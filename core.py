# obsidian_exporter_full.py
"""
Полнофункциональный Obsidian Exporter (tkinter GUI) — ВЕРСИЯ С ИСПРАВЛЕНИЕМ ПУТЕЙ
- Абсолютные пути для шаблонов, временных файлов и итогов
- Автопоиск/скачивание eisvogel (multi-file) в папку templates рядом со скриптом
- Поддержка Обсидиан [[links]], рекурсивный обход, защита от циклов
- Экспорт: PDF (pandoc + xelatex), HTML, DOCX, EPUB
- Preview (HTML), сжатие изображений (локальная копия), выбор шрифтов, пресеты тем
- 4 способа выбора стартовой заметки: drag&drop / file picker / JSON от плагина / obsidian:// URL
- JSON watcher (опционально)
"""
import os
import re
import sys
import json
import time
import shutil
import tempfile
import threading
import urllib.request
import subprocess
import webbrowser
from pathlib import Path
from tkinter import (
    Tk, Frame, Label, Entry, Button, Text, Scrollbar, END, StringVar, BooleanVar,
    filedialog, messagebox, colorchooser
)
from tkinter.ttk import Combobox, Progressbar, Checkbutton

import self
from PIL import Image, ImageFile, Image

ImageFile.LOAD_TRUNCATED_IMAGES = True

# ----------------- BASE DIR / TEMPLATES -----------------
if getattr(sys, "frozen", False):
    # for PyInstaller single-file exe
    BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(sys.executable)))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")
os.makedirs(TEMPLATES_DIR, exist_ok=True)

# raw multi-file Eisvogel (we will save it as 'eisvogel.latex' inside templates)
TEMPLATE_RAW_URL = "https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/template-multi-file/eisvogel.latex"
TEMPLATE_BASE_NAME = "eisvogel.latex"
TEMPLATE_BASE_PATH = os.path.join(TEMPLATES_DIR, TEMPLATE_BASE_NAME)
TEMPLATE_DARK_NAME = "eisvogel-dark.latex"
TEMPLATE_LIGHT_NAME = "eisvogel-light.latex"
TEMPLATE_DARK_PATH = os.path.join(TEMPLATES_DIR, TEMPLATE_DARK_NAME)
TEMPLATE_LIGHT_PATH = os.path.join(TEMPLATES_DIR, TEMPLATE_LIGHT_NAME)

CONFIG_FILE = os.path.join(BASE_DIR, "obs_exporter_config.json")

# ----------------- Defaults -----------------
KNOWN_CYRILLIC_FONTS = [
    "DejaVu Sans", "DejaVu Serif", "Noto Sans", "Noto Serif",
    "Arial", "Times New Roman", "Liberation Sans", "PT Sans",
    "Roboto", "Segoe UI", "Calibri", "Georgia"
]

PRESETS = {
    "Obsidian Dark": {"accent": "#7C4DFF", "bg": "#0F1115", "text": "#E6E6E6"},
    "Obsidian Light": {"accent": "#7C4DFF", "bg": "#FFFFFF", "text": "#222222"},
    "Clean Docs": {"accent": "#2E7D32", "bg": "#FFFFFF", "text": "#222222"},
    "Midnight": {"accent": "#4DA3FF", "bg": "#0B1220", "text": "#E0E6F0"}
}

LINK_RE = re.compile(r"\[\[([^\]\|#]+)(?:#([^\]\|]+))?(?:\|[^\]]+)?\]\]")
IMAGE_RE = re.compile(r"!\[\[([^\]]+)\]\]")

# ----------------- Utilities -----------------
def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print("Config save error:", e)

def slugify(s: str) -> str:
    s = s.strip().lower()
    s = re.sub(r"\s+", "-", s)
    s = re.sub(r"[^\w\-]", "", s)
    return s

def log_append(text_widget: Text, s: str):
    text_widget.insert(END, s + "\n")
    text_widget.see(END)

# ----------------- Template handling -----------------
def find_local_template():
    """
    Ищет локальный шаблон рядом со скриптом (в templates/ и в BASE_DIR).
    Возвращает абсолютный путь или None.
    """
    candidates = [
        TEMPLATE_BASE_PATH,
        os.path.join(TEMPLATES_DIR, "eisvogel.tex"),
        os.path.join(BASE_DIR, "eisvogel.latex"),
        os.path.join(BASE_DIR, "eisvogel.tex"),
        os.path.join(TEMPLATES_DIR, "eisvogel.latex"),
    ]
    for c in candidates:
        if c and os.path.isfile(c):
            return os.path.abspath(c)

    # Поиск по имени "eisvogel" в BASE_DIR (рекурсивно)
    for root, dirs, files in os.walk(BASE_DIR):
        for fn in files:
            if "eisvogel" in fn.lower():
                return os.path.abspath(os.path.join(root, fn))
    return None

def verify_template_content(text: str) -> bool:
    """
    Быстрая эвристика: шаблон должен содержать \begin{document} и/или $body$.
    Возвращает True если это похоже на корректный LaTeX шаблон.
    """
    if not text or len(text) < 200:
        return False
    lowered = text.lower()
    if r"\begin{document}" in text:
        return True
    if "$body$" in text or "{body}" in text:
        return True
    # возможно шаблон в формате .tex с другими маркерами — как fallback допускаем наличие '\documentclass'
    if r"\documentclass" in text:
        return True
    return False

def download_template(log_widget=None):
    """
    Гарантированно пытается вернуть абсолютный путь к корректному eisvogel-шаблону.
    1) если есть локальный — вернёт его;
    2) иначе по очереди попробует список raw-URL;
    3) если ничего не найдено/валидно — бросит RuntimeError с понятной инструкцией.
    """
    # 1) локальный
    local = find_local_template()
    if local:
        if log_widget: log_append(log_widget, f"Using local template: {local}")
        return local

    # 2) список кандидатов raw URL (попробовать по очереди)
    candidate_raw_urls = [
        # canonical multi-file template (raw) - основной
        "https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/template-multi-file/eisvogel.latex",
        # основной .tex в корне репозитория (альтернатива)
        "https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/eisvogel.tex",
        # форк enhuiz (если нужен именно он)
        "https://raw.githubusercontent.com/enhuiz/eisvogel/master/eisvogel.tex",
        # запасной: прямой .latex в master (если есть)
        "https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/eisvogel.latex",
    ]

    last_errs = []
    target_path = os.path.abspath(TEMPLATE_BASE_PATH)

    for url in candidate_raw_urls:
        try:
            if log_widget: log_append(log_widget, f"Trying download from: {url}")
            req = urllib.request.urlopen(url, timeout=15)
            if req.getcode() != 200:
                last_errs.append((url, f"HTTP {req.getcode()}"))
                if log_widget: log_append(log_widget, f"  -> HTTP {req.getcode()}")
                continue
            raw_bytes = req.read()
            try:
                text = raw_bytes.decode("utf-8")
            except Exception:
                text = raw_bytes.decode("latin-1", errors="replace")
            # verify content
            if not verify_template_content(text):
                last_errs.append((url, "content check failed (no \\begin{document} / $body$)"))
                if log_widget: log_append(log_widget, f"  -> downloaded but verification failed")
                continue
            # write to templates dir
            os.makedirs(os.path.dirname(target_path), exist_ok=True)
            with open(target_path, "w", encoding="utf-8") as f:
                f.write(text)
            if log_widget: log_append(log_widget, f"Template saved to: {target_path}")
            return os.path.abspath(target_path)
        except urllib.error.HTTPError as e:
            last_errs.append((url, f"HTTPError {e.code}"))
            if log_widget: log_append(log_widget, f"  -> HTTPError {e.code} for {url}")
            continue
        except urllib.error.URLError as e:
            last_errs.append((url, f"URLError {e}"))
            if log_widget: log_append(log_widget, f"  -> URLError {e} for {url}")
            continue
        except Exception as e:
            last_errs.append((url, str(e)))
            if log_widget: log_append(log_widget, f"  -> Exception {e} for {url}")
            continue

    # 3) ничего не подошло — сообщить пользователю и дать ручные ссылки
    msg_lines = [
        "Не удалось автоматически скачать корректный шаблон Eisvogel.",
        "Попробуй вручную скачать один из этих raw-файлов и положить как templates/eisvogel.latex рядом со скриптом:",
        "",
        "1) Wandmalfarbe (multi-file):",
        "   https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/template-multi-file/eisvogel.latex",
        "",
        "2) Wandmalfarbe (single-file):",
        "   https://raw.githubusercontent.com/Wandmalfarbe/pandoc-latex-template/master/eisvogel.tex",
        "",
        "3) Форк enhuiz (альтернатива):",
        "   https://raw.githubusercontent.com/enhuiz/eisvogel/master/eisvogel.tex",
        "",
        "После скачивания перезапусти экспортёр. Последние ошибки при попытках скачивания:",
    ]
    for u, e in last_errs:
        msg_lines.append(f" - {u} -> {e}")

    full_msg = "\n".join(msg_lines)
    if log_widget:
        log_append(log_widget, full_msg)
    raise RuntimeError(full_msg)

def create_theme_templates(base_template_path: str, accent_hex: str, font_for_tex: str, log_widget=None):
    """
    Create dark/light templates in templates dir from base_template_path.
    Returns (dark_abs, light_abs)
    """
    base_abs = os.path.abspath(base_template_path)
    if not os.path.isfile(base_abs):
        raise FileNotFoundError(f"Base template not found: {base_abs}")
    with open(base_abs, "r", encoding="utf-8") as f:
        base = f.read()

    # set font
    if font_for_tex and (font_for_tex.lower().endswith(".ttf") or font_for_tex.lower().endswith(".otf") or os.path.isabs(font_for_tex)):
        font_tex = font_for_tex.replace("\\", "/")
        if "\\setmainfont" in base:
            base2 = re.sub(r"\\setmainfont\{[^\}]*\}", f"\\setmainfont{{{font_tex}}}", base)
        else:
            base2 = base.replace("\\usepackage{fontspec}", "\\usepackage{fontspec}\n\\setmainfont{" + font_tex + "}")
    else:
        if font_for_tex:
            if "\\setmainfont" in base:
                base2 = re.sub(r"\\setmainfont\{[^\}]*\}", f"\\setmainfont{{{font_for_tex}}}", base)
            else:
                base2 = base.replace("\\usepackage{fontspec}", "\\usepackage{fontspec}\n\\setmainfont{" + font_for_tex + "}")
        else:
            base2 = base

    accent_rgb = tuple(int(accent_hex.lstrip("#")[i:i+2], 16) for i in (0,2,4))

    dark_txt = base2.replace("\\definecolor{chaptercolor}", f"\\definecolor{{chaptercolor}}{{RGB}}{{{accent_rgb[0]},{accent_rgb[1]},{accent_rgb[2]}}}")
    dark_txt = dark_txt.replace("\\definecolor{titlepagecolor}", "\\definecolor{titlepagecolor}{rgb}{0.07,0.07,0.07}")
    dark_txt = dark_txt.replace("\\definecolor{grey}", "\\definecolor{grey}{gray}{0.12}")
    dark_txt = dark_txt.replace("\\definecolor{lightgrey}", "\\definecolor{lightgrey}{gray}{0.18}")
    dark_path = os.path.abspath(TEMPLATE_DARK_PATH)
    with open(dark_path, "w", encoding="utf-8") as f:
        f.write(dark_txt)

    light_txt = base2.replace("\\definecolor{chaptercolor}", f"\\definecolor{{chaptercolor}}{{RGB}}{{{accent_rgb[0]},{accent_rgb[1]},{accent_rgb[2]}}}")
    light_txt = light_txt.replace("\\definecolor{titlepagecolor}", "\\definecolor{titlepagecolor}{rgb}{0.95,0.95,0.95}")
    light_txt = light_txt.replace("\\definecolor{grey}", "\\definecolor{grey}{gray}{0.92}")
    light_txt = light_txt.replace("\\definecolor{lightgrey}", "\\definecolor{lightgrey}{gray}{0.98}")
    light_path = os.path.abspath(TEMPLATE_LIGHT_PATH)
    with open(light_path, "w", encoding="utf-8") as f:
        f.write(light_txt)

    if log_widget:
        log_append(log_widget, f"Theme templates created: {dark_path}, {light_path}")
    return dark_path, light_path

# ----------------- Fonts detection -----------------
def available_cyrillic_fonts():
    try:
        import tkinter.font as tkfont
        fams = list(tkfont.families())
    except Exception:
        fams = []
    present = [f for f in KNOWN_CYRILLIC_FONTS if f in fams]
    if not present and fams:
        present = fams[:8]
    if not present:
        present = KNOWN_CYRILLIC_FONTS[:6]
    return present

# ----------------- Notes discovery & recursion -----------------
def find_note_path(vault_root: str, note_name: str):
    # try direct and underscore variants then search tree
    candidates = [
        os.path.join(vault_root, note_name + ".md"),
        os.path.join(vault_root, note_name.replace(" ", "_") + ".md"),
        os.path.join(vault_root, note_name)
    ]
    for c in candidates:
        if os.path.isfile(c):
            return os.path.abspath(c)
    for root, dirs, files in os.walk(vault_root):
        for fn in files:
            if fn.lower() == (note_name + ".md").lower() or fn.lower() == (note_name.replace(" ", "_") + ".md").lower():
                return os.path.abspath(os.path.join(root, fn))
    return None

def collect_recursive_from_file(start_md_path: str, log_widget=None, progress_cb=None):
    vault_root = os.path.dirname(start_md_path)
    start_name = os.path.splitext(os.path.basename(start_md_path))[0]
    visited = set()
    order = []

    def process(name):
        if name in visited:
            return
        visited.add(name)
        path = find_note_path(vault_root, name)
        if not path:
            order.append(("MISSING", name))
            if log_widget: log_append(log_widget, f"⚠️ Not found: {name}")
            return
        order.append(("NOTE", path))
        if log_widget: log_append(log_widget, f"Added note: {path}")
        try:
            with open(path, "r", encoding="utf-8") as f:
                txt = f.read()
        except Exception as e:
            if log_widget: log_append(log_widget, f"Read error {path}: {e}")
            return
        for m in LINK_RE.finditer(txt):
            linked = m.group(1).strip()
            if progress_cb: progress_cb(f"Found link: {linked}")
            process(linked)

    process(start_name)
    return order

# ----------------- Build compiled markdown -----------------
def build_compiled_markdown_from_order(order, output_md_path, vault_root_hint, log_widget=None, images_tempdir=None, progress_cb=None):
    anchors = {}
    for kind, item in order:
        if kind == "NOTE":
            base = os.path.splitext(os.path.basename(item))[0]
            anchors[base] = slugify(base)

    out_lines = []
    total = len(order)
    i = 0
    for kind, item in order:
        i += 1
        if progress_cb: progress_cb(f"Processing {i}/{total}")
        if kind == "MISSING":
            out_lines.append(f"# ⚠️ Not found: {item}\n\n")
            continue
        path = item
        base = os.path.splitext(os.path.basename(path))[0]
        anchor = anchors.get(base, slugify(base))
        title = base.replace("_", " ")
        out_lines.append(f"# {title} {{#{anchor}}}\n")
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
        except Exception as e:
            out_lines.append(f"> Error reading: {e}\n")
            continue

        # images: ![[img]] -> ![img](relpath-to-temp-or-vault)
        def img_repl(m):
            imgname = m.group(1)
            found = None
            for r, d, files in os.walk(vault_root_hint):
                if imgname in files:
                    full = os.path.join(r, imgname)
                    if images_tempdir:
                        dst = os.path.join(images_tempdir, imgname)
                        rel = os.path.relpath(dst, os.path.dirname(output_md_path)).replace("\\", "/")
                        found = rel
                    else:
                        rel = os.path.relpath(full, os.path.dirname(output_md_path)).replace("\\", "/")
                        found = rel
                    break
            if found:
                return f"![{imgname}]({found})"
            else:
                return f"![{imgname}]({imgname})"

        content = IMAGE_RE.sub(img_repl, content)

        # links [[Note]] and [[Note#Heading]]
        def link_repl(m):
            note = m.group(1).strip()
            heading = m.group(2)
            target_anchor = anchors.get(note)
            if not target_anchor:
                return f"[{note}]"
            if heading:
                hslug = slugify(heading)
                return f"[{heading}](#{target_anchor}-{hslug})"
            else:
                return f"[{note}](#{target_anchor})"
        content = LINK_RE.sub(link_repl, content)

        # add ids to headings inside the note
        def add_heading_ids(line):
            m = re.match(r"^(#{1,6})\s+(.*)", line)
            if not m:
                return line
            hashes = m.group(1)
            title_text = m.group(2).strip()
            if re.search(r"\{\#[^\}]+\}\s*$", title_text):
                return line
            hslug = slugify(title_text)
            return f"{hashes} {title_text} {{#{anchor}-{hslug}}}"

        lines = [add_heading_ids(ln) for ln in content.splitlines()]
        out_lines.append("\n".join(lines) + "\n\n\\newpage\n\n")

    with open(output_md_path, "w", encoding="utf-8") as out:
        out.write("\n".join(out_lines))
    if log_widget: log_append(log_widget, f"Compiled markdown: {os.path.abspath(output_md_path)}")
    return output_md_path

# ----------------- Images: copy & compress (temp) -----------------
def copy_and_compress_images(vault_root, temp_images_dir, max_width=1600, quality=85, log_widget=None, progress_cb=None):
    os.makedirs(temp_images_dir, exist_ok=True)
    count = 0
    for root, dirs, files in os.walk(vault_root):
        for fn in files:
            if fn.lower().endswith((".png", ".jpg", ".jpeg")):
                src = os.path.join(root, fn)
                dst = os.path.join(temp_images_dir, fn)
                try:
                    img = Image.open(src)
                    if img.mode in ("RGBA", "LA"):
                        bg = Image.new("RGB", img.size, (255,255,255))
                        bg.paste(img, mask=img.split()[3])
                        img = bg
                    w, h = img.size
                    if w > max_width:
                        new_h = int(max_width * h / w)
                        img = img.resize((max_width, new_h), Image.LANCZOS)
                    ext = os.path.splitext(fn)[1].lower()
                    if ext in (".jpg", ".jpeg"):
                        img.save(dst, "JPEG", quality=quality, optimize=True)
                    else:
                        img.save(dst, "PNG", optimize=True)
                    count += 1
                    if log_widget: log_append(log_widget, f"Image processed: {src}")
                    if progress_cb: progress_cb(f"Image: {fn}")
                except Exception as e:
                    if log_widget: log_append(log_widget, f"Image error {src}: {e}")
    return count

# ----------------- Pandoc wrappers (use absolute paths & log stderr) -----------------
def run_cmd(cmd, log_widget=None):
    try:
        res = subprocess.run(cmd, check=True, capture_output=True, text=True)
        if log_widget and res.stdout:
            log_append(log_widget, res.stdout.strip())
        return True, res.stdout, res.stderr
    except subprocess.CalledProcessError as e:
        if log_widget:
            if e.stdout:
                log_append(log_widget, e.stdout.strip())
            if e.stderr:
                log_append(log_widget, e.stderr.strip())
        return False, e.stdout if hasattr(e, "stdout") else "", e.stderr if hasattr(e, "stderr") else str(e)

def pandoc_to_html(md_path, html_path, log_widget=None):
    md_abs = os.path.abspath(md_path)
    html_abs = os.path.abspath(html_path)
    cmd = ["pandoc", md_abs, "-o", html_abs, "--from", "markdown", "--standalone"]
    ok, out, err = run_cmd(cmd, log_widget=log_widget)
    if ok and log_widget: log_append(log_widget, f"HTML created: {html_abs}")
    return ok

def pandoc_to_pdf(md_path, pdf_path, template_path, pdf_engine="xelatex", log_widget=None):
    md_abs = os.path.abspath(md_path)
    pdf_abs = os.path.abspath(pdf_path)
    tpl_abs = os.path.abspath(template_path) if template_path else None
    cmd = ["pandoc", md_abs, "-o", pdf_abs, "--from", "markdown", f"--pdf-engine={pdf_engine}"]
    if tpl_abs:
        cmd += ["--template", tpl_abs]
    cmd += ["--toc", "--number-sections", "--highlight-style", "tango"]
    ok, out, err = run_cmd(cmd, log_widget=log_widget)
    if ok and log_widget: log_append(log_widget, f"PDF created: {pdf_abs}")
    return ok

def pandoc_generic(md_path, out_path, fmt, template=None, pdf_engine="xelatex", log_widget=None):
    if fmt == "pdf":
        return pandoc_to_pdf(md_path, out_path, template, pdf_engine=pdf_engine, log_widget=log_widget)
    else:
        md_abs = os.path.abspath(md_path)
        out_abs = os.path.abspath(out_path)
        cmd = ["pandoc", md_abs, "-o", out_abs, "--from", "markdown"]
        ok, out, err = run_cmd(cmd, log_widget=log_widget)
        if ok and log_widget: log_append(log_widget, f"{fmt.upper()} created: {out_abs}")
        return ok

# ----------------- Obsidian URL & JSON parsing -----------------
def parse_obsidian_url(url: str):
    try:
        if not url.startswith("obsidian://"):
            return (None, None)
        q = url.split("?", 1)[1] if "?" in url else ""
        import urllib.parse
        params = urllib.parse.parse_qs(q)
        vault = params.get("vault", [None])[0]
        file = params.get("file", [None])[0]
        if file:
            file = urllib.parse.unquote(file)
        return (vault, file)
    except Exception:
        return (None, None)

def read_active_json(json_path: str):
    try:
        with open(json_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

# ----------------- JSON watcher -----------------
def start_json_watcher(json_path: str, callback, stop_event: threading.Event, log_widget=None):
    last_mtime = None
    while not stop_event.is_set():
        try:
            if os.path.exists(json_path):
                m = os.path.getmtime(json_path)
                if last_mtime is None or m != last_mtime:
                    last_mtime = m
                    data = read_active_json(json_path)
                    if data:
                        callback(data)
                        if log_widget: log_append(log_widget, f"JSON updated: {json_path}")
        except Exception as e:
            if log_widget: log_append(log_widget, f"Watcher error: {e}")
        time.sleep(0.8)

# ----------------- GUI -----------------
class ExporterApp:
    def __init__(self, root):
        self.root = root
        root.title("Obsidian Exporter — Full (fixed paths)")
        root.geometry("980x720")

        self.cfg = load_config()

        # state variables
        self.custom_ttf = StringVar(value=self.cfg.get("custom_ttf", ""))
        self.font_choice = StringVar(value=self.cfg.get("font", "DejaVu Sans"))
        self.preset_choice = StringVar(value=self.cfg.get("preset", "Obsidian Dark"))
        self.accent_color = self.cfg.get("accent", PRESETS[self.preset_choice.get()]["accent"])
        self.compress_images = BooleanVar(value=self.cfg.get("compress_images", True))
        self.max_img_w = StringVar(value=str(self.cfg.get("max_img_w", 1600)))
        self.jpeg_q = StringVar(value=str(self.cfg.get("jpeg_q", 85)))
        self.auto_watch_json = BooleanVar(value=self.cfg.get("auto_watch_json", False))
        self.json_watch_thread = None
        self.json_stop_event = None

        # optional explicit executables
        self.pandoc_path_var = StringVar(value=self.cfg.get("pandoc_path", "pandoc"))
        self.xelatex_path_var = StringVar(value=self.cfg.get("xelatex_path", "xelatex"))

        # Top - file selection & inputs
        top = Frame(root)
        top.pack(fill="x", padx=8, pady=6)

        Label(top, text="Main Markdown (.md) — drag & drop or choose:").grid(row=0, column=0, sticky="w")
        self.entry_md = Entry(top, width=85)
        self.entry_md.grid(row=1, column=0, columnspan=3, padx=6, pady=4)
        Button(top, text="Choose file", command=self.choose_md_file).grid(row=1, column=3, padx=6)

        Label(top, text="Active-note JSON (from plugin) (optional):").grid(row=2, column=0, sticky="w", pady=4)
        self.entry_json = Entry(top, width=70)
        self.entry_json.grid(row=3, column=0, columnspan=2, padx=6)
        Button(top, text="Choose JSON", command=self.choose_json).grid(row=3, column=2, padx=6)
        Button(top, text="Load JSON once", command=self.load_from_json).grid(row=3, column=3, padx=6)
        Checkbutton(top, text="Auto watch JSON", variable=self.auto_watch_json).grid(row=4, column=0, sticky="w", padx=6, pady=4)

        Label(top, text="Or paste obsidian://open?... URL:").grid(row=5, column=0, sticky="w", pady=4)
        self.entry_url = Entry(top, width=85)
        self.entry_url.grid(row=6, column=0, columnspan=3, padx=6)
        Button(top, text="Use URL (resolve)", command=self.use_obsidian_url).grid(row=6, column=3, padx=6)

        # executables frame
        execf = Frame(root)
        execf.pack(fill="x", padx=8, pady=4)
        Label(execf, text="Pandoc executable (optional absolute path):").grid(row=0, column=0, sticky="w")
        Entry(execf, textvariable=self.pandoc_path_var, width=60).grid(row=0, column=1, padx=6)
        Label(execf, text="XeLaTeX (pdf-engine) path:").grid(row=1, column=0, sticky="w")
        Entry(execf, textvariable=self.xelatex_path_var, width=60).grid(row=1, column=1, padx=6)

        # Settings frame
        cfgf = Frame(root, relief="groove", borderwidth=1)
        cfgf.pack(fill="x", padx=8, pady=6)

        Label(cfgf, text="Preset theme:").grid(row=0, column=0, sticky="w", padx=6)
        self.pres_cb = Combobox(cfgf, values=list(PRESETS.keys()), textvariable=self.preset_choice, width=25)
        self.pres_cb.grid(row=0, column=1, padx=6)
        Button(cfgf, text="Accent color...", command=self.choose_accent).grid(row=0, column=2, padx=6)

        Label(cfgf, text="Font (Cyrillic-safe):").grid(row=1, column=0, sticky="w", padx=6, pady=6)
        fonts = available_cyrillic_fonts()
        self.font_cb = Combobox(cfgf, values=fonts, textvariable=self.font_choice, width=30)
        self.font_cb.grid(row=1, column=1, padx=6)
        Button(cfgf, text="Choose TTF...", command=self.choose_ttf).grid(row=1, column=2, padx=6)

        Label(cfgf, text="Image options:").grid(row=2, column=0, sticky="w", padx=6)
        Checkbutton(cfgf, text="Compress images (local copy)", variable=self.compress_images).grid(row=2, column=1, sticky="w")
        Label(cfgf, text="Max width px:").grid(row=3, column=0, sticky="w", padx=6, pady=6)
        Entry(cfgf, textvariable=self.max_img_w, width=8).grid(row=3, column=1, sticky="w")
        Label(cfgf, text="JPEG quality:").grid(row=3, column=2, sticky="w")
        Entry(cfgf, textvariable=self.jpeg_q, width=6).grid(row=3, column=3, sticky="w")

        # Format options
        fmtf = Frame(root)
        fmtf.pack(fill="x", padx=8, pady=6)
        self.chk_pdf = BooleanVar(value=True); Checkbutton(fmtf, text="PDF", variable=self.chk_pdf).pack(side="left", padx=6)
        self.chk_html = BooleanVar(value=True); Checkbutton(fmtf, text="HTML", variable=self.chk_html).pack(side="left", padx=6)
        self.chk_docx = BooleanVar(value=False); Checkbutton(fmtf, text="DOCX", variable=self.chk_docx).pack(side="left", padx=6)
        self.chk_epub = BooleanVar(value=False); Checkbutton(fmtf, text="EPUB", variable=self.chk_epub).pack(side="left", padx=6)

        # Actions
        btnf = Frame(root)
        btnf.pack(fill="x", padx=8, pady=6)
        Button(btnf, text="Preview (HTML)", command=lambda: threading.Thread(target=self.preview).start()).pack(side="left", padx=6)
        Button(btnf, text="Export", command=lambda: threading.Thread(target=self.export_all).start()).pack(side="left", padx=6)
        Button(btnf, text="Save settings", command=self.save_settings).pack(side="right", padx=6)

        # Progress & log
        mid = Frame(root)
        mid.pack(fill="both", expand=True, padx=8, pady=6)
        self.progress = Progressbar(mid, orient="horizontal", mode="determinate")
        self.progress.pack(fill="x", pady=6)
        self.log = Text(mid, height=18)
        self.log.pack(fill="both", expand=True, side="left")
        sb = Scrollbar(mid, command=self.log.yview)
        sb.pack(side="right", fill="y")
        self.log.configure(yscrollcommand=sb.set)

        # load config to UI
        self.apply_cfg_to_ui()

        # auto watch JSON if requested
        if self.auto_watch_json.get():
            self.start_json_watcher_if_needed()

    # UI helpers
    def choose_md_file(self):
        p = filedialog.askopenfilename(title="Choose main markdown", filetypes=[("Markdown","*.md")])
        if p:
            self.entry_md.delete(0, END)
            self.entry_md.insert(0, os.path.abspath(p))

    def choose_json(self):
        p = filedialog.askopenfilename(title="Choose active-note JSON", filetypes=[("JSON","*.json"),("All","*.*")])
        if p:
            self.entry_json.delete(0, END)
            self.entry_json.insert(0, os.path.abspath(p))

    def choose_ttf(self):
        p = filedialog.askopenfilename(title="Choose TTF/OTF font", filetypes=[("Fonts","*.ttf;*.otf")])
        if p:
            self.custom_ttf.set(p)
            self.font_choice.set(p)
            log_append(self.log, f"Custom font set: {p}")

    def choose_accent(self):
        c = colorchooser.askcolor(title="Choose accent color")
        if c and c[1]:
            self.accent_color = c[1]
            log_append(self.log, f"Accent color set: {self.accent_color}")

    def apply_cfg_to_ui(self):
        cfg = self.cfg
        if cfg.get("main_md"):
            self.entry_md.delete(0, END); self.entry_md.insert(0, cfg["main_md"])
        if cfg.get("json_path"):
            self.entry_json.delete(0, END); self.entry_json.insert(0, cfg["json_path"])
        if cfg.get("obs_url"):
            self.entry_url.delete(0, END); self.entry_url.insert(0, cfg["obs_url"])
        if cfg.get("pandoc_path"):
            self.pandoc_path_var.set(cfg["pandoc_path"])
        if cfg.get("xelatex_path"):
            self.xelatex_path_var.set(cfg["xelatex_path"])
        if cfg.get("custom_ttf"):
            self.custom_ttf.set(cfg["custom_ttf"])
            self.font_choice.set(cfg.get("font", self.font_choice.get()))

    def save_settings(self):
        cfg = {
            "main_md": self.entry_md.get().strip(),
            "json_path": self.entry_json.get().strip(),
            "obs_url": self.entry_url.get().strip(),
            "font": self.font_choice.get(),
            "custom_ttf": self.custom_ttf.get(),
            "preset": self.preset_choice.get(),
            "accent": getattr(self, "accent_color", PRESETS[self.preset_choice.get()]["accent"]),
            "compress_images": self.compress_images.get(),
            "max_img_w": int(self.max_img_w.get()),
            "jpeg_q": int(self.jpeg_q.get()),
            "auto_watch_json": self.auto_watch_json.get(),
            "pandoc_path": self.pandoc_path_var.get(),
            "xelatex_path": self.xelatex_path_var.get()
        }
        save_config(cfg)
        messagebox.showinfo("Saved", "Settings saved to " + CONFIG_FILE)

    # JSON handling
    def load_from_json(self):
        jp = self.entry_json.get().strip()
        if not jp:
            messagebox.showwarning("JSON", "Specify path to JSON file from plugin")
            return
        data = read_active_json(jp)
        if not data:
            messagebox.showerror("Read JSON", "Cannot read JSON or JSON invalid")
            return
        if data.get("absPath") and os.path.isfile(data["absPath"]):
            self.entry_md.delete(0, END); self.entry_md.insert(0, data["absPath"]); log_append(self.log, f"Loaded from JSON absPath: {data['absPath']}"); return
        if data.get("path"):
            vault_root = os.path.dirname(jp)
            p = find_note_path(vault_root, data["path"].replace("\\", "/"))
            if p:
                self.entry_md.delete(0, END); self.entry_md.insert(0, p); log_append(self.log, f"Loaded from JSON relative path: {p}"); return
        if data.get("obsidian_url"):
            vault, file = parse_obsidian_url(data["obsidian_url"])
            if file:
                vault_root = os.path.dirname(jp)
                p = find_note_path(vault_root, file)
                if p:
                    self.entry_md.delete(0, END); self.entry_md.insert(0, p); log_append(self.log, f"Loaded from JSON obsidian_url: {p}"); return
        messagebox.showwarning("Not found", "Could not resolve path from JSON")

    def use_obsidian_url(self):
        url = self.entry_url.get().strip()
        if not url:
            messagebox.showwarning("URL", "Paste obsidian://open?... URL")
            return
        vault, file = parse_obsidian_url(url)
        if not file:
            messagebox.showerror("Parse", "Cannot parse Obsidian URL")
            return
        vault_root = filedialog.askdirectory(title="Select Vault root to resolve file path")
        if not vault_root:
            return
        p = find_note_path(vault_root, file)
        if p:
            self.entry_md.delete(0, END); self.entry_md.insert(0, p); log_append(self.log, f"Loaded from URL resolved: {p}")
        else:
            messagebox.showerror("Not found", "Could not find file in selected Vault root")

    # JSON watcher
    def start_json_watcher_if_needed(self):
        jp = self.entry_json.get().strip()
        if not jp or not os.path.exists(jp):
            log_append(self.log, "JSON watcher: file not specified or does not exist.")
            return
        if self.json_watch_thread and self.json_watch_thread.is_alive():
            log_append(self.log, "Watcher already running.")
            return
        self.json_stop_event = threading.Event()
        self.json_watch_thread = threading.Thread(target=start_json_watcher, args=(jp, self._on_json_change, self.json_stop_event, self.log), daemon=True)
        self.json_watch_thread.start()
        log_append(self.log, "JSON watcher started.")

    def stop_json_watcher(self):
        if self.json_stop_event:
            self.json_stop_event.set()
            self.json_watch_thread = None
            log_append(self.log, "JSON watcher stopped.")

    def _on_json_change(self, data):
        def apply():
            if data.get("absPath") and os.path.isfile(data["absPath"]):
                self.entry_md.delete(0, END); self.entry_md.insert(0, data["absPath"])
                log_append(self.log, f"Auto-loaded absPath from JSON: {data['absPath']}")
            elif data.get("path"):
                vault_root = os.path.dirname(self.entry_json.get().strip())
                p = find_note_path(vault_root, data["path"])
                if p:
                    self.entry_md.delete(0, END); self.entry_md.insert(0, p)
                    log_append(self.log, f"Auto-loaded relative path from JSON: {p}")
            elif data.get("obsidian_url"):
                self.entry_url.delete(0, END); self.entry_url.insert(0, data.get("obsidian_url"))
                log_append(self.log, "Auto-loaded obsidian_url from JSON")
        self.root.after(1, apply)

    # Preview & Export
    def preview(self):
        md = self.entry_md.get().strip()
        if not md or not os.path.isfile(md):
            messagebox.showwarning("Select", "Choose the main .md file")
            return
        try:
            self.progress['value'] = 0; self.progress.update()
            log_append(self.log, "=== Preview (HTML) ===")
            base_tpl = download_template(self.log)
            preset = PRESETS.get(self.preset_choice.get(), PRESETS["Obsidian Dark"])
            accent = getattr(self, "accent_color", preset["accent"])
            font_for_tex = self.font_choice.get() if not self.custom_ttf.get() else self.custom_ttf.get()
            tpl_dark, tpl_light = create_theme_templates(base_tpl, accent, font_for_tex, log_widget=self.log)

            order = collect_recursive_from_file(md, log_widget=self.log, progress_cb=lambda s: log_append(self.log, s))
            tmp_md = tempfile.NamedTemporaryFile(delete=False, suffix=".md", mode="w", encoding="utf-8")
            tmp_md_path = os.path.abspath(tmp_md.name)
            temp_images = None
            if self.compress_images.get():
                temp_images = tempfile.mkdtemp(prefix="obs_images_")
                copy_and_compress_images(os.path.dirname(md), temp_images, max_width=int(self.max_img_w.get()), quality=int(self.jpeg_q.get()), log_widget=self.log, progress_cb=lambda s: log_append(self.log, s))
            build_compiled_markdown_from_order(order, tmp_md_path, os.path.dirname(md), log_widget=self.log, images_tempdir=temp_images, progress_cb=lambda s: log_append(self.log, s))
            tmp_md.close()
            tmp_html = tempfile.NamedTemporaryFile(delete=False, suffix=".html")
            tmp_html.close()

            # Use configured pandoc path if provided
            orig_path = os.environ.get("PATH", "")
            pandoc_exe = self.pandoc_path_var.get().strip() or "pandoc"
            # try running pandoc HTML
            ok = pandoc_to_html(tmp_md_path, tmp_html.name, log_widget=self.log)
            if ok:
                webbrowser.open("file://" + os.path.abspath(tmp_html.name))
                log_append(self.log, f"Preview opened: {tmp_html.name}")
            try: os.remove(tmp_md_path)
            except: pass
            if temp_images: shutil.rmtree(temp_images, ignore_errors=True)
        except Exception as e:
            messagebox.showerror("Preview error", str(e)); log_append(self.log, f"Preview exception: {e}")

    def export_all(self):
        md = self.entry_md.get().strip()
        if not md or not os.path.isfile(md):
            messagebox.showwarning("Select", "Choose the main .md file")
            return
        folder = filedialog.askdirectory(title="Choose export folder")
        if not folder:
            return
        try:
            log_append(self.log, "=== Export start ===")
            base_tpl = download_template(self.log)
            preset = PRESETS.get(self.preset_choice.get(), PRESETS["Obsidian Dark"])
            accent = getattr(self, "accent_color", preset["accent"])
            font_for_tex = self.font_choice.get() if not self.custom_ttf.get() else self.custom_ttf.get()
            tpl_dark, tpl_light = create_theme_templates(base_tpl, accent, font_for_tex, log_widget=self.log)

            order = collect_recursive_from_file(md, log_widget=self.log, progress_cb=lambda s: log_append(self.log, s))
            tmp_md = tempfile.NamedTemporaryFile(delete=False, suffix=".md", mode="w", encoding="utf-8")
            tmp_md_path = os.path.abspath(tmp_md.name)
            images_temp = None
            if self.compress_images.get():
                images_temp = tempfile.mkdtemp(prefix="obs_images_")
                copy_and_compress_images(os.path.dirname(md), images_temp, max_width=int(self.max_img_w.get()), quality=int(self.jpeg_q.get()), log_widget=self.log, progress_cb=lambda s: log_append(self.log, s))
            build_compiled_markdown_from_order(order, tmp_md_path, os.path.dirname(md), log_widget=self.log, images_tempdir=images_temp, progress_cb=lambda s: log_append(self.log, s))
            tmp_md.close()

            # formats
            if self.chk_html.get():
                out_html = os.path.join(folder, "export.html")
                pandoc_generic(tmp_md_path, out_html, "html", log_widget=self.log)
            if self.chk_docx.get():
                out_docx = os.path.join(folder, "export.docx")
                pandoc_generic(tmp_md_path, out_docx, "docx", log_widget=self.log)
            if self.chk_epub.get():
                out_epub = os.path.join(folder, "export.epub")
                pandoc_generic(tmp_md_path, out_epub, "epub", log_widget=self.log)
            if self.chk_pdf.get():
                tpl = tpl_light if self.preset_choice.get() in ("Obsidian Light", "Clean Docs") else tpl_dark
                out_pdf = os.path.join(folder, "export.pdf")
                # use configured xelatex path if set
                pdf_engine = self.xelatex_path_var.get().strip() or "xelatex"
                success = pandoc_to_pdf(tmp_md_path, out_pdf, tpl, pdf_engine=pdf_engine, log_widget=self.log)
                if success:
                    size_mb = os.path.getsize(out_pdf) / (1024*1024)
                    log_append(self.log, f"PDF size: {size_mb:.2f} MB")
                    if messagebox.askyesno("Done", "Open PDF?"):
                        if sys.platform == "win32":
                            os.startfile(out_pdf)
                        else:
                            webbrowser.open("file://" + os.path.abspath(out_pdf))

            # cleanup
            try: os.remove(tmp_md_path)
            except: pass
            if images_temp: shutil.rmtree(images_temp, ignore_errors=True)
            log_append(self.log, "=== Export finished ===")
            messagebox.showinfo("Export", "Export finished")
        except Exception as e:
            messagebox.showerror("Export error", str(e)); log_append(self.log, f"Export exception: {e}")

# ----------------- Main -----------------
def main():
    root = Tk()
    app = ExporterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
log_append(self.log, "=== Export finished ===")
try:
    messagebox.showinfo("Export", "Экспорт завершён")
except Exception as e:
    messagebox.showerror("Export error", str(e)); log_append(self.log, f"Export exception: {e}")

# ----------------- Main -----------------
def main():
    root = Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
