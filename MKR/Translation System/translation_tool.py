import os
import re
import json

def _stream_create(client, **kwargs):
    """messages.create via streaming (required by the SDK for large max_tokens)."""
    kwargs.pop("stream", None)
    with client.messages.stream(**kwargs) as _s:
        return _s.get_final_message()
import sys
import time
import random
import unicodedata
import importlib
import subprocess
import threading
import queue
from typing import Dict, List, Optional, Tuple

# ============================ PACKAGE INSTALLATION ============================
REQUIRED_PACKAGES = [
    ("openai",     "openai"),
    ("anthropic",  "anthropic"),
    ("docx",       "python-docx"),
    ("pandas",  "pandas"),
    ("requests","requests"),
    ("bs4",       "beautifulsoup4"),
    ("openpyxl",  "openpyxl"),
    ("playwright","playwright"),
    ("sacrebleu", "sacrebleu"),      # used by the Evaluate window
]

def install_missing_packages():
    for module_name, pip_name in REQUIRED_PACKAGES:
        try:
            importlib.import_module(module_name)
        except ImportError:
            print(f"[INSTALL] Installing {pip_name}...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name, "-q"])
            if module_name == "playwright":
                print("[INSTALL] Downloading Playwright browser (Chromium)...")
                subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])

install_missing_packages()

import tkinter as tk
from tkinter import ttk, filedialog, scrolledtext, messagebox
import pandas as pd
import docx
from docx.opc.exceptions import PackageNotFoundError
from docx.shared import RGBColor
import openai
import anthropic
import requests
from bs4 import BeautifulSoup

# ============================ CONFIG ============================
# ---- AI providers ----
# The provider and model are chosen in the GUI. API keys are NOT stored in the
# code: they are read from environment variables or from api_keys.txt next to
# this script (see get_api_key below).
PROVIDERS: Dict[str, Dict[str, str]] = {
    "OpenAI (GPT)":       {"api": "openai",    "model": "gpt-6-sol"},
    "Anthropic (Claude)": {"api": "anthropic", "model": "claude-opus-5-5"},
}
DEFAULT_PROVIDER    = "OpenAI (GPT)"
API_KEYS_FILE       = "api_keys.txt"   # lives next to this script, never shared
API_KEY_NAMES       = {"openai": "OPENAI_API_KEY", "anthropic": "ANTHROPIC_API_KEY"}
TRANSLATION_MODEL   = PROVIDERS[DEFAULT_PROVIDER]["model"]   # default only; the model chosen in the window is used
DEBUG_WEBSEARCH     = True
CALL_DELAY_SECS     = 2
MAX_RETRIES         = 6
MAX_OUTPUT_TOKENS   = 32000   # output ceiling per API call
MEMOQ_TAG_COLOR_HEX = "800000"

# Glossary mode (selectable in the GUI; used for the thesis experiment):
#   "tokens" - [USE:term] tokens in the text + glossary block in the prompt (normal work)
#   "prompt" - glossary block in the prompt only, no tokens in the text
#   "none"   - no glossary at all (baseline)
GLOSSARY_MODES = ("tokens", "prompt", "none")

def get_api_key(api: str) -> str:
    """Return the API key for "openai" or "anthropic".

    Looked up in this order:
      1. environment variable OPENAI_API_KEY / ANTHROPIC_API_KEY;
      2. api_keys.txt next to this script, lines of the form NAME=value
         (blank lines and lines starting with # are ignored).
    The file is re-read on every call, so edits apply without a restart.
    """
    name = API_KEY_NAMES[api]
    value = os.environ.get(name, "").strip()
    if value:
        return value
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), API_KEYS_FILE)
    if os.path.isfile(path):
        with open(path, encoding="utf-8-sig") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, val = line.partition("=")
                if key.strip() == name:
                    return val.strip().strip('"').strip("'")
    return ""


class TruncatedOutputError(Exception):
    """Raised when a response is cut off at the output ceiling (batch incomplete)."""
    pass


class SegmentCountError(Exception):
    """Raised when a batch cannot be split back into the expected row count."""
    pass


class PartialTranslationError(Exception):
    """Raised when a run fails partway but the completed rows were saved."""
    def __init__(self, rows_done: int, rows_total: int, path_out: str, cause: str):
        self.rows_done  = rows_done
        self.rows_total = rows_total
        self.path_out   = path_out
        self.cause      = cause
        super().__init__(
            f"Translation stopped after row {rows_done} of {rows_total}. "
            f"Partial file saved. Cause: {cause}"
        )

# Per-language batch sizes. Keys are lowercase; fallback is 10.
BATCH_SIZE_MAP: Dict[str, int] = {
    "arabic":           10,
    "bengali":           6,
    "farsi":            10,
    "persian":          10,
    "farsi/persian":    10,
    "french":           10,
    "german":           10,
    "gujarati":          5,
    "hindi":             7,
    "japanese":         10,
    "kannada":           4,
    "korean":           10,
    "malayalam":         6,
    "marathi":           7,
    "nepali":            7,
    "nepalese":          7,
    "nepali/nepalese":   7,
    "tamil":             6,
    "telugu":            6,
    "urdu":              9,
    "vietnamese":       10,
}
DEFAULT_BATCH_SIZE = 10

def _lang_key(lang: str) -> str:
    """'Chinese (Simplified)' -> 'chinese simplified' so GUI names match the maps."""
    k = (lang or "").strip().lower().replace("(", " ").replace(")", " ")
    return re.sub(r"\s+", " ", k).strip()


def get_batch_size(lang: str) -> int:
    """Return the batch size for *lang*, falling back to DEFAULT_BATCH_SIZE."""
    return BATCH_SIZE_MAP.get(_lang_key(lang), DEFAULT_BATCH_SIZE)
ROW_SEP = "\n%%ROW_BREAK%%\n"
BATCH_SPLIT_RETRIES = 2          # extra retries when AI merges rows

# ============================ LANGUAGE LIST ============================
LANGUAGES = [
    "Acholi", "Afrikaans", "Albanian", "Amharic", "Arabic", "Armenian", "Assamese",
    "Azerbaijani", "Basque", "Belarusian", "Bengali", "Bhojpuri", "Bosnian", "Bulgarian",
    "Burmese", "Catalan", "Cebuano", "Chichewa", "Chinese (Mandarin)",
    "Chinese (Cantonese)", "Chinese (Simplified)" ,"Chinese (Traditional)", "Corsican", "Croatian",
    "Czech", "Danish", "Dari", "Dutch", "English", "Esperanto", "Estonian",
    "Farsi", "Filipino", "Finnish", "French", "Frisian",
    "Galician", "Georgian", "German", "Greek", "Gujarati", "Haitian Creole",
    "Hausa", "Hawaiian", "Hebrew", "Hindi", "Hmong", "Hungarian",
    "Icelandic", "Igbo", "Indonesian", "Irish", "Italian", "Japanese",
    "Javanese", "Kannada", "Kazakh", "Khmer", "Kinyarwanda", "Korean",
    "Kurdish (Sorani)", "Kurdish (Kurmanji)", "Kyrgyz", "Lao", "Latin", "Latin American Spanish", "Latvian",
    "Lithuanian", "Luxembourgish", "Macedonian", "Malagasy", "Malay",
    "Malayalam", "Maltese", "Maori", "Marathi", "Mongolian", "Nepali",
    "Nepali/Nepalese", "Nigerian Pidgin", "Norwegian", "Odia", "Oromo", "Pashto", "Polish",
    "European Portuguese", "Portuguese (Brazilian)", "Punjabi", "Romanian", "Russian",
    "Samoan", "Scots Gaelic", "Serbian", "Sesotho", "Shona", "Sindhi",
    "Sinhala", "Slovak", "Slovenian", "Somali", "European Spanish", "Sundanese",
    "Swahili", "Swedish", "Tagalog", "Tajik", "Tamil", "Tatar", "Telugu", "Thai", "Tsonga",
    "Turkish", "Turkmen", "Ukrainian", "Urdu", "Uyghur", "Uzbek",
    "Vietnamese", "Welsh", "Xhosa", "Yiddish", "Yoruba", "Zulu",
]


class AutocompleteEntry(ttk.Entry):
    """A ttk.Entry that shows a filtered Listbox dropdown as the user types."""

    def __init__(self, parent, textvariable, completions: list,
                 bg: str, panel: str, fg: str, **kwargs):
        super().__init__(parent, textvariable=textvariable, **kwargs)
        self._var = textvariable
        self._completions = completions
        self._bg = bg
        self._panel = panel
        self._fg = fg
        self._listbox = None
        self._lb = None

        self._var.trace_add("write", self._on_text_changed)
        self.bind("<Down>",     self._focus_listbox)
        self.bind("<Escape>",   self._close_dropdown)
        self.bind("<FocusOut>", self._on_focus_out)

    def _on_text_changed(self, *_):
        typed = self._var.get().strip().lower()
        if not typed:
            self._close_dropdown()
            return
        matches = [c for c in self._completions if typed in c.lower()]
        if not matches:
            self._close_dropdown()
            return
        self._show_dropdown(matches)

    def _show_dropdown(self, matches: list):
        if self._listbox is None:
            self._listbox = tk.Toplevel(self)
            self._listbox.wm_overrideredirect(True)
            self._listbox.configure(bg=self._panel)
            frame = tk.Frame(self._listbox, bg=self._panel,
                             highlightbackground="#444", highlightthickness=1)
            frame.pack(fill="both", expand=True)
            scrollbar = tk.Scrollbar(frame, orient="vertical")
            self._lb = tk.Listbox(
                frame,
                yscrollcommand=scrollbar.set,
                bg=self._panel, fg=self._fg,
                selectbackground="#e94560", selectforeground="white",
                font=("Consolas", 10),
                relief="flat", bd=0,
                activestyle="none",
                highlightthickness=0,
            )
            scrollbar.config(command=self._lb.yview)
            scrollbar.pack(side="right", fill="y")
            self._lb.pack(side="left", fill="both", expand=True)
            self._lb.bind("<ButtonRelease-1>", self._on_select)
            self._lb.bind("<Return>",          self._on_select)
            self._lb.bind("<Escape>",          self._close_dropdown)
            self._lb.bind("<FocusOut>",        self._on_focus_out)

        self._lb.delete(0, "end")
        for item in matches:
            self._lb.insert("end", item)

        self.update_idletasks()
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = self.winfo_width()
        visible = min(len(matches), 8)
        h = visible * 20 + 4
        self._listbox.geometry(f"{w}x{h}+{x}+{y}")
        self._listbox.lift()
        self._listbox.deiconify()

    def _close_dropdown(self, *_):
        if self._listbox:
            self._listbox.withdraw()

    def _on_select(self, *_):
        if self._lb:
            sel = self._lb.curselection()
            if sel:
                self._var.set(self._lb.get(sel[0]))
                self.icursor("end")
        self._close_dropdown()
        self.focus_set()

    def _focus_listbox(self, *_):
        if self._lb and self._listbox and self._listbox.winfo_viewable():
            self._lb.focus_set()
            if not self._lb.curselection():
                self._lb.selection_set(0)
                self._lb.activate(0)

    def _on_focus_out(self, event):
        self.after(150, self._check_focus)

    def _check_focus(self):
        try:
            focused = self.focus_get()
        except Exception:
            focused = None
        if focused not in (self, self._lb):
            self._close_dropdown()


# ============================ UTILITIES ============================
NBSP = "\u00A0"

def _norm(t: str) -> str:
    if t is None:
        return ""
    t = unicodedata.normalize("NFKC", str(t))
    t = (
        t.replace("\u2018", "'").replace("\u2019", "'")
         .replace("\u201c", '"').replace("\u201d", '"')
    )
    t = t.replace(NBSP, " ")
    return t.strip()

# ============================ STYLE MARKERS ============================
# ---- XML namespace used throughout ----
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_W = "{%s}" % _W_NS

def _run_color_hex(run) -> Optional[str]:
    try:
        rgb = run.font.color.rgb
        return str(rgb) if rgb is not None else None
    except Exception:
        return None

def _run_underline_bool(run) -> bool:
    try:
        u = run.font.underline
        return bool(u) if u is not None else False
    except Exception:
        return False

def _run_superscript_bool(run) -> bool:
    try:
        return bool(run.font.superscript)
    except Exception:
        return False

# ---- XML-level helpers (used for runs inside hyperlinks) ----
def _xml_run_text(r_elem) -> str:
    """Get concatenated text of all <w:t> children of a <w:r>."""
    return "".join((t.text or "") for t in r_elem.findall(_W + "t"))

def _xml_run_rpr(r_elem):
    """Return the <w:rPr> element or None."""
    return r_elem.find(_W + "rPr")

def _xml_rpr_bool(rpr, tag_local: str) -> bool:
    if rpr is None:
        return False
    elem = rpr.find(_W + tag_local)
    if elem is None:
        return False
    val = elem.get(_W + "val")
    if val is not None and val.lower() in ("false", "0"):
        return False
    return True

def _xml_rpr_superscript(rpr) -> bool:
    if rpr is None:
        return False
    va = rpr.find(_W + "vertAlign")
    if va is None:
        return False
    return va.get(_W + "val") == "superscript"

_HEX_COLOR_RE = re.compile(r'^[0-9A-Fa-f]{6}$')

def _xml_rpr_color(rpr) -> Optional[str]:
    if rpr is None:
        return None
    c = rpr.find(_W + "color")
    if c is None:
        return None
    val = c.get(_W + "val")
    if not val:
        return None
    val_upper = val.upper()
    # Reject "AUTO" (Word's automatic/inherited color) and any non-hex value
    if not _HEX_COLOR_RE.match(val_upper):
        return None
    return val_upper

def _xml_rpr_underline(rpr) -> bool:
    if rpr is None:
        return False
    u = rpr.find(_W + "u")
    if u is None:
        return False
    val = u.get(_W + "val")
    return val is not None and val.lower() != "none"

def _xml_run_state(r_elem) -> "StyleState":
    """Extract (bold, italic, underline, superscript, color_hex) from a <w:r> XML element."""
    rpr = _xml_run_rpr(r_elem)
    return (
        _xml_rpr_bool(rpr, "b"),
        _xml_rpr_bool(rpr, "i"),
        _xml_rpr_underline(rpr),
        _xml_rpr_superscript(rpr),
        _xml_rpr_color(rpr),
    )

StyleState = Tuple[bool, bool, bool, bool, Optional[str]]
# OOXML highlight val names that count as "red" or "dark red".
# <w:highlight w:val="red"/> or <w:highlight w:val="darkRed"/>
_RED_HIGHLIGHT_VALS = {"red", "darkred"}

def _xml_rpr_highlight(rpr) -> Optional[str]:
    """Return the w:val of <w:highlight> inside *rpr*, or None if absent."""
    if rpr is None:
        return None
    h = rpr.find(_W + "highlight")
    if h is None:
        return None
    return (h.get(_W + "val") or "").lower() or None

def _cell_all_text_highlighted_red(cell) -> bool:
    """Return True when every run with visible text in *cell* carries a
    red or dark-red highlight (w:highlight val='red' or 'darkRed').
    Whitespace-only runs are ignored.  An empty cell returns False."""
    has_text = False
    for paragraph in cell.paragraphs:
        for r_elem in paragraph._element.iter(_W + "r"):
            txt = _xml_run_text(r_elem)
            if not txt or not txt.strip():
                continue                      # ignore whitespace-only runs
            has_text = True
            rpr = _xml_run_rpr(r_elem)
            highlight = _xml_rpr_highlight(rpr)
            if highlight not in _RED_HIGHLIGHT_VALS:
                return False                  # at least one non-red-highlighted run
    return has_text                           # True only if >=1 run and all highlighted red


def _open_tags(state: StyleState) -> str:
    bold, italic, underline, super_, color = state
    s = ""
    if color:     s += f"%%COLOR={color}%%"
    if bold:      s += "%%BOLD%%"
    if italic:    s += "%%ITALIC%%"
    if underline: s += "%%UNDERLINE%%"
    if super_:    s += "%%SUPER%%"
    return s

def _close_tags(state: StyleState) -> str:
    bold, italic, underline, super_, color = state
    s = ""
    if super_:    s += "%%/SUPER%%"
    if underline: s += "%%/UNDERLINE%%"
    if italic:    s += "%%/ITALIC%%"
    if bold:      s += "%%/BOLD%%"
    if color:     s += "%%/COLOR%%"
    return s

def extract_text_with_style_markers(cell) -> str:
    """Extract cell text with inline style markers.

    Uses XML-level iteration so that runs inside <w:hyperlink> and other
    container elements (which python-docx's paragraph.runs skips) are
    included.  This is critical for superscripted citation numbers that
    are wrapped in hyperlink elements.

    Soft line breaks (<w:br> with no w:type, i.e. Shift+Enter) are
    preserved as '\n' so they survive the round-trip through the AI and
    are written back as <w:br> elements by apply_style_markers_to_cell.
    Page/column breaks (<w:br w:type="page|column|textWrapping">) are
    also emitted as '\n' to avoid losing structure.
    """
    parts: List[str] = []
    cur_state: StyleState = (False, False, False, False, None)

    def _process_r(r_elem):
        """Emit text and line-break markers for a single <w:r> element."""
        nonlocal cur_state
        # Walk direct children in document order so <w:br> and <w:t>
        # are emitted in the correct sequence.
        for child in r_elem:
            local = child.tag.replace(_W, "") if child.tag.startswith(_W) else ""
            if local == "t":
                txt = child.text or ""
                if not txt:
                    continue
                new_state = _xml_run_state(r_elem)
                if new_state != cur_state:
                    parts.append(_close_tags(cur_state))
                    parts.append(_open_tags(new_state))
                    cur_state = new_state
                parts.append(txt)
            elif local == "br":
                # <w:br> with no w:type (or any type) → soft line break
                parts.append("\n")

    for paragraph in cell.paragraphs:
        # Walk ALL descendants of the paragraph element in document order.
        # We stop recursing into <w:r> ourselves and call _process_r instead,
        # so that <w:br> and <w:t> inside the same run stay in order.
        for elem in paragraph._element.iter():
            if elem.tag == _W + "r":
                _process_r(elem)

    parts.append(_close_tags(cur_state))
    return "".join(parts)

_INVALID_XML_RE = re.compile(
    r'[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]'   # control chars not allowed in XML 1.0
)
 
def sanitize_xml_string(s: str) -> str:
    """Remove NULL bytes and control characters that are illegal in XML 1.0."""
    if s is None:
        return ""
    return _INVALID_XML_RE.sub("", str(s))


def _add_run_with_breaks(paragraph, text: str,
                         bold: bool, italic: bool, underline: bool,
                         superscript: bool, color_hex: Optional[str]) -> None:
    """Add *text* to *paragraph*, inserting <w:br/> XML elements wherever
    the text contains a newline character so that soft line breaks (Shift+Enter)
    are preserved in the output document.
    """
    from lxml import etree as _etree
    segments = text.split("\n")
    for seg_idx, seg in enumerate(segments):
        if seg_idx > 0:
            # Insert a soft line break run before each segment after the first.
            # A <w:br> with no w:type attribute is a standard soft line break.
            br_run = paragraph.add_run("")
            _etree.SubElement(
                br_run._element,
                "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}br",
            )
        if not seg:
            continue
        run = paragraph.add_run(sanitize_xml_string(seg))
        run.font.bold        = bold
        run.font.italic      = italic
        run.font.underline   = underline
        run.font.superscript = superscript
        if color_hex:
            run.font.color.rgb = RGBColor.from_string(color_hex)


def apply_style_markers_to_cell(cell, value: str) -> None:
    if value is None:
        cell.text = ""
        return
    value = str(value)
    has_any_marker = any(
        m in value for m in ("%%BOLD%%", "%%ITALIC%%", "%%UNDERLINE%%", "%%SUPER%%", "%%COLOR=")
    )
    if not has_any_marker:
        # No style markers — but still preserve \n as <w:br> if present.
        if "\n" not in value:
            cell.text = sanitize_xml_string(value)
        else:
            cell.text = ""
            paragraph = cell.paragraphs[0]
            _add_run_with_breaks(paragraph, value, False, False, False, False, None)
        return
    cell.text = ""
    paragraph = cell.paragraphs[0]
    token_re = re.compile(
        r'(%%BOLD%%|%%/BOLD%%|%%ITALIC%%|%%/ITALIC%%|'
        r'%%UNDERLINE%%|%%/UNDERLINE%%|%%SUPER%%|%%/SUPER%%|'
        r'%%COLOR=[0-9A-Fa-f]{6}%%|%%/COLOR%%)'
    )
    tokens = token_re.split(value)
    bold = italic = underline = superscript = False
    color_hex: Optional[str] = None
    for tok in tokens:
        if not tok:
            continue
        if tok == "%%BOLD%%":       bold = True;       continue
        if tok == "%%/BOLD%%":      bold = False;      continue
        if tok == "%%ITALIC%%":     italic = True;     continue
        if tok == "%%/ITALIC%%":    italic = False;    continue
        if tok == "%%UNDERLINE%%":  underline = True;  continue
        if tok == "%%/UNDERLINE%%": underline = False; continue
        if tok == "%%SUPER%%":      superscript = True;  continue
        if tok == "%%/SUPER%%":     superscript = False; continue
        if tok.startswith("%%COLOR=") and tok.endswith("%%"):
            candidate = tok[8:-2]
            # Only accept valid 6-digit hex colors; ignore AUTO or anything else
            if _HEX_COLOR_RE.match(candidate):
                color_hex = candidate
            # else: leave color_hex unchanged (don't set it to an invalid value)
            continue
        if tok == "%%/COLOR%%":
            color_hex = None; continue
        _add_run_with_breaks(paragraph, tok, bold, italic, underline, superscript, color_hex)


# ============================ PARAGRAPH FORMAT COPY ============================
from copy import deepcopy

def copy_source_paragraph_format(src_cell, tgt_cell) -> None:
    """Copy paragraph-level properties (style, numbering, indentation, etc.)
    from the first paragraph of *src_cell* to the first paragraph of *tgt_cell*.

    This preserves numbered-list formatting and heading styles (which carry
    bold/font-size) that would otherwise be lost when the translation is
    written via ``apply_style_markers_to_cell``.
    """
    src_paras = src_cell.paragraphs
    tgt_paras = tgt_cell.paragraphs
    if not src_paras or not tgt_paras:
        return

    src_pPr = src_paras[0]._element.find(_W + "pPr")
    if src_pPr is None:
        return  # nothing to copy

    tgt_p_elem = tgt_paras[0]._element
    # Remove any existing pPr on the target paragraph
    old_pPr = tgt_p_elem.find(_W + "pPr")
    if old_pPr is not None:
        tgt_p_elem.remove(old_pPr)

    # Deep-copy the source pPr and insert as the first child
    tgt_p_elem.insert(0, deepcopy(src_pPr))

# ============================ POST-TRANSLATION DOCX FIXUPS ============================
# Applied to translation cells only, never to source cells.

# BCP-47 language tag map — keyed by lowercase target language name as typed in the GUI.
# Add more entries as needed.
_LANG_BCP47: Dict[str, str] = {
    # Arabic
    "arabic":                   "ar-SA",
    # Armenian
    "armenian":                 "hy-AM",
    # Azerbaijani
    "azerbaijani":              "az-Latn-AZ",
    # Bengali
    "bengali":                  "bn-BD",
    # Bulgarian
    "bulgarian":                "bg-BG",
    # Burmese / Myanmar
    "burmese":                  "my-MM",
    # Chinese (Simplified)
    "chinese simplified":       "zh-CN",
    "chinese_simplified":       "zh-CN",
    # Chinese (Traditional)
    "chinese traditional":      "zh-TW",
    "chinese_traditional":      "zh-TW",
    # Croatian
    "croatian":                 "hr-HR",
    # Czech
    "czech":                    "cs-CZ",
    # Danish
    "danish":                   "da-DK",
    # Dutch
    "dutch":                    "nl-NL",
    # Dzongkha / Bhutanese
    "dzongkha":                 "dz-BT",
    "bhutanese":                "dz-BT",
    # Farsi / Persian / Dari
    "farsi":                    "fa-IR",
    "persian":                  "fa-IR",
    "farsi/persian":            "fa-IR",
    "dari":                     "prs-AF",
    # Finnish
    "finnish":                  "fi-FI",
    # French
    "french":                   "fr-FR",
    # Georgian
    "georgian":                 "ka-GE",
    # German
    "german":                   "de-DE",
    # Greek
    "greek":                    "el-GR",
    # Gujarati
    "gujarati":                 "gu-IN",
    # Hebrew
    "hebrew":                   "he-IL",
    # Hindi
    "hindi":                    "hi-IN",
    # Hungarian
    "hungarian":                "hu-HU",
    # Indonesian
    "indonesian":               "id-ID",
    # Italian
    "italian":                  "it-IT",
    # Japanese
    "japanese":                 "ja-JP",
    # Kannada
    "kannada":                  "kn-IN",
    # Kazakh
    "kazakh":                   "kk-KZ",
    # Khmer / Cambodian
    "khmer":                    "km-KH",
    "cambodian":                "km-KH",
    # Korean
    "korean":                   "ko-KR",
    # Kurdish (Sorani)
    "kurdish sorani":           "ku-Arab-IQ",
    "kurdish_sorani":           "ku-Arab-IQ",
    "sorani":                   "ku-Arab-IQ",
    # Lao
    "lao":                      "lo-LA",
    # Latvian
    "latvian":                  "lv-LV",
    # Lithuanian
    "lithuanian":               "lt-LT",
    # Malay
    "malay":                    "ms-MY",
    # Malayalam
    "malayalam":                "ml-IN",
    # Marathi
    "marathi":                  "mr-IN",
    # Mongolian
    "mongolian":                "mn-MN",
    # Nepali / Nepalese
    "nepali":                   "ne-NP",
    "nepalese":                 "ne-NP",
    "nepali/nepalese":          "ne-NP",
    # Norwegian
    "norwegian":                "nb-NO",
    # Oriya / Odia
    "odia":                     "or-IN",
    "oriya":                    "or-IN",
    # Polish
    "polish":                   "pl-PL",
    # Portuguese (Brazil)
    "portuguese":               "pt-BR",
    "portuguese brazil":        "pt-BR",
    "portuguese_brazil":        "pt-BR",
    # Portuguese (Portugal)
    "portuguese portugal":      "pt-PT",
    "portuguese_portugal":      "pt-PT",
    # Punjabi
    "punjabi":                  "pa-IN",
    # Romanian
    "romanian":                 "ro-RO",
    # Russian
    "russian":                  "ru-RU",
    # Serbian
    "serbian":                  "sr-Latn-RS",
    # Sinhala
    "sinhala":                  "si-LK",
    # Slovak
    "slovak":                   "sk-SK",
    # Slovenian
    "slovenian":                "sl-SI",
    # Spanish
    "spanish":                  "es-ES",
    # GUI names that previously had no entry
    "european spanish":         "es-ES",
    "european portuguese":      "pt-PT",
    "portuguese brazilian":     "pt-BR",
    # Swahili
    "swahili":                  "sw-KE",
    # Tamil
    "tamil":                    "ta-IN",
    # Telugu
    "telugu":                   "te-IN",
    # Thai
    "thai":                     "th-TH",
    # Turkish
    "turkish":                  "tr-TR",
    # Ukrainian
    "ukrainian":                "uk-UA",
    # Urdu
    "urdu":                     "ur-PK",
    # Uzbek
    "uzbek":                    "uz-Latn-UZ",
    "uzbek cyrillic":           "uz-Cyrl-UZ",
    "uzbek_cyrillic":           "uz-Cyrl-UZ",
    # Vietnamese
    "vietnamese":               "vi-VN",
    # Yoruba
    "yoruba":                   "yo-NG",
    # Zulu
    "zulu":                     "zu-ZA",
}

# Source languages whose w:lang tags we want to overwrite in the translation column.
# Anything NOT in this set is left untouched.
_SOURCE_LANG_VALS_TO_REPLACE = {
    # English variants
    "en-US", "en-GB", "en-AU", "en-CA", "en-NZ", "en-ZA", "en-IN",
    # Ukrainian
    "uk-UA",
}


def _get_bcp47(tgt_lang: str) -> Optional[str]:
    """Return the BCP-47 tag for *tgt_lang*, or None if unknown."""
    return _LANG_BCP47.get(_lang_key(tgt_lang))


def _is_complex_script_lang(bcp47: str) -> bool:
    """Return True for languages that use complex-script (Bidi / Indic) rendering."""
    if not bcp47:
        return False
    prefix = bcp47.split("-")[0].lower()
    # Arabic, Hebrew, Syriac, RTL scripts
    _COMPLEX_PREFIXES = {
        "ar", "he", "fa", "ur", "ps", "prs", "ku", "ug",  # RTL
        "hi", "mr", "gu", "pa", "bn", "or", "ta", "te",   # Indic
        "kn", "ml", "si", "ne", "sa", "my", "km", "lo",   # Indic / SE Asian
        "dz", "bo",                                         # Tibetan scripts
    }
    return prefix in _COMPLEX_PREFIXES


def _set_run_lang(r_elem, bcp47: str, is_complex: bool, is_rtl: bool = False) -> None:
    """Set <w:lang> and complex-script markers on a single <w:r> element.

    Three cases:

    1. Latin-script (is_complex=False):
         <w:lang w:val="de-DE"/>
         Simple: w:val carries the language; Find works on the Latin slot.

    2. LTR complex-script — Indic, Burmese, Lao etc. (is_complex=True, is_rtl=False):
         <w:cs/> + <w:lang w:val="hi-IN" w:bidi="hi-IN"/>
         <w:cs/> tells Word to use complex-script rendering for this run,
         which makes Word search w:bidi (not w:val) in Find Format > Language,
         and switches font rendering to the cs slot in rFonts.
         Both w:val and w:bidi must carry the BCP-47 tag so Find works
         regardless of which slot Word inspects.
         No <w:rtl/> — paragraph direction stays LTR.

    3. RTL complex-script — Arabic, Farsi, Urdu, Hebrew etc. (is_complex=True, is_rtl=True):
         <w:rtl/> + <w:lang w:val="zxx" w:bidi="fa-IR"/>
         <w:rtl/> implicitly enables complex-script rendering (no w:cs needed).
         w:val must NOT carry the BCP-47 because "Latin Farsi" doesn't exist
         in Word's registry; "zxx" suppresses Latin spell-check.
         w:bidi carries the real language; Find searches w:bidi for RTL runs.
    """
    from lxml import etree as _etree
    rpr = r_elem.find(_W + "rPr")
    if rpr is None:
        rpr = _etree.SubElement(r_elem, _W + "rPr")
        r_elem.insert(0, rpr)

    # Always remove the old <w:lang> — we will write the correct one.
    existing_lang = rpr.find(_W + "lang")
    if existing_lang is not None:
        rpr.remove(existing_lang)

    lang_elem = _etree.SubElement(rpr, _W + "lang")

    if not is_complex:
        # Case 1 — Latin script
        lang_elem.set(_W + "val", bcp47)

    elif is_rtl:
        # Case 3 — RTL complex (Arabic, Farsi, Urdu, Hebrew …)
        lang_elem.set(_W + "val", "zxx")
        lang_elem.set(_W + "bidi", bcp47)
        # <w:rtl/> triggers complex-script rendering and makes Find search w:bidi.
        if rpr.find(_W + "rtl") is None:
            rtl_elem = _etree.SubElement(rpr, _W + "rtl")
            rpr.remove(rtl_elem)
            lang_idx = list(rpr).index(lang_elem)
            rpr.insert(lang_idx, rtl_elem)

    else:
        # Case 2 — LTR complex (Indic, Burmese, Lao …)
        # <w:cs/> tells Word to use complex-script rendering for this LTR run.
        # Without it, Word treats the run as Latin even with a cs font assigned.
        # With it, Find searches w:bidi and the cs font slot is activated.
        if rpr.find(_W + "cs") is None:
            cs_elem = _etree.Element(_W + "cs")
            rpr.insert(0, cs_elem)   # cs before other rPr children
        lang_elem.set(_W + "val", bcp47)
        lang_elem.set(_W + "bidi", bcp47)


def _xml_rpr_is_explicitly_on(rpr, tag_local: str) -> bool:
    """Return True only when <w:TAG> is present AND not suppressed (w:val != "0"/"false")."""
    if rpr is None:
        return False
    elem = rpr.find(_W + tag_local)
    if elem is None:
        return False
    val = elem.get(_W + "val")
    # An element with no w:val attribute means "on".
    # w:val="0" or w:val="false" explicitly turns it off.
    return val is None or val.lower() not in ("0", "false")


def _set_complex_bold_italic(r_elem) -> None:
    """Mirror <w:b> → <w:bCs> and <w:i> → <w:iCs> on a run element,
    independently and only when the corresponding Latin property is
    explicitly ON in the run's own rPr.

    Rules:
      • <w:b/>  present and on  → add <w:bCs/> (bold complex)
      • <w:i/>  present and on  → add <w:iCs/> (italic complex)
      • Each is independent — bold-only never gains iCs, italic-only never gains bCs.
      • If bCs / iCs already exist they are left untouched.
    """
    from lxml import etree as _etree
    rpr = r_elem.find(_W + "rPr")
    if rpr is None:
        return  # no run-level formatting at all — nothing to mirror

    latin_bold   = _xml_rpr_is_explicitly_on(rpr, "b")
    latin_italic = _xml_rpr_is_explicitly_on(rpr, "i")

    if latin_bold and rpr.find(_W + "bCs") is None:
        bcs = _etree.Element(_W + "bCs")
        b_elem = rpr.find(_W + "b")
        b_idx  = list(rpr).index(b_elem)
        rpr.insert(b_idx + 1, bcs)

    if latin_italic and rpr.find(_W + "iCs") is None:
        ics = _etree.Element(_W + "iCs")
        i_elem = rpr.find(_W + "i")
        i_idx  = list(rpr).index(i_elem)
        rpr.insert(i_idx + 1, ics)


# Language → (font_name, font_slot)
# font_slot values:
#   "cs"       → w:rFonts w:cs       (complex-script / Bidi slot)
#   "eastAsia" → w:rFonts w:eastAsia (CJK / Asian-text slot)
#   "ascii"    → w:rFonts w:ascii + w:hAnsi (Latin slot, rare)
# Languages not listed keep their existing font.
_LANG_FONT_MAP: Dict[str, Tuple[str, str]] = {
    # --- RTL / complex-script ---
    "arabic":           ("Yakout Linotype Light", "cs"),
    "dari":             ("Vazir",                 "cs"),
    "farsi":            ("Vazir",                 "cs"),
    "persian":          ("Vazir",                 "cs"),
    "farsi/persian":    ("Vazir",                 "cs"),
    "urdu":             ("Jameel Noori Nastaleeq","cs"),
    # --- Indic / complex-script (LTR) ---
    "bengali":          ("Vrinda",                "cs"),
    "burmese":          ("Pyidaungsu Book",        "cs"),
    "gujarati":         ("Shruti",                "cs"),
    "hindi":            ("Arial Unicode MS",       "cs"),
    "kannada":          ("Tunga",                 "cs"),
    "malayalam":        ("Anek Malayalam",         "cs"),
    "marathi":          ("DVOT-Surekh",            "cs"),
    "nepali":           ("Annapurna SIL",          "cs"),
    "nepali/nepalese":  ("Annapurna SIL",          "cs"),
    "nepalese":         ("Annapurna SIL",          "cs"),
    "tamil":            ("Arial Unicode MS",       "cs"),
    "telugu":           ("Gautami",               "cs"),
    "lao":              ("Phetsarath",             "cs"),
    # --- CJK / East-Asian slot ---
    "japanese":         ("MS Mincho",             "eastAsia"),
    "korean":           ("KoPub Batang",           "eastAsia"),
    "chinese simplified":  ("DengXian",           "eastAsia"),
    "chinese_simplified":  ("DengXian",           "eastAsia"),
}

def _get_lang_font(tgt_lang: str) -> Tuple[Optional[str], str]:
    """Return (font_name, slot) for *tgt_lang*, or (None, "cs") if not mapped."""
    entry = _LANG_FONT_MAP.get(_lang_key(tgt_lang))
    if entry:
        return entry
    return None, "cs"

# RTL BCP-47 prefixes — used to decide whether to set paragraph bidi direction.
_RTL_BCP47_PREFIXES = {"ar", "fa", "ur", "he", "ps", "prs", "ku", "ug"}

def _is_rtl_lang(bcp47: str) -> bool:
    """Return True for languages that require right-to-left paragraph direction."""
    return bcp47.split("-")[0].lower() in _RTL_BCP47_PREFIXES


def _set_run_font(r_elem, font_name: str, slot: str = "cs") -> None:
    """Set a font on the specified rFonts slot of a run element.

    Parameters
    ----------
    font_name : font family name to apply
    slot      : "cs"       → w:rFonts w:cs       (complex/Bidi script)
                "eastAsia" → w:rFonts w:eastAsia  (CJK / East-Asian)
                "ascii"    → w:rFonts w:ascii + w:hAnsi (Latin)
    """
    from lxml import etree as _etree
    rpr = r_elem.find(_W + "rPr")
    if rpr is None:
        rpr = _etree.Element(_W + "rPr")
        r_elem.insert(0, rpr)

    rfonts = rpr.find(_W + "rFonts")
    if rfonts is None:
        rfonts = _etree.Element(_W + "rFonts")
        rpr.insert(0, rfonts)   # rFonts must be first child of rPr

    if slot == "cs":
        rfonts.set(_W + "cs", font_name)
    elif slot == "eastAsia":
        rfonts.set(_W + "eastAsia", font_name)
    elif slot == "ascii":
        rfonts.set(_W + "ascii", font_name)
        rfonts.set(_W + "hAnsi", font_name)


def _set_paragraph_rtl(paragraph) -> None:
    """Set <w:bidi/> on the paragraph's <w:pPr> to force right-to-left layout.

    This is the OOXML equivalent of Format > Paragraph > Right-to-left in Word.
    Without it, even RTL runs are laid out in a LTR paragraph frame, so the
    cursor, alignment, and list markers remain left-aligned.
    """
    from lxml import etree as _etree
    p_elem = paragraph._element
    ppr = p_elem.find(_W + "pPr")
    if ppr is None:
        ppr = _etree.Element(_W + "pPr")
        p_elem.insert(0, ppr)

    if ppr.find(_W + "bidi") is None:
        bidi = _etree.Element(_W + "bidi")
        # <w:bidi> belongs near the top of pPr, after <w:pStyle> / <w:numPr>
        # but before spacing/indent/jc.  Insert after the last of those if present,
        # otherwise just prepend.
        insert_after_tags = {_W + "pStyle", _W + "numPr", _W + "tabs"}
        insert_idx = 0
        for idx, child in enumerate(ppr):
            if child.tag in insert_after_tags:
                insert_idx = idx + 1
        ppr.insert(insert_idx, bidi)


def apply_post_translation_fixups(cell, bcp47: str, is_complex: bool,
                                  font_name: Optional[str] = None,
                                  font_slot: str = "cs",
                                  rtl: bool = False) -> None:
    """Apply language tag, complex bold/italic, font, and paragraph-direction
    fixups to every run and paragraph in *cell*.

    Parameters
    ----------
    cell      : target docx table cell (never the source cell)
    bcp47     : BCP-47 language tag (e.g. "fa-IR")
    is_complex: True for RTL/Indic scripts
    font_name : font to apply (None = leave as-is)
    font_slot : rFonts slot — "cs", "eastAsia", or "ascii"
    rtl       : True → set <w:bidi/> on each paragraph (RTL layout)
    """
    for paragraph in cell.paragraphs:
        if rtl:
            _set_paragraph_rtl(paragraph)
        for r_elem in paragraph._element.iter(_W + "r"):
            # Skip runs that contain only a <w:br> or are empty
            texts = [t.text for t in r_elem.findall(_W + "t") if t.text]
            if not texts:
                continue
            _set_run_lang(r_elem, bcp47, is_complex, is_rtl=rtl)
            _set_complex_bold_italic(r_elem)
            if font_name:
                _set_run_font(r_elem, font_name, slot=font_slot)


# ============================ MEMOQ TAG LOCK ============================
MEMOQ_TAG_RE = re.compile(r'(\[\d+\}|\[\d+\]|\{\d+\]|\{\d+\})')

def _scan_state_at_positions(text: str, positions: List[int]) -> Dict[int, StyleState]:
    pos_set = set(positions)
    out: Dict[int, StyleState] = {}
    bold = italic = underline = super_ = False
    color: Optional[str] = None
    i = 0
    n = len(text)
    while i <= n:
        if i in pos_set:
            out[i] = (bold, italic, underline, super_, color)
        if i == n:
            break
        if text.startswith("%%BOLD%%", i):       bold = True;  i += 8;  continue
        if text.startswith("%%/BOLD%%", i):      bold = False; i += 9;  continue
        if text.startswith("%%ITALIC%%", i):     italic = True;  i += 10; continue
        if text.startswith("%%/ITALIC%%", i):    italic = False; i += 11; continue
        if text.startswith("%%UNDERLINE%%", i):  underline = True;  i += 13; continue
        if text.startswith("%%/UNDERLINE%%", i): underline = False; i += 14; continue
        if text.startswith("%%SUPER%%", i):      super_ = True;  i += 9;  continue
        if text.startswith("%%/SUPER%%", i):     super_ = False; i += 10; continue
        if text.startswith("%%COLOR=", i):
            m = re.match(r"%%COLOR=([0-9A-Fa-f]{6})%%", text[i:])
            if m:
                color = m.group(1).upper(); i += len(m.group(0)); continue
        if text.startswith("%%/COLOR%%", i):     color = None; i += 10; continue
        i += 1
    return out

def memoQ_tag_lock(text_with_markers: str, offset: int = 0) -> Tuple[str, Dict[str, str]]:
    matches = list(MEMOQ_TAG_RE.finditer(text_with_markers))
    if not matches:
        return text_with_markers, {}
    starts = [m.start() for m in matches]
    state_at = _scan_state_at_positions(text_with_markers, starts)
    out_parts: List[str] = []
    token_map: Dict[str, str] = {}
    last = 0
    forced_color = MEMOQ_TAG_COLOR_HEX.upper()
    for idx, m in enumerate(matches):
        out_parts.append(text_with_markers[last:m.start()])
        tag_text = m.group(0)
        tok = f"[[MQTAG{offset + idx}]]"
        st = state_at.get(m.start(), (False, False, False, False, None))
        prev_color = (st[4].upper() if st[4] else None)
        if prev_color == forced_color:
            repl = tag_text
        else:
            repl = f"%%COLOR={forced_color}%%{tag_text}%%/COLOR%%"
            if prev_color:
                repl += f"%%COLOR={prev_color}%%"
        token_map[tok] = repl
        out_parts.append(tok)
        last = m.end()
    out_parts.append(text_with_markers[last:])
    return "".join(out_parts), token_map

def untokenize_memoq_tags(text: str, token_map: Dict[str, str]) -> str:
    for tok, repl in token_map.items():
        text = text.replace(tok, repl)
    return text

# ============================ SUPERSCRIPT LOCK ============================
_SUPER_RE = re.compile(r'%%SUPER%%(.*?)%%/SUPER%%', re.DOTALL)

def superscript_lock(text: str) -> Tuple[str, Dict[str, str]]:
    """Replace %%SUPER%%...%%/SUPER%% spans with [[SUPn]] tokens so the AI
    cannot accidentally drop superscripted citation numbers or ordinal letters."""
    token_map: Dict[str, str] = {}
    counter = 0
    def _replace(m):
        nonlocal counter
        tok = f"[[SUP{counter}]]"
        token_map[tok] = m.group(0)
        counter += 1
        return tok
    locked = _SUPER_RE.sub(_replace, text)
    return locked, token_map

def unlock_superscripts(text: str, token_map: Dict[str, str]) -> str:
    """Restore [[SUPn]] tokens back to their %%SUPER%%…%%/SUPER%% form."""
    for tok, original in token_map.items():
        text = text.replace(tok, original)
    return text

# ============================ GLOSSARY ============================
GLOSS_TERM_COL_ALIASES  = ("english term", "term", "source", "english")
GLOSS_CAT_COL_ALIASES   = ("category", "group", "section")
GLOSS_DEF_COL_ALIASES   = ("context / definition", "definition", "context",
                           "notes", "description")
GLOSS_TGT_COL_ALIASES   = ("target", "translation", "target term")

GLOSS_DEF_MAX_CHARS     = 160    # definitions truncated to keep the prompt lean
GLOSS_RESOLVE_CHUNK     = 40     # terms per resolution API call
GLOSS_BLOCK_FILTER      = True   # only include terms present in the document
GLOSS_RESOLVE_RETRIES   = 3      # attempts per resolution call
GLOSS_REVIEW_PASS       = True   # second AI pass auditing the finished term list
GLOSS_API               = "openai"  # "anthropic" or "openai" — set per build


def _read_table_any(path: str) -> "pd.DataFrame":
    """Read a CSV or XLSX glossary into a DataFrame with lower-cased headers."""
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path, encoding="utf-8-sig", sep=None, engine="python")
    df.columns = [str(c).strip().lower() for c in df.columns]
    return df


def _pick_col(df: "pd.DataFrame", aliases: Tuple[str, ...]) -> Optional[str]:
    for a in aliases:
        if a in df.columns:
            return a
    return None


def read_glossary_file(path: str) -> Tuple[str, Dict[str, str], List[Dict[str, str]]]:
    """Read a glossary file.

    Returns (kind, mapping, terms) where kind is "bilingual", "monolingual"
    or "" (unreadable).  `mapping` is source→target (bilingual only);
    `terms` is a list of {term, category, definition} dicts (monolingual).
    """
    try:
        df = _read_table_any(path)
    except Exception:
        return "", {}, []

    term_col = _pick_col(df, GLOSS_TERM_COL_ALIASES)
    tgt_col  = _pick_col(df, GLOSS_TGT_COL_ALIASES)
    cat_col  = _pick_col(df, GLOSS_CAT_COL_ALIASES)
    def_col  = _pick_col(df, GLOSS_DEF_COL_ALIASES)

    if term_col is None:
        return "", {}, []

    if tgt_col is not None:
        mapping = {}
        for s, t in zip(df[term_col], df[tgt_col]):
            s, t = _norm(str(s)), _norm(str(t))
            if s and t and s.lower() != "nan" and t.lower() != "nan":
                mapping[s] = t
        return "bilingual", mapping, []

    terms: List[Dict[str, str]] = []
    seen = set()
    for _, row in df.iterrows():
        term = _norm(str(row[term_col])) if not pd.isna(row[term_col]) else ""
        if not term or term.lower() in seen:
            continue
        seen.add(term.lower())
        cat = _norm(str(row[cat_col])) if cat_col and not pd.isna(row[cat_col]) else ""
        dfn = _norm(str(row[def_col])) if def_col and not pd.isna(row[def_col]) else ""
        terms.append({"term": term, "category": cat, "definition": dfn})
    return "monolingual", {}, terms


_PAREN_NOTE_RE = re.compile(r"\s*\([^)]*\)")
# "/" separates alternative forms of one entry; "X vs. Y" does the same in the
# glossaries Claude generates.  Both are split only at the TOP level, so a term
# like "Inductive Bible Study Process (Observation / Interpretation / Application)"
# stays whole — the slashes inside the parentheses belong to the phrase.
_ALT_SEP_RE = re.compile(r"\s*/\s*|\s+vs\.?\s+", re.IGNORECASE)


def _split_alternatives(text: str) -> List[str]:
    """Split a term (or a target) into its alternative forms, ignoring parentheses."""
    spans: List[str] = []

    def _mask(m):
        spans.append(m.group(0))
        return "\x00%d\x00" % (len(spans) - 1)

    masked = re.sub(r"\([^)]*\)|（[^）]*）", _mask, str(text))
    out: List[str] = []
    for part in _ALT_SEP_RE.split(masked):
        part = re.sub(r"\x00(\d+)\x00", lambda m: spans[int(m.group(1))], part)
        part = _norm(part)
        if part:
            out.append(part)
    return out or [_norm(text)]


def _paren_forms(part: str) -> List[str]:
    """Surface forms of a single alternative: with and without its parenthetical."""
    part = _norm(part)
    without = _norm(_PAREN_NOTE_RE.sub("", part))
    forms = [without]
    notes = re.findall(r"\(([^)]*)\)", part)
    if notes and not any(re.search(r"(?i)capital|lowercase|uppercase|lit\.|sic|"
                                   r"pronounc|spelled", nt) for nt in notes):
        forms.append(_norm(part.replace("(", "").replace(")", "")))
    return [f for f in forms if f]


def term_variants(term: str) -> List[str]:
    """Surface forms of a glossary term as it may appear in running text.

      "discipler / disciple / disciple-making"  -> three forms
      "the Divine (capital D)"                  -> "the Divine"
      "security vs. assurance"                  -> "security", "assurance"
      "Process (Observation / Interpretation)"  -> kept whole (slashes are inside)
    """
    out: List[str] = []
    for part in _split_alternatives(term):
        for v in _paren_forms(part):
            if v not in out:
                out.append(v)
    return out or [_norm(term)]


def aligned_variant_targets(term: str, target: str) -> Optional[Dict[str, str]]:
    """Pair each source alternative with its OWN target alternative.

    The AI mirrors the source's slash structure in the target, so
    "steward / stewardship" comes back as "管理者/管理責任".  Each English form
    must take its matching half — giving every form the whole slashed string
    would inject "管理者/管理責任" wherever "steward" appears.

      same number of parts   -> paired one to one
      a single target part   -> every source form takes it
      any other mismatch     -> None (ambiguous; left to the prompt block)
    """
    src = _split_alternatives(term)
    tgt = _split_alternatives(target)
    if len(tgt) == 1:
        pairs = [(s, tgt[0]) for s in src]
    elif len(src) == len(tgt):
        pairs = list(zip(src, tgt))
    else:
        return None
    out: Dict[str, str] = {}
    for s, t in pairs:
        t = _norm(t)
        if not t:
            continue
        for v in _paren_forms(s):
            out[v] = t
    return out


def _case_ambiguous(terms: List[Dict[str, str]]) -> set:
    """Terms that differ from another term only by capitalisation.

    Matching in this pipeline is case-insensitive, so such pairs (e.g.
    "the Divine" vs "the divine") cannot be told apart by the tokenizer.
    They are kept in the prompt reference block — where the definitions
    explain the difference — but excluded from mechanical enforcement.
    """
    counts: Dict[str, int] = {}
    for t in terms:
        for v in term_variants(t["term"]):
            counts[v.lower()] = counts.get(v.lower(), 0) + 1
    return {k for k, v in counts.items() if v > 1}


def _term_is_dnt(t: Dict[str, str]) -> bool:
    """True if the definition says the term must not be translated."""
    d = t.get("definition", "").lower()
    return ("do not translate" in d or "don't translate" in d
            or "proper name" in d and "translate" not in d)


def resolved_glossary_path(glossary_path: str, lang: str) -> str:
    stem, _ = os.path.splitext(glossary_path)
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", lang).strip("_") or "target"
    return f"{stem}__{safe}.resolved.csv"


_GLOSS_KEY_MAP = {
    "\u2026": "...", "\u2013": "-", "\u2014": "-", "\u2012": "-", "\u2212": "-",
    "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"',
    "\u00a0": " ", "\u200b": "", "\u200c": "",
}


def _gloss_key(text: str) -> str:
    """Loose key for matching a glossary term across files.

    A term round-tripping through Excel can come back with an ellipsis
    character turned into three dots, a smart quote flattened, or a
    non-breaking space — which would make the cached rendering invisible and
    silently re-resolve (and re-bill) that term on every run.  Matching is
    therefore done on a normalised key, while the term's own spelling from the
    glossary file stays authoritative.
    """
    t = _norm(text)
    for a, b in _GLOSS_KEY_MAP.items():
        t = t.replace(a, b)
    return re.sub(r"\s+", " ", t).strip().lower()


def _load_resolved_csv(path: str, terms: Optional[List[Dict[str, str]]] = None) -> Dict[str, str]:
    """Read the user-editable resolved list, keyed by the glossary's own terms."""
    if not os.path.isfile(path):
        return {}
    try:
        df = pd.read_csv(path, encoding="utf-8-sig", sep=None, engine="python")
        df.columns = [str(c).strip().lower() for c in df.columns]
        if not {"source", "target"}.issubset(set(df.columns)):
            return {}
        raw: Dict[str, str] = {}
        for s, t in zip(df["source"], df["target"]):
            s, t = _norm(str(s)), _norm(str(t))
            if s and t and t.lower() != "nan":
                raw[s] = t
        if not terms:
            return raw
        by_key = {_gloss_key(s): t for s, t in raw.items()}
        out: Dict[str, str] = {}
        for term in terms:
            hit = raw.get(term["term"]) or by_key.get(_gloss_key(term["term"]))
            if hit:
                out[term["term"]] = hit
        return out
    except Exception:
        return {}


def _save_resolved_csv(path: str, terms: List[Dict[str, str]],
                       mapping: Dict[str, str],
                       notes: Optional[Dict[str, str]] = None) -> None:
    """Write the AI-resolved term list.

    `review` carries a machine-generated flag (e.g. "changed by review pass",
    "shares target with: X") so the human editor at the end of the workflow can
    go straight to the few terms that need a second look.
    """
    notes = notes or {}
    rows = [{"source": t["term"],
             "target": mapping.get(t["term"], ""),
             "category": t.get("category", ""),
             "review": notes.get(t["term"], ""),
             "definition": t.get("definition", "")}
            for t in terms]
    pd.DataFrame(rows).to_csv(path, index=False, encoding="utf-8-sig")


_RESOLVE_SYSTEM = (
    "You are a senior terminologist for a Christian ministry translation "
    "project. You produce the single canonical {lang} rendering of each "
    "English term in a glossary. These renderings are then enforced "
    "mechanically across an entire book series, so internal consistency "
    "matters more than the elegance of any individual term.\n"
    "Rules:\n"
    "1. Output ONLY lines of the form: <english term><TAB><{lang} term>\n"
    "2. One line per requested term, in the same order, no numbering, no "
    "notes, no commentary, no markdown, no blank lines.\n"
    "3. Give the base/citation (dictionary) form — translators inflect it for "
    "grammar. No case endings, particles, or articles.\n"
    "4. DISTINCTNESS: two different English terms must never receive the same "
    "{lang} term. If the natural rendering collides with another term's, "
    "differentiate it (a qualifier, a compound, or a transliteration).\n"
    "5. FAMILY COHERENCE: terms in the same category, and terms whose "
    "definitions cross-reference each other, must use a shared root or "
    "pattern so the reader sees they belong together.\n"
    "6. Proper names and coined sacred names marked [DO NOT TRANSLATE] are "
    "transliterated into the {lang} script (kept in Latin script only if "
    "{lang} uses Latin script) — never rendered semantically.\n"
    "7. Terms differing only by capitalisation must stay distinguishable in "
    "{lang}, per their definitions.\n"
    "8. Prefer the established church-standard {lang} equivalent where one "
    "exists (Holy Spirit, Soul, Prophet, Heaven, Grace…). Invent only when "
    "no standard exists.\n"
    "9. PRIOR USAGE (when shown) is human-approved translation from this same "
    "series and OVERRIDES your own preference — reuse that wording."
)

_REVIEW_SYSTEM = (
    "You are auditing a {lang} glossary produced by another terminologist for "
    "a Christian ministry book series. You are looking only for defects that "
    "would damage consistency:\n"
    "  (a) two English terms sharing one {lang} term;\n"
    "  (b) related terms (same category, or cross-referencing definitions) "
    "rendered with unrelated roots when they should share one;\n"
    "  (c) a rendering that contradicts the term's definition;\n"
    "  (d) an inflected, articled or non-citation form;\n"
    "  (e) a proper name translated semantically instead of transliterated.\n"
    "Output ONLY the lines you are CHANGING, as: "
    "<english term><TAB><corrected {lang} term>\n"
    "Output nothing at all if the glossary is sound. No commentary, no "
    "markdown, no explanations. Do not restate lines you are keeping."
)


def _tm_evidence_for(term: str, tm_pairs: Optional[List[Tuple[str, str]]],
                     max_pairs: int = 2) -> List[Tuple[str, str]]:
    """Find up to `max_pairs` human-approved TM segments containing `term`."""
    if not tm_pairs:
        return []
    pats = [_phrase_pat(v) for v in term_variants(term)]
    found: List[Tuple[str, str]] = []
    for src, tgt in tm_pairs:
        if len(src) > 400:
            continue
        if any(p.search(src) for p in pats):
            found.append((src, tgt))
            if len(found) >= max_pairs:
                break
    return found


def _parse_term_lines(raw: str, chunk: List[Dict[str, str]],
                      mapping: Dict[str, str]) -> int:
    """Parse <term><TAB><target> lines, matching back to requested terms."""
    got = 0
    by_lower = {t["term"].lower(): t["term"] for t in chunk}
    for line in raw.splitlines():
        line = line.strip().lstrip("-•* ").strip()
        if not line:
            continue
        parts = re.split(r"\t+|\s{2,}|\s+\|\s+|\s+=\s+", line, maxsplit=1)
        if len(parts) != 2:
            continue
        src, tgt = _norm(parts[0]), _norm(parts[1])
        key = by_lower.get(src.lower())
        if key and tgt:
            mapping[key] = tgt
            got += 1
    return got


def _build_context_block(terms: List[Dict[str, str]]) -> str:
    """The whole glossary, compressed — shown to the model on every chunk.

    This is what keeps chunk 3 coherent with chunk 1: the model always sees
    the full term family, not just the 40 terms it is currently answering.
    It goes in a cached system block, so it is charged once.
    """
    lines = []
    cat = None
    for t in terms:
        if t.get("category") != cat:
            cat = t.get("category")
            lines.append(f"\n[{cat}]")
        d = t["definition"][:110]
        lines.append(f"{t['term']}" + (f" — {d}" if d else ""))
    return ("FULL GLOSSARY UNDER TRANSLATION (context — do not answer for "
            "these unless asked):\n" + "\n".join(lines))


def _collision_groups(mapping: Dict[str, str]) -> List[List[str]]:
    """English terms that ended up sharing one target term."""
    by_tgt: Dict[str, List[str]] = {}
    for s, t in mapping.items():
        if t:
            by_tgt.setdefault(_norm(t).lower(), []).append(s)
    return [v for v in by_tgt.values() if len(v) > 1]


def resolve_glossary_terms(terms: List[Dict[str, str]], lang: str, client,
                           log_fn, cache_path: str,
                           tm_pairs: Optional[List[Tuple[str, str]]] = None,
                           model: str = None, api: Optional[str] = None) -> Dict[str, str]:
    """Produce the AI glossary: English term list → target term list.

    Consistency is engineered in four ways, because no human checks this file
    before it is used:

      1. WHOLE-GLOSSARY CONTEXT — every chunk call carries the complete term
         list (cached, so paid for once), not just its own 40 terms, so
         related terms get related renderings.
      2. PRIOR USAGE — when a translation memory is loaded, human-approved
         segments containing the term are shown as binding precedent.
      3. AUDIT PASS — one extra call re-reads the finished list as a whole and
         returns only the lines it wants to change.
      4. COLLISION REPAIR — terms that still share a target are detected in
         code and sent back to be differentiated. Anything unresolved is
         flagged in the `review` column of the CSV for the human editor.

    The result is cached in `cache_path`; later runs and later documents make
    no API calls at all, which is what makes terminology identical across the
    whole series.
    """
    model = model or TRANSLATION_MODEL
    notes: Dict[str, str] = {}
    mapping = _load_resolved_csv(cache_path, terms)
    if mapping:
        log_fn(f"• Glossary: reusing resolved terms → {os.path.basename(cache_path)}")
    missing = [t for t in terms if not mapping.get(t["term"])]
    if not missing:
        return mapping

    log_fn(f"• Glossary: resolving {len(missing)} term(s) into {lang} "
           f"(one-off — cached for every later run and document)…")

    sys_blocks_base = [
        {"type": "text", "text": _RESOLVE_SYSTEM.format(lang=lang)},
        {"type": "text", "text": _build_context_block(terms),
         "cache_control": {"type": "ephemeral"}},
    ]

    def _call(system_blocks, user_text, max_tokens=8000) -> str:
        """One resolution call, on whichever API this build uses."""
        if (api or GLOSS_API) == "openai":
            sys_text = "\n\n".join(b["text"] for b in system_blocks)
            resp = client.chat.completions.create(
                model=model,
                max_completion_tokens=max_tokens,
                messages=[{"role": "system", "content": sys_text},
                          {"role": "user",   "content": user_text}],
            )
            return (resp.choices[0].message.content or "").strip()
        resp = _stream_create(client, 
            model=model, max_tokens=max_tokens,
            system=system_blocks,
            messages=[{"role": "user", "content": user_text}],
        )
        return "".join(b.text for b in resp.content if hasattr(b, "text")).strip()

    # ---------- pass 1: resolve in chunks, with full-glossary context ----------
    tm_hits = 0
    for i in range(0, len(missing), GLOSS_RESOLVE_CHUNK):
        chunk = missing[i:i + GLOSS_RESOLVE_CHUNK]
        lines = []
        for t in chunk:
            d = t["definition"][:GLOSS_DEF_MAX_CHARS]
            dnt = " [DO NOT TRANSLATE — transliterate]" if _term_is_dnt(t) else ""
            lines.append(f"{t['term']}\t{d}{dnt}")
            for src, tgt in _tm_evidence_for(t["term"], tm_pairs):
                lines.append(f"    PRIOR USAGE — EN: {src[:200]}")
                lines.append(f"    PRIOR USAGE — {lang}: {tgt[:200]}")
                tm_hits += 1
        # Terms already settled (earlier chunks / earlier runs) are shown so the
        # model does not collide with, or diverge from, them.
        settled = [f"{s}\t{t}" for s, t in mapping.items() if t][:200]
        user_text = (
            (("ALREADY-FIXED TERMS (do not repeat, do not collide with these, "
              "match their style and roots):\n" + "\n".join(settled) + "\n\n")
             if settled else "")
            + f"Provide the canonical {lang} term for each of the following "
              "English terms. Text after the tab is the definition — use it to "
              "disambiguate, never output it.\n\n"
            + "\n".join(lines)
        )
        raw, got = "", 0
        for attempt in range(1, GLOSS_RESOLVE_RETRIES + 1):
            try:
                raw = _call(sys_blocks_base, user_text)
                got = _parse_term_lines(raw, chunk, mapping)
                if got:
                    break
                log_fn(f"    ⚠ chunk {i // GLOSS_RESOLVE_CHUNK + 1} returned "
                       f"nothing usable (attempt {attempt}/{GLOSS_RESOLVE_RETRIES})")
            except Exception as e:
                log_fn(f"    ⚠ chunk {i // GLOSS_RESOLVE_CHUNK + 1} failed "
                       f"(attempt {attempt}/{GLOSS_RESOLVE_RETRIES}): {e}")
            if attempt < GLOSS_RESOLVE_RETRIES:
                time.sleep(3 * attempt)
        log_fn(f"    ✓ resolved {got}/{len(chunk)} term(s)")
    if tm_hits:
        log_fn(f"    ↳ {tm_hits} term(s) grounded in human-approved TM usage")

    # ---- pass 1b: gap fill — never let one bad chunk cost 40 terms ----
    gaps = [t for t in terms if not mapping.get(t["term"])]
    if gaps:
        log_fn(f"• Glossary: {len(gaps)} term(s) still unresolved — retrying in small groups")
        for i in range(0, len(gaps), 10):
            grp = gaps[i:i + 10]
            lines = []
            for t in grp:
                d = t["definition"][:GLOSS_DEF_MAX_CHARS]
                dnt = " [DO NOT TRANSLATE — transliterate]" if _term_is_dnt(t) else ""
                lines.append(f"{t['term']}\t{d}{dnt}")
            txt = (f"Provide the canonical {lang} term for each of the following "
                   "English terms. Answer for EVERY term listed, with no omissions.\n\n"
                   + "\n".join(lines))
            for attempt in range(1, GLOSS_RESOLVE_RETRIES + 1):
                try:
                    if _parse_term_lines(_call(sys_blocks_base, txt), grp, mapping):
                        break
                except Exception as e:
                    log_fn(f"    ⚠ gap-fill group failed: {e}")
                if attempt < GLOSS_RESOLVE_RETRIES:
                    time.sleep(3 * attempt)
        left = sum(1 for t in terms if not mapping.get(t["term"]))
        log_fn(f"    ✓ gap fill recovered {len(gaps) - left} of {len(gaps)} term(s)")

    # ---------- pass 2: whole-list audit ----------
    if GLOSS_REVIEW_PASS and mapping:
        try:
            listing = "\n".join(
                f"{t['term']}\t{mapping[t['term']]}\t{t['definition'][:110]}"
                for t in terms if mapping.get(t["term"])
            )
            raw = _call(
                [{"type": "text", "text": _REVIEW_SYSTEM.format(lang=lang)}],
                "Audit this glossary. Columns: English term, "
                f"{lang} term, definition.\n\n{listing}",
                max_tokens=8000,
            )
            fixes: Dict[str, str] = {}
            _parse_term_lines(raw, terms, fixes)
            applied = 0
            for k, v in fixes.items():
                if _norm(v) and _norm(v).lower() != _norm(mapping.get(k, "")).lower():
                    notes[k] = f"changed by review pass (was: {mapping.get(k,'')})"
                    mapping[k] = v
                    applied += 1
            log_fn(f"• Glossary: review pass adjusted {applied} term(s)")
        except Exception as e:
            log_fn(f"⚠ Glossary review pass skipped: {e}")

    # ---------- pass 3: collision repair ----------
    groups = _collision_groups({t["term"]: mapping.get(t["term"], "") for t in terms})
    if groups:
        log_fn(f"• Glossary: {len(groups)} target-term collision(s) — requesting "
               f"differentiation")
        try:
            by_term = {t["term"]: t for t in terms}
            blocks = []
            for grp in groups:
                blocks.append(
                    f"COLLISION — these all became '{mapping[grp[0]]}':\n" +
                    "\n".join(
                        f"{s}\t{by_term.get(s, {}).get('definition', '')[:140]}"
                        for s in grp)
                )
            raw = _call(
                [{"type": "text", "text": _RESOLVE_SYSTEM.format(lang=lang)}],
                "Each group below collapsed several distinct English terms into "
                f"one {lang} term. Give every listed term a DISTINCT {lang} "
                "rendering (you may keep the existing one for the single best "
                "fitting term in each group). Output one line per listed term.\n\n"
                + "\n\n".join(blocks),
                max_tokens=4000,
            )
            fixes: Dict[str, str] = {}
            _parse_term_lines(raw, terms, fixes)
            for k, v in fixes.items():
                if _norm(v):
                    mapping[k] = v
        except Exception as e:
            log_fn(f"⚠ Collision repair skipped: {e}")

        # Whatever still collides is dropped from enforcement and flagged:
        # enforcing two English terms onto one target would corrupt meaning.
        for grp in _collision_groups({t["term"]: mapping.get(t["term"], "")
                                      for t in terms}):
            for s in grp:
                notes[s] = ("shares target with: " +
                            ", ".join(x for x in grp if x != s))
            log_fn(f"    ⚠ unresolved collision, flagged for the editor: "
                   f"{', '.join(grp)}")

    # Flag targets that added a parenthetical the source never had: these are
    # usually the model's own annotation ("(plural)", "(with God)") and would be
    # emitted literally if the term were enforced.
    for t in terms:
        tgt = _norm(mapping.get(t["term"], ""))
        if tgt and re.search(r"[(\uff08]", tgt) and not re.search(r"[(\uff08]", t["term"]):
            notes.setdefault(t["term"],
                             "target adds a parenthetical the source lacks - check it "
                             "is part of the term, not a note")

    still_missing = [t["term"] for t in terms if not mapping.get(t["term"])]
    if still_missing:
        for s in still_missing:
            notes[s] = "not resolved"
        log_fn(f"⚠ {len(still_missing)} term(s) unresolved and skipped: "
               f"{', '.join(still_missing[:6])}"
               + ("…" if len(still_missing) > 6 else ""))
    try:
        _save_resolved_csv(cache_path, terms, mapping, notes)
        flagged = sum(1 for v in notes.values() if v)
        log_fn(f"• Glossary: saved → {os.path.basename(cache_path)}"
               + (f"  ({flagged} term(s) flagged in the 'review' column)"
                  if flagged else ""))
    except Exception as e:
        log_fn(f"⚠ Could not save resolved glossary: {e}")
    return mapping


def expand_mapping_to_variants(terms: List[Dict[str, str]],
                               mapping: Dict[str, str],
                               log_fn=None) -> Dict[str, str]:
    """Build the enforceable source→target map actually used by the tokenizer.

    Each surface variant points at ITS OWN target term (see
    aligned_variant_targets).  Left out: terms indistinguishable
    case-insensitively, targets shared by two different terms, targets equal to
    the source, and entries whose source and target alternatives cannot be
    paired — those stay in the prompt block only.
    """
    ambiguous = _case_ambiguous(terms)
    collided = {t.lower() for grp in _collision_groups(
        {t["term"]: mapping.get(t["term"], "") for t in terms}) for t in
        [mapping[grp[0]]]}
    out: Dict[str, str] = {}
    unaligned: List[str] = []
    for t in terms:
        tgt = _norm(mapping.get(t["term"], ""))
        if not tgt or tgt.lower() in collided:
            continue
        pairs = aligned_variant_targets(t["term"], tgt)
        if pairs is None:
            unaligned.append(t["term"])
            continue
        for v, tv in pairs.items():
            if v.lower() in ambiguous:
                continue
            if v.lower() == tv.lower():
                continue
            out[v] = tv
    if unaligned and log_fn:
        log_fn("⚠ Glossary: %d term(s) whose source and target forms do not "
               "line up were left to the prompt block, not enforced: %s"
               % (len(unaligned), ", ".join(unaligned[:4])
                  + ("…" if len(unaligned) > 4 else "")))
    return out


def collect_docx_source_text(path: str) -> str:
    """Concatenate all source-column text of a VF-style DOCX (for term filtering)."""
    try:
        doc = docx.Document(path)
    except Exception:
        return ""
    chunks: List[str] = []
    for table in doc.tables:
        for row in table.rows:
            cells = row.cells
            if len(cells) == 3:          # ID | source | target (memoQ MTT)
                chunks.append(cells[1].text)
            elif cells:                  # source | target
                chunks.append(cells[0].text)
    return "\n".join(chunks)


def build_glossary_reference_block(terms: List[Dict[str, str]],
                                   mapping: Dict[str, str],
                                   doc_text: str = "") -> str:
    """Compact, cache-friendly glossary block for the system prompt.

    Only terms that appear in `doc_text` are included (when it is supplied and
    GLOSS_BLOCK_FILTER is on), definitions are truncated, and the terms are
    grouped by category.  This block belongs in the *cached* prefix of the
    system prompt — never in the per-batch user message.
    """
    if not terms:
        return ""
    use: List[Dict[str, str]] = []
    for t in terms:
        if not mapping.get(t["term"]):
            continue
        if GLOSS_BLOCK_FILTER and doc_text:
            if not any(_phrase_pat(v).search(doc_text) for v in term_variants(t["term"])):
                continue
        use.append(t)
    if not use:
        return ""

    by_cat: Dict[str, List[Dict[str, str]]] = {}
    for t in use:
        by_cat.setdefault(t.get("category") or "General", []).append(t)

    lines: List[str] = []
    for cat, items in by_cat.items():
        lines.append(f"\n[{cat}]")
        for t in items:
            dfn = t["definition"][:GLOSS_DEF_MAX_CHARS].rstrip()
            tgt = mapping[t["term"]]
            dnt = "  (proper name — transliterate, never translate)" if _term_is_dnt(t) else ""
            lines.append(f"{t['term']} = {tgt}{dnt}" + (f"  — {dfn}" if dfn else ""))

    return (
        "\n\n\n========================================================\n"
        "MINISTRY GLOSSARY — MANDATORY TERMINOLOGY\n"
        "========================================================\n"
        "These are the approved renderings for this book series. Every "
        "occurrence of an English term below MUST be translated with its "
        "listed target term, inflected as the target grammar requires. "
        "Never vary the rendering between sentences, paragraphs or documents. "
        "The text after '—' is the meaning of the term in this ministry's "
        "usage; use it to disambiguate (note especially terms that differ "
        "only by capitalisation). Do not output the English term or this "
        "list itself.\n"
        + "\n".join(lines)
    )


def build_bilingual_glossary_block(mapping: Dict[str, str], doc_text: str = "") -> str:
    """Glossary block for a bilingual (source/target) glossary.

    Only terms that occur in the document are listed, so the block stays small
    and sits in the cached part of the system prompt.
    """
    use = []
    for src, tgt in mapping.items():
        if not src or not tgt:
            continue
        if doc_text and not _phrase_pat(_norm(src)).search(doc_text):
            continue
        use.append((src, tgt))
    if not use:
        return ""
    lines = [f"{s} = {t}" for s, t in sorted(use, key=lambda x: x[0].lower())]
    return (
        "\n\n\n========================================================\n"
        "MINISTRY GLOSSARY — MANDATORY TERMINOLOGY\n"
        "========================================================\n"
        "Every occurrence of an English term below MUST be translated with its "
        "listed target term, inflected as the target grammar requires. Never vary "
        "the rendering between sentences or documents. Do not output this list.\n"
        + "\n".join(lines)
    )


def load_glossary(glossary_path: Optional[str] = None, lang: Optional[str] = None) -> Dict[str, str]:
    """Legacy bilingual loader (CSV/XLSX with source+target columns)."""
    candidates: List[str] = []
    if glossary_path:
        candidates.append(glossary_path)
    if (not glossary_path) and lang:
        candidates.extend([f"{lang}_glossary.csv", f"{lang.lower()}_glossary.csv"])
    for path in candidates:
        if os.path.isfile(path):
            kind, mapping, _terms = read_glossary_file(path)
            if kind == "bilingual":
                return mapping
    return {}
def _phrase_pat(src_norm: str) -> re.Pattern:
    return re.compile(rf"(?<!\w){re.escape(src_norm)}(?:s|ed|ing)?(?!\w)", re.IGNORECASE)


# ============================ STYLE MARKER VALIDATION ============================
# The AI sometimes drops or misplaces a closing %%/ITALIC%% (or other) marker
# when it reorders a phrase (e.g. English "continuing in faith" → Japanese
# "継続する信仰").  apply_style_markers_to_cell keeps a style ON until it sees
# the closer, so one lost closer italicises the rest of the cell.
_MARKER_PAIR_RE = re.compile(
    r'%%(/?)(BOLD|ITALIC|UNDERLINE|SUPER|COLOR)(?:=[0-9A-Fa-f]{6})?%%'
)


def _marker_counts(text: str) -> Dict[str, int]:
    """Count opening markers per style type."""
    counts: Dict[str, int] = {}
    for m in _MARKER_PAIR_RE.finditer(text or ""):
        if not m.group(1):
            counts[m.group(2)] = counts.get(m.group(2), 0) + 1
    return counts


def style_markers_ok(text: str, source: Optional[str] = None) -> bool:
    """True when every opener is closed before it re-opens and before the end,
    no closer appears without an opener, and (if *source* is given) the
    translation has the same number of spans per style as the source."""
    open_: Dict[str, bool] = {}
    for m in _MARKER_PAIR_RE.finditer(text or ""):
        closing, kind = bool(m.group(1)), m.group(2)
        if closing:
            if not open_.get(kind):
                return False
            open_[kind] = False
        else:
            if open_.get(kind) and kind != "COLOR":   # COLOR may switch value
                return False
            open_[kind] = True
    if any(open_.values()):
        return False
    if source is not None:
        src_c, tgt_c = _marker_counts(source), _marker_counts(text)
        for kind in ("BOLD", "ITALIC", "UNDERLINE"):
            if src_c.get(kind, 0) != tgt_c.get(kind, 0):
                return False
    return True


def repair_style_markers(text: str) -> str:
    """Last-resort repair: keep only properly paired spans.  An opener with no
    matching closer, and a closer with no opener, are removed — so a broken
    span becomes plain text instead of formatting the whole rest of the cell."""
    matches = list(_MARKER_PAIR_RE.finditer(text or ""))
    drop = set()
    pending: Dict[str, int] = {}          # kind -> index of current opener
    for idx, m in enumerate(matches):
        closing, kind = bool(m.group(1)), m.group(2)
        if closing:
            if kind in pending:
                del pending[kind]
            else:
                drop.add(idx)
        else:
            if kind in pending and kind != "COLOR":
                drop.add(pending[kind])   # earlier opener never closed
            pending[kind] = idx
    drop.update(pending.values())
    if not drop:
        return text
    out, last = [], 0
    for idx, m in enumerate(matches):
        if idx in drop:
            out.append(text[last:m.start()])
            last = m.end()
    out.append(text[last:])
    return "".join(out)

_STYLE_MARKER_RE = re.compile(
    r'%%(?:BOLD|/BOLD|ITALIC|/ITALIC|UNDERLINE|/UNDERLINE|SUPER|/SUPER|'
    r'COLOR=[0-9A-Fa-f]{6}|/COLOR)%%'
)

def _strip_style_markers(text: str) -> Tuple[str, List[int]]:
    """Strip style markers and return (clean_text, pos_map).

    pos_map[i] gives the index in the *original* text that corresponds
    to character i in clean_text.
    """
    clean_parts: List[str] = []
    pos_map: List[int] = []
    last = 0
    for m in _STYLE_MARKER_RE.finditer(text):
        seg = text[last:m.start()]
        for j, ch in enumerate(seg):
            clean_parts.append(ch)
            pos_map.append(last + j)
        last = m.end()
    seg = text[last:]
    for j, ch in enumerate(seg):
        clean_parts.append(ch)
        pos_map.append(last + j)
    # sentinel so pos_map[len(clean)] == len(original)
    pos_map.append(len(text))
    return "".join(clean_parts), pos_map

def _compute_bold_ranges(text: str) -> List[Tuple[int, int]]:
    """Return a list of (start, end) character ranges that fall inside
    %%BOLD%%...%%/BOLD%% spans in *text*.  Glossary tokens must NOT be
    injected into these spans (Rule 9 override).
    """
    ranges: List[Tuple[int, int]] = []
    bold_start: Optional[int] = None
    i = 0
    while i < len(text):
        if text.startswith("%%BOLD%%", i):
            bold_start = i
            i += 8
        elif text.startswith("%%/BOLD%%", i):
            if bold_start is not None:
                ranges.append((bold_start, i + 9))
                bold_start = None
            i += 9
        else:
            i += 1
    return ranges

def _in_bold_range(pos: int, bold_ranges: List[Tuple[int, int]]) -> bool:
    """Return True if *pos* falls inside any bold-protected range."""
    return any(start <= pos < end for start, end in bold_ranges)

def _shift_bold_ranges(
    bold_ranges: List[Tuple[int, int]],
    insert_pos: int,
    old_len: int,
    new_len: int,
) -> List[Tuple[int, int]]:
    """Adjust bold ranges after a substitution at *insert_pos* that replaced
    *old_len* characters with *new_len* characters."""
    delta = new_len - old_len
    updated: List[Tuple[int, int]] = []
    for start, end in bold_ranges:
        if insert_pos <= start:
            updated.append((start + delta, end + delta))
        elif insert_pos < end:
            updated.append((start, end + delta))
        else:
            updated.append((start, end))
    return updated

# Pattern that matches one or more memoQ-style tags at the very start of text,
# e.g. "[1] [2}" or "[1]" alone — used to detect bibliographic footnote cells
# (Rule 10: glossary tokens must NOT be injected into these cells).
_BIBLIO_START_RE = re.compile(r'^(?:\[\d+[}\]]|\{\d+[}\]])\s*(?:\[\d+[}\]]|\{\d+[}\]])?')

def _is_bibliographic_row(text: str) -> bool:
    """Return True if *text* is a bibliographic footnote cell (Rule 10).

    Bibliographic cells are identified by starting with one or two memoQ
    tags such as ``[1] [2}`` directly at the beginning of the cell content
    (ignoring leading style markers).  Glossary tokens must never be injected
    into these cells.
    """
    # Strip style markers so the tag detection works even when the opening
    # run happens to carry a colour or bold marker.
    clean, _ = _strip_style_markers(text)
    clean = clean.lstrip()
    return bool(_BIBLIO_START_RE.match(clean))


def tag_glossary_sources(text: str, glossary: Dict[str, str]) -> Tuple[str, Dict[str, str], List[str]]:
    """Inject [USE:TARGET_TERM] instruction tokens into the source text.

    Design — Option B tokens:
      The token format is [USE:TARGET_TERM] rather than [[GLOSSn=TARGET_TERM]].
      This reframes the token as an *instruction* to the model ("translate the
      marked English word/phrase using this target term, inflecting it correctly
      for the grammar of the target language") rather than a *literal output
      constraint* ("output exactly this string").  The model therefore handles
      morphology, case suffixes, prepositions, and adjective integration
      naturally, instead of gluing raw nominative forms onto case endings.

    Token scope — the marked span covers only the glossary source word/phrase
    itself (plus any immediately preceding article: the/a/an).  Prepositions and
    adjectives are deliberately left outside the token so the model sees the
    full syntactic context and can choose the correct inflected form.

    The token_map returned maps each token string to its target term so that
    untokenize_targets() can recover the term if the model drops the token.
    """
    t = _norm(text)
    token_map: Dict[str, str] = {}
    matched_sources: List[str] = []
    idx = 0
    per_source_token: Dict[str, str] = {}
    # Only absorb articles — prepositions and adjectives are intentionally left
    # outside the token so the model sees full syntactic context.
    article_re = re.compile(r'(?i)\b(the|a|an)\s+$')

    # Build a marker-free view for matching, with a map back to `t`
    clean, pos_map = _strip_style_markers(t)

    # Track %%BOLD%%...%%/BOLD%% spans so we never inject glossary tokens
    # into scripture phrases marked bold (Rule 10 overrides Rule 5).
    bold_ranges = _compute_bold_ranges(t)

    for src in sorted(glossary.keys(), key=len, reverse=True):
        srcn = _norm(src)
        if not srcn:
            continue
        tgtn = _norm(glossary[src])
        if srcn.lower() == tgtn.lower():        # source == target → skip
            continue
        pat = _phrase_pat(srcn)
        search_from = 0
        while True:
            m = pat.search(clean, search_from)
            if not m:
                break
            start = m.start()
            article_match = article_re.search(clean[:start])
            clean_span_start = article_match.start() if article_match else start
            clean_span_end   = m.end()

            orig_span_start = pos_map[clean_span_start]
            orig_span_end   = pos_map[clean_span_end]

            if _in_bold_range(orig_span_start, bold_ranges):
                search_from = clean_span_end
                continue

            tok = per_source_token.get(srcn)
            if tok is None:
                # Option B token: instruction-style.
                # Format: [USE:TARGET_TERM] — tells the model which term to use
                # while leaving morphology and integration to the model.
                tok = f"[USE:{glossary[src]}]"
                idx += 1
                per_source_token[srcn] = tok
                token_map[tok] = glossary[src]

            t = t[:orig_span_start] + tok + t[orig_span_end:]
            bold_ranges = _shift_bold_ranges(
                bold_ranges, orig_span_start,
                orig_span_end - orig_span_start, len(tok),
            )
            clean = clean[:clean_span_start] + tok + clean[clean_span_end:]
            new_pos_map = pos_map[:clean_span_start]
            for k in range(len(tok)):
                new_pos_map.append(orig_span_start + k)
            new_pos_map.extend(
                p + (len(tok) - (orig_span_end - orig_span_start))
                for p in pos_map[clean_span_end:]
            )
            pos_map = new_pos_map
            search_from = clean_span_start + len(tok)
            matched_sources.append(src)
    return t, token_map, matched_sources

def untokenize_targets(text: str, token_map: Dict[str, str]) -> str:
    """Remove any [USE:TERM] tokens the model left in its output.

    The model should consume the token and produce the inflected term inline,
    so ideally no [USE:…] tokens remain.  This function is a safety net for
    the rare case where the model copies the token verbatim instead of using it.

    Handles:
      [USE:TARGET_TERM]  → TARGET_TERM   (model copied token unchanged)
      [[GLOSSn=TERM]]    → TERM          (legacy format, kept for backward compat)
      [[GLOSSn]]         → TERM          (legacy plain token)
    """
    # Option B: strip any [USE:TERM] tokens the model left behind
    text = re.sub(r'\[USE:([^\]]*)\]', lambda m: m.group(1), text)
    # Safety net: model sometimes wraps the output target term in brackets,
    # e.g. [ઉદ્ધાર] instead of ઉદ્ધાર.  Strip brackets around any known target term.
    for tgt in token_map.values():
        if tgt:
            escaped = re.escape(tgt)
            text = re.sub(r'\[' + escaped + r'\]', tgt, text)
    # Legacy [[GLOSSn=TERM]] fallback
    text = re.sub(
        r'\[\[GLOSS\d+=([^\]]*)\]\]',
        lambda m: m.group(1),
        text
    )
    # Legacy plain [[GLOSSn]] fallback
    for tok, tgt in token_map.items():
        plain_tok = re.sub(r'=.*', ']]', tok)
        text = text.replace(plain_tok, tgt)
    return text

# ============================ LANGUAGE-SPECIFIC INFLECTION FIXES ============================
#
# Each fix_*_inflections() function targets phonologically or orthographically
# IMPOSSIBLE sequences that can only arise from a model mechanically appending
# a case suffix to a raw nominative glossary term.  Every pattern is safe to
# apply globally — it cannot match valid text in the target language.
#
# Safety principle: if a sequence could appear in natural correct text,
# it must NOT be included here.  Only sequences that are provably impossible
# in the target language's phonology/orthography are targeted.

def fix_tamil_inflections(text: str) -> str:
    """Tamil: Dravidian, agglutinative. Oblique stem differs from nominative."""
    text = re.sub(r'ம்(த்த)', r'\1', text)
    text = re.sub(r'ம்மும்', 'மும்', text)
    text = re.sub(r'ம்மே',   'மே',   text)
    text = re.sub(r'ம்(ம்)', r'\1',  text)
    text = re.sub(r'ல்-?க்கு', 'லுக்கு', text)
    text = re.sub(r'ல்த்தின்', 'லின்', text)
    text = re.sub(r'ல்த்தில்', 'லில்', text)
    text = re.sub(r'ல்த்தை',  'லை',   text)
    return text

def fix_kannada_inflections(text: str) -> str:
    """Kannada: Dravidian, agglutinative."""
    text = re.sub(r'ಂ(ತ್ತ)', r'\1', text)
    text = re.sub(r'ಂ(ನ್ನ)', r'\1', text)
    text = re.sub(r'ಲ್-?ಕ್ಕು', 'ಲಿಗೆ', text)
    text = re.sub(r'ಲ್ತ್ತಿನ್', 'ಲಿನ್', text)
    text = re.sub(r'ಲ್ತ್ತಲ್ಲಿ', 'ಲ್ಲಿ',  text)
    text = re.sub(r'ಳ್-?ಕ್ಕು', 'ಳಿಗೆ', text)
    return text

def fix_malayalam_inflections(text: str) -> str:
    """Malayalam: Dravidian, agglutinative. Chillu letters are word-final only."""
    text = re.sub(r'ംക്കു', 'ത്തിനു', text)
    text = re.sub(r'ംനു',   'ത്തിനു', text)
    text = re.sub(r'ംത്തിൽ', 'ത്തിൽ', text)
    text = re.sub(r'ംൽ',    'ത്തിൽ', text)
    text = re.sub(r'ംത്തിന്റെ', 'ത്തിന്റെ', text)
    text = re.sub(r'ൽക്കു', 'ലിനു',    text)
    text = re.sub(r'ൽത്തിൽ', 'ലിൽ',   text)
    text = re.sub(r'ൽത്തിന്റെ', 'ലിന്റെ', text)
    return text

def fix_telugu_inflections(text: str) -> str:
    """Telugu: Dravidian, agglutinative. Sunna (ం) is nasal coda."""
    text = re.sub(r'ంతో',  'తో',  text)
    text = re.sub(r'ంకు',  'నికి', text)
    text = re.sub(r'ంకి',  'నికి', text)
    text = re.sub(r'ంలో',  'లో',  text)
    text = re.sub(r'ంం',   'ం',   text)
    return text

def fix_bengali_inflections(text: str) -> str:
    """Bengali: Indo-Aryan, agglutinative case suffixes."""
    text = re.sub(r'ংকে',  'কে',       text)
    text = re.sub(r'ংএর',  'এর',       text)
    text = re.sub(r'ংে',   'ে',         text)
    text = re.sub(r'ংং',   'ং',         text)
    return text

def fix_gujarati_inflections(text: str) -> str:
    """Gujarati: Indo-Aryan, vibhakti suffixes fuse onto stems.
    Anusvara after a vowel sign is valid before a suffix (અહીંનો, ત્યાંનું,
    છોકરાંને), so suffix rules only fire right after a bare consonant."""
    text = re.sub(r'ંં', 'ં', text)
    _NV = r'(?<![\u0ABE-\u0ACC])'   # not preceded by a dependent vowel sign
    text = re.sub(_NV + r'ંનો', 'નો', text)
    text = re.sub(_NV + r'ંની', 'ની', text)
    text = re.sub(_NV + r'ંનું', 'નું', text)
    text = re.sub(_NV + r'ંને', 'ને', text)
    text = re.sub(_NV + r'ંમાં', 'માં', text)
    return text

def fix_marathi_inflections(text: str) -> str:
    """Marathi: Indo-Aryan, agglutinative."""
    text = re.sub(r'ंं', 'ं', text)
    text = re.sub(r'ंला', 'ला', text)
    text = re.sub(r'ंच्या', 'च्या', text)
    text = re.sub(r'ंमध्ये', 'मध्ये', text)
    text = re.sub(r'ंने', 'ने', text)
    return text

def fix_nepali_inflections(text: str) -> str:
    """Nepali: Indo-Aryan Devanagari. Postpositions attach to oblique stem."""
    text = re.sub(r'ंं', 'ं', text)
    text = re.sub(r'ंलाई', 'लाई', text)
    text = re.sub(r'ंको', 'को', text)
    text = re.sub(r'ंमा', 'मा', text)
    text = re.sub(r'ंले', 'ले', text)
    return text

def fix_sinhala_inflections(text: str) -> str:
    """Sinhala: highly agglutinative, case suffixes fuse onto stems."""
    text = re.sub(r'ංං', 'ං', text)
    text = re.sub(r'ංට', 'ට', text)
    text = re.sub(r'ංගේ', 'ගේ', text)
    text = re.sub(r'ංදී', 'දී', text)
    return text

def fix_turkish_inflections(text: str) -> str:
    """Turkish: Turkic, highly agglutinative, vowel harmony obligatory.
    Guard: stem must be ≥ 3 characters.
    """
    _BACK  = set('aıouAIOU')
    _FRONT = set('eöiüEÖİÜ')
    def _harmony(stem):
        for ch in reversed(stem):
            if ch in _BACK:  return 'back'
            if ch in _FRONT: return 'front'
        return ''
    def _fix(m, back_sfx, front_sfx):
        stem = m.group(1)
        h = _harmony(stem)
        if h == 'back':  return stem + back_sfx
        if h == 'front': return stem + front_sfx
        return m.group(0)
    text = re.sub(r'(\w{3,})(da|de)\b',   lambda m: _fix(m, 'da', 'de'),   text)
    text = re.sub(r'(\w{3,})(dan|den)\b',  lambda m: _fix(m, 'dan', 'den'), text)
    _TR_CONS = r'[bcçdfgğhjklmnprsştvyzBCÇDFGĞHJKLMNPRSŞTVYZ]'
    text = re.sub(rf'(\w{{3,}}{_TR_CONS})(a|e)\b', lambda m: _fix(m, 'a', 'e'), text)
    return text

def fix_uzbek_inflections(text: str) -> str:
    """Uzbek (Cyrillic): Turkic, agglutinative."""
    text = re.sub(r'нн\b', 'н', text)
    text = re.sub(r'лл\b', 'л', text)
    text = re.sub(r'мм\b', 'м', text)
    text = re.sub(r'([аеёиоуыэюяАЕЁИОУЫЭЮЯ])нг\b', r'\1нинг', text)
    return text

def fix_kazakh_inflections(text: str) -> str:
    """Kazakh: Turkic, agglutinative, vowel harmony.
    Guard: stem must be ≥ 3 characters.
    """
    _BACK_KZ  = set('аоұуАОҰУ')
    _FRONT_KZ = set('еіөүЕІӨҮ')
    def _harmony_kz(stem):
        for ch in reversed(stem):
            if ch in _BACK_KZ:  return 'back'
            if ch in _FRONT_KZ: return 'front'
        return ''
    def _fix_kz(m, back_sfx, front_sfx):
        stem = m.group(1)
        h = _harmony_kz(stem)
        if h == 'back':  return stem + back_sfx
        if h == 'front': return stem + front_sfx
        return m.group(0)
    text = re.sub(r'ңң', 'ң', text)
    text = re.sub(r'нн\b', 'н', text)
    text = re.sub(r'(\w{3,})(да|де)\b',   lambda m: _fix_kz(m, 'да', 'де'),   text)
    text = re.sub(r'(\w{3,})(дан|ден)\b',  lambda m: _fix_kz(m, 'дан', 'ден'), text)
    text = re.sub(r'(\w{3,})(ға|ге)\b',   lambda m: _fix_kz(m, 'ға', 'ге'),   text)
    return text

def fix_hungarian_inflections(text: str) -> str:
    """Hungarian: Uralic, highly agglutinative, vowel harmony.
    Guard: requires ≥ 1 consonant between last vowel and suffix.
    """
    _BACK_HU  = r'[aáoóuúAÁOÓUÚ]'
    _FRONT_HU = r'[eéiíöőüűEÉIÍÖŐÜŰ]'
    _CONS_HU  = r'[^aáeéiíoóöőuúüűAÁEÉIÍOÓÖŐUÚÜŰ]'
    text = re.sub(rf'({_BACK_HU}{_CONS_HU}{{1,}})ben\b', r'\1ban', text)
    text = re.sub(rf'({_FRONT_HU}{_CONS_HU}{{1,}})ban\b', r'\1ben', text)
    text = re.sub(rf'({_BACK_HU}{_CONS_HU}{{1,}})nek\b', r'\1nak', text)
    text = re.sub(rf'({_FRONT_HU}{_CONS_HU}{{1,}})nak\b', r'\1nek', text)
    text = re.sub(rf'({_BACK_HU}{_CONS_HU}{{1,}})be\b', r'\1ba', text)
    text = re.sub(rf'({_FRONT_HU}{_CONS_HU}{{1,}})ba\b', r'\1be', text)
    return text

def fix_burmese_inflections(text: str) -> str:
    """Burmese: doubled asat (််) is phonologically impossible."""
    text = re.sub(r'််', '်', text)
    return text

def fix_thai_inflections(text: str) -> str:
    """Thai: doubled ที่ and ๆ are impossible."""
    text = re.sub(r'ที่ที่', 'ที่', text)
    text = re.sub(r'ๆๆ', 'ๆ', text)
    return text

def fix_khmer_inflections(text: str) -> str:
    """Khmer: doubled coeng (្្) is phonologically impossible."""
    text = re.sub(r'្្', '្', text)
    return text

def fix_lao_inflections(text: str) -> str:
    """Lao: doubled tone marks are orthographically impossible."""
    text = re.sub(r'່່', '່', text)
    text = re.sub(r'້້', '້', text)
    return text

def fix_kurdish_sorani_inflections(text: str) -> str:
    """Kurdish Sorani: double ezafe and Arabic ي used instead of ی."""
    text = re.sub(r'یی\b', 'ی', text)
    text = re.sub(r'(\S)ي(\s)', r'\1ی\2', text)
    return text

def fix_mongolian_inflections(text: str) -> str:
    """Mongolian (Cyrillic): agglutinative, vowel harmony."""
    text = re.sub(r'нн\b', 'н', text)
    text = re.sub(r'мм\b', 'м', text)
    text = re.sub(r'([аоуАОУ])([^аэоөуүАЭОӨУҮ]*)эд\b', r'\1\2ад', text)
    text = re.sub(r'([эөүЭӨҮ])([^аэоөуүАЭОӨУҮ]*)ад\b', r'\1\2эд', text)
    return text

def fix_dzongkha_inflections(text: str) -> str:
    """Dzongkha: doubled tsheg (་་) is impossible."""
    text = re.sub(r'་་', '་', text)
    return text

def fix_farsi_ezafe(text: str) -> str:
    """Farsi: double ezafe and Arabic ي used instead of Persian ی."""
    text = re.sub(r'اای', 'ای', text)
    text = re.sub(r'یی\b', 'ی', text)
    text = re.sub(r'(\S)ي(\s)', r'\1ی\2', text)
    return text


# ============================ POST-PROCESSING ============================

RLM = "\u200F"  # Right-to-Left Mark (U+200F)

def _fix_french_nbsp(text: str) -> str:
    """Enforce French non-breaking space rules:
    - NBSP before : ; ! ? \u00bb
    - NBSP after \u00ab

    Idempotent: any existing regular, non-breaking or narrow no-break space
    before the punctuation mark is absorbed rather than added to.

    Three classes of text are deliberately left alone:
      * URLs, e-mail addresses and memoQ tags (masked out before processing);
      * colons between digits (ratio or reference forms such as 3:1);
      * colons inside a pure-ASCII neighbourhood, which indicates an
        untranslated English citation or footnote title, where the client's
        language helps require English spacing.
    """
    NBSP = "\u00A0"
    SPACES = "[ \u00A0\u202F]*"

    # 1. Mask spans that must keep English spacing.
    store = []

    def _mask(m):
        store.append(m.group(0))
        return "\x00%d\x00" % (len(store) - 1)

    text = re.sub(
        r"https?://\S+|\S+@\S+\.\w+|\[\d+[\]}]|[{\[]\d+[\]}]",
        _mask,
        text,
    )

    src = text  # stable copy for look-around during substitution

    # 2. Insert the non-breaking spaces.
    def _repl(m):
        punct = m.group(1)
        if punct == ":":
            before = src[:m.start()].rstrip(" \u00A0\u202F")
            after = src[m.end():m.end() + 1]
            if before[-1:].isdigit() and after.isdigit():
                return punct                       # 3:1 - numeric, leave alone
            window = src[max(0, m.start() - 60):m.start() + 60]
            if window.isascii():
                return punct                       # untranslated English citation
        return NBSP + punct

    text = re.sub(SPACES + r"([;:!?\u00bb])", _repl, text)
    text = re.sub(r"(\u00ab)" + SPACES, r"\1" + NBSP, text)

    # 3. Restore the masked spans.
    return re.sub(r"\x00(\d+)\x00", lambda m: store[int(m.group(1))], text)

_SCRIPTURE_REF_RE = re.compile(
    r"""
    (                                    # group 1: book name
        (?:(?:اول|دوم|سوم)\s+)?         #   optional ordinal prefix
        [\u0600-\u06FF]+                 #   first Farsi/Dari word
        (?:\s+[\u0600-\u06FF]+)*        #   optional extra Farsi/Dari words
    )
    (\s+)                                # group 2: space before chapter
    (\d+)                                # group 3: chapter number
    [ \u200F]*:[ \u200F]*               # colon with optional spaces/RLMs
    (\d+)                                # group 4: start verse
    (                                    # group 5: optional verse range tail
        (?:[ \u200F]*[-\u2010\u2011][ \u200F]*\d+(?:[ \u200F]*:[ \u200F]*\d+)?)*
    )
    """,
    re.VERBOSE,
)

def _normalise_verse_range(tail: str) -> str:
    tail = re.sub(r"[ \u200F]*([-\u2010\u2011])[ \u200F]*", RLM + r"\1", tail)
    tail = re.sub(r"[ \u200F]*:[ \u200F]*", RLM + ":", tail)
    return tail

def fix_scripture_refs(text: str) -> str:
    """Normalise Farsi/Dari scripture references by inserting RLM before colons
    and dashes in verse ranges so that right-to-left rendering is correct."""
    def _replace(m: re.Match) -> str:
        book  = m.group(1)
        space = m.group(2)
        chap  = m.group(3)
        verse = m.group(4)
        tail  = m.group(5)
        normalised_tail = _normalise_verse_range(tail) if tail else ""
        return f"{book}{space}{chap}{RLM}:{verse}{normalised_tail}"
    return _SCRIPTURE_REF_RE.sub(_replace, text)


def post_edit(text: str, lang: str) -> str:
    norm = _lang_key(lang)
    fallback = {
        "farsi":      {"الله": "خداوند"},
        "dari":       {"الله": "خداوند"},
        "persian":    {"الله": "خداوند"},
        "indonesian": {"Allah": "Tuhan"},
        "malay":      {"Allah": "Tuhan"},
        "spanish":    {"Alá": "Dios"},
        "german":     {"Allah": "Gott"},
    }
    for wrong, right in fallback.get(norm, {}).items():
        text = re.sub(rf"\b{re.escape(wrong)}\b", right, text)
    if norm in ("farsi", "dari", "persian"):
        text = fix_scripture_refs(text)
        text = fix_farsi_ezafe(text)
    if norm == "urdu":
        ARABIC_HYPHEN = "\u2010"
        text = re.sub(r"([۰-۹])[۔-]([۰-۹])", rf"\1{ARABIC_HYPHEN}\2", text)
    if norm == "french":
        text = _fix_french_nbsp(text)
    # ---- inflection post-fixes (alphabetical by language) ----
    if norm == "bengali":
        text = fix_bengali_inflections(text)
    if norm in ("bhutanese", "dzongkha"):
        text = fix_dzongkha_inflections(text)
    if norm == "burmese":
        text = fix_burmese_inflections(text)
    if norm == "gujarati":
        text = fix_gujarati_inflections(text)
    if norm == "hungarian":
        text = fix_hungarian_inflections(text)
    if norm == "kannada":
        text = fix_kannada_inflections(text)
    if norm == "kazakh":
        text = fix_kazakh_inflections(text)
    if norm == "khmer":
        text = fix_khmer_inflections(text)
    if norm in ("kurdish sorani", "kurdish_sorani", "sorani"):
        text = fix_kurdish_sorani_inflections(text)
    if norm == "lao":
        text = fix_lao_inflections(text)
    if norm == "malayalam":
        text = fix_malayalam_inflections(text)
    if norm == "marathi":
        text = fix_marathi_inflections(text)
    if norm == "mongolian":
        text = fix_mongolian_inflections(text)
    if norm == "nepali":
        text = fix_nepali_inflections(text)
    if norm == "sinhala":
        text = fix_sinhala_inflections(text)
    if norm == "tamil":
        text = fix_tamil_inflections(text)
    if norm == "telugu":
        text = fix_telugu_inflections(text)
    if norm == "thai":
        text = fix_thai_inflections(text)
    if norm == "turkish":
        text = fix_turkish_inflections(text)
    if norm in ("uzbek", "uzbek_cyrillic", "uzbek cyrillic"):
        text = fix_uzbek_inflections(text)
    return text

def enforce_targets_canonical(text: str, glossary: Dict[str, str]) -> str:
    t = _norm(text)
    for _src, tgt in glossary.items():
        tgtn = _norm(tgt)
        pat_t = re.compile(rf"(?<!\w){re.escape(tgtn)}(?!\w)", re.IGNORECASE)
        t = pat_t.sub(tgtn, t)
    return t

def _target_present_pat(tgt_norm: str) -> re.Pattern:
    """Match a glossary target term allowing for target-language inflection.

    Anchored only at the START: in agglutinative and case-marking languages a
    correctly used glossary term appears with a suffix glued on, which a
    trailing word boundary would reject — producing a false "Missed" warning.
    """
    esc = re.escape(tgt_norm)
    if len(tgt_norm) >= 5:
        esc = re.escape(tgt_norm[:-1]) + re.escape(tgt_norm[-1]) + "?"
    return re.compile(rf"(?<!\w){esc}", re.IGNORECASE)


def audit_row(source_text: str, output_tr: str, glossary: Dict[str, str]) -> Optional[str]:
    s = _norm(source_text)
    o = _norm(output_tr)
    missed = [
        src for src, tgt in glossary.items()
        if _phrase_pat(_norm(src)).search(s)
        and not _target_present_pat(_norm(tgt)).search(o)
    ]
    if missed:
        return "Missed: " + ", ".join(missed[:6]) + ("…+more" if len(missed) > 6 else "")
    return None

# ============================ FOOTNOTE MARKER STRIPPING ============================
def strip_footnote_markers(text: str) -> str:
    """Remove Bible footnote reference markers ([a], [b], [c]...) from source text.

    Handles all three forms that survive DOCX extraction:
      %%SUPER%%[a]%%/SUPER%%   - superscript-wrapped single letter (most common)
      [[a](url)]               - markdown-link form produced by some extractors
      [a]                      - bare bracketed letter (fallback)

    Only single lowercase letters are stripped so that genuine tokens like
    [USE:term], [[MQTAG0]], and [[SUP0]] are never touched.
    """
    # 1. Superscript-wrapped footnote letter
    text = re.sub(r'%%SUPER%%\[?[a-z]\]?%%/SUPER%%', '', text, flags=re.IGNORECASE)
    # 2. Markdown-link form: [[a](url)]
    text = re.sub(r'\[\[[a-z]\]\([^)]*\)\]', '', text, flags=re.IGNORECASE)
    # 3. Bare bracketed single letter - guard against [USE:...], [[MQTAG...]], etc.
    text = re.sub(r'(?<!\[)\[([a-z])\](?!\()', lambda m: '', text)
    return text


# ============================ VERSE RANGE EXPANSION ============================
def _expand_bible_com_range(url: str) -> list:
    """Expand a bible.com verse-range URL into individual single-verse URLs.

    e.g. .../LEV.5.1-6.BENGALI-BSI  ->  [...LEV.5.1..., ...LEV.5.2..., ..., ...LEV.5.6...]
    Returns [url] unchanged for single-verse URLs and non-bible.com hosts.
    """
    from urllib.parse import urlparse
    parsed = urlparse(url)
    if "bible.com" not in parsed.netloc:
        return [url]
    segment = parsed.path.rstrip("/").split("/")[-1]
    parts = segment.split(".")
    if len(parts) < 4:
        return [url]
    book, chap, verse_part = parts[0], parts[1], parts[2]
    version_code = ".".join(parts[3:])
    range_m = re.match(r"^(\d+)-(\d+)$", verse_part)
    if not range_m:
        return [url]
    v_start, v_end = int(range_m.group(1)), int(range_m.group(2))
    if v_start >= v_end or (v_end - v_start) > 50:
        return [url]
    base = url[:url.rfind(segment)]
    return [f"{base}{book}.{chap}.{v}.{version_code}" for v in range(v_start, v_end + 1)]


def _make_bible_com_verse_key(url: str) -> str:
    """Return a clean per-verse key for a single-verse bible.com URL.
    e.g.  .../LEV.5.3.BENGALI-BSI  ->  'LEV.5.3'
    """
    segment = url.rstrip("/").split("/")[-1]
    parts = segment.split(".")
    if len(parts) >= 3 and parts[1].isdigit() and parts[2].isdigit():
        return f"{parts[0]}.{parts[1]}.{parts[2]}"
    return segment


# ============================ BIBLE / VERSE LOADING ============================
def load_text_file(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        return f.read().strip()

def load_bible_books(bible_books_file: str, log_fn) -> str:
    """Load Bible book names from the Excel file and build a lookup block for the prompt.

    Supports two layouts:
      • 2-column  (original): "Full Name" | "Abbreviation"
        — Arabic only; Claude must guess the English form.
      • 4-column  (new):      "Full Name" | "Abbreviation" | "English Full Name" | "English Abbreviation"
        — Provides explicit English→Arabic mappings so Claude never has to guess
          whether a source reference is full or abbreviated.

    The 4-column layout produces lines like:
        James / Jas  →  يعقوب | abbr: يع
    which let Claude match the exact English token in the source text and
    choose the correct Arabic form without ambiguity.

    Special case: when a book's English full name and abbreviation are identical
    (e.g. Acts), a parenthesis-position note is appended to the entry so the
    tie-breaking rule travels with the book data and is never overridden by the
    generic header.
    """
    if not bible_books_file or not os.path.isfile(bible_books_file):
        if bible_books_file:
            log_fn(f"⚠ Bible books file not found: '{bible_books_file}' — continuing without it.")
        return ""
    try:
        df = pd.read_excel(bible_books_file)
        required_2col = {"Full Name", "Abbreviation"}
        if not required_2col.issubset(df.columns):
            log_fn(f"⚠ '{bible_books_file}' missing columns — skipping.")
            return ""

        # Detect whether the optional English columns are present
        has_english_cols = (
            "English Full Name" in df.columns
            and "English Abbreviation" in df.columns
        )

        lines_out = []
        skipped = 0
        for _, row in df.iterrows():
            full = str(row["Full Name"]).strip()
            abbr = str(row["Abbreviation"]).strip()
            if not full or full.lower() == "nan" or not abbr or abbr.lower() == "nan":
                skipped += 1
                continue

            if has_english_cols:
                en_full = str(row["English Full Name"]).strip()
                en_abbr = str(row["English Abbreviation"]).strip()
                # Skip rows where English columns are empty / NaN
                en_full = "" if en_full.lower() == "nan" else en_full
                en_abbr = "" if en_abbr.lower() == "nan" else en_abbr

                if en_full or en_abbr:
                    if en_full and en_abbr and en_full.lower() != en_abbr.lower():
                        # Normal case: distinct full and abbreviated English forms
                        en_part = f"{en_full} / {en_abbr}"
                        lines_out.append(f"  {en_part}  →  {full} | abbr: {abbr}")
                    else:
                        # Special case: full name and abbreviation are identical in English.
                        # The source form cannot be determined by string matching alone,
                        # so append an explicit parenthesis-position rule to this entry.
                        en_part = en_full or en_abbr
                        lines_out.append(
                            f"  {en_part}  →  {full} | abbr: {abbr}"
                            f"  [full name = abbreviation in English:"
                            f" use {full} when outside parentheses,"
                            f" use {abbr} when inside parentheses]"
                        )
                else:
                    # English columns present but empty for this row — fall back
                    lines_out.append(f"  {full} | abbr: {abbr}")
            else:
                lines_out.append(f"  {full} | abbr: {abbr}")

        if not lines_out:
            return ""

        log_fn(f"• Loaded {len(lines_out)} Bible book names from '{os.path.basename(bible_books_file)}'"
               + (" (with English lookup columns)" if has_english_cols else ""))

        if has_english_cols:
            header = (
                "\n\nBible Book Names for this language"
                " (use these exact names/abbreviations — no extra punctuation).\n"
                "Each line shows: English full / English abbreviation  →  target-language full | abbr: target-language abbreviation.\n"
                "Match the source text against the English forms to decide which target-language form to use:\n"
                "  • If the source uses the English full name → use the target-language full name.\n"
                "  • If the source uses the English abbreviation → use the target-language abbreviation.\n"
            )
        else:
            header = (
                "\n\nBible Book Names for this language"
                " (use these exact names/abbreviations — no extra punctuation):\n"
            )

        return header + "\n".join(lines_out)

    except Exception as e:
        log_fn(f"⚠ Could not read bible books file: {e}")
        return ""

def _make_verse_key(url: str) -> str:
    """Return a human-readable key for a verse URL.

    Supports BibleGateway (?search=Book+Ch:V&version=VER) as well as
    the legacy bskorea-style (?book=…&chap=…&sec=…) format.
    """
    from urllib.parse import urlparse, parse_qs
    parsed = urlparse(url)
    params = parse_qs(parsed.query)

    # ---- BibleGateway: ?search=Proverbs+3:5&version=CUVMPS ----
    if "search" in params:
        search = params["search"][0].replace("+", " ").strip()
        version = params.get("version", [""])[0].strip()
        return f"{search} ({version})" if version else search

    # ---- Legacy bskorea-style ----
    if "book" in params and "chap" in params:
        book = params["book"][0]
        chap = params["chap"][0]
        sec  = params.get("sec", [""])[0].strip()
        ver  = params.get("version", [""])[0]
        key  = f"{book}.{chap}"
        if sec: key += f".{sec}"
        if ver: key += f".{ver}"
        return key

    # ---- el-elupath-elu.in: /bible-verse-presentation/bnv/Mark/2/1 ----
    if "el-elupath-elu.in" in parsed.netloc:
        parts = [p for p in parsed.path.strip("/").split("/") if p]
        # Expected: ["bible-verse-presentation", "<version>", "<Book>", "<chapter>", "<verse>"]
        if len(parts) >= 5:
            book, chap, verse = parts[2], parts[3], parts[4]
            return f"{book}.{chap}.{verse}"
        elif len(parts) >= 4:
            book, chap = parts[2], parts[3]
            return f"{book}.{chap}"

    # ---- bibliatodo.com (Kannada KANJV-BSI) ----
    # URL: /referencias-cruzadas/<version>/<KannadaBook>-<chapter>-<verse>
    # Last path segment format: "ಲೂಕ-19-2"  (Kannada name + chapter + verse, hyphen-separated)
    if "bibliatodo.com" in parsed.netloc:
        from urllib.parse import unquote as _unquote
        seg = _unquote(parsed.path.rstrip("/").split("/")[-1])
        # Last two hyphen-parts are chapter and verse numbers; rest is book name
        parts = seg.rsplit("-", 2)
        if len(parts) == 3 and parts[1].isdigit() and parts[2].isdigit():
            return f"{parts[0]}.{parts[1]}.{parts[2]}"
        return seg

    last = parsed.path.rstrip("/").split("/")[-1]
    if last and "." in last:
        return last
    return last or url


# ============================ BIBLEGATEWAY BOOK NAME MAP ============================
# Maps English book names / abbreviations (as used in BibleGateway URLs) to
# bolls.life integer book IDs (1-66, standard Protestant canon order).
_BG_BOOK_TO_ID: Dict[str, int] = {
    "genesis": 1, "gen": 1, "exodus": 2, "exo": 2, "ex": 2,
    "leviticus": 3, "lev": 3, "numbers": 4, "num": 4,
    "deuteronomy": 5, "deut": 5, "deu": 5, "dt": 5,
    "joshua": 6, "josh": 6, "jos": 6,
    "judges": 7, "judg": 7, "jdg": 7,
    "ruth": 8, "rut": 8,
    "1 samuel": 9, "1samuel": 9, "1sam": 9, "1sa": 9,
    "2 samuel": 10, "2samuel": 10, "2sam": 10, "2sa": 10,
    "1 kings": 11, "1kings": 11, "1kgs": 11, "1ki": 11,
    "2 kings": 12, "2kings": 12, "2kgs": 12, "2ki": 12,
    "1 chronicles": 13, "1chronicles": 13, "1chr": 13, "1ch": 13,
    "2 chronicles": 14, "2chronicles": 14, "2chr": 14, "2ch": 14,
    "ezra": 15, "ezr": 15, "nehemiah": 16, "neh": 16,
    "esther": 17, "est": 17, "esth": 17,
    "job": 18, "psalms": 19, "psalm": 19, "psa": 19, "ps": 19,
    "proverbs": 20, "prov": 20, "pro": 20,
    "ecclesiastes": 21, "eccl": 21, "ecc": 21,
    "song of solomon": 22, "song": 22, "sos": 22, "sng": 22,
    "isaiah": 23, "isa": 23, "jeremiah": 24, "jer": 24,
    "lamentations": 25, "lam": 25,
    "ezekiel": 26, "ezek": 26, "eze": 26,
    "daniel": 27, "dan": 27, "da": 27,
    "hosea": 28, "hos": 28, "joel": 29, "jol": 29,
    "amos": 30, "amo": 30, "obadiah": 31, "obad": 31, "oba": 31,
    "jonah": 32, "jon": 32, "micah": 33, "mic": 33,
    "nahum": 34, "nah": 34, "habakkuk": 35, "hab": 35,
    "zephaniah": 36, "zeph": 36, "zep": 36,
    "haggai": 37, "hag": 37, "zechariah": 38, "zech": 38, "zec": 38,
    "malachi": 39, "mal": 39,
    "matthew": 40, "matt": 40, "mat": 40, "mt": 40,
    "mark": 41, "mrk": 41, "mk": 41,
    "luke": 42, "luk": 42, "lk": 42,
    "john": 43, "jhn": 43, "jn": 43,
    "acts": 44, "act": 44,
    "romans": 45, "rom": 45,
    "1 corinthians": 46, "1corinthians": 46, "1cor": 46, "1co": 46,
    "2 corinthians": 47, "2corinthians": 47, "2cor": 47, "2co": 47,
    "galatians": 48, "gal": 48, "ephesians": 49, "eph": 49,
    "philippians": 50, "phil": 50, "php": 50,
    "colossians": 51, "col": 51,
    "1 thessalonians": 52, "1thessalonians": 52, "1thess": 52, "1th": 52,
    "2 thessalonians": 53, "2thessalonians": 53, "2thess": 53, "2th": 53,
    "1 timothy": 54, "1timothy": 54, "1tim": 54, "1ti": 54,
    "2 timothy": 55, "2timothy": 55, "2tim": 55, "2ti": 55,
    "titus": 56, "tit": 56, "philemon": 57, "phlm": 57, "phm": 57,
    "hebrews": 58, "heb": 58, "james": 59, "jas": 59, "jms": 59,
    "1 peter": 60, "1peter": 60, "1pet": 60, "1pe": 60,
    "2 peter": 61, "2peter": 61, "2pet": 61, "2pe": 61,
    "1 john": 62, "1john": 62, "1jhn": 62, "1jn": 62,
    "2 john": 63, "2john": 63, "2jhn": 63, "2jn": 63,
    "3 john": 64, "3john": 64, "3jhn": 64, "3jn": 64,
    "jude": 65, "jud": 65,
    "revelation": 66, "rev": 66, "re": 66,
}

# Maps BibleGateway version codes → bolls.life translation slugs
# (only versions known to exist on bolls.life are listed)
_BG_VERSION_TO_BOLLS: Dict[str, str] = {
    # Chinese versions — bolls.life uses "CUV" for the base text;
    # CUVMPS/CUVMPT differ only in punctuation style so CUV is an
    # acceptable bolls.life fallback when the exact slug isn't available.
    "CUVMPS": "CUV",    # Chinese Union Version Modern Punctuation Simplified → CUV
    "CUVMPT": "CUV",    # Chinese Union Version Modern Punctuation Traditional → CUV
    "CUVS":   "CUV",    # CUV Simplified
    "CUV":    "CUV",    # CUV Traditional / base
    "CNVS":   "CNVS",   # Chinese New Version Simplified (if available)
    "CNVT":   "CNVT",   # Chinese New Version Traditional (if available)
    "CCB":    "CCB",    # Chinese Contemporary Bible
    "KJV":    "KJV",
    "NIV":    "NIV",
    "ESV":    "ESV",
    "NLT":    "NLT",
    "NASB":   "NASB",
    "NKJV":   "NKJV",
    "CSB":    "CSB",
    "RUSV":   "RUSV",
    "NRT":    "NRT",
    # Add more BibleGateway_code: bolls_slug pairings here as needed
}


def _parse_bg_search(search_str: str) -> Optional[Tuple[str, int, int]]:
    """Parse 'Proverbs 3:5' or '1 Thessalonians 5:16' → (book_key, chapter, verse).
    Returns None if parsing fails."""
    import re as _re
    # Normalise: collapse runs of whitespace, strip
    s = _re.sub(r"\s+", " ", search_str.replace("+", " ")).strip()
    # Match optional leading number + book name + chapter:verse
    m = _re.match(
        r"^(\d\s+)?([A-Za-z ]+?)\s+(\d+):(\d+)\s*$", s
    )
    if not m:
        return None
    prefix = (m.group(1) or "").strip()
    book_raw = m.group(2).strip()
    chapter = int(m.group(3))
    verse   = int(m.group(4))
    book_key = (f"{prefix} {book_raw}".strip() if prefix else book_raw).lower()
    return book_key, chapter, verse


def _fetch_verse_bolls(book_key: str, chapter: int, verse: int,
                       version: str, headers: dict, timeout: int) -> str:
    """Fetch a single verse from bolls.life API.
    Returns the verse text string, or '' on failure."""
    import re as _re
    import json as _json

    bolls_version = _BG_VERSION_TO_BOLLS.get(version, "")
    if not bolls_version:
        return ""
    book_id = _BG_BOOK_TO_ID.get(book_key, 0)
    if not book_id:
        # Try stripping a leading digit + space variant
        alt = _re.sub(r"^(\d) ", r"\1 ", book_key)
        book_id = _BG_BOOK_TO_ID.get(alt, 0)
    if not book_id:
        return ""

    url = f"https://bolls.life/get-verse/{bolls_version}/{book_id}/{chapter}/{verse}/"
    try:
        resp = requests.get(url, headers=headers, timeout=timeout)
        resp.raise_for_status()
        data = resp.json()
        text = data.get("text", "")
        # Strip residual HTML tags (bolls returns HTML sometimes)
        text = BeautifulSoup(text, "html.parser").get_text(separator=" ", strip=True)
        text = _re.sub(r"\s{2,}", " ", text).strip()
        return text
    except Exception:
        return ""


def _fetch_verse_biblegateway_print(search: str, version: str,
                                    headers: dict, timeout: int) -> str:
    """Fetch verse from BibleGateway's ?interface=print endpoint.
    This is server-side rendered and does NOT require JavaScript.
    Returns verse text or '' on failure."""
    import re as _re
    from urllib.parse import urlencode

    params = urlencode({"search": search, "version": version, "interface": "print"})
    url = f"https://www.biblegateway.com/passage/?{params}"
    try:
        resp = requests.get(url, headers=headers, timeout=timeout)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")

        # Remove noise
        for tag in soup.find_all(class_=lambda c: c and any(
                frag in (c if isinstance(c, str) else " ".join(c))
                for frag in ("footnote", "crossreference", "publisher-info",
                             "full-chap-link", "passage-other-trans"))):
            tag.decompose()
        for tag in soup.find_all("sup"):
            tag.decompose()

        # Strip verse/chapter numbers
        for span in soup.find_all("span", class_=lambda c: c and any(
                frag in (c if isinstance(c, str) else " ".join(c))
                for frag in ("chapternum", "versenum"))):
            span.decompose()

        # The print page wraps verse text in .passage-text or .result-text-style-normal
        for cls in ("passage-text", "result-text-style-normal"):
            pt = soup.find(class_=lambda c: c and cls in
                           (c if isinstance(c, str) else " ".join(c)))
            if pt:
                raw = pt.get_text(separator=" ", strip=True)
                raw = _re.sub(r"\s{2,}", " ", raw).strip()
                if raw:
                    return raw

        # Fallback: any <p> inside <div class="passage-col">
        for div in soup.find_all("div", class_=lambda c: c and "passage" in
                                 (c if isinstance(c, str) else " ".join(c))):
            raw = div.get_text(separator=" ", strip=True)
            raw = _re.sub(r"\s{2,}", " ", raw).strip()
            if raw and len(raw) > 5:
                return raw

    except Exception:
        pass
    return ""

def _extract_bible_com_next_data(html: str, url: str = "") -> str:
    """Read verse text from bible.com's embedded __NEXT_DATA__ JSON.

    bible.com no longer renders data-usfm spans in the page, so the HTML
    fallbacks were picking up navigation text ("Skip to content  Verse of
    the Day ..."). The real verse text is still shipped in this JSON block.
    """
    import json as _json
    soup = BeautifulSoup(html, "html.parser")
    tag = soup.find("script", id="__NEXT_DATA__")
    if not tag or not tag.string:
        return ""
    try:
        data = _json.loads(tag.string)
    except Exception:
        return ""

    found: List[str] = []
    target = _make_bible_com_verse_key(url).upper() if url else ""

    def _usfm_matches(node) -> bool:
        u = node.get("usfm")
        if u is None and isinstance(node.get("reference"), dict):
            u = node["reference"].get("usfm")
        vals = u if isinstance(u, list) else [u]
        vals = [str(v).upper() for v in vals if v]
        if not target:
            return bool(vals)
        return any(v == target or v.startswith(target + "+") for v in vals)

    def _walk(node):
        if isinstance(node, dict):
            content = node.get("content")
            # Only real verse nodes whose usfm matches the requested verse.
            # SEO/share/meta nodes (truncated "... - Bible App" text) are ignored.
            if isinstance(content, str) and content.strip() and _usfm_matches(node):
                found.append(content)
                return
            for v in node.values():
                _walk(v)
        elif isinstance(node, list):
            for v in node:
                _walk(v)

    page_props = data.get("props", {}).get("pageProps", {})
    # Never walk the whole pageProps: it contains SEO/meta text.
    if "verses" not in page_props:
        return ""
    _walk(page_props["verses"])

    texts: List[str] = []
    for c in found:
        t = BeautifulSoup(c, "html.parser").get_text(" ", strip=True)
        t = re.sub(r"\s{2,}", " ", t).strip()
        if t and t not in texts:
            texts.append(t)
    return " ".join(texts)


def _extract_verse_from_html(html: str, url: str = "") -> str:
    """Extract verse text from a fetched HTML page.

    Supports bskorea (legacy) and bible.com / YouVersion (all languages).
    For bible.com, tries multiple strategies because bible.com's renderer
    varies page-to-page (some emit data-usfm spans, others render a plain
    heading + paragraph structure with no span attributes).
    """
    from urllib.parse import urlparse, parse_qs as _pqs

    soup = BeautifulSoup(html, "html.parser")
    host = urlparse(url).netloc if url else ""

    # ---- bskorea (legacy, unchanged) ----
    if "bskorea" in host:
        import re as _re
        from urllib.parse import parse_qs, urlparse as _up
        sec = parse_qs(_up(url).query).get("sec", [""])[0].strip()
        raw = soup.get_text(separator="|SPLIT|")
        parts = [p.strip() for p in raw.split("|SPLIT|") if p.strip()]
        full = " ".join(parts)
        verse_pat = _re.compile(
            r"(?<!\d)(\d{1,3})\s+(?:(?:\d+\)|[\u3131-\u318E]\))\s*)*([(\uFF08\[\uAC00-\uD7A3][\s\S]*?)(?=(?<!\d)\d{1,3}\s+(?:(?:\d+\)|[\u3131-\u318E]\))\s*)*[(\uFF08\[\uAC00-\uD7A3]|$)"
        )
        all_verses = {}
        for m in verse_pat.finditer(full):
            vnum = m.group(1)
            vtext = m.group(2).strip()
            vtext = _re.sub(r'\[[ㄱ-ㅎ]\)\]', '', vtext)
            vtext = _re.sub(r'\[\d+\)\]', '', vtext)
            vtext = _re.sub(r'[가-힣]{1,4}\s+\d+:\d+[가-힣이하\s;]*', '', vtext)
            vtext = _re.sub(r'\s+', ' ', vtext).strip()
            if vtext and vnum.isdigit() and int(vnum) < 200:
                all_verses[vnum] = vtext
        if sec and sec in all_verses:
            return all_verses[sec]
        elif sec and sec not in all_verses:
            return ""
        elif all_verses:
            return " | ".join(
                f"[{n}] {t}" for n, t in
                sorted(all_verses.items(), key=lambda x: int(x[0])))
        return ""

    # ---- bibliatodo.com (Kannada KANJV-BSI) ----
    # Verse text: <span class="bt-verse-text"> inside <p class="bt-current ...">
    if "bibliatodo.com" in host:
        # Primary: current/active verse paragraph
        p = soup.find("p", class_="bt-current")
        if p:
            span = p.find("span", class_="bt-verse-text")
            if span:
                t = re.sub(r"\s{2,}", " ", span.get_text(separator=" ", strip=True)).strip()
                if t:
                    return t
        # Fallback: any bt-verse-text span on page
        span = soup.find("span", class_="bt-verse-text")
        if span:
            t = re.sub(r"\s{2,}", " ", span.get_text(separator=" ", strip=True)).strip()
            if t:
                return t
        return ""

    # ---- el-elupath-elu.in Bengali Bible site ----
    # Slides: <div class="mySlides fade"> inside <div class="slideshow-container w3-fill">
    # Active slide has style="display: block;", hidden ones have style="display: none;"
    # After our JS manipulation, exactly one .mySlides div has display:block.
    if "el-elupath-elu.in" in host:
        # Primary: find the one .mySlides div with display:block
        for slide in soup.find_all("div", class_="mySlides"):
            style = slide.get("style", "").replace(" ", "")
            if "display:block" in style:
                t = re.sub(r"\s{2,}", " ", slide.get_text(separator=" ", strip=True)).strip()
                if len(t) > 10:
                    return t

        # Fallback: no display:block found (requests path or JS did not run) —
        # return the longest .mySlides text (best guess)
        slide_texts = [
            re.sub(r"\s{2,}", " ", s.get_text(separator=" ", strip=True)).strip()
            for s in soup.find_all("div", class_="mySlides")
            if len(s.get_text(strip=True)) > 10
        ]
        if slide_texts:
            return max(slide_texts, key=len)
        return ""

    # ---- bible.com / YouVersion (all language versions) ----

    if "bible.com" in host:
        _nd = _extract_bible_com_next_data(html, url)
        if _nd and not _verse_text_is_failure(_nd):
            return _nd

    # Extract the version code from the URL (e.g. "NMV" from .../JHN.14.15.NMV)
    version_code = ""
    if url:
        m = re.search(r"\.([A-Z0-9]{2,10})(?:[/?#].*)?$", url)
        if m:
            version_code = m.group(1).upper()

    def _clean(text: str) -> str:
        text = text.replace("\xa0", " ")
        text = re.sub(r"[ \t]{2,}", " ", text)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()

    def _is_stop(text: str) -> bool:
        t = _clean(text).lower()
        if not t:
            return True
        stop_starts = (
            "read ", "listen ", "compare ", "related videos",
            "verse images", "image:", "previousnext",
            "free reading plans", "bible app", "download the app",
            "get the app", "youversion", "ministry", "useful links",
            "encouraging and challenging", "a digital ministry",
            "privacy policy", "terms", "facebook", "twitter",
            "instagram", "youtube", "pinterest", "\u00a9",
        )
        return t.startswith(stop_starts)

    def _is_junk(text: str) -> bool:
        t = _clean(text)
        if not t:
            return True
        low = t.lower()
        exact_junk = {
            "share", "search", "search icon", "language selector",
            "youversion logo", "bible", "plans", "videos",
            "english (us)", "##", "#",
            "skip to content", "verse of the day", "today", "recents",
        }
        if low in exact_junk:
            return True
        if "| youversion" in low:
            return True
        if _is_stop(t):
            return True
        return False

    def _looks_like_verse(text: str) -> bool:
        t = _clean(text)
        if len(t) < 5:
            return False
        if _is_junk(t):
            return False
        if version_code and re.search(r"\b" + re.escape(version_code) + r"\b", t, re.IGNORECASE):
            return False
        if ":" in t and len(t) < 35:
            return False
        return True

    def _dedupe_join(pieces: list) -> str:
        seen = []
        for p in pieces:
            p = _clean(p)
            if p and p not in seen:
                seen.append(p)
        return _clean(" ".join(seen))

    # Strategy A: <span data-usfm="..."> (original template, still used on some pages)
    spans = soup.find_all("span", attrs={"data-usfm": True})
    if spans:
        texts = [s.get_text(" ", strip=True) for s in spans if s.get_text(strip=True)]
        if texts:
            r = _clean(" ".join(texts))
            r = re.sub(r"^(?:[A-Z]{2,6}\d*\s+){2,}", "", r).strip()
            if r and len(r) > 3:
                return r

    # Strategy B: legacy class-name fragments
    for cls in ["ChapterContent_verse", "verse-content", "YouVersionVerseText"]:
        tags = soup.find_all(
            class_=lambda c: c and cls in (c if isinstance(c, str) else " ".join(c))
        )
        if tags:
            t = " ".join(x.get_text(" ", strip=True) for x in tags if x.get_text(strip=True))
            if t:
                r = _clean(t)
                r = re.sub(r"^(?:[A-Z]{2,6}\d*\s+){2,}", "", r).strip()
                if r and len(r) > 3:
                    return r

    # Strategy C: visible lines after the "... VERSION" heading
    visible_soup = BeautifulSoup(html, "html.parser")
    for bad in visible_soup(["script", "style", "noscript"]):
        bad.decompose()
    lines = [_clean(ln) for ln in visible_soup.get_text("\n", strip=True).splitlines()]
    lines = [ln for ln in lines if ln]

    if version_code:
        nmv_indexes = [
            i for i, ln in enumerate(lines)
            if re.search(r"\b" + re.escape(version_code) + r"\b", ln, re.IGNORECASE)
        ]
        for start in nmv_indexes:
            pieces = []
            for ln in lines[start + 1: start + 40]:
                if _is_stop(ln) and pieces:
                    break
                if _is_junk(ln):
                    continue
                if _looks_like_verse(ln):
                    pieces.append(ln)
            r = _dedupe_join(pieces)
            if r and len(r) > 5:
                return r

    # Strategy D: flat text scan after the version code marker
    flat = _clean(visible_soup.get_text(" ", strip=True))
    if version_code:
        hits = list(re.finditer(r"\b" + re.escape(version_code) + r"\b", flat, re.IGNORECASE))
        for hit in hits:
            segment = _clean(flat[hit.end(): hit.end() + 3000])
            segment = re.sub(r"^(?:share\s+)+", "", segment, flags=re.IGNORECASE)
            segment = re.sub(r"^[-\u2013\u2014:]\s*", "", segment)
            stop_m = re.search(
                r"\s(?:Read|Listen|Compare|Related Videos|Verse Images|"
                r"PreviousNext|Free Reading Plans|Bible App|Download the App|YouVersion)\b",
                segment, re.IGNORECASE,
            )
            candidate = _clean(segment[: stop_m.start()] if stop_m else segment)
            if _looks_like_verse(candidate):
                return candidate

    # Strategy E: meta description tags (last resort; may be truncated for long passages)
    for attr, val in [
        ("property", "og:description"),
        ("name", "twitter:description"),
        ("name", "description"),
    ]:
        meta = soup.find("meta", attrs={attr: val})
        if meta and meta.get("content"):
            t = _clean(meta["content"])
            if (len(t) > 10
                    and "youversion" not in t.lower()[:80]
                    and "bible app" not in t.lower()[:80]):
                return t

    # Strategy F: title tag fallback (truncated, but better than nothing)
    if soup.title and soup.title.string:
        title = _clean(soup.title.string)
        m = re.search(r"\)\s*[-\u2013\u2014]\s*(.*?)\s*\|\s*YouVersion", title, re.IGNORECASE)
        if m:
            candidate = _clean(m.group(1))
            if _looks_like_verse(candidate):
                return candidate

    return ""

_BIBLE_COM_CHAPTER_HTML: Dict[str, str] = {}

def _fetch_bible_com_chapter_fallback(url: str, log_fn, pw_page=None,
                                      cached_only: bool = False) -> str:
    """Fetch the chapter page for a bible.com verse URL and pull the exact verse
    by its data-usfm id (e.g. GEN.49.17). Used when the verse page gives no
    usable text (truncated SEO/meta text such as '... - Bible App').
    Tries plain requests first, then the headless browser if available."""
    segment = url.rstrip("/").split("/")[-1]
    parts = segment.split(".")
    if len(parts) < 4:
        return ""
    book, chapter, verse_part = parts[0], parts[1], parts[2]
    version_code = ".".join(parts[3:])
    m = re.match(r"^(\d+)(?:-(\d+))?$", verse_part)
    if not m:
        return ""
    v1 = int(m.group(1)); v2 = int(m.group(2)) if m.group(2) else v1
    targets = {f"{book}.{chapter}.{v}".upper() for v in range(v1, v2 + 1)}
    chapter_url = f"{url[: url.rfind(segment)]}{book}.{chapter}.{version_code}"

    def _from_html(html: str) -> str:
        soup = BeautifulSoup(html, "html.parser")
        got = []
        for span in soup.find_all("span", attrs={"data-usfm": True}):
            ids = {u.upper() for u in re.split(r"[+\s]+", span.get("data-usfm", "")) if u}
            if ids & targets:
                for lab in span.find_all(class_=lambda c: c and "label" in
                                         (c if isinstance(c, str) else " ".join(c))):
                    lab.decompose()
                for note in span.find_all(class_=lambda c: c and "note" in
                                          (c if isinstance(c, str) else " ".join(c))):
                    note.decompose()
                t = span.get_text(" ", strip=True)
                t = re.sub(r"^\d[\d\-]*\s*", "", t).strip()
                if t and t not in got:
                    got.append(t)
        if got:
            return re.sub(r"\s{2,}", " ", " ".join(got)).strip()
        # JSON route: chapter content HTML embedded in __NEXT_DATA__
        tag = soup.find("script", id="__NEXT_DATA__")
        if tag and tag.string and "data-usfm" in tag.string:
            import json as _json
            try:
                data = _json.loads(tag.string)
            except Exception:
                return ""
            out = []
            def _walk(n):
                if isinstance(n, dict):
                    for v in n.values(): _walk(v)
                elif isinstance(n, list):
                    for v in n: _walk(v)
                elif isinstance(n, str) and "data-usfm" in n:
                    r = _from_html_spans_only(n)
                    if r and r not in out:
                        out.append(r)
            def _from_html_spans_only(h):
                s2 = BeautifulSoup(h, "html.parser")
                acc = []
                for sp in s2.find_all("span", attrs={"data-usfm": True}):
                    ids = {u.upper() for u in re.split(r"[+\s]+", sp.get("data-usfm", "")) if u}
                    if ids & targets:
                        for lab in sp.find_all(class_=lambda c: c and ("label" in (c if isinstance(c, str) else " ".join(c)) or "note" in (c if isinstance(c, str) else " ".join(c)))):
                            lab.decompose()
                        t = re.sub(r"^\d[\d\-]*\s*", "", sp.get_text(" ", strip=True)).strip()
                        if t and t not in acc:
                            acc.append(t)
                return " ".join(acc)
            _walk(data)
            return re.sub(r"\s{2,}", " ", " ".join(out)).strip()
        return ""

    # Each chapter page is downloaded once per run and reused for every verse.
    if chapter_url in _BIBLE_COM_CHAPTER_HTML:
        return _from_html(_BIBLE_COM_CHAPTER_HTML[chapter_url])
    if cached_only:
        return ""
    log_fn(f"  [chapter page] {chapter_url}")
    try:
        r = requests.get(chapter_url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}, timeout=15)
        r.raise_for_status()
        t = _from_html(r.text)
        if t:
            _BIBLE_COM_CHAPTER_HTML[chapter_url] = r.text
            return t
    except Exception as e:
        log_fn(f"  [chapter fallback] requests error: {e}")
    if pw_page is not None:
        try:
            pw_page.goto(chapter_url, wait_until="domcontentloaded", timeout=30000)
            pw_page.wait_for_timeout(1500)
            _h = pw_page.content()
            t = _from_html(_h)
            if t:
                _BIBLE_COM_CHAPTER_HTML[chapter_url] = _h
                return t
        except Exception as e:
            log_fn(f"  [chapter fallback] browser error: {e}")
    return ""


_VERSE_FAILURE_PHRASES = [
    "no available verses",
    "skip to content",
    "verse of the day",
    "- bible app",
    "| youversion",
]

def _verse_text_is_failure(text: str) -> bool:
    """Return True if *text* looks like a fetch-failure placeholder or a
    'No Available Verses' page snippet rather than actual verse content."""
    low = text.lower().strip()
    if any(phrase in low for phrase in _VERSE_FAILURE_PHRASES):
        return True
    return low.endswith("bible app") or low.endswith("youversion")


def fetch_all_verses(links_file: str, log_fn):
    """Fetch all Bible verses from the links file.

    Returns a tuple ``(verse_block: str, failed_keys: list[str])``.

    ``verse_block`` is the assembled verse text suitable for injection into
    the system prompt.  ``failed_keys`` is the list of verse keys for which
    fetching or extraction failed (including "No Available Verses" pages) —
    the caller should refuse to start translation when this list is non-empty.

    For BibleGateway URLs the strategy is:
      1. Try BibleGateway's ?interface=print endpoint (server-side rendered, no JS needed).
      2. If that fails or returns empty, fall back to bolls.life REST API.

    For all other hosts (bible.com, bskorea, ...) Playwright is used to fetch
    fully-rendered HTML so that bible.com's JS-driven templates are handled
    correctly.  Falls back to a plain requests.get if Playwright is not installed.
    """
    from urllib.parse import urlparse, parse_qs

    if not links_file or not os.path.isfile(links_file):
        return "", []
    raw_links = [l.strip() for l in load_text_file(links_file).splitlines() if l.strip()]
    if not raw_links:
        return "", []
    # Expand bible.com range URLs (e.g. LEV.5.1-6 -> LEV.5.1 ... LEV.5.6)
    # before fetching so that each verse lands under its own key.
    links = []
    for raw in raw_links:
        links.extend(_expand_bible_com_range(raw))
    if len(links) != len(raw_links):
        log_fn(f"\u2022 Expanded {len(raw_links)} link(s) -> {len(links)} individual verse(s)")
    log_fn(f"\u2022 Fetching {len(links)} Bible verse(s) via HTTP...")

    bg_headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9",
        "Referer": "https://www.biblegateway.com/",
    }
    bolls_headers = {
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
    }
    generic_headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}

    # Open ONE Playwright browser for all non-BG URLs (avoid per-URL startup cost).
    # Falls back to requests silently if playwright is not installed.
    has_non_bg = any(
        not ("biblegateway" in urlparse(u).netloc
             and "search" in parse_qs(urlparse(u).query))
        for u in links
    )
    pw_ctx = pw_browser = pw_page = None
    if has_non_bg:
        try:
            from playwright.sync_api import sync_playwright
            pw_ctx     = sync_playwright().start()
            pw_browser = pw_ctx.chromium.launch(headless=True)
            pw_page    = pw_browser.new_page()
            _BLOCKED   = {"image", "media", "font"}
            pw_page.route(
                "**/*",
                lambda route: (
                    route.abort()
                    if route.request.resource_type in _BLOCKED
                    else route.continue_()
                ),
            )
            log_fn("  \u2022 Headless browser ready")
        except Exception as e:
            log_fn(f"  \u26a0 Playwright not available ({e}) \u2014 falling back to requests")

    try:
        results = []
        _n_before = len(links)
        links = list(dict.fromkeys(links))
        if len(links) != _n_before:
            log_fn(f"  \u2022 Skipped {_n_before - len(links)} duplicate verse link(s)")
        _BIBLE_COM_CHAPTER_HTML.clear()
        failed_keys = []
        for url in links:
            if "bible.com" in url:
                _cached = _fetch_bible_com_chapter_fallback(url, log_fn, cached_only=True)
                if _cached and not _verse_text_is_failure(_cached):
                    _ck = _make_bible_com_verse_key(url)
                    results.append(f"[{_ck}] {_cached}")
                    log_fn(f"  \u2713 {_ck}: {_cached[:60]}{'...' if len(_cached) > 60 else ''}")
                    continue
            parsed = urlparse(url)
            host = parsed.netloc
            params = parse_qs(parsed.query)
            # Use a clean per-verse key for bible.com single-verse URLs.
            if "bible.com" in host:
                verse_key = _make_bible_com_verse_key(url)
            else:
                verse_key = _make_verse_key(url)

            # ---- BibleGateway URLs: two-stage fetch (unchanged) ----
            if "biblegateway" in host and "search" in params:
                search  = params["search"][0].replace("+", " ").strip()
                version = params.get("version", ["KJV"])[0].strip()
                verse_text = ""

                try:
                    verse_text = _fetch_verse_biblegateway_print(
                        search, version, bg_headers, timeout=15)
                    if verse_text:
                        log_fn(f"  \u2713 {verse_key} [BG-print]: "
                               f"{verse_text[:60]}{'...' if len(verse_text) > 60 else ''}")
                except Exception as e:
                    log_fn(f"  \u26a0 {verse_key} BG-print failed ({e}), trying bolls.life\u2026")

                if not verse_text:
                    parsed_ref = _parse_bg_search(search)
                    if parsed_ref:
                        book_key, chapter, verse = parsed_ref
                        try:
                            verse_text = _fetch_verse_bolls(
                                book_key, chapter, verse, version, bolls_headers, timeout=10)
                            if verse_text:
                                log_fn(f"  \u2713 {verse_key} [bolls.life]: "
                                       f"{verse_text[:60]}{'...' if len(verse_text) > 60 else ''}")
                        except Exception as e:
                            log_fn(f"  \u2717 {verse_key} bolls.life failed: {e}")

                if verse_text and _verse_text_is_failure(verse_text):
                    log_fn(f"  ✗ {verse_key} — No Available Verses (page returned failure content)")
                    failed_keys.append(verse_key)
                    results.append(f"[{verse_key}] (no available verses)")
                elif verse_text:
                    results.append(f"[{verse_key}] {verse_text}")
                else:
                    log_fn(f"  \u26a0 {verse_key} \u2014 could not extract verse text from any source")
                    failed_keys.append(verse_key)
                    results.append(f"[{verse_key}] (extraction failed \u2014 see {url})")

            # ---- Non-BibleGateway URLs: Playwright (with requests fallback) ----
            else:
                html = ""
                if pw_page is not None:
                    try:
                        # ---- bibliatodo.com: server-side rendered, use requests directly ----
                        # ---- el-elupath-elu.in: skip page load if same chapter ----
                        if "bibliatodo.com" in host:
                            try:
                                import requests as _req
                                _hdrs = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
                                _r = _req.get(url, headers=_hdrs, timeout=15)
                                _r.raise_for_status()
                                html = _r.text
                            except Exception as _e:
                                log_fn(f"  \u2717 {verse_key} \u2014 fetch failed: {_e}")
                                failed_keys.append(verse_key)
                                results.append(f"[{verse_key}] (fetch failed)")
                                continue
                        elif "el-elupath-elu.in" in host:
                            # URL format: /bnv/<Book>/<chapter>/<verse>
                            # All verses of a chapter live as slides on one page, so
                            # we only need to navigate when the chapter changes.
                            chapter_url = url.rsplit("/", 2)[0] + "/1/"  # .../Book/chapter/1/
                            if pw_page.url.rsplit("/", 2)[0] != url.rsplit("/", 2)[0]:
                                pw_page.goto(url, wait_until="domcontentloaded", timeout=30000)
                            # else: already on the right chapter page — skip reload
                        else:
                            pw_page.goto(url, wait_until="domcontentloaded", timeout=30000)

                        # ---- el-elupath-elu.in special handling ----
                        # Slides are <div class="mySlides fade"> inside
                        # <div class="slideshow-container w3-fill">.
                        # Active slide has style="display: block;", others "display: none;".
                        # We use JS to hide all .mySlides then show only the target index.
                        if "el-elupath-elu.in" in host:
                            try:
                                path_parts = [p for p in parsed.path.strip("/").split("/") if p]
                                verse_num = int(path_parts[-1]) if path_parts else 1

                                # Wait until .mySlides elements exist in DOM
                                # (they are static HTML so this is near-instant)
                                pw_page.wait_for_selector(".mySlides", state="attached", timeout=10000)

                                # JS: hide all mySlides, reveal only the target (1-indexed)
                                pw_page.evaluate(
                                    "(function(target){"
                                    "  var slides = document.querySelectorAll('.mySlides');"
                                    "  if (!slides.length) return;"
                                    "  slides.forEach(function(s){ s.style.display='none'; });"
                                    "  var idx = Math.min(target - 1, slides.length - 1);"
                                    "  slides[idx].style.display='block';"
                                    "})(" + str(verse_num) + ")"
                                )
                                # No animation to wait for — JS manipulates DOM directly

                            except Exception as e_slide:
                                log_fn(f"  \u26a0 {verse_key} \u2014 slide nav failed ({e_slide}), using page as-is")
                        elif "bibliatodo.com" not in host:
                            pw_page.wait_for_timeout(100)

                        # Only read from Playwright for non-bibliatodo URLs
                        # (bibliatodo already fetched html via requests above)
                        if "bibliatodo.com" not in host:
                            html = pw_page.content()
                    except Exception as e:
                        log_fn(f"  \u2717 {verse_key} \u2014 browser fetch failed: {e}")
                        failed_keys.append(verse_key)
                        results.append(f"[{verse_key}] (fetch failed)")
                        continue
                else:
                    try:
                        resp = requests.get(url, headers=generic_headers, timeout=15)
                        resp.raise_for_status()
                        html = resp.text
                    except Exception as e:
                        log_fn(f"  \u2717 {verse_key} \u2014 fetch failed: {e}")
                        failed_keys.append(verse_key)
                        results.append(f"[{verse_key}] (fetch failed)")
                        continue

                verse_text = _extract_verse_from_html(html, url=url)
                if "bible.com" in url and (not verse_text or _verse_text_is_failure(verse_text)):
                    log_fn(f"  \u26a0 {verse_key} \u2014 verse page incomplete, using chapter page\u2026")
                    verse_text = _fetch_bible_com_chapter_fallback(url, log_fn, pw_page=pw_page)
                if verse_text and _verse_text_is_failure(verse_text):
                    log_fn(f"  ✗ {verse_key} — No Available Verses (page returned failure content)")
                    failed_keys.append(verse_key)
                    results.append(f"[{verse_key}] (no available verses)")
                elif verse_text:
                    results.append(f"[{verse_key}] {verse_text}")
                    log_fn(f"  \u2713 {verse_key}: "
                           f"{verse_text[:60]}{'...' if len(verse_text) > 60 else ''}")
                else:
                    log_fn(f"  \u26a0 {verse_key} \u2014 could not extract verse text")
                    failed_keys.append(verse_key)
                    results.append(f"[{verse_key}] (extraction failed \u2014 see {url})")

    finally:
        if pw_browser:
            try:
                pw_browser.close()
            except Exception:
                pass
        if pw_ctx:
            try:
                pw_ctx.stop()
            except Exception:
                pass

    return "\n".join(results), failed_keys

# ============================ TRANSLATION ENGINE ============================
class TranslationEngine:
    def __init__(self, log_fn, provider: str = DEFAULT_PROVIDER, model: Optional[str] = None):
        cfg = PROVIDERS.get(provider) or PROVIDERS[DEFAULT_PROVIDER]
        self.provider = provider if provider in PROVIDERS else DEFAULT_PROVIDER
        self.api = cfg["api"]
        self.model = (model or "").strip() or cfg["model"]
        if self.api == "openai":
            # OpenAI caches the longest common prompt prefix automatically.
            self.client = openai.OpenAI(api_key=get_api_key("openai"))
        else:
            # Anthropic: the stable part of the prompt is marked for caching
            # explicitly (see _api_call_with_retry).
            self.client = anthropic.Anthropic(api_key=get_api_key("anthropic"))
        self.log = log_fn
        self._system_prompt: Optional[str] = None
        self._failed_verse_keys: List[str] = []
        self.glossary_mode: str = "tokens"
        # Token usage over the whole run (for cost reporting in the thesis).
        self.usage = {"calls": 0, "prompt": 0, "cached": 0, "completion": 0}

    def log_usage(self) -> None:
        u = self.usage
        self.log(f"• API usage ({self.provider}, {self.model}): {u['calls']} call(s), "
                 f"prompt tokens {u['prompt']:,} (of them cached {u['cached']:,}), "
                 f"completion tokens {u['completion']:,}")

    def preflight_check(self, attempts: int = 2) -> Tuple[bool, str]:
        """Send a tiny request to confirm the API and model are reachable."""
        last_msg = ""
        status_url = ("https://status.openai.com" if self.api == "openai"
                      else "https://status.anthropic.com")
        for attempt in range(1, attempts + 1):
            try:
                if self.api == "openai":
                    self.client.models.retrieve(self.model)
                else:
                    _stream_create(self.client, model=self.model, max_tokens=16,
                                   messages=[{"role": "user", "content": "ping"}])
                return True, "API reachable"
            except (openai.APIStatusError, anthropic.APIStatusError) as e:
                code = getattr(e, "status_code", None)
                if code in (500, 502, 503, 529):
                    last_msg = (f"The {self.provider} API is currently overloaded/unavailable.\n\n"
                                "This is a server-side capacity problem, not a problem "
                                "with your key or this script. Wait a while and try "
                                f"again; check {status_url} for updates.")
                elif code in (401, 403):
                    last_msg = (f"Authentication failed ({code}).\n\n"
                                "The API key appears to be invalid or revoked.")
                elif code == 404:
                    last_msg = (f"Model '{self.model}' was not found for this API key (404).\n\n"
                                "Check the model name in the window.")
                elif code == 429:
                    last_msg = ("Rate limited (429).\n\nToo many requests on this key. "
                                "If another run is already going, let it finish first.")
                else:
                    last_msg = f"API returned status {code}: {e}"
            except (openai.APIConnectionError, anthropic.APIConnectionError) as e:
                last_msg = (f"Could not reach the {self.provider} API: {e}\n\n"
                            "Check the internet connection, proxy, or firewall.")
            except Exception as e:
                last_msg = f"{type(e).__name__}: {e}"
            if attempt < attempts:
                self.log(f"  Preflight attempt {attempt} failed — retrying in 5s…")
                time.sleep(5)
        return False, last_msg

    def build_system_prompt(self, prompt_file: str, bible_books_file: str, links_file: str,
                            main_bible_book: str = "") -> str:
        prompt = load_text_file(prompt_file)
        if main_bible_book:
            count = prompt.count("1 Timothy")
            prompt = prompt.replace("1 Timothy", main_bible_book)
            self.log(f"• Main Bible Book : '{main_bible_book}' — replaced {count} occurrence(s) of '1 Timothy' in prompt")
        else:
            self.log("• Main Bible Book : not detected — prompt unchanged")
        prompt += load_bible_books(bible_books_file, self.log)
        verses, failed_verse_keys = fetch_all_verses(links_file, self.log)
        self._failed_verse_keys = failed_verse_keys  # caller checks this before translating
        if verses:
            prompt += (
                "\n\nThe following are the exact Bible verse texts fetched from the provided links. "
                "Use these when translating scripture quotes:\n\n" + verses
            )
        return prompt

    def _send(self, system: str, user_text: str):
        """One API call. Returns (response, finish_reason_was_truncated)."""
        if self.api == "openai":
            response = self.client.chat.completions.create(
                model=self.model,
                max_completion_tokens=MAX_OUTPUT_TOKENS,
                messages=[{"role": "system", "content": system},
                          {"role": "user",   "content": user_text}],
            )
            u = getattr(response, "usage", None)
            d = getattr(u, "prompt_tokens_details", None)
            cached = getattr(d, "cached_tokens", 0) or 0
            prompt = getattr(u, "prompt_tokens", 0) or 0
            completion = getattr(u, "completion_tokens", 0) or 0
            truncated = (getattr(response.choices[0], "finish_reason", None) == "length"
                         if response.choices else False)
            cache_note = (f"Cache HIT  — {cached:,} prompt tokens read from cache" if cached
                          else "Cache MISS — prompt prefix will be cached for next batch")
        else:
            # Everything before the first per-batch CRITICAL RULE is identical
            # for every batch and is marked as a cache breakpoint.
            split_idx = system.find("\n\nCRITICAL RULE")
            cached_part = system[:split_idx] if split_idx != -1 else system
            dynamic_part = system[split_idx:] if split_idx != -1 else ""
            blocks = [{"type": "text", "text": cached_part,
                       "cache_control": {"type": "ephemeral"}}]
            if dynamic_part:
                blocks.append({"type": "text", "text": dynamic_part})
            response = _stream_create(self.client, model=self.model,
                                      max_tokens=MAX_OUTPUT_TOKENS, system=blocks,
                                      messages=[{"role": "user", "content": user_text}])
            u = getattr(response, "usage", None)
            cached = getattr(u, "cache_read_input_tokens", 0) or 0
            written = getattr(u, "cache_creation_input_tokens", 0) or 0
            prompt = (getattr(u, "input_tokens", 0) or 0) + cached + written
            completion = getattr(u, "output_tokens", 0) or 0
            truncated = getattr(response, "stop_reason", None) == "max_tokens"
            cache_note = (f"Cache HIT  — {cached:,} tokens read from cache" if cached
                          else f"Cache MISS — {written:,} tokens written to cache")
        self.usage["calls"] += 1
        self.usage["prompt"] += prompt
        self.usage["cached"] += cached
        self.usage["completion"] += completion
        return response, truncated, cache_note

    def _api_call_with_retry(self, system: str, user_text: str):
        transient = (openai.RateLimitError, openai.APIConnectionError,
                     openai.InternalServerError,
                     anthropic.RateLimitError, anthropic.APIConnectionError,
                     anthropic.InternalServerError,
                     json.JSONDecodeError, ValueError)
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                time.sleep(CALL_DELAY_SECS)
                response, truncated, cache_note = self._send(system, user_text)
                if attempt == 1:
                    self.log(f"    💾 {cache_note}")
                if truncated:
                    self.log(f"    ⛔ TRUNCATED — hit the {MAX_OUTPUT_TOKENS:,}-token output "
                             "ceiling. This batch is INCOMPLETE.")
                    raise TruncatedOutputError(
                        f"Output truncated at the token limit ({MAX_OUTPUT_TOKENS}). "
                        "Batch incomplete — run halted.")
                return response
            except TruncatedOutputError:
                raise
            except (openai.APIStatusError, anthropic.APIStatusError) as e:
                code = getattr(e, "status_code", None)
                if code in (429, 500, 502, 503, 529) and attempt < MAX_RETRIES:
                    wait = (2 ** attempt) * 5 + random.uniform(0, 3)
                    self.log(f"  [API {code}] {e} — retry {attempt + 1}/{MAX_RETRIES} "
                             f"in {wait:.0f}s")
                    time.sleep(wait)
                    continue
                self.log(f"  [API ERROR {code}] {e}")
                raise
            except transient as e:
                if attempt == MAX_RETRIES:
                    raise
                wait = (2 ** attempt) * 3 + random.uniform(0, 2)
                self.log(f"  [{type(e).__name__}] {e} — retry {attempt + 1}/{MAX_RETRIES} "
                         f"in {wait:.0f}s")
                time.sleep(wait)

    def _extract_text(self, response) -> str:
        if self.api == "openai":
            return (response.choices[0].message.content or "").strip()
        return "".join(b.text for b in response.content if hasattr(b, "text")).strip()

    def translate_batch(self, rows: List[str], src_lang: str, tgt_lang: str,
                        glossary: Dict[str, str], system: str,
                        _marker_retry: bool = True) -> List[str]:
        if not rows:
            return []

        # ---- lock superscripts, memoQ tags, glossary terms ----
        locked_rows, mq_maps, gloss_maps, sup_maps = [], [], [], []
        mq_tag_counter = 0   # keeps [[MQTAGn]] unique across the batch
        for row in rows:
            # Strip Bible footnote markers ([a], [b], etc.) from source before
            # sending to the AI so they are never copied into the translation.
            row = strip_footnote_markers(row)
            sup_locked, sup_map = superscript_lock(row)
            mq_tagged, mq_map  = memoQ_tag_lock(sup_locked, offset=mq_tag_counter)
            mq_tag_counter += len(mq_map)
            # Rule 10 override: bibliographic footnote cells (starting with
            # memoQ tags like [1] [2}) must never receive glossary tokens.
            if _is_bibliographic_row(row) or self.glossary_mode != "tokens":
                gloss_tagged, gloss_map = mq_tagged, {}
            else:
                gloss_tagged, gloss_map, _ = tag_glossary_sources(mq_tagged, glossary)
            locked_rows.append(gloss_tagged)
            mq_maps.append(mq_map)
            gloss_maps.append(gloss_map)
            sup_maps.append(sup_map)

        # ---- build system prompt additions ----
        # NOTE: All three token reminders are included unconditionally so that
        # the stable portion of the system prompt is always identical across
        # every batch call.  Conditional inclusion shifts the cache boundary
        # and causes unnecessary OpenAI cache misses.
        sys_prompt = system
        sys_prompt += (
            "\nTokens like [USE:TARGET_TERM] are glossary instructions — see Rule 5 for full details."
        )
        sys_prompt += "\nTokens like [[MQTAG0]] must be copied exactly and kept in position."
        sys_prompt += (
            "\n\nCRITICAL RULE — STYLE MARKERS: The source contains paired inline "
            "formatting markers: %%ITALIC%%…%%/ITALIC%%, %%BOLD%%…%%/BOLD%%, "
            "%%UNDERLINE%%…%%/UNDERLINE%%, %%COLOR=XXXXXX%%…%%/COLOR%%. "
            "Wrap ONLY the translation of the text that was inside each pair "
            "(usually one word or short phrase) in the same pair. Every opening "
            "marker MUST have its closing marker, and the output must contain the "
            "same number of each marker as the input. If word order changes, move "
            "the whole pair with its words — never leave a marker open, and never "
            "extend a span to the surrounding sentence. Never translate or alter "
            "the marker text itself."
        )
        sys_prompt += (
            "\nTokens like [[SUP0]], [[SUP1]], … are superscript placeholders "
            "(citation numbers, ordinal letters, etc.). Copy each one exactly "
            "as-is into the translated text at the same position relative to "
            "its surrounding word."
        )

        n = len(rows)
        sys_prompt += (
            f"\n\nCRITICAL RULE — SEGMENT COUNT: The input contains exactly {n} "
            f"segment(s) separated by the delimiter %%ROW_BREAK%%.  "
            f"Translate each segment independently.  "
            f"Your output MUST contain exactly {n - 1} %%ROW_BREAK%% delimiter(s) "
            f"(producing exactly {n} translated segments).  "
            "Do NOT merge, reorder, or skip any segment.  "
            "Even single-sentence or heading-only segments must appear as their own segment."
        )

        # ---- call API with retry on wrong segment count ----
        combined = ROW_SEP.join(locked_rows)
        translated_rows: Optional[List[str]] = None

        for split_try in range(1 + BATCH_SPLIT_RETRIES):
            response = self._api_call_with_retry(sys_prompt, combined)
            raw = self._extract_text(response)
            parts = raw.split("%%ROW_BREAK%%")
            if len(parts) == n:
                translated_rows = parts
                break
            if len(parts) > n:
                translated_rows = parts[:n]
                break
            # Not enough segments — the AI merged rows
            if split_try < BATCH_SPLIT_RETRIES:
                self.log(
                    f"    ⚠ AI returned {len(parts)} segment(s) instead of {n} — "
                    f"retrying ({split_try + 1}/{BATCH_SPLIT_RETRIES})…"
                )
            else:
                # Never pad with empty strings — that silently blanks rows and
                # leaves merged content in the wrong cell. Translate one row at
                # a time instead: a batch of one cannot be merged.
                self.log(
                    f"    ⚠ AI still returned {len(parts)} segment(s) after "
                    f"{BATCH_SPLIT_RETRIES} retries — falling back to one row at a time."
                )
                single_results: List[str] = []
                for _i, _single in enumerate(rows):
                    self.log(f"      ↳ single-row retry {_i + 1}/{n}")
                    single_results.extend(
                        self.translate_batch([_single], src_lang, tgt_lang,
                                             glossary, system)
                    )
                if len(single_results) != n:
                    raise SegmentCountError(
                        f"Single-row fallback produced {len(single_results)} rows "
                        f"for a batch of {n} — run halted to avoid misalignment."
                    )
                self.log(f"    ✓ single-row fallback recovered all {n} rows")
                return single_results

        # ---- post-process each row ----
        results = []
        for i, tr in enumerate(translated_rows):
            out = unlock_superscripts(tr.strip(), sup_maps[i])
            out = untokenize_targets(out, gloss_maps[i])
            out = untokenize_memoq_tags(out, mq_maps[i])
            out = post_edit(out, tgt_lang)
            out = enforce_targets_canonical(out, glossary)
            if _lang_key(tgt_lang) == "french":
                out = _fix_french_nbsp(out)   # re-apply: _norm() above turns NBSP back into spaces
            if not style_markers_ok(out, rows[i]):
                if _marker_retry:
                    self.log(f"    ⚠ Row {i + 1}/{n}: unbalanced or missing style "
                             f"markers — retrying this row alone…")
                    retry = self.translate_batch([rows[i]], src_lang, tgt_lang,
                                                 glossary, system,
                                                 _marker_retry=False)
                    if retry and style_markers_ok(retry[0], rows[i]):
                        self.log(f"    ✓ Row {i + 1}/{n}: markers fixed on retry")
                        out = retry[0]
                    else:
                        cand = retry[0] if retry else out
                        # Prefer the attempt that is at least structurally valid
                        if style_markers_ok(cand):
                            out = cand
                        else:
                            out = repair_style_markers(cand)
                        self.log(f"    ⚠ Row {i + 1}/{n}: style markers still "
                                 f"mismatched — broken spans removed. CHECK "
                                 f"ITALIC/BOLD MANUALLY in this row.")
                else:
                    # Inner single-row call: hand back as-is; the outer
                    # call decides whether to repair.
                    pass
            results.append(out)
        return results

    def translate_docx(self, path_in: str, path_out: str, src_lang: str, tgt_lang: str,
                       glossary: Dict[str, str], system: str, progress_fn=None, stop_event=None) -> None:
        try:
            doc = docx.Document(path_in)
        except PackageNotFoundError as e:
            self.log(f"⚠ Skipping non-DOCX/lock file: {os.path.basename(path_in)} ({e})")
            return
        if not doc.tables:
            self.log(f"⚠ {os.path.basename(path_in)} has no tables — skipped.")
            doc.save(path_out)
            return

        # Resolve BCP-47 tag once for the whole document.
        _bcp47       = _get_bcp47(tgt_lang)
        _is_complex  = _is_complex_script_lang(_bcp47 or "")
        _font_name, _font_slot = _get_lang_font(tgt_lang)
        _rtl         = _is_rtl_lang(_bcp47 or "") if _bcp47 else False
        if _bcp47:
            _cs_note   = " (complex script)" if _is_complex else ""
            _font_note = f", font → {_font_name} [{_font_slot}]" if _font_name else ""
            _rtl_note  = ", paragraph RTL" if _rtl else ""
            self.log(f"• Post-translation fixups: language tag → {_bcp47}{_cs_note}"
                     f"{_font_note}{_rtl_note}, complex bold/italic mirroring ON")
        else:
            self.log(f"⚠ No BCP-47 tag found for '{tgt_lang}' — language tag fixup skipped")

        for table in doc.tables:
            # Each entry: (tgt_cell, source_text, src_cell)
            pending: List[Tuple[object, str, object]] = []
            for row in table.rows:
                cell_count = len(row.cells)
                if cell_count == 2:
                    src_cell, tgt_cell = row.cells[0], row.cells[1]
                elif cell_count == 3:
                    src_cell, tgt_cell = row.cells[1], row.cells[2]
                else:
                    continue
                source_text = (extract_text_with_style_markers(src_cell) or "").strip()
                target_text = (extract_text_with_style_markers(tgt_cell) or "").strip()
                if source_text and _cell_all_text_highlighted_red(src_cell):
                    self.log(f"  🔴 Skipping (all text highlighted red/dark-red): {source_text[:60]!r}")
                elif source_text and not target_text:
                    pending.append((tgt_cell, source_text, src_cell))
                elif source_text and target_text:
                    self.log(f"  ⏭ Skipping (already translated): {source_text[:60]!r}")
            total = len(pending)
            batch_size = get_batch_size(tgt_lang)
            self.log(f"  → {total} rows to translate in batches of {batch_size} (language: {tgt_lang})")
            for batch_start in range(0, total, batch_size):
                if stop_event and stop_event.is_set():
                    self.log("⛔ Translation stopped by user.")
                    doc.save(path_out)
                    return
                batch = pending[batch_start: batch_start + batch_size]
                tgt_cells  = [b[0] for b in batch]
                src_texts  = [b[1] for b in batch]
                src_cells  = [b[2] for b in batch]
                self.log(f"  [BATCH {batch_start+1}–{batch_start+len(batch)}/{total}]")
                try:
                    translated_list = self.translate_batch(src_texts, src_lang=src_lang,
                                                           tgt_lang=tgt_lang, glossary=glossary,
                                                           system=system)
                except Exception as exc:
                    # Save everything translated so far, then report how far we got.
                    try:
                        doc.save(path_out)
                        self.log(f"  💾 Partial file saved: {os.path.basename(path_out)}")
                    except Exception as save_exc:
                        self.log(f"  ✗ Could not save partial file: {save_exc}")
                        raise exc
                    raise PartialTranslationError(
                        rows_done=batch_start,
                        rows_total=total,
                        path_out=path_out,
                        cause=f"{type(exc).__name__}: {exc}",
                    ) from exc
                for i, (cell, src_text, translated, s_cell) in enumerate(
                        zip(tgt_cells, src_texts, translated_list, src_cells)):
                    self.log(f"    ✓ Row {batch_start+i+1}: {src_text[:50]!r}")
                    apply_style_markers_to_cell(cell, translated)
                    # Copy paragraph format (style, numbering, indentation)
                    # from the source cell so headings stay bold and
                    # numbered lists keep their list markers.
                    copy_source_paragraph_format(s_cell, cell)
                    # Apply language tag + complex bold/italic fixups
                    # to the translation cell only (never the source cell).
                    if _bcp47:
                        apply_post_translation_fixups(
                            cell, _bcp47, _is_complex,
                            font_name=_font_name, font_slot=_font_slot,
                            rtl=_rtl)
                    warn = audit_row(src_text, translated, glossary)
                    if warn:
                        self.log(f"    ⮕ {warn}")
                if progress_fn:
                    progress_fn(min(batch_start + len(batch), total), total)
        # (usage is reported after saving)
        doc.save(path_out)
        self.log(f"✓ Saved: {os.path.basename(path_out)}")
        self.log_usage()


# ============================ EVALUATION MODULE ============================
def _load_helper_module(name: str):
    """Load <name>.py from the folder this script is in."""
    import importlib.util
    here = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(here, name + ".py")
    if not os.path.isfile(path):
        raise FileNotFoundError(f"{name}.py was not found next to this script:\n" + here)
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def _load_evaluator():
    return _load_helper_module("evaluate_translation")


# ============================ GUI ============================
class TranslationApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("AI Translation Tool v9.0")
        self.geometry("820x760")
        self.resizable(True, True)
        self.configure(bg="#1a1a2e")
        self._stop_event = threading.Event()
        self._log_queue = queue.Queue()
        self._setup_styles()
        self._build_ui()
        self._poll_log()

    # ---- Styles ----
    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        BG    = "#1a1a2e"
        PANEL = "#16213e"
        ACC   = "#e94560"
        FG    = "#eaeaea"
        style.configure("TFrame",       background=BG)
        style.configure("Panel.TFrame", background=PANEL)
        style.configure("TLabel",       background=BG, foreground=FG, font=("Georgia", 10))
        style.configure("Head.TLabel",  background=BG, foreground=ACC,
                        font=("Georgia", 13, "bold"))
        style.configure("Sub.TLabel",   background=PANEL, foreground=FG, font=("Georgia", 10))
        style.configure("TEntry",       fieldbackground="#0f3460", foreground=FG,
                        insertcolor=FG, font=("Consolas", 10))
        style.configure("Accent.TButton", background=ACC, foreground="white",
                        font=("Georgia", 10, "bold"), padding=6)
        style.map("Accent.TButton",
                  background=[("active", "#c73652"), ("disabled", "#555")])
        style.configure("Stop.TButton", background="#ff8800", foreground="white",
                        font=("Georgia", 10, "bold"), padding=6)
        style.map("Stop.TButton",
                  background=[("active", "#e07000"), ("disabled", "#555")])
        style.configure("TProgressbar", troughcolor=PANEL, background=ACC,
                        thickness=8)
        self.BG = BG; self.PANEL = PANEL; self.ACC = ACC; self.FG = FG

    # ---- UI Build ----
    def _build_ui(self):
        pad = {"padx": 16, "pady": 6}

        # Title
        title = ttk.Label(self, text="⟡  AI Translation Tool v9.0", style="Head.TLabel")
        title.pack(pady=(18, 4))
        ttk.Label(self, text="Batch DOCX translator powered by GPT or Claude",
                  foreground="#888", background=self.BG,
                  font=("Georgia", 9, "italic")).pack()

        # Main content frame
        main = ttk.Frame(self, style="TFrame")
        main.pack(fill="both", expand=True, padx=20, pady=10)

        # Left column
        left = ttk.Frame(main, style="TFrame")
        left.pack(side="left", fill="both", expand=True, padx=(0, 8))

        # ---- Required fields panel ----
        req_panel = ttk.Frame(left, style="Panel.TFrame")
        req_panel.pack(fill="x", pady=(0, 8))

        ttk.Label(req_panel, text="Required", foreground=self.ACC,
                  background=self.PANEL, font=("Georgia", 10, "bold")).pack(
                  anchor="w", padx=12, pady=(10, 4))

        self.lang_var     = tk.StringVar()
        self.prompt_var   = tk.StringVar()
        self.source_var   = tk.StringVar()

        # ---- AI provider and model ----
        self.provider_var = tk.StringVar(value=DEFAULT_PROVIDER)
        self.model_var    = tk.StringVar(value=PROVIDERS[DEFAULT_PROVIDER]["model"])
        prov_row = ttk.Frame(req_panel, style="Panel.TFrame")
        prov_row.pack(fill="x", padx=12, pady=3)
        ttk.Label(prov_row, text="AI Provider / Model:", foreground=self.ACC,
                  background=self.PANEL, font=("Georgia", 9),
                  width=22, anchor="w").pack(side="left")
        prov_box = ttk.Combobox(prov_row, textvariable=self.provider_var,
                                values=list(PROVIDERS), state="readonly", width=18)
        prov_box.pack(side="left", padx=(4, 4))
        ttk.Entry(prov_row, textvariable=self.model_var, width=18).pack(
            side="left", fill="x", expand=True, padx=(0, 4))
        self.provider_var.trace_add("write", lambda *_: self.model_var.set(
            PROVIDERS.get(self.provider_var.get(), PROVIDERS[DEFAULT_PROVIDER])["model"]))

        # ---- Searchable language picker ----
        lang_row = ttk.Frame(req_panel, style="Panel.TFrame")
        lang_row.pack(fill="x", padx=12, pady=3)
        ttk.Label(lang_row, text="Target Language:", foreground=self.ACC,
                  background=self.PANEL, font=("Georgia", 9),
                  width=22, anchor="w").pack(side="left")
        self._lang_entry = AutocompleteEntry(
            lang_row, textvariable=self.lang_var,
            completions=LANGUAGES,
            bg=self.BG, panel=self.PANEL, fg=self.FG,
            width=28,
        )
        self._lang_entry.pack(side="left", fill="x", expand=True, padx=(4, 4))
        self.lang_var.trace_add("write", lambda *_: self.after(200, self._autofill_language_files))
        ttk.Label(lang_row, text="🔍", background=self.PANEL,
                  foreground="#888", font=("Consolas", 11)).pack(side="left")
        self._file_row(req_panel, "Prompt File (.txt):", self.prompt_var, [("Text", "*.txt"), ("All", "*.*")], required=True)
        self._file_row(req_panel, "Source File (.docx):", self.source_var,[("DOCX", "*.docx"), ("All", "*.*")], required=True)

        # ---- Optional fields panel ----
        opt_panel = ttk.Frame(left, style="Panel.TFrame")
        opt_panel.pack(fill="x", pady=(0, 8))

        ttk.Label(opt_panel, text="Optional", foreground="#aaa",
                  background=self.PANEL, font=("Georgia", 10, "bold")).pack(
                  anchor="w", padx=12, pady=(10, 4))

        self.glossary_var        = tk.StringVar()
        self.bible_books_var     = tk.StringVar()
        self.verses_var          = tk.BooleanVar(value=True)

        self._file_row(opt_panel, "Glossary (.csv/.xlsx):",     self.glossary_var,
                       [("Glossary", "*.csv *.xlsx"), ("CSV", "*.csv"),
                        ("Excel", "*.xlsx"), ("All", "*.*")])
        self._file_row(opt_panel, "Bible Books (.xlsx):", self.bible_books_var, [("Excel", "*.xlsx"), ("All", "*.*")])
        verses_row = ttk.Frame(opt_panel, style="Panel.TFrame")
        verses_row.pack(fill="x", padx=12, pady=3)
        ttk.Label(verses_row, text="Bible verses:", foreground="#888",
                  background=self.PANEL, font=("Georgia", 9),
                  width=22, anchor="w").pack(side="left")
        tk.Checkbutton(verses_row, text="find references in the source and fetch "
                       "official verse texts (bible.com)", variable=self.verses_var,
                       bg=self.PANEL, fg=self.FG, selectcolor="#0f3460",
                       activebackground=self.PANEL, activeforeground=self.FG,
                       font=("Georgia", 9), bd=0, highlightthickness=0).pack(side="left", padx=(4, 0))

        # ---- Glossary mode (experiment switch) ----
        self.mode_var = tk.StringVar(value="tokens")
        mode_row = ttk.Frame(opt_panel, style="Panel.TFrame")
        mode_row.pack(fill="x", padx=12, pady=(3, 10))
        ttk.Label(mode_row, text="Glossary mode:", foreground="#888",
                  background=self.PANEL, font=("Georgia", 9),
                  width=22, anchor="w").pack(side="left")
        ttk.Combobox(mode_row, textvariable=self.mode_var, values=GLOSSARY_MODES,
                     state="readonly", width=12).pack(side="left", padx=(4, 4))

        # ---- Buttons ----
        btn_frame = ttk.Frame(left, style="TFrame")
        btn_frame.pack(fill="x", pady=4)
        self.run_btn = ttk.Button(btn_frame, text="▶  Run Translation",
                                  style="Accent.TButton", command=self._start_translation)
        self.run_btn.pack(side="left", expand=True, fill="x", padx=(0, 6))
        self.stop_btn = ttk.Button(btn_frame, text="⏹  Stop",
                                   style="Stop.TButton", command=self._stop_translation,
                                   state="disabled")
        self.stop_btn.pack(side="left", expand=True, fill="x")
        self.eval_btn = ttk.Button(btn_frame, text="📊  Evaluate",
                                   style="Accent.TButton", command=self._open_evaluation)
        self.eval_btn.pack(side="left", expand=True, fill="x", padx=(6, 0))

        # Progress
        prog_frame = ttk.Frame(left, style="TFrame")
        prog_frame.pack(fill="x", pady=4)
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(prog_frame, variable=self.progress_var,
                                            maximum=100, style="TProgressbar")
        self.progress_bar.pack(fill="x")
        self.status_var = tk.StringVar(value="Ready")
        ttk.Label(prog_frame, textvariable=self.status_var,
                  foreground="#888", background=self.BG,
                  font=("Consolas", 9)).pack(anchor="w", pady=(2, 0))

        # ---- Log ----
        log_lbl = ttk.Label(self, text="Log", foreground=self.ACC,
                            background=self.BG, font=("Georgia", 10, "bold"))
        log_lbl.pack(anchor="w", padx=20, pady=(4, 0))
        self.log_box = scrolledtext.ScrolledText(
            self, height=12, bg="#0d1117", fg="#c9d1d9",
            font=("Consolas", 9), bd=0, relief="flat",
            insertbackground="white", wrap="word"
        )
        self.log_box.pack(fill="both", expand=True, padx=20, pady=(4, 14))
        self.log_box.tag_config("err",  foreground="#ff6b6b")
        self.log_box.tag_config("ok",   foreground="#56d364")
        self.log_box.tag_config("warn", foreground="#e3b341")
        self.log_box.configure(state="disabled")

    def _file_row(self, parent, label: str, var: tk.StringVar,
                  filetypes, required=False, is_text=False):
        row = ttk.Frame(parent, style="Panel.TFrame")
        row.pack(fill="x", padx=12, pady=3)
        color = self.ACC if required else "#888"
        ttk.Label(row, text=label, foreground=color, background=self.PANEL,
                  font=("Georgia", 9), width=22, anchor="w").pack(side="left")
        entry = ttk.Entry(row, textvariable=var, width=28)
        entry.pack(side="left", fill="x", expand=True, padx=(4, 4))
        if not is_text:
            ttk.Button(row, text="…", width=3,
                       command=lambda v=var, ft=filetypes: self._browse_file(v, ft)
                       ).pack(side="left")
        return row

    def _browse_file(self, var: tk.StringVar, filetypes):
        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            var.set(path)

    # ---- Language resources next to the script ----
    def _script_dir(self) -> str:
        return os.path.dirname(os.path.abspath(__file__))

    def _autofill_language_files(self):
        """When the target language matches files named <Language>_Prompt.txt,
        <Language>_glossary.csv/.xlsx and <Language>_BibleBooksList.xlsx in the
        script folder, fill the empty fields (or fields filled automatically before)."""
        lang = self.lang_var.get().strip()
        if not lang:
            return
        base = self._script_dir()
        auto = getattr(self, "_auto_filled", {})
        found = {
            "prompt": [f"{lang}_Prompt.txt"],
            "glossary": [f"{lang}_glossary.csv", f"{lang}_glossary.xlsx",
                         f"{lang}_Glossary.csv", f"{lang}_Glossary.xlsx"],
            "books": [f"{lang}_BibleBooksList.xlsx"],
        }
        targets = {"prompt": self.prompt_var, "glossary": self.glossary_var,
                   "books": self.bible_books_var}
        filled = []
        for key, names in found.items():
            var = targets[key]
            path = next((os.path.join(base, n) for n in names
                         if os.path.isfile(os.path.join(base, n))), "")
            current = var.get().strip()
            if path and (not current or current == auto.get(key)):
                var.set(path)
                auto[key] = path
                filled.append(os.path.basename(path))
        self._auto_filled = auto
        if filled:
            self.status_var.set("Auto-filled: " + ", ".join(filled))

    def _bible_version_for(self, lang: str) -> Tuple[str, str]:
        """Read '<Lang> Version ID: n' / '<Lang> Version Code: X' from <Lang>_Bible_Version.txt."""
        path = os.path.join(self._script_dir(), f"{lang}_Bible_Version.txt")
        vid = vcode = ""
        if os.path.isfile(path):
            txt = open(path, encoding="utf-8").read()
            m = re.search(r"Version ID:\s*(\S+)", txt)
            n = re.search(r"Version Code:\s*(\S+)", txt)
            vid = m.group(1) if m else ""
            vcode = n.group(1) if n else ""
        return vid, vcode

    def _prepare_verses(self, src: str, lang: str) -> Tuple[str, str]:
        """Find Bible references in the source document (bible_link_generator.py).

        Returns (links_file, main_book):
          links_file - <source>_<Language>_links.txt with bible.com links in the
                       version from <Language>_Bible_Version.txt ("" if not available).
                       An existing file is reused, so it can be edited by hand.
          main_book  - English name of the most frequently cited book, i.e. the
                       book the commentary is about (used in the prompt rules).
        Runs in the worker thread: no dialogs here, only log messages.
        """
        gen = _load_helper_module("bible_link_generator")
        refs = gen.extract_refs_from_file(src, gen.build_pattern())
        code_to_name: Dict[str, str] = {}
        for name, code in gen.book_names.items():
            code_to_name.setdefault(code, name)
        counts: Dict[str, int] = {}
        for r in refs:
            counts[r["book_code"]] = counts.get(r["book_code"], 0) + 1
        # Main book: taken from the file name when it names a book
        # ("Josh Chapter 13.docx" -> Joshua), otherwise the most cited book.
        # Commentaries cite their own book mostly as bare "13:1", so counting
        # named references alone would pick a different book.
        main_book, how = "", ""
        fname = os.path.splitext(os.path.basename(src))[0]
        hits = [k for k in gen.book_names
                if len(k.rstrip(".")) >= 3
                and re.search(r"(?<![A-Za-z])" + re.escape(k.rstrip(".")) + r"(?![A-Za-z])", fname)]
        if hits:
            main_book = code_to_name.get(gen.book_names[max(hits, key=len)], "")
            how = "from file name"
        elif counts:
            main_book = code_to_name.get(max(counts, key=counts.get), "")
            how = "most cited book"
        self._log(f"• Bible references in source: {len(refs)}"
                  + (f" — main book: {main_book} ({how})" if main_book else ""))

        if not self.verses_var.get():
            self._log("• Bible verses: switched off — verse texts not fetched.")
            return "", main_book
        if not refs:
            return "", main_book
        out = os.path.splitext(src)[0] + f"_{lang}_links.txt"
        if os.path.isfile(out):
            self._log(f"• Bible verses: using existing links file → {os.path.basename(out)}")
            return out, main_book
        vid, vcode = self._bible_version_for(lang)
        if not vid or not vcode:
            self._log(f"⚠ Bible verses: {lang}_Bible_Version.txt not found next to the "
                      "script — verse texts not fetched.")
            return "", main_book
        links = gen.generate_links(refs, vid, vcode.upper())
        gen.write_output(links, out)
        self._log(f"• Bible verses: {len(links)} link(s) ({vid}/{vcode.upper()}) → "
                  f"{os.path.basename(out)}")
        return out, main_book

    # ---- Evaluation window ----
    def _open_evaluation(self):
        """Compare translations with a human-edited reference (evaluate_translation.py)."""
        win = tk.Toplevel(self)
        win.title("Evaluate translations")
        win.geometry("900x820")
        win.configure(bg=self.BG)

        ref_var = tk.StringVar()
        gl_default = self.glossary_var.get().strip()
        lang = self.lang_var.get().strip()
        if gl_default and lang:
            try:
                resolved = resolved_glossary_path(gl_default, lang)
                if os.path.isfile(resolved):
                    gl_default = resolved      # English-only glossary -> use its resolved list
            except Exception:
                pass
        gl_var = tk.StringVar(value=gl_default)
        hyps: List[str] = []
        last = getattr(self, "_last_output", "")
        if last and os.path.isfile(last):
            hyps.append(last)

        panel = ttk.Frame(win, style="Panel.TFrame")
        panel.pack(fill="x", padx=16, pady=(16, 8))
        ttk.Label(panel, text="Compare AI translations with a human-edited reference",
                  foreground=self.ACC, background=self.PANEL,
                  font=("Georgia", 10, "bold")).pack(anchor="w", padx=12, pady=(10, 4))
        self._file_row(panel, "Reference (.docx):", ref_var, [("DOCX", "*.docx"), ("All", "*.*")],
                       required=True)
        self._file_row(panel, "Glossary (.csv/.xlsx):", gl_var,
                       [("Glossary", "*.csv *.xlsx"), ("All", "*.*")])

        ttk.Label(panel, text="Translations to evaluate:", foreground="#888",
                  background=self.PANEL, font=("Georgia", 9)).pack(anchor="w", padx=12, pady=(6, 2))
        lb = tk.Listbox(panel, height=4, bg=self.PANEL, fg=self.FG, relief="flat",
                        highlightthickness=1, highlightbackground="#444")
        lb.pack(fill="x", padx=12)

        def refresh():
            lb.delete(0, "end")
            for p in hyps:
                lb.insert("end", os.path.basename(p))
        refresh()

        def add_files():
            ps = filedialog.askopenfilenames(parent=win, filetypes=[("DOCX", "*.docx")])
            for p in ps:
                if p not in hyps:
                    hyps.append(p)
            refresh()

        def clear_files():
            hyps.clear()
            refresh()

        brow = ttk.Frame(panel, style="Panel.TFrame")
        brow.pack(fill="x", padx=12, pady=(4, 10))
        ttk.Button(brow, text="Add files…", command=add_files).pack(side="left")
        ttk.Button(brow, text="Clear", command=clear_files).pack(side="left", padx=6)

        # Results table (metrics as rows, files as columns)
        tstyle = ttk.Style(win)
        tstyle.configure("Eval.Treeview", background="#0d1117", fieldbackground="#0d1117",
                         foreground="#c9d1d9", rowheight=24)
        tstyle.configure("Eval.Treeview.Heading", background=self.PANEL, foreground=self.ACC,
                         font=("Georgia", 10, "bold"), relief="flat")
        tstyle.map("Eval.Treeview", background=[("selected", "#1f3b63")])
        table_frame = ttk.Frame(win, style="TFrame")
        table = ttk.Treeview(table_frame, style="Eval.Treeview", show="headings", height=14)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=table.xview)
        table.configure(xscrollcommand=xscroll.set)
        table.pack(fill="both", expand=True)
        xscroll.pack(fill="x")
        status = tk.StringVar(value="Select the reference and the translations, then press "
                                    "Evaluate. The last translated file is added automatically.")
        status_lbl = tk.Label(win, textvariable=status, bg=self.BG, fg="#c9d1d9",
                              font=("Georgia", 9), justify="left", anchor="w", wraplength=720)
        report = {"path": ""}

        def show(text):
            status.set(text)

        def short_labels(names):
            """Column titles: strip the part all compared files have in common
            ("..._none", "..._prompt" -> "none", "prompt")."""
            if len(names) < 2:
                return [n if len(n) <= 40 else n[:37] + "…" for n in names]
            pre = os.path.commonprefix(names)
            suf = os.path.commonprefix([n[::-1] for n in names])[::-1]
            out_ = []
            for n in names:
                core = n[len(pre):len(n) - len(suf) if suf else len(n)].strip(" _-")
                out_.append(core or n)
            if len(set(out_)) < len(out_):
                out_ = [n if len(n) <= 40 else n[:37] + "…" for n in names]
            return out_

        def fill_table(summary):
            metrics = [k for k in summary[0] if k != "File"]
            files = [s_["File"] for s_ in summary]
            labels = ["Reference"] + short_labels(files[1:])
            cols = ["metric"] + [f"c{i}" for i in range(len(files))]
            table.configure(columns=cols)
            table.heading("metric", text="Metric", anchor="w")
            table.column("metric", width=260, minwidth=200, anchor="w", stretch=False)
            for i, lab in enumerate(labels):
                table.heading(f"c{i}", text=lab, anchor="center")
                table.column(f"c{i}", width=max(110, 9 * len(lab) + 20),
                             anchor="center", stretch=True)
            table.delete(*table.get_children())
            for m in metrics:
                vals = []
                for s_ in summary:
                    v = s_.get(m)
                    vals.append("—" if v is None else
                                (f"{v:.2f}".rstrip("0").rstrip(".") if isinstance(v, float) else str(v)))
                table.insert("", "end", values=[m] + vals)
            legend = "; ".join(f"{lab} = {f}" for lab, f in zip(labels[1:], files[1:])
                               if lab != f)
            return legend

        def open_report():
            p = report["path"]
            if not p or not os.path.isfile(p):
                return
            try:
                if sys.platform == "darwin":
                    subprocess.Popen(["open", p])
                elif os.name == "nt":
                    os.startfile(p)
                else:
                    subprocess.Popen(["xdg-open", p])
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=win)

        def worker(ref, gl, files):
            try:
                ev = _load_evaluator()
                path, summary = ev.evaluate(ref, files, gl or None)
                report["path"] = path

                def done():
                    legend = fill_table(summary)
                    show(("Columns: " + legend + "\n" if legend else "")
                         + "Report saved: " + path)
                    run_b.config(state="normal")
                self.after(0, done)
                # shown in the window log only (not written to a translation log file)
                self._log_queue.put(f"✓ Evaluation report saved → {path}")
            except Exception as e:
                msg = f"{type(e).__name__}: {e}"
                self.after(0, lambda: (show("ERROR\n" + msg), run_b.config(state="normal")))

        def run_eval():
            ref = ref_var.get().strip()
            if not ref or not os.path.isfile(ref):
                messagebox.showwarning("Missing file", "Select the reference file.", parent=win)
                return
            if not hyps:
                messagebox.showwarning("Missing files", "Add at least one translation.", parent=win)
                return
            run_b.config(state="disabled")
            show("Calculating… (the first run may install the 'sacrebleu' package)")
            threading.Thread(target=worker, args=(ref, gl_var.get().strip(), list(hyps)),
                             daemon=True).start()

        actions = ttk.Frame(win, style="TFrame")
        actions.pack(fill="x", padx=16, pady=(0, 8))
        run_b = ttk.Button(actions, text="▶  Evaluate", style="Accent.TButton", command=run_eval)
        run_b.pack(side="left", expand=True, fill="x", padx=(0, 6))
        ttk.Button(actions, text="Open Excel report", style="Stop.TButton",
                   command=open_report).pack(side="left", expand=True, fill="x")
        table_frame.pack(fill="both", expand=True, padx=16, pady=(0, 6))
        status_lbl.pack(fill="x", padx=16, pady=(0, 14))

    # ---- Logging ----
    def _log(self, msg: str):
        self._log_queue.put(msg)
        path = getattr(self, "_log_file", None)
        if path:
            try:
                with open(path, "a", encoding="utf-8") as f:
                    f.write(time.strftime("%H:%M:%S ") + msg + "\n")
            except Exception:
                pass

    def _poll_log(self):
        # Follow new lines only if the user is already at the end of the log;
        # if they scrolled up to read, keep their position.
        at_bottom = self.log_box.yview()[1] >= 0.999
        try:
            while True:
                msg = self._log_queue.get_nowait()
                self.log_box.configure(state="normal")
                tag = None
                if msg.startswith("✓") or msg.startswith("•"):
                    tag = "ok"
                elif msg.startswith("⚠") or msg.startswith("✗") or "ERROR" in msg.upper():
                    tag = ("err" if "ERROR" in msg.upper() or msg.startswith("✗") else "warn")
                if tag:
                    self.log_box.insert("end", msg + "\n", tag)
                else:
                    self.log_box.insert("end", msg + "\n")
                if at_bottom:
                    self.log_box.see("end")
                self.log_box.configure(state="disabled")
        except queue.Empty:
            pass
        self.after(80, self._poll_log)

    # ---- Progress ----
    def _set_progress(self, done: int, total: int):
        pct = (done / total * 100) if total else 0
        self.progress_var.set(pct)
        self.status_var.set(f"{done} / {total} rows")

    # ---- Validation ----
    def _validate(self) -> bool:
        errors = []
        if not self.lang_var.get().strip():
            errors.append("Target Language is required.")
        if not self.prompt_var.get().strip():
            errors.append("Prompt File is required.")
        elif not os.path.isfile(self.prompt_var.get()):
            errors.append(f"Prompt file not found: {self.prompt_var.get()}")
        if not self.source_var.get().strip():
            errors.append("Source File is required.")
        elif not os.path.isfile(self.source_var.get()):
            errors.append(f"Source file not found: {self.source_var.get()}")
        if errors:
            messagebox.showerror("Missing / Invalid Input", "\n".join(errors))
            return False
        return True

    # ---- Translation Thread ----
    def _start_translation(self):
        if not self._validate():
            return
        self._stop_event.clear()
        self.run_btn.config(state="disabled")
        self.stop_btn.config(state="normal")
        self.progress_var.set(0)
        self.status_var.set("Starting…")
        thread = threading.Thread(target=self._run_translation, daemon=True)
        thread.start()

    def _stop_translation(self):
        self._stop_event.set()
        self._log("⛔ Stop requested…")

    def _run_translation(self):
        try:
            tgt_lang         = self.lang_var.get().strip()
            prompt_file      = self.prompt_var.get().strip()
            source_file      = self.source_var.get().strip()
            glossary_path    = self.glossary_var.get().strip() or None
            bible_books      = self.bible_books_var.get().strip() or ""

            gloss_mode       = self.mode_var.get().strip() or "tokens"
            t_start          = time.time()

            # Output: same folder as source; non-default modes get a suffix
            src_dir   = os.path.dirname(os.path.abspath(source_file))
            base_name = os.path.splitext(os.path.basename(source_file))[0]
            suffix    = "" if gloss_mode == "tokens" else f"_{gloss_mode}"
            output_path = os.path.join(src_dir, f"{tgt_lang}_{base_name}{suffix}.docx")
            self._log_file = os.path.splitext(output_path)[0] + "_log.txt"

            self._log(f"• Target language : {tgt_lang}")
            self._log(f"• Prompt file     : {os.path.basename(prompt_file)}")
            self._log(f"• Source file     : {os.path.basename(source_file)}")
            self._log(f"• Output          : {output_path}")
            self._log(f"• Glossary mode   : {gloss_mode}")
            self._log(f"• AI provider     : {self.provider_var.get()} — model {self.model_var.get().strip()}")

            provider = self.provider_var.get().strip() or DEFAULT_PROVIDER
            api = PROVIDERS.get(provider, PROVIDERS[DEFAULT_PROVIDER])["api"]
            if not get_api_key(api):
                key_name = API_KEY_NAMES[api]
                self._log(f"✗ No API key for {provider}: add a line {key_name}=... "
                          f"to {API_KEYS_FILE} next to the program.")
                self.after(0, lambda: self.status_var.set("API key missing"))
                self.after(0, lambda p=provider, k=key_name: messagebox.showerror(
                    "API key missing",
                    f"No API key found for {p}.\n\n"
                    f"Create (or open) the file {API_KEYS_FILE} in the same folder as "
                    f"the program and add the line:\n\n{k}=your-key-here\n\n"
                    "Nothing has been fetched or translated."))
                return
            engine = TranslationEngine(self._log, provider=provider,
                                       model=self.model_var.get().strip())

            self._log("• Checking API availability…")
            ok, msg = engine.preflight_check()
            if not ok:
                self._log(f"✗ Preflight failed — {msg.splitlines()[0]}")
                self._log("  Nothing was fetched or translated. Try again later.")
                self.after(0, lambda: self.status_var.set("API unavailable"))
                self.after(0, lambda m=msg: messagebox.showerror(
                    "API Unavailable",
                    f"{m}\n\nNothing has been fetched or translated, "
                    "so no work has been lost."))
                return
            self._log("  ✓ API reachable — continuing")

            links_file, main_bible_book = self._prepare_verses(source_file, tgt_lang)

            self._log("• Building system prompt…")
            system = engine.build_system_prompt(prompt_file, bible_books, links_file, main_bible_book)

            # ---- Glossary (bilingual CSV/XLSX, or monolingual term list) ----
            glossary: Dict[str, str] = {}
            gloss_terms: List[Dict[str, str]] = []
            gloss_resolved: Dict[str, str] = {}
            if gloss_mode == "none":
                self._log("• Glossary mode 'none': glossary not used (baseline run).")
            elif glossary_path and os.path.isfile(glossary_path):
                kind, glossary, gloss_terms = read_glossary_file(glossary_path)
                if kind == "bilingual":
                    self._log(f"• Glossary loaded (bilingual): {len(glossary)} terms")
                elif kind == "monolingual":
                    self._log(f"• Glossary loaded (English-only): {len(gloss_terms)} terms")
                    gloss_resolved = resolve_glossary_terms(
                        gloss_terms, tgt_lang, engine.client, self._log,
                        cache_path=resolved_glossary_path(glossary_path, tgt_lang),
                        model=engine.model, api=engine.api,
                    )
                    glossary = expand_mapping_to_variants(gloss_terms, gloss_resolved, self._log)
                    self._log(f"• Glossary: {len(glossary)} enforceable source form(s)")
                else:
                    self._log(f"⚠ Glossary file not understood: "
                              f"{os.path.basename(glossary_path)} - continuing without it.")
            else:
                glossary = load_glossary(glossary_path=glossary_path, lang=tgt_lang)
                if glossary:
                    self._log(f"• Glossary loaded: {len(glossary)} terms")
                else:
                    self._log("• No glossary loaded.")

            # ---- Glossary definitions block -> CACHED part of system prompt ----
            gloss_block = ""
            if gloss_terms and gloss_resolved:
                doc_text = collect_docx_source_text(source_file)
                gloss_block = build_glossary_reference_block(
                    gloss_terms, gloss_resolved, doc_text=doc_text)
            elif glossary:
                gloss_block = build_bilingual_glossary_block(
                    glossary, doc_text=collect_docx_source_text(source_file))
            if True:
                if gloss_block:
                    system += gloss_block
                    self._log(f"• Glossary reference block injected into cached "
                              f"system prompt (~{len(gloss_block) // 4:,} tokens)")


            self._log(f"• Translating {os.path.basename(source_file)}…")

            # ---- Abort if any verse fetch failed ----
            if engine._failed_verse_keys:
                failed_list = ", ".join(engine._failed_verse_keys)
                self._log(f"✗ Translation aborted — {len(engine._failed_verse_keys)} verse(s) "
                          f"could not be fetched: {failed_list}")
                self._log(f"  Open {os.path.basename(links_file)} (next to the source file), "
                          "delete or correct the failed links, then run again.")
                self.after(0, lambda: self.status_var.set("Aborted — verse fetch errors"))
                self.after(0, lambda: messagebox.showerror(
                    "Verse Fetch Errors",
                    f"{len(engine._failed_verse_keys)} verse(s) could not be fetched:\n\n"
                    f"{chr(10).join(engine._failed_verse_keys)}\n\n"
                    "Translation has been aborted.\n"
                    f"Open {os.path.basename(links_file)} next to the source file,\n"
                    "delete or correct those links, and run again."
                ))
                return

            engine.glossary_mode = gloss_mode
            self._last_output = output_path
            engine.translate_docx(
                path_in=source_file,
                path_out=output_path,
                src_lang="English",
                tgt_lang=tgt_lang,
                glossary=glossary,
                system=system,
                progress_fn=lambda d, t: self.after(0, self._set_progress, d, t),
                stop_event=self._stop_event,
            )

            mins, secs = divmod(int(time.time() - t_start), 60)
            self._log(f"• Total time: {mins} min {secs} s")
            if not self._stop_event.is_set():
                self._log(f"✓ Translation complete → {output_path}")
                self.after(0, lambda: self.status_var.set("Complete ✓"))
                self.after(0, lambda: messagebox.showinfo(
                    "Done", f"Translation saved to:\n{output_path}"))
        except PartialTranslationError as e:
            self._log(f"⚠ PARTIAL: translated {e.rows_done} of {e.rows_total} row(s).")
            self._log(f"  Cause: {e.cause}")
            self._log(f"  Partial file saved: {e.path_out}")
            self.after(0, lambda e=e: self.status_var.set(
                f"Partial — {e.rows_done}/{e.rows_total} rows"))
            self.after(0, lambda e=e: messagebox.showwarning(
                "Translation Incomplete",
                f"The file has been translated up to row {e.rows_done} "
                f"of {e.rows_total}.\n\n"
                f"The partial translation has been saved to:\n{e.path_out}\n\n"
                "To translate the rest of the file, use this saved file as the "
                "source file and run the translation again. Rows that are already "
                "translated will be skipped automatically.\n\n"
                f"Reason the run stopped:\n{e.cause}"
            ))
        except Exception as e:
            import traceback
            self._log(f"✗ ERROR: {e}")
            self._log(traceback.format_exc())
            self.after(0, lambda: self.status_var.set("Error"))
            self.after(0, lambda e=e: messagebox.showerror("Error", str(e)))
        finally:
            self.after(0, lambda: self.run_btn.config(state="normal"))
            self.after(0, lambda: self.stop_btn.config(state="disabled"))


# ============================ MAIN ============================
if __name__ == "__main__":
    app = TranslationApp()
    app.mainloop()
