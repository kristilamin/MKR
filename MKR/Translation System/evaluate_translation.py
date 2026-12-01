"""
Translation evaluation tool for memoQ MTT tables (DOCX).

Compares one or more translated tables with a human-edited reference table
and writes an Excel report with:
  TA     - terminology accuracy (share of glossary-term occurrences rendered
           with the approved target term, inflected forms accepted)
  TCons  - terminology consistency (share of recurring glossary terms rendered
           with the approved term in ALL of their occurrences)
  chrF   - character n-gram F-score against the reference (sacrebleu)
  TER    - translation edit rate against the reference (sacrebleu); with a
           post-edited reference this is HTER (post-editing effort)
  Tags / Formatting / Structure preserved - per-row structural integrity

Usage:
  python3 evaluate_translation.py                (opens a small window)
  python3 evaluate_translation.py REF.docx [--glossary G.csv] HYP1.docx HYP2.docx ...
"""
import os
import re
import sys
import importlib
import subprocess
import unicodedata
from collections import Counter
from typing import Dict, List, Optional, Tuple

REQUIRED_PACKAGES = [
    ("docx", "python-docx"),
    ("pandas", "pandas"),
    ("openpyxl", "openpyxl"),
    ("sacrebleu", "sacrebleu"),
]


def install_missing_packages():
    for module_name, pip_name in REQUIRED_PACKAGES:
        try:
            importlib.import_module(module_name)
        except ImportError:
            print(f"[INSTALL] Installing {pip_name}...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", pip_name, "-q"])


install_missing_packages()

import docx                      # noqa: E402
import pandas as pd              # noqa: E402
from sacrebleu.metrics import CHRF, TER   # noqa: E402

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
MEMOQ_TAG_RE = re.compile(r"(\[\d+\}|\[\d+\]|\{\d+\]|\{\d+\})")
BIBLIO_START_RE = re.compile(r"^(?:\[\d+[}\]]|\{\d+[}\]])")
FLAGS = ("bold", "italic", "underline", "superscript")


# ============================ DOCX READING ============================
def _rpr_on(rpr, local: str) -> bool:
    if rpr is None:
        return False
    el = rpr.find(W + local)
    if el is None:
        return False
    val = el.get(W + "val")
    return val is None or val.lower() not in ("0", "false", "none")


def _run_flags(r) -> Tuple[bool, bool, bool, bool]:
    rpr = r.find(W + "rPr")
    sup = False
    if rpr is not None:
        va = rpr.find(W + "vertAlign")
        sup = va is not None and va.get(W + "val") == "superscript"
    return (_rpr_on(rpr, "b"), _rpr_on(rpr, "i"), _rpr_on(rpr, "u"), sup)


def read_cell(cell) -> Dict:
    """Plain text, text without bold parts, and formatting span counts."""
    text_parts: List[str] = []
    nonbold_parts: List[str] = []
    spans = Counter()
    prev = (False, False, False, False)
    for p_i, para in enumerate(cell.paragraphs):
        if p_i:
            text_parts.append("\n")
            nonbold_parts.append("\n")
        for r in para._element.iter(W + "r"):
            for ch in r:
                if ch.tag == W + "t" and ch.text:
                    flags = _run_flags(r)
                    text_parts.append(ch.text)
                    nonbold_parts.append(" " if flags[0] else ch.text)
                    if ch.text.strip():
                        for k, name in enumerate(FLAGS):
                            if flags[k] and not prev[k]:
                                spans[name] += 1
                        prev = flags
                elif ch.tag == W + "br":
                    text_parts.append("\n")
                    nonbold_parts.append("\n")
    text = "".join(text_parts).strip()
    return {"text": text,
            "nonbold": "".join(nonbold_parts),
            "spans": {n: spans.get(n, 0) for n in FLAGS},
            "tags": Counter(MEMOQ_TAG_RE.findall(text))}


def read_table_file(path: str) -> Dict[str, Dict]:
    """Return {row_key: {"id", "src", "tgt"}} for all data rows of all tables."""
    d = docx.Document(path)
    out: Dict[str, Dict] = {}
    idx = 0
    for table in d.tables:
        for row in table.rows:
            cells = row.cells
            if len(cells) == 3:
                id_text = cells[0].text.strip()
                m = re.match(r"(\d+)", id_text)
                if not m:                       # header rows
                    continue
                key = m.group(1)
                src_c, tgt_c = cells[1], cells[2]
            elif len(cells) == 2:
                idx += 1
                key = str(idx)
                src_c, tgt_c = cells[0], cells[1]
            else:
                continue
            src = read_cell(src_c)
            if not src["text"]:
                continue
            out[key] = {"id": key, "src": src, "tgt": read_cell(tgt_c)}
    return out


# ============================ GLOSSARY ============================
_PAREN_RE = re.compile(r"\s*\([^)]*\)")
_ALT_RE = re.compile(r"\s*/\s*|\s+vs\.?\s+", re.IGNORECASE)


def _nfc(t: str) -> str:
    t = unicodedata.normalize("NFC", t or "")
    return (t.replace("‘", "'").replace("’", "'")
             .replace("“", '"').replace("”", '"')
             .replace(" ", " "))


def _split_alts(text: str) -> List[str]:
    masked, keep = text, []

    def _m(m):
        keep.append(m.group(0))
        return "\x00%d\x00" % (len(keep) - 1)
    masked = re.sub(r"\([^)]*\)", _m, text)
    parts = []
    for p in _ALT_RE.split(masked):
        p = re.sub(r"\x00(\d+)\x00", lambda m: keep[int(m.group(1))], p).strip()
        if p:
            parts.append(p)
    return parts or [text.strip()]


def load_glossary(path: str) -> List[Tuple[str, str]]:
    """Read a bilingual glossary (CSV/XLSX with source+target columns).

    The *.resolved.csv produced by the translation tool also works.
    Entries with alternatives ("steward / stewardship") are paired form by form.
    """
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path, encoding="utf-8-sig", sep=None, engine="python")
    df.columns = [str(c).strip().lower() for c in df.columns]
    s_col = next((c for c in ("source", "english term", "term", "english") if c in df.columns), None)
    t_col = next((c for c in ("target", "translation", "target term") if c in df.columns), None)
    if s_col is None or t_col is None:
        raise ValueError("Glossary needs a source column and a target column "
                         "(e.g. 'source' and 'target').")
    pairs: Dict[str, str] = {}
    for s, t in zip(df[s_col], df[t_col]):
        s, t = _nfc(str(s)).strip(), _nfc(str(t)).strip()
        if not s or not t or s.lower() == "nan" or t.lower() == "nan":
            continue
        src_alts, tgt_alts = _split_alts(s), _split_alts(t)
        if len(tgt_alts) == 1:
            combos = [(a, tgt_alts[0]) for a in src_alts]
        elif len(src_alts) == len(tgt_alts):
            combos = list(zip(src_alts, tgt_alts))
        else:
            continue                                  # cannot be paired reliably
        for a, b in combos:
            a = _PAREN_RE.sub("", a).strip()
            b = _PAREN_RE.sub("", b).strip()
            if a and b and a.lower() != b.lower():
                pairs[a] = b
    # case-ambiguous sources cannot be told apart by case-insensitive matching
    low = Counter(k.lower() for k in pairs)
    return sorted([(s, t) for s, t in pairs.items() if low[s.lower()] == 1],
                  key=lambda x: -len(x[0]))


def _src_pattern(term: str) -> re.Pattern:
    return re.compile(rf"(?<!\w){re.escape(term)}(?:s|es|ed|ing|'s)?(?!\w)", re.IGNORECASE)


def _is_letter_or_mark(ch: str) -> bool:
    return unicodedata.category(ch)[0] in ("L", "M")

def _drop_last_letter(term: str) -> str:
    """Remove the last letter together with its combining marks.

    In Indic scripts one written letter can be several code points: Tamil
    "ம்" is the consonant plus a virama. Inflection replaces the whole letter
    (வேதாகமம் -> வேதாகமத்தில்), so the base character and its marks are
    dropped together, not just the final code point.
    """
    i = len(term) - 1
    while i > 0 and unicodedata.category(term[i])[0] == "M":
        i -= 1
    return term[:i]

def count_target(term: str, text: str) -> int:
    """Occurrences of a target term at a word start; any suffix is allowed and,
    for terms of 5+ characters, the final letter may change (inflection)."""
    stem = _drop_last_letter(term) if len(term) >= 5 else term
    n, i = 0, 0
    low_text, low_stem = text.lower(), stem.lower()
    while True:
        i = low_text.find(low_stem, i)
        if i < 0:
            return n
        if i == 0 or not _is_letter_or_mark(text[i - 1]):
            n += 1
        i += len(low_stem)

def count_source_terms(text: str, glossary: List[Tuple[str, str]]) -> Counter:
    """Count glossary terms in source text, longest first, without overlaps."""
    counts = Counter()
    work = _nfc(text)
    for src, _tgt in glossary:
        pat = _src_pattern(src)
        hits = list(pat.finditer(work))
        if hits:
            counts[src] += len(hits)
            work = pat.sub(lambda m: "\x01" * len(m.group(0)), work)
    return counts


# Short explanations shown next to each metric in the Summary sheet.
METRIC_HELP = {
    "Rows compared": "Data rows matched with the reference by segment ID",
    "Rows translated": "Rows with a non-empty translation",
    "Rows missing in file": "Reference rows not found in this file",
    "Term occurrences in source (O)": "Glossary terms found in the English text (bold quotes and bibliography excluded)",
    "Rendered with approved term (M)": "Occurrences translated with the approved glossary target (inflected forms accepted)",
    "TA, %": "Terminology accuracy = M / O",
    "Terms used 2+ times": "Glossary terms occurring at least twice in the document",
    "Of them fully consistent": "Recurring terms rendered with the approved target in ALL occurrences",
    "TCons, %": "Terminology consistency = fully consistent / terms used 2+ times",
    "chrF": "Character n-gram similarity to the reference, 0-100 (higher = closer)",
    "TER (HTER), %": "Edits needed to reach the reference, % of words (lower = less post-editing)",
    "Tags preserved, %": "Rows whose memoQ tags match the source",
    "Formatting preserved, %": "Rows whose bold/italic/underline/superscript spans match the source",
    "Structure preserved, %": "Rows with both tags and formatting preserved",
}


# ============================ EVALUATION ============================
def evaluate(ref_path: str, hyp_paths: List[str],
             glossary_path: Optional[str] = None,
             out_path: Optional[str] = None):
    ref = read_table_file(ref_path)
    glossary = load_glossary(glossary_path) if glossary_path else []
    gl_map = dict(glossary)

    systems = [("Reference (human-edited)", ref_path, ref)]
    for p in hyp_paths:
        systems.append((os.path.splitext(os.path.basename(p))[0], p, read_table_file(p)))

    summary, row_rows, term_rows = [], [], []
    chrf_metric, ter_metric = CHRF(), TER()

    for name, path, data in systems:
        is_ref = data is ref
        keys = [k for k in ref if k in data]
        missing_rows = len(ref) - len(keys)
        hyps, refs = [], []
        O = M = 0
        term_o, term_m = Counter(), Counter()
        tags_ok = fmt_ok = struct_ok = translated = 0

        for k in keys:
            row = data[k]
            hyp_text = row["tgt"]["text"]
            ref_text = ref[k]["tgt"]["text"]
            if hyp_text:
                translated += 1
            hyps.append(hyp_text)
            refs.append(ref_text)

            t_ok = row["tgt"]["tags"] == row["src"]["tags"]
            f_ok = row["tgt"]["spans"] == row["src"]["spans"]
            tags_ok += t_ok
            fmt_ok += f_ok
            struct_ok += (t_ok and f_ok)

            missed = []
            biblio = bool(BIBLIO_START_RE.match(row["src"]["text"]))
            if glossary and not biblio:
                src_counts = count_source_terms(row["src"]["nonbold"], glossary)
                hyp_plain = _nfc(MEMOQ_TAG_RE.sub("", hyp_text))
                for term, o in src_counts.items():
                    found = min(o, count_target(gl_map[term], hyp_plain))
                    O += o
                    M += found
                    term_o[term] += o
                    term_m[term] += found
                    if found < o:
                        missed.append(term)

            r_entry = {"File": name, "Row ID": int(k) if k.isdigit() else k,
                       "Bibliographic": "yes" if biblio else "",
                       "Tags preserved": "yes" if t_ok else "NO",
                       "Formatting preserved": "yes" if f_ok else "NO",
                       "Missed terms": ", ".join(missed)}
            if not is_ref:
                r_entry["chrF"] = round(chrf_metric.sentence_score(hyp_text, [ref_text]).score, 2)
                r_entry["TER"] = round(ter_metric.sentence_score(hyp_text, [ref_text]).score, 2)
            row_rows.append(r_entry)

        recurring = [t for t, o in term_o.items() if o >= 2]
        consistent = [t for t in recurring if term_m[t] == term_o[t]]
        for t in sorted(term_o, key=lambda x: -term_o[x]):
            term_rows.append({"File": name, "Term": t, "Approved target": gl_map[t],
                              "Occurrences in source": term_o[t],
                              "Rendered with approved term": term_m[t],
                              "Accuracy, %": round(100 * term_m[t] / term_o[t], 1)})

        n = len(keys) or 1
        entry = {
            "File": name,
            "Rows compared": len(keys),
            "Rows translated": translated,
            "Rows missing in file": missing_rows,
            "Term occurrences in source (O)": O if glossary else None,
            "Rendered with approved term (M)": M if glossary else None,
            "TA, %": round(100 * M / O, 1) if O else None,
            "Terms used 2+ times": len(recurring) if glossary else None,
            "Of them fully consistent": len(consistent) if glossary else None,
            "TCons, %": round(100 * len(consistent) / len(recurring), 1) if recurring else None,
            "chrF": None if is_ref else round(chrf_metric.corpus_score(hyps, [refs]).score, 2),
            "TER (HTER), %": None if is_ref else round(ter_metric.corpus_score(hyps, [refs]).score, 2),
            "Tags preserved, %": round(100 * tags_ok / n, 1),
            "Formatting preserved, %": round(100 * fmt_ok / n, 1),
            "Structure preserved, %": round(100 * struct_ok / n, 1),
        }
        summary.append(entry)

    if not out_path:
        base = os.path.splitext(ref_path)[0]
        out_path = base + "_evaluation.xlsx"
    # Summary is transposed: one row per metric, one column per file,
    # plus a short explanation of each metric.
    metrics = [k for k in summary[0] if k != "File"]
    table = {"Metric": metrics,
             "Description": [METRIC_HELP.get(m, "") for m in metrics]}
    for s_ in summary:
        table[s_["File"]] = [s_[m] for m in metrics]
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        pd.DataFrame(table).to_excel(xw, sheet_name="Summary", index=False)
        pd.DataFrame(row_rows).to_excel(xw, sheet_name="By row", index=False)
        if term_rows:
            pd.DataFrame(term_rows).to_excel(xw, sheet_name="By term", index=False)
        for ws in xw.book.worksheets:
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col[:200])
                ws.column_dimensions[col[0].column_letter].width = min(max(10, width + 2), 60)
            ws.freeze_panes = "B2"
    return out_path, summary


def _summary_text(summary) -> str:
    lines = []
    for s in summary:
        parts = [f"{s['File']}:"]
        for k in ("TA, %", "TCons, %", "chrF", "TER (HTER), %", "Structure preserved, %"):
            if s.get(k) is not None:
                parts.append(f"{k} {s[k]}")
        lines.append("  ".join(parts))
    return "\n".join(lines)


# ============================ GUI ============================
def run_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox

    root = tk.Tk()
    root.title("Translation Evaluation")
    root.geometry("640x380")
    ref_var, gl_var = tk.StringVar(), tk.StringVar()
    hyps: List[str] = []

    def pick(var, types):
        p = filedialog.askopenfilename(filetypes=types)
        if p:
            var.set(p)

    def pick_hyps():
        ps = filedialog.askopenfilenames(filetypes=[("DOCX", "*.docx")])
        if ps:
            hyps[:] = list(ps)
            lb.delete(0, "end")
            for p in hyps:
                lb.insert("end", os.path.basename(p))

    def run():
        if not ref_var.get() or not hyps:
            messagebox.showwarning("Missing files", "Select a reference and at least one translation.")
            return
        status.set("Calculating…")
        root.update()
        try:
            out, summary = evaluate(ref_var.get(), hyps, gl_var.get() or None)
            status.set("Done: " + out)
            messagebox.showinfo("Done", f"Report saved:\n{out}\n\n{_summary_text(summary)}")
        except Exception as e:
            status.set("Error")
            messagebox.showerror("Error", str(e))

    pad = {"padx": 12, "pady": 4}
    for label, var, types in (("Reference - human-edited translation (.docx):", ref_var, [("DOCX", "*.docx")]),
                              ("Glossary (.csv/.xlsx, optional):", gl_var,
                               [("Glossary", "*.csv *.xlsx")])):
        tk.Label(root, text=label, anchor="w").pack(fill="x", **pad)
        row = tk.Frame(root)
        row.pack(fill="x", padx=12)
        tk.Entry(row, textvariable=var).pack(side="left", fill="x", expand=True)
        tk.Button(row, text="…", command=lambda v=var, t=types: pick(v, t)).pack(side="left")
    tk.Label(root, text="Translations to evaluate (you can select several):", anchor="w").pack(fill="x", **pad)
    tk.Button(root, text="Select translation files…", command=pick_hyps).pack(anchor="w", padx=12)
    lb = tk.Listbox(root, height=4)
    lb.pack(fill="x", padx=12, pady=4)
    tk.Button(root, text="▶  Evaluate", command=run).pack(pady=8)
    status = tk.StringVar(value="")
    tk.Label(root, textvariable=status, wraplength=600).pack()
    root.mainloop()


if __name__ == "__main__":
    args = sys.argv[1:]
    if not args:
        run_gui()
    else:
        gl = None
        if "--glossary" in args:
            i = args.index("--glossary")
            gl = args[i + 1]
            del args[i:i + 2]
        out, summary = evaluate(args[0], args[1:], gl)
        print(_summary_text(summary))
        print("Report:", out)
