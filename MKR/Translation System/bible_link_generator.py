import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document


# ── Book name → Bible.com code ────────────────────────────────────────────────
# Add your own entries here, e.g.: 'Genesis': 'GEN', 'Gen': 'GEN', ...
book_names = {
    'Genesis': 'GEN', 'Gen': 'GEN', 'Ge': 'GEN', 'Gen.': 'GEN',
    'Exodus': 'EXO', 'Exod': 'EXO', 'Exo': 'EXO', 'Ex': 'EXO', 'Exod.': 'EXO', 'Exo.': 'EXO', 'Ex.': 'EXO',
    'Leviticus': 'LEV', 'Lev': 'LEV', 'Le': 'LEV', 'Lev.': 'LEV',
    'Numbers': 'NUM', 'Num': 'NUM', 'Nu': 'NUM', 'Num.': 'NUM',
    'Deuteronomy': 'DEU', 'Deut': 'DEU', 'Deu': 'DEU', 'De': 'DEU', 'Dt': 'DEU', 'Deut.': 'DEU', 'Deu.': 'DEU',
    'Joshua': 'JOS', 'Jos': 'JOS', 'Josh': 'JOS', 'Jos.': 'JOS', 'Josh.': 'JOS',
    'Judges': 'JDG', 'Judg': 'JDG', 'Jdg': 'JDG', 'Judg.': 'JDG', 'Jdg.': 'JDG',
    'Ruth': 'RUT', 'Rut': 'RUT', 'Ru': 'RUT', 'Rut.': 'RUT',
    '1 Samuel': '1SA', 'First Samuel': '1SA', '1 Sam': '1SA', '1 Sa': '1SA', '1 S': '1SA', '1 Sam.': '1SA', '1 Sa.': '1SA',
    '2 Samuel': '2SA', 'Second Samuel': '2SA', '2 Sam': '2SA', '2 Sa': '2SA', '2 S': '2SA', '2 Sam.': '2SA', '2 Sa.': '2SA',
    '1 Kings': '1KI', 'First Kings': '1KI', '1 Kgs': '1KI', '1 Ki': '1KI', '1 K': '1KI', '1 Kgs.': '1KI', '1 Ki.': '1KI',
    '2 Kings': '2KI', 'Second Kings': '2KI', '2 Kgs': '2KI', '2 Ki': '2KI', '2 K': '2KI', '2 Kgs.': '2KI', '2 Ki.': '2KI',
    '1 Chronicles': '1CH', 'First Chronicles': '1CH', '1 Chr': '1CH', '1 Ch': '1CH', '1Chr': '1CH', '1 Chron': '1CH', '1 Chr.': '1CH', '1 Ch.': '1CH', '1Chr.': '1CH', '1 Chron.': '1CH',
    '2 Chronicles': '2CH', 'Second Chronicles': '2CH', '2 Chr': '2CH', '2 Ch': '2CH', '2Chr': '2CH', '2 Chron': '2CH', '2 Chr.': '2CH', '2 Ch.': '2CH', '2Chr.': '2CH', '2 Chron.': '2CH',
    'Ezra': 'EZR', 'Ezr': 'EZR', 'Ezr.': 'EZR',
    'Nehemiah': 'NEH', 'Neh': 'NEH', 'Ne': 'NEH', 'Neh.': 'NEH',
    'Esther': 'EST', 'Est': 'EST', 'Esth': 'EST', 'Est.': 'EST', 'Esth.': 'EST',
    'Job': 'JOB', 'Jb': 'JOB',
    'Psalm': 'PSA', 'Ps': 'PSA', 'Ps.': 'PSA', 'Psalms': 'PSA', 'Pss.': 'PSA',
    'Proverbs': 'PRO', 'Prov': 'PRO', 'Pro': 'PRO', 'Pr': 'PRO', 'Prov.': 'PRO', 'Pro.': 'PRO', 'Pr.': 'PRO',
    'Ecclesiastes': 'ECC', 'Eccl': 'ECC', 'Ecc': 'ECC', 'Ec': 'ECC', 'Eccl.': 'ECC', 'Ecc.': 'ECC', 'Ec.': 'ECC',
    'Song of Solomon': 'SNG', 'S. of Sol': 'SNG', 'Song': 'SNG', 'Song.': 'SNG',
    'Isaiah': 'ISA', 'Isa': 'ISA', 'Is': 'ISA', 'Isa.': 'ISA',
    'Jeremiah': 'JER', 'Jer': 'JER', 'Je': 'JER', 'Jer.': 'JER',
    'Lamentations': 'LAM', 'Lam': 'LAM', 'La': 'LAM', 'Lam.': 'LAM',
    'Ezekiel': 'EZK', 'Ezek': 'EZK', 'Eze': 'EZK', 'Ezk': 'EZK', 'Ezek.': 'EZK', 'Eze.': 'EZK', 'Ezk.': 'EZK',
    'Daniel': 'DAN', 'Dan': 'DAN', 'Da': 'DAN', 'Dan.': 'DAN',
    'Hosea': 'HOS', 'Hos': 'HOS', 'Ho': 'HOS', 'Hos.': 'HOS',
    'Joel': 'JOL', 'Jl': 'JOL', 'Jl.': 'JOL',
    'Amos': 'AMO', 'Amo': 'AMO', 'Am': 'AMO', 'Amo.': 'AMO',
    'Obadiah': 'OBA', 'Oba': 'OBA', 'Obad': 'OBA', 'Ob': 'OBA', 'Oba.': 'OBA', 'Obad.': 'OBA',
    'Jonah': 'JON', 'Jona': 'JON', 'Jon': 'JON', 'Jona.': 'JON', 'Jon.': 'JON',
    'Micah': 'MIC', 'Mic': 'MIC', 'Mi': 'MIC', 'Mic.': 'MIC',
    'Nahum': 'NAM', 'Nah': 'NAM', 'Na': 'NAM', 'Nah.': 'NAM',
    'Habakkuk': 'HAB', 'Hab': 'HAB', 'Hab.': 'HAB',
    'Zephaniah': 'ZEP', 'Zep': 'ZEP', 'Zeph': 'ZEP', 'Zep.': 'ZEP', 'Zeph.': 'ZEP',
    'Haggai': 'HAG', 'Hag': 'HAG', 'Hag.': 'HAG',
    'Zechariah': 'ZEC', 'Zec': 'ZEC', 'Zech': 'ZEC', 'Zec.': 'ZEC', 'Zech.': 'ZEC',
    'Malachi': 'MAL', 'Mal': 'MAL', 'Mal.': 'MAL',
    'Matthew': 'MAT', 'Matt': 'MAT', 'Mt': 'MAT', 'Mat': 'MAT', 'Matt.': 'MAT', 'Mt.': 'MAT', 'Mat.': 'MAT',
    'Mark': 'MRK', 'Mk': 'MRK', 'Mar': 'MRK', 'Mk.': 'MRK', 'Mar.': 'MRK',
    'Luke': 'LUK', 'Lk': 'LUK', 'Luk': 'LUK', 'Lu': 'LUK', 'Lk.': 'LUK', 'Luk.': 'LUK',
    'John': 'JHN', 'Jn': 'JHN', 'Jn.': 'JHN',
    'Acts': 'ACT', 'Act': 'ACT', 'Ac': 'ACT', 'Act.': 'ACT',
    'Romans': 'ROM', 'Rom': 'ROM', 'Ro': 'ROM', 'Rom.': 'ROM',
    '1 Corinthians': '1CO', 'First Corinthians': '1CO', '1 Cor': '1CO', '1Cor': '1CO', '1Co': '1CO', '1 Co': '1CO', '1 Cor.': '1CO', '1Cor.': '1CO',
    '2 Corinthians': '2CO', 'Second Corinthians': '2CO', '2 Cor': '2CO', '2Cor': '2CO', '2Co': '2CO', '2 Co': '2CO', '2 Cor.': '2CO', '2Cor.': '2CO',
    'Galatians': 'GAL', 'Gal': 'GAL', 'Ga': 'GAL', 'Gal.': 'GAL',
    'Ephesians': 'EPH', 'Eph': 'EPH', 'Ep': 'EPH', 'Eph.': 'EPH',
    'Philippians': 'PHP', 'Phil': 'PHP', 'Ph': 'PHP', 'Phil.': 'PHP',
    'Colossians': 'COL', 'Col': 'COL', 'Col.': 'COL',
    '1 Thessalonians': '1TH', 'First Thessalonians': '1TH', '1 Thess': '1TH', '1 Thes': '1TH', '1Thess': '1TH', '1Th': '1TH', '1 Th': '1TH', '1 Thess.': '1TH', '1Thess.': '1TH',
    '2 Thessalonians': '2TH', 'Second Thessalonians': '2TH', '2 Thess': '2TH', '2 Thes': '2TH', '2Thess': '2TH', '2Th': '2TH', '2 Th': '2TH', '2 Thess.': '2TH', '2Thess.': '2TH',
    '1 Timothy': '1TI', 'First Timothy': '1TI', '1 Tim': '1TI', '1Tim': '1TI', '1 Ti': '1TI', '1 Tim.': '1TI', '1Tim.': '1TI',
    '2 Timothy': '2TI', 'Second Timothy': '2TI', '2 Tim': '2TI', '2Tim': '2TI', '2 Ti': '2TI', '2 Tim.': '2TI', '2Tim.': '2TI',
    'Titus': 'TIT', 'Tit': 'TIT', 'Tt': 'TIT', 'Tit.': 'TIT',
    'Philemon': 'PHM', 'Phm': 'PHM', 'Phile': 'PHM', 'Phm.': 'PHM', 'Phile.': 'PHM',
    'Hebrews': 'HEB', 'Heb': 'HEB', 'He': 'HEB', 'Heb.': 'HEB',
    'James': 'JAS', 'Jam': 'JAS', 'Jas': 'JAS', 'Js': 'JAS', 'Ja': 'JAS', 'Jam.': 'JAS', 'Jas.': 'JAS',
    '1 Peter': '1PE', 'First Peter': '1PE', '1Pet': '1PE', '1 Pet': '1PE', '1 Pt': '1PE', '1 Pe': '1PE', '1Pet.': '1PE', '1 Pet.': '1PE',
    '2 Peter': '2PE', 'Second Peter': '2PE', '2 Pet': '2PE', '2Pet': '2PE', '2 Pt': '2PE', '2 Pe': '2PE', '2 Pet.': '2PE', '2Pet.': '2PE',
    '1 John': '1JN', 'First John': '1JN', '1 Jn': '1JN', '1Jn': '1JN', '1 Jn.': '1JN', '1Jn.': '1JN',
    '2 John': '2JN', 'Second John': '2JN', '2 Jn': '2JN', '2Jn': '2JN', '2 Jn.': '2JN', '2Jn.': '2JN',
    '3 John': '3JN', 'Third John': '3JN', '3 Jn': '3JN', '3Jn': '3JN', '3 Jn.': '3JN', '3Jn.': '3JN',
    'Jude': 'JUD', 'Jud': 'JUD', 'Jd': 'JUD', 'Jud.': 'JUD',
    'Revelation': 'REV', 'Rev': 'REV', 'Re': 'REV', 'Rev.': 'REV',
}

# ── Single-chapter books (cited as "Philemon 5" with no chapter number) ───────
# Add abbreviations for single-chapter books here, e.g.: 'Jude', 'Jud', ...
single_chapter_books = {
    'Philemon', 'Phm', 'Phile', 'Phm.', 'Phile.',
    '2 John', 'Second John', '2 Jn', '2Jn', '2 Jn.', '2Jn.',
    '3 John', 'Third John', '3 Jn', '3Jn', '3 Jn.', '3Jn.',
    'Jude', 'Jud', 'Jd', 'Jud.',
}

# ── Core logic ────────────────────────────────────────────────────────────────

def normalize_book_name(book):
    normalized = book.strip('.').replace(" ", "").lower()
    for key in book_names:
        if key.replace(" ", "").lower() == normalized:
            return book_names[key]
    return book.upper()


def build_url(book_code, chapter, start_v, end_v, version_id, version_code):
    verse_part = f"{start_v}-{end_v}" if end_v != start_v else start_v
    return f"https://www.bible.com/bible/{version_id}/{book_code}.{chapter}.{verse_part}.{version_code}"


def build_pattern():
    sorted_books = '|'.join(sorted(map(re.escape, book_names.keys()), key=len, reverse=True))
    # Verse group: one or more comma-separated verse numbers/ranges (e.g. "2, 5" or "3-7, 10")
    verse_group = r'\d+[a-z]?(?:[-–]\d+[a-z]?)?(?:\s*,\s*\d+[a-z]?(?:[-–]\d+[a-z]?)?)*'
    # Standard pattern: Book chapter:verse(s)
    standard = re.compile(
        rf'\b({sorted_books})\.?\s*(\d+):({verse_group})',
        flags=re.IGNORECASE,
    )
    # Single-chapter pattern: Book verse(s) — chapter is always 1
    sc_books = '|'.join(sorted(map(re.escape, single_chapter_books), key=len, reverse=True))
    single_ch = re.compile(
        rf'\b({sc_books})\.?\s*({verse_group})',
        flags=re.IGNORECASE,
    )
    return standard, single_ch


def _iter_table_paragraphs(table):
    """Yield every paragraph inside a table, including nested tables."""
    for row in table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                yield para
            for nested in cell.tables:
                yield from _iter_table_paragraphs(nested)


def _iter_all_paragraphs(doc):
    """Yield body paragraphs first, then every paragraph inside tables."""
    for para in doc.paragraphs:
        yield para
    for table in doc.tables:
        yield from _iter_table_paragraphs(table)


def extract_refs_from_file(filepath, patterns):
    standard_pat, single_ch_pat = patterns
    doc = Document(filepath)
    refs = []

    # Table cells are scanned too: memoQ MTT files keep all text in a table.
    for para in _iter_all_paragraphs(doc):
        text = para.text
        # Track spans matched by standard pattern to avoid double-matching
        standard_spans = []
        for m in standard_pat.finditer(text):
            standard_spans.append(m.span())
            refs.append({
                'book_code': normalize_book_name(m.group(1).strip()),
                'chapter': m.group(2).strip(),
                'verses_raw': m.group(3).strip().rstrip(',;. ')
            })
        # Single-chapter matches only where standard didn't already match
        for m in single_ch_pat.finditer(text):
            if any(m.start() >= s and m.end() <= e for s, e in standard_spans):
                continue
            refs.append({
                'book_code': normalize_book_name(m.group(1).strip()),
                'chapter': '1',
                'verses_raw': m.group(2).strip().rstrip(',;. ')
            })

    return refs


def generate_links(refs, version_id, version_code):
    links = []

    for ref in refs:
        for vr in re.findall(r'(\d+[a-z]?(?:[-–]\d+[a-z]?)?)', ref['verses_raw']):
            if re.search(r'[-–]', vr):
                sv, ev = re.split(r'[-–]', vr)
            else:
                sv = ev = vr

            sn = re.match(r'\d+', sv).group()
            en = re.match(r'\d+', ev).group() if ev != sv else sn

            url = build_url(ref['book_code'], ref['chapter'], sn, en, version_id, version_code)
            links.append(url)

    # Remove duplicates while keeping the original order
    return list(dict.fromkeys(links))


def write_output(links, output_path):
    with open(output_path, "w", encoding="utf-8") as f:
        for link in links:
            f.write(link + "\n")


# ── GUI ───────────────────────────────────────────────────────────────────────

class App(tk.Tk):
    BG = "#1a1c2e"
    ACCENT = "#4f8ef7"
    TEXT = "#e8eaf6"
    SUCCESS = "#34d399"
    ERROR = "#f87171"

    def __init__(self):
        super().__init__()

        self.title("Bible.com Link Generator")
        self.configure(bg=self.BG)
        self.geometry("700x500")

        self._build_ui()

    def _build_ui(self):
        tk.Label(
            self,
            text="Bible.com Link Generator",
            font=("Georgia", 18, "bold"),
            bg=self.BG,
            fg=self.ACCENT
        ).pack(pady=15)

        tk.Label(self, text="Version ID", bg=self.BG, fg=self.TEXT).pack()
        self._ver_id = tk.Entry(self)
        self._ver_id.insert(0, "")
        self._ver_id.pack()

        tk.Label(self, text="Version Code", bg=self.BG, fg=self.TEXT).pack()
        self._ver_code = tk.Entry(self)
        self._ver_code.insert(0, "")
        self._ver_code.pack()

        tk.Label(self, text="Input File", bg=self.BG, fg=self.TEXT).pack(pady=(15, 0))

        row = tk.Frame(self, bg=self.BG)
        row.pack(fill="x", padx=20)

        self._src_var = tk.StringVar()

        tk.Entry(row, textvariable=self._src_var).pack(side="left", fill="x", expand=True)

        tk.Button(
            row,
            text="Browse",
            command=self._browse_src
        ).pack(side="left", padx=5)

        self._run_btn = tk.Button(
            self,
            text="Generate Links",
            command=self._run
        )
        self._run_btn.pack(pady=20)

        self._status_lbl = tk.Label(self, text="", bg=self.BG, fg=self.SUCCESS)
        self._status_lbl.pack()

    def _browse_src(self):
        f = filedialog.askopenfilename(
            title="Select Word file",
            filetypes=[("Word files", "*.docx")]
        )
        if f:
            self._src_var.set(f)

    def _run(self):
        src = self._src_var.get().strip()
        ver_id = self._ver_id.get().strip()
        ver_code = self._ver_code.get().strip().upper()
        fname = os.path.splitext(os.path.basename(src))[0] + "_links.txt"

        if not src:
            messagebox.showwarning("Missing input", "Please select a file.")
            return
        if not ver_id or not ver_code:
            messagebox.showwarning("Missing input",
                                   "Enter the bible.com Version ID and Version Code\n"
                                   "(e.g. Gujarati 1691 / GUJOVBSI, Tamil 339 / TAOVBSI).")
            return

        out = os.path.dirname(src)

        self._run_btn.config(state="disabled")
        self._status_lbl.config(text="Working...", fg=self.ACCENT)

        threading.Thread(
            target=self._worker,
            args=(src, out, ver_id, ver_code, fname),
            daemon=True
        ).start()

    def _worker(self, src, out, ver_id, ver_code, fname):
        try:
            pattern = build_pattern()
            refs = extract_refs_from_file(src, pattern)
            links = generate_links(refs, ver_id, ver_code)

            if not links:
                self.after(0, lambda: self._status_lbl.config(
                    text="No references found.",
                    fg=self.ERROR
                ))
                return

            out_path = os.path.join(out, fname)

            write_output(links, out_path)

            self.after(0, lambda: self._status_lbl.config(
                text=f"Saved {len(links)} link(s): {out_path}",
                fg=self.SUCCESS
            ))

        except Exception as exc:
            self.after(0, lambda exc=exc: self._status_lbl.config(
                text=f"Error: {exc}",
                fg=self.ERROR
            ))

        finally:
            self.after(0, lambda: self._run_btn.config(state="normal"))


if __name__ == "__main__":
    app = App()
    app.mainloop()
