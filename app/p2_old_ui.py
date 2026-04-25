# D:\gp_document_system\app\ui.py
import os
import re
import json
import textwrap
import tkinter as tk
from tkinter import filedialog
from tkinter import ttk
from pathlib import Path
from datetime import datetime

from openpyxl import load_workbook

# ---------------- Project 1 pipeline ----------------
from gp_document_system.core.pipeline import process_letter_file

# ---------------- Project 2 (OCR + Search) ----------------
import fitz  # PyMuPDF
import numpy as np
from sklearn.feature_extraction.text import TfidfVectorizer

# OCR deps
try:
    import pytesseract
    from PIL import Image
except Exception:
    pytesseract = None
    Image = None


# ===================== CONFIG =====================
APP_NAME = "RMCA Database"

GP_BLUE = "#0072BC"
GP_BG = "#F3F6FA"
CARD_BG = "white"

# Project 1 (Excel)
EXCEL_PATH = Path(r"D:\gp_document_system\data\excel\letters_database.xlsx")
DISPLAY_COLUMNS = [
    "Letter Type",
    "Reference Number",
    "Subject",
    "Date",
    "Issued By",
    "Attention",
    "Sign",
    "Letter Link"
]

# Project 2 (Guidelines)
BOT_NAME = "Regulatory Expert"
GUIDELINES_DIR = Path(r"D:\gp_document_system\guidelines")
GUIDELINES_PDFS_DIR = GUIDELINES_DIR / "pdfs"
GUIDELINES_INDEX_DIR = GUIDELINES_DIR / "index"


# ------------- UTIL (wrap long text) -------------
def wrap_text(value, width=60):
    if not value:
        return ""
    return "\n".join(textwrap.wrap(str(value), width))


# ===================== PROJECT 2: OCR + Search =====================

BN2EN = str.maketrans({
    "০": "0", "১": "1", "২": "2", "৩": "3", "৪": "4",
    "৫": "5", "৬": "6", "৭": "7", "৮": "8", "৯": "9",
})

def normalize_text(s: str) -> str:
    if not s:
        return ""
    s = s.replace("\u200c", " ").replace("\u200d", " ").replace("\ufeff", " ")
    s = s.translate(BN2EN)
    s = s.lower()
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    s = re.sub(r"[^\w\u0980-\u09FF\s\-\(\)\/\.\:\,\%]", " ", s)  # keep Bangla range
    s = re.sub(r"\s+", " ", s).strip()
    return s


def intent_boost(query: str) -> str:
    """
    Adds keyword bridges so Bangla/English queries match OCR Bengali text better.
    """
    qn = normalize_text(query)
    add = []

    if any(x in qn for x in ["r&d", "rnd", "research", "development", "আর অ্যান্ড ডি", "রিসার্চ", "ডেভেলপমেন্ট"]):
        add += ["r&d", "rnd", "research and development", "রিসার্চ", "ডেভেলপমেন্ট", "রিসার্চ এন্ড ডেভেলপমেন্ট"]

    if any(x in qn for x in ["3 days", "3 day", "৩ দিন", "three day", "maximum", "max", "volume", "ভলিউম", "সর্বোচ্চ"]):
        add += ["৩ দিন", "3 days", "maximum", "সর্বোচ্চ", "ভলিউম", "ডাটা", "জিবি", "mb", "gb"]

    if any(x in qn for x in ["ccsp", "validity", "মেয়াদ", "মেয়াদ", "minimum", "min", "ন্যূনতম", "সর্বনিম্ন"]):
        add += ["ccsp", "গ্রাহক কেন্দ্রিক বিশেষ প্যাকেজ", "validity", "মেয়াদ", "ন্যূনতম", "সর্বনিম্ন", "দিন"]

    if any(x in qn for x in ["carry forward", "carryforward", "ক্যারি", "ক্যারি ফরওয়ার্ড", "ক্যারি ফরওয়ার্ড"]):
        add += ["carry forward", "carryforward", "ক্যারি ফরওয়ার্ড", "ক্যারি ফরওয়ার্ড", "অব্যবহৃত ডাটা", "পরবর্তী প্যাকেজ"]

    if any(x in qn for x in ["loyalty", "point", "পয়েন্ট", "পয়েন্ট", "redeem", "redemption", "রিডেম", "রিডিম"]):
        add += ["loyalty", "point", "redeem", "redemption", "লয়ালিটি পয়েন্ট", "রিডেম্পশন", "রিডিম"]

    if any(x in qn for x in ["unlimited", "আনলিমিটেড", "অসীম", "no limit"]):
        add += ["unlimited", "আনলিমিটেড", "অসীম", "মেয়াদবিহীন", "ভলিউম আনলিমিটেড", "ভলিউম"]

    if add:
        return query + " " + " ".join(add)
    return query


def ensure_ocr_ready() -> tuple[bool, str]:
    if pytesseract is None or Image is None:
        return (False, "OCR packages not found. Install: pip install pytesseract pillow")
    # Optional: help Tesseract path if user didn’t set it
    # If you already set it elsewhere, keep it.
    possible = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    if getattr(pytesseract.pytesseract, "tesseract_cmd", "") in ("", "tesseract"):
        for p in possible:
            if os.path.exists(p):
                pytesseract.pytesseract.tesseract_cmd = p
                break
    return (True, "OK")


class GuidelineKB:
    """
    OCR-first guideline QA:
      - OCR all PDFs in guidelines/pdfs
      - Build chunks with file + page evidence
      - TF-IDF (word + char) similarity computed separately (NO shape mismatch)
      - Answer with guideline + page + evidence snippet
    """
    def __init__(self):
        self.chunks: list[dict] = []
        self.word_vec: TfidfVectorizer | None = None
        self.char_vec: TfidfVectorizer | None = None
        self.word_mat = None
        self.char_mat = None
        self.index_meta = {"built_at": None, "pdfs": 0}

    def is_ready(self) -> bool:
        return (
            self.word_mat is not None
            and self.char_mat is not None
            and len(self.chunks) > 0
        )

    def _pix_to_pil(self, pix: fitz.Pixmap) -> Image.Image:
        if pix.alpha:
            pix = fitz.Pixmap(pix, 0)
        return Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    def _ocr_page(self, page: fitz.Page) -> str:
        mat = fitz.Matrix(2.5, 2.5)
        pix = page.get_pixmap(matrix=mat)
        img = self._pix_to_pil(pix)
        txt = pytesseract.image_to_string(img, lang="ben+eng")
        txt = txt.replace("\x0c", " ").strip()
        return txt

    def rebuild_from_folder(self, pdf_dir: Path, index_dir: Path, progress_cb=None):
        ok, msg = ensure_ocr_ready()
        if not ok:
            raise RuntimeError(msg)

        pdf_dir.mkdir(parents=True, exist_ok=True)
        index_dir.mkdir(parents=True, exist_ok=True)

        pdfs = sorted(list(pdf_dir.glob("*.pdf")))
        self.chunks = []
        self.word_mat = None
        self.char_mat = None
        self.word_vec = None
        self.char_vec = None

        built_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        total_pdfs = len(pdfs)

        total_pages_all = 0
        for p in pdfs:
            try:
                d = fitz.open(p)
                total_pages_all += d.page_count
                d.close()
            except Exception:
                pass
        if total_pages_all <= 0:
            total_pages_all = 1

        done_pages = 0
        chunk_id = 0

        for pdf_path in pdfs:
            cache_path = index_dir / f"{pdf_path.stem}__ocr.jsonl"
            doc = fitz.open(pdf_path)
            page_count = doc.page_count

            with open(cache_path, "w", encoding="utf-8") as f:
                for pidx in range(page_count):
                    page = doc.load_page(pidx)
                    ocr_text = self._ocr_page(page)

                    rec = {"file": pdf_path.name, "page": pidx + 1, "text": ocr_text}
                    f.write(json.dumps(rec, ensure_ascii=False) + "\n")

                    done_pages += 1
                    if progress_cb:
                        progress_cb(done_pages, total_pages_all, pdf_path.name, pidx + 1, page_count)

            doc.close()

            # Load cache into chunks
            with open(cache_path, "r", encoding="utf-8") as f:
                for line in f:
                    rec = json.loads(line)
                    raw = (rec.get("text") or "").strip()
                    if not raw:
                        continue

                    parts = re.split(r"\n\s*\n", raw)
                    for part in parts:
                        part = part.strip()
                        if len(part) < 80:
                            continue
                        if len(part) > 2000:
                            part = part[:2000]

                        self.chunks.append({
                            "chunk_id": chunk_id,
                            "file": rec["file"],
                            "page": int(rec["page"]),
                            "text": part
                        })
                        chunk_id += 1

        corpus = [normalize_text(c["text"]) for c in self.chunks]
        if not corpus:
            self.index_meta = {"built_at": built_at, "pdfs": total_pdfs}
            return

        # Build 2 separate vector spaces
        self.word_vec = TfidfVectorizer(analyzer="word", ngram_range=(1, 2), min_df=1)
        self.word_mat = self.word_vec.fit_transform(corpus)

        self.char_vec = TfidfVectorizer(analyzer="char_wb", ngram_range=(3, 5), min_df=1)
        self.char_mat = self.char_vec.fit_transform(corpus)

        self.index_meta = {"built_at": built_at, "pdfs": total_pdfs}
        meta_path = index_dir / "_meta.json"
        with open(meta_path, "w", encoding="utf-8") as f:
            json.dump(self.index_meta, f, ensure_ascii=False, indent=2)

    def _top_hits(self, query: str, top_k: int = 5):
        if not self.is_ready():
            return []

        q = intent_boost(query)
        qn = normalize_text(q)

        qw = self.word_vec.transform([qn])
        qc = self.char_vec.transform([qn])

        # Similarity in each space (same number of rows => safe)
        sim_w = (self.word_mat @ qw.T).toarray().ravel()
        sim_c = (self.char_mat @ qc.T).toarray().ravel()

        # Combine scores
        sims = (sim_w * 0.60) + (sim_c * 0.40)

        idxs = np.argsort(-sims)[:top_k]
        out = []
        for idx in idxs:
            score = float(sims[idx])
            if score <= 0:
                continue
            out.append((score, self.chunks[int(idx)]))
        return out

    def _best_lines(self, text: str, query: str, max_lines: int = 10) -> str:
        qn = normalize_text(query)
        keys = [t for t in re.split(r"\s+", qn) if len(t) >= 3][:10]

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        scored = []
        for ln in lines:
            ln_n = normalize_text(ln)
            s = 0
            for k in keys:
                if k in ln_n:
                    s += 1
            if re.search(r"\d", ln_n):
                s += 0.5
            if s > 0:
                scored.append((s, ln))

        if scored:
            scored.sort(key=lambda x: x[0], reverse=True)
            picked = [x[1] for x in scored[:max_lines]]
            return "\n".join(picked)

        t = re.sub(r"\n{2,}", "\n", text).strip()
        return t[:800]

    def answer(self, query: str) -> str:
        hits = self._top_hits(query, top_k=5)
        if not hits:
            return (
                "I couldn’t find a confident match in the guideline PDFs.\n"
                "Tip: add 1–2 extra keywords (Bangla/English) and ask again."
            )

        best = hits[0][1]
        evidence = self._best_lines(best["text"], query, max_lines=10)

        extra = ""
        if len(hits) > 1:
            second = hits[1][1]
            if (second["file"] != best["file"]) or (second["page"] != best["page"]):
                extra_evi = self._best_lines(second["text"], query, max_lines=6)
                extra = (
                    f"\n\nSupporting evidence:\n"
                    f"Guideline: {second['file']}\n"
                    f"Page: {second['page']}\n"
                    f"{extra_evi}"
                )

        return (
            f"Guideline: {best['file']}\n"
            f"Page: {best['page']}\n\n"
            f"{evidence}"
            f"{extra}"
        )


# ===================== MAIN APP (Project 1 + Project 2) =====================

class RMCAApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_NAME)
        self.root.state("zoomed")

        self._excel_last_mtime = None

        # Project 1 state
        self.selected_files = []
        self._row_link_map = {}

        # Project 2 state
        self.kb = GuidelineKB()
        self._index_building = False

        style = ttk.Style()
        style.theme_use("clam")

        style.configure("Treeview",
                        font=("Segoe UI", 10),
                        rowheight=55,
                        borderwidth=1,
                        relief="solid")
        style.configure("Treeview.Heading",
                        font=("Segoe UI", 10, "bold"),
                        borderwidth=1,
                        relief="solid")

        # Tabs
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)

        self.tab_upload = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_upload, text="Uploading Files")

        self.tab_faq = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_faq, text="FAQ")

        self._build_upload_ui()
        self._build_faq_ui()

        self.refresh_table(force=True)
        self._schedule_auto_refresh()

        # Bot greeting (FAQ)
        self._bot(
            "Hello! I am Regulatory Expert.\n"
            "Ask questions in Bangla or English. I will answer with guideline name + page number + evidence.\n\n"
            "First, click “Rebuild Index” (OCR) so I can read scanned PDFs."
        )

    # ---------------- TAB 1: Uploading Files (KEEP PROJECT 1 BEHAVIOR) ----------------
    def _build_upload_ui(self):
        header = tk.Frame(self.tab_upload, bg=GP_BLUE, height=60)
        header.pack(fill="x")

        tk.Label(header,
                 text="Regulatory Archive",
                 bg=GP_BLUE, fg="white",
                 font=("Segoe UI", 16, "bold"),
                 padx=16, pady=14).pack(side="left")

        main = tk.Frame(self.tab_upload, bg=GP_BG)
        main.pack(fill="both", expand=True)

        # Minimal top bar: centered button only
        topbar = tk.Frame(main, bg=GP_BG)
        topbar.pack(fill="x", pady=(16, 6))
        center = tk.Frame(topbar, bg=GP_BG)
        center.pack()

        tk.Button(center,
                  text="Upload Letters (Auto Process)",
                  command=self.choose_files,
                  width=28,
                  bg=GP_BLUE, fg="white",
                  font=("Segoe UI", 11, "bold"),
                  relief="flat").pack()

        self.status_label = tk.Label(main, text="Status: Ready.", bg=GP_BG, fg="black", font=("Segoe UI", 10))
        self.status_label.pack(pady=(4, 10))

        table_card = tk.Frame(main, bg=CARD_BG, bd=1, relief="solid")
        table_card.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        tk.Label(table_card,
                 text="Letters Database (Live View from Excel)",
                 bg=CARD_BG, fg=GP_BLUE,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=10)

        table_frame = tk.Frame(table_card)
        table_frame.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        self.tree = ttk.Treeview(table_frame, columns=DISPLAY_COLUMNS, show="headings")

        for col in DISPLAY_COLUMNS:
            self.tree.heading(col, text=col)

            if col == "Subject":
                self.tree.column(col, width=520, anchor="w")
            elif col in ("Reference Number", "Attention"):
                self.tree.column(col, width=240, anchor="w")
            elif col in ("Issued By", "Sign"):
                self.tree.column(col, width=220, anchor="w")
            elif col in ("Date", "Letter Type"):
                self.tree.column(col, width=140, anchor="center")
            elif col == "Letter Link":
                self.tree.column(col, width=90, anchor="center")
            else:
                self.tree.column(col, width=180, anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        table_frame.grid_rowconfigure(0, weight=1)
        table_frame.grid_columnconfigure(0, weight=1)

        self.tree.tag_configure("odd", background="#F7FBFF")
        self.tree.tag_configure("even", background="white")

        self.tree.bind("<Double-1>", self.on_row_double_click)

    def _set_status(self, msg, color="black"):
        self.status_label.config(text=msg, fg=color)
        self.root.update_idletasks()

    # Duplicate prevention by filename from Excel "Letter Link"
    def get_existing_filenames(self):
        names = set()
        if not EXCEL_PATH.exists():
            return names

        wb = load_workbook(EXCEL_PATH)
        ws = wb["Letters"] if "Letters" in wb.sheetnames else wb.active

        header = [cell.value for cell in ws[1]]
        if "Letter Link" not in header:
            return names

        col = header.index("Letter Link") + 1
        for r in range(2, ws.max_row + 1):
            # value can be the displayed link text, but hyperlink target is the real file
            c = ws.cell(row=r, column=col)
            target = None
            if c.hyperlink and c.hyperlink.target:
                target = c.hyperlink.target
            elif c.value:
                target = str(c.value)

            if target:
                names.add(Path(str(target)).name.lower())

        return names

    def choose_files(self):
        filetypes = [
            ("PDF files", "*.pdf"),
            ("Image files", "*.png *.jpg *.jpeg *.tiff"),
            ("All files", "*.*")
        ]
        filepaths = filedialog.askopenfilenames(title="Select letters", filetypes=filetypes)
        if not filepaths:
            self._set_status("Status: No file selected.")
            return

        existing = self.get_existing_filenames()
        self.selected_files = []
        skipped = 0

        for p in filepaths:
            name = Path(p).name.lower()
            if name in existing:
                skipped += 1
            else:
                self.selected_files.append(Path(p))

        if not self.selected_files:
            self._set_status(f"Status: All selected files already uploaded. Skipped {skipped}.", "orange")
            return

        self._set_status("Status: Processing uploaded files...", GP_BLUE)
        self.root.after(200, self.process_letters)

    def process_letters(self):
        ok = 0
        fail = 0
        for idx, f in enumerate(self.selected_files, start=1):
            self._set_status(f"Processing {idx}/{len(self.selected_files)}: {f.name}", GP_BLUE)
            result = process_letter_file(f)
            if result.get("ok"):
                ok += 1
            else:
                fail += 1

        self.selected_files = []
        self.refresh_table(force=True)
        self._set_status(f"Status: Done. Success={ok}, Failed={fail}", "green" if fail == 0 else "orange")

    def refresh_table(self, force=False):
        if not EXCEL_PATH.exists():
            return

        mtime = EXCEL_PATH.stat().st_mtime
        if (not force) and self._excel_last_mtime == mtime:
            return
        self._excel_last_mtime = mtime

        wb = load_workbook(EXCEL_PATH)
        ws = wb["Letters"] if "Letters" in wb.sheetnames else wb.active

        header = [cell.value for cell in ws[1]]
        header_map = {name: idx for idx, name in enumerate(header) if name}

        for item in self.tree.get_children():
            self.tree.delete(item)
        self._row_link_map.clear()

        row_num = 0
        for r in range(2, ws.max_row + 1):
            row_num += 1
            values = []
            link_target = None

            for col_name in DISPLAY_COLUMNS:
                c = ws.cell(row=r, column=header_map[col_name] + 1)

                if col_name == "Letter Link":
                    values.append("Open")
                    link_target = c.hyperlink.target if (c.hyperlink and c.hyperlink.target) else c.value
                else:
                    values.append(wrap_text(c.value, 60))

            tag = "even" if row_num % 2 == 0 else "odd"
            item_id = self.tree.insert("", "end", values=values, tags=(tag,))
            self._row_link_map[item_id] = str(link_target) if link_target else None

    def _schedule_auto_refresh(self):
        self.refresh_table(force=False)
        self.root.after(3000, self._schedule_auto_refresh)

    def on_row_double_click(self, event):
        item_id = self.tree.focus()
        if not item_id:
            return
        link = self._row_link_map.get(item_id)
        if link and os.path.exists(link):
            os.startfile(link)

    # ---------------- TAB 2: FAQ (Project 2) ----------------
    def _build_faq_ui(self):
        header = tk.Frame(self.tab_faq, bg=GP_BLUE, height=60)
        header.pack(fill="x")

        tk.Label(header,
                 text="Guideline Query",
                 bg=GP_BLUE, fg="white",
                 font=("Segoe UI", 16, "bold"),
                 padx=16, pady=14).pack(side="left")

        main = tk.Frame(self.tab_faq, bg=GP_BG)
        main.pack(fill="both", expand=True)

        top = tk.Frame(main, bg=GP_BG)
        top.pack(fill="x", padx=18, pady=(14, 8))

        self.guidelines_info = tk.Label(
            top,
            text=f"Guidelines folder: {GUIDELINES_PDFS_DIR}  |  PDFs: 0",
            bg=GP_BG, fg="black",
            font=("Segoe UI", 10)
        )
        self.guidelines_info.pack(side="left")

        self.rebuild_btn = tk.Button(
            top,
            text="Rebuild Index",
            command=self.on_rebuild_index,
            bg=GP_BLUE, fg="white",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
            padx=14, pady=6
        )
        self.rebuild_btn.pack(side="right")

        # progress bar (NOT in chat)
        self.pb_frame = tk.Frame(main, bg=GP_BG)
        self.pb_frame.pack(fill="x", padx=18, pady=(0, 10))

        self.pb_label = tk.Label(self.pb_frame, text="", bg=GP_BG, fg="black", font=("Segoe UI", 10))
        self.pb_label.pack(side="left")

        self.progress = ttk.Progressbar(self.pb_frame, orient="horizontal", mode="determinate")
        self.progress.pack(side="right", fill="x", expand=True, padx=(10, 0))
        self.progress["value"] = 0

        card = tk.Frame(main, bg=CARD_BG, bd=1, relief="solid")
        card.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        tk.Label(card, text=f"{BOT_NAME}", bg=CARD_BG, fg=GP_BLUE, font=("Segoe UI", 12, "bold"))\
            .pack(anchor="w", padx=12, pady=10)

        self.chat_text = tk.Text(card, wrap="word", state="disabled", font=("Segoe UI", 11), bg="white")
        self.chat_text.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        # Chat styles
        self.chat_text.tag_configure("bot_name", foreground=GP_BLUE, font=("Segoe UI", 11, "bold"))
        self.chat_text.tag_configure("user_name", foreground="#2E7D32", font=("Segoe UI", 11, "bold"))  # green-ish
        self.chat_text.tag_configure("bot_msg", foreground="black", font=("Segoe UI", 11))
        self.chat_text.tag_configure("user_msg", foreground="black", font=("Segoe UI", 11))
        self.chat_text.tag_configure("meta", foreground="#6B7280", font=("Segoe UI", 10, "italic"))

        bottom = tk.Frame(main, bg=GP_BG)
        bottom.pack(fill="x", padx=18, pady=(0, 18))

        self.chat_entry = tk.Entry(bottom, font=("Segoe UI", 12))
        self.chat_entry.pack(side="left", fill="x", expand=True)

        tk.Button(bottom,
                  text="Send",
                  command=self.on_send_query,
                  bg=GP_BLUE, fg="white",
                  font=("Segoe UI", 10, "bold"),
                  relief="flat",
                  padx=14, pady=6).pack(side="left", padx=10)

        self.chat_entry.bind("<Return>", lambda e: self.on_send_query())

        # Initial info row
        self._refresh_guidelines_count()

    def _refresh_guidelines_count(self):
        GUIDELINES_PDFS_DIR.mkdir(parents=True, exist_ok=True)
        pdfs = list(GUIDELINES_PDFS_DIR.glob("*.pdf"))
        self.guidelines_info.config(
            text=f"Guidelines folder: {GUIDELINES_PDFS_DIR}  |  PDFs: {len(pdfs)}"
        )

    def _append_chat(self, who: str, msg: str, who_tag: str, msg_tag: str):
        self.chat_text.config(state="normal")
        self.chat_text.insert("end", f"{who}: ", who_tag)
        self.chat_text.insert("end", f"{msg}\n\n", msg_tag)
        self.chat_text.config(state="disabled")
        self.chat_text.see("end")

    def _user(self, msg: str):
        self._append_chat("You", msg, "user_name", "user_msg")

    def _bot(self, msg: str):
        self._append_chat(BOT_NAME, msg, "bot_name", "bot_msg")

    def _bot_meta(self, msg: str):
        self._append_chat(BOT_NAME, msg, "bot_name", "meta")

    def on_rebuild_index(self):
        if self._index_building:
            return

        self._refresh_guidelines_count()

        # UI lock
        self._index_building = True
        self.rebuild_btn.config(state="disabled")
        self.chat_entry.config(state="disabled")
        self.progress["value"] = 0
        self.pb_label.config(text="Rebuilding guideline index with OCR… this may take a few minutes.")

        self._bot_meta("Rebuilding guideline index with OCR… this may take a few minutes.")
        self.root.after(200, self._rebuild_index_worker)

    def _rebuild_index_worker(self):
        try:
            def progress_cb(done_pages, total_pages, fname, page_i, page_total):
                pct = int((done_pages / total_pages) * 100)
                self.progress["maximum"] = 100
                self.progress["value"] = pct
                self.pb_label.config(
                    text=f"OCR indexing: {fname} (page {page_i}/{page_total})  [{pct}%]"
                )
                self.root.update_idletasks()

            self.kb.rebuild_from_folder(GUIDELINES_PDFS_DIR, GUIDELINES_INDEX_DIR, progress_cb=progress_cb)

            self._refresh_guidelines_count()

            if self.kb.is_ready():
                self.pb_label.config(text=f"✅ Index rebuilt successfully with OCR. PDFs indexed: {self.kb.index_meta.get('pdfs', 0)}")
                self.progress["value"] = 100
                self._bot(f"✅ Index rebuilt successfully with OCR. PDFs indexed: {self.kb.index_meta.get('pdfs', 0)}")
            else:
                self.pb_label.config(text="Index rebuild finished, but no readable text was extracted.")
                self._bot("Index rebuild finished, but I could not extract readable text. Please verify Tesseract Bengali language is installed (ben).")

        except Exception as e:
            self.pb_label.config(text=f"Index rebuild failed: {e}")
            self._bot(f"Index rebuild failed: {e}")

        finally:
            self._index_building = False
            self.rebuild_btn.config(state="normal")
            self.chat_entry.config(state="normal")

    def on_send_query(self):
        q = self.chat_entry.get().strip()
        if not q:
            return
        self.chat_entry.delete(0, "end")
        self._user(q)

        if self._index_building:
            self._bot("Index is rebuilding now. Please wait a moment and ask again after it finishes.")
            return

        if not self.kb.is_ready():
            self._bot("Please click “Rebuild Index” first so I can read the scanned guideline PDFs.")
            return

        ans = self.kb.answer(q)
        self._bot(ans)


# ---------------- RUN ----------------
def run_app():
    root = tk.Tk()
    RMCAApp(root)
    root.mainloop()


if __name__ == "__main__":
    run_app()
