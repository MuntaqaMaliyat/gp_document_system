import os
import tkinter as tk
from tkinter import filedialog
from tkinter import ttk
from pathlib import Path
from openpyxl import load_workbook
import textwrap

from gp_document_system.core.pipeline import process_letter_file


# ---------------- CONFIG ----------------
APP_NAME = "RMCA Database"
BOT_NAME = "Regulatory Expert"

GP_BLUE = "#0072BC"
GP_BG = "#F3F6FA"
CARD_BG = "white"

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


# ------------- UTIL (wrap long text) -------------
def wrap_text(value, width=60):
    if not value:
        return ""
    return "\n".join(textwrap.wrap(str(value), width))


# ---------------- MAIN APP ----------------
class RMCAApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(APP_NAME)
        self.root.state("zoomed")

        self._excel_last_mtime = None
        self.selected_files = []

        style = ttk.Style()
        style.theme_use("clam")

        # Treeview styling
        style.configure("Treeview",
                        font=("Segoe UI", 10),
                        rowheight=55,
                        borderwidth=1,
                        relief="solid")
        style.configure("Treeview.Heading",
                        font=("Segoe UI", 10, "bold"),
                        borderwidth=1,
                        relief="solid")

        # -------- NOTEBOOK (TABS) --------
        self.notebook = ttk.Notebook(root)
        self.notebook.pack(fill="both", expand=True)

        # TAB 1 — Uploading Files
        self.tab_upload = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_upload, text="Uploading Files")

        # TAB 2 — FAQ
        self.tab_faq = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_faq, text="FAQ")

        self._build_upload_ui()
        self._build_faq_ui()

        self.refresh_table(force=True)
        self._schedule_auto_refresh()

    # ---------------- TAB 1 UI (Uploading Files) ----------------
    def _build_upload_ui(self):
        # Header
        header = tk.Frame(self.tab_upload, bg=GP_BLUE, height=60)
        header.pack(fill="x")

        tk.Label(header,
                 text="Regulatory Archive",
                 bg=GP_BLUE, fg="white",
                 font=("Segoe UI", 16, "bold"),
                 padx=16, pady=14).pack(side="left")

        main = tk.Frame(self.tab_upload, bg=GP_BG)
        main.pack(fill="both", expand=True)

        # -------- TOP BAR (ONLY CENTERED BUTTON) --------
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

        self.status_label = tk.Label(main,
                                     text="Status: Ready.",
                                     bg=GP_BG,
                                     fg="black",
                                     font=("Segoe UI", 10))
        self.status_label.pack(pady=(4, 10))

        # -------- TABLE PANEL --------
        table_card = tk.Frame(main, bg=CARD_BG, bd=1, relief="solid")
        table_card.pack(fill="both", expand=True, padx=18, pady=(0, 18))

        tk.Label(table_card,
                 text="Letters Database (Live View from Excel)",
                 bg=CARD_BG,
                 fg=GP_BLUE,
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

        # Zebra rows
        self.tree.tag_configure("odd", background="#F7FBFF")
        self.tree.tag_configure("even", background="white")

        self.tree.bind("<Double-1>", self.on_row_double_click)
        self._row_link_map = {}

    # ---------------- TAB 2 UI (FAQ) ----------------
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

        chat_card = tk.Frame(main, bg=CARD_BG, bd=1, relief="solid")
        chat_card.pack(fill="both", expand=True, padx=18, pady=18)

        tk.Label(chat_card,
                 text=f"{BOT_NAME} (FAQ Chat)",
                 bg=CARD_BG,
                 fg=GP_BLUE,
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=12, pady=10)

        self.chat_text = tk.Text(chat_card,
                                 wrap="word",
                                 state="disabled",
                                 font=("Segoe UI", 11),
                                 bg="white")
        self.chat_text.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        self._chat_bot(f"Hello! I am {BOT_NAME}. Ask your regulatory guideline questions here.")

    # ---------------- CORE LOGIC ----------------
    def _set_status(self, msg, color="black"):
        self.status_label.config(text=msg, fg=color)
        self.root.update_idletasks()

    # -------- DUPLICATE CHECK (by filename) --------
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
            val = ws.cell(row=r, column=col).value
            if val:
                names.add(Path(val).name.lower())

        return names

    def choose_files(self):
        filetypes = [
            ("PDF files", "*.pdf"),
            ("Image files", "*.png *.jpg *.jpeg *.tiff"),
            ("All files", "*.*")
        ]

        filepaths = filedialog.askopenfilenames(
            title="Select letters (Auto processing enabled)",
            filetypes=filetypes
        )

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
        ok_count = 0
        fail_count = 0

        for idx, f in enumerate(self.selected_files, start=1):
            self._set_status(f"Processing {idx}/{len(self.selected_files)}: {f.name}", GP_BLUE)

            result = process_letter_file(f)
            if result.get("ok"):
                ok_count += 1
            else:
                fail_count += 1

        self.selected_files = []
        self.refresh_table(force=True)
        self.show_success_popup(ok_count, fail_count)

    # ---------------- EXCEL TABLE ----------------
    def refresh_table(self, force=False):
        if not EXCEL_PATH.exists():
            return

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
                    link_target = c.hyperlink.target if c.hyperlink else c.value
                else:
                    values.append(wrap_text(c.value, 60))

            tag = "even" if row_num % 2 == 0 else "odd"
            item_id = self.tree.insert("", "end", values=values, tags=(tag,))
            self._row_link_map[item_id] = link_target

        self._set_status("Status: Table updated successfully.", "green")

    def _schedule_auto_refresh(self):
        self.refresh_table(force=False)
        self.root.after(3000, self._schedule_auto_refresh)

    # ---------------- OPEN FILE ----------------
    def on_row_double_click(self, event):
        item_id = self.tree.focus()
        if not item_id:
            return

        link = self._row_link_map.get(item_id)

        if not link:
            self._set_status("Status: No file path found for this row.", "red")
            return

        if not os.path.exists(link):
            self._set_status("Status: Original file not found on disk.", "red")
            return

        os.startfile(link)

    # ---------------- POPUP ----------------
    def show_success_popup(self, ok, fail):
        popup = tk.Toplevel(self.root)
        popup.title("Processing Completed")
        popup.geometry("420x220")
        popup.resizable(False, False)
        popup.configure(bg="white")

        popup.transient(self.root)
        popup.grab_set()

        header = tk.Frame(popup, bg=GP_BLUE, height=50)
        header.pack(fill="x")

        tk.Label(header, text=APP_NAME,
                 bg=GP_BLUE, fg="white",
                 font=("Segoe UI", 14, "bold"),
                 pady=12).pack()

        body = tk.Frame(popup, bg="white")
        body.pack(fill="both", expand=True, padx=20, pady=20)

        msg = f"Processing Completed!\n\nSuccessful Files: {ok}\nFailed Files: {fail}"

        tk.Label(body, text=msg,
                 bg="white",
                 fg="black",
                 font=("Segoe UI", 11),
                 justify="center").pack(pady=10)

        tk.Button(body, text="OK", width=12,
                  bg=GP_BLUE, fg="white",
                  font=("Segoe UI", 10, "bold"),
                  command=popup.destroy).pack(pady=12)

    # ---------------- CHAT HELPERS ----------------
    def _chat_append(self, sender, msg, tag):
        self.chat_text.config(state="normal")
        self.chat_text.insert("end", f"{sender}: {msg}\n\n")
        self.chat_text.config(state="disabled")
        self.chat_text.see("end")

    def _chat_bot(self, msg):
        self._chat_append(BOT_NAME, msg, "bot")


# ---------------- RUN ----------------
def run_app():
    root = tk.Tk()
    RMCAApp(root)
    root.mainloop()


if __name__ == "__main__":
    run_app()
