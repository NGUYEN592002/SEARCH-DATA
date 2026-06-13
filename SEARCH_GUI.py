import os
import shutil
import glob
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd

# ===========================
# COLORS & STYLE
# ===========================
BG_DARK      = "#1e1e2e"
BG_PANEL     = "#2a2a3e"
BG_INPUT     = "#313145"
ACCENT       = "#7c6af7"
ACCENT_HOVER = "#9b8cff"
SUCCESS      = "#50fa7b"
WARNING      = "#ffb86c"
ERROR_COL    = "#ff5555"
TEXT_MAIN    = "#cdd6f4"
TEXT_SUB     = "#6c7086"
BORDER       = "#45475a"

# ===========================
# FIND 図番 COLUMN IN EXCEL
# ===========================
def find_zubango_column_in_sheet(file_path, sheet_name):
    """
    Scan a specific sheet for a column whose header contains '図番'.
    Tries header rows 0-4 to handle merged/offset headers.
    Returns (col_index, header_row) or (None, None) if not found.
    """
    try:
        for header_row in range(0, 5):
            df_head = pd.read_excel(
                file_path, sheet_name=sheet_name,
                header=header_row, nrows=1
            )
            for col_idx, col_name in enumerate(df_head.columns):
                if "図番" in str(col_name):
                    return col_idx, header_row
    except Exception:
        pass
    return None, None


def get_drawing_codes_from_excels(directory, log_callback):
    """
    Read all Excel files in the directory.
    For each file, iterate every sheet and auto-detect the '図番' column.
    Returns a nested dict:
        { excel_filename -> { sheet_name -> [drawing_codes] } }
    """
    excel_map = {}
    excel_files = [
        f for f in glob.glob(os.path.join(directory, "*.xlsx"))
        if not os.path.basename(f).startswith("~$")
    ]

    if not excel_files:
        log_callback("[!] No .xlsx files found in DATA_DIR.", "warn")
        return excel_map

    for file_path in excel_files:
        filename = os.path.basename(file_path)
        log_callback(f"--- Reading: {filename}", "info")

        try:
            xl = pd.ExcelFile(file_path)
            sheet_names = xl.sheet_names
        except Exception as e:
            log_callback(f"  [!] Cannot open {filename}: {e}", "error")
            continue

        log_callback(f"  Sheets found: {', '.join(sheet_names)}", "info")
        sheet_map = {}

        for sheet in sheet_names:
            col_idx, header_row = find_zubango_column_in_sheet(file_path, sheet)

            if col_idx is None:
                log_callback(f"  [!] Sheet '{sheet}': column '図番' not found — Skipped.", "warn")
                continue

            try:
                df = pd.read_excel(
                    file_path, sheet_name=sheet,
                    header=header_row, usecols=[col_idx]
                )
                codes = df.iloc[:, 0].dropna().astype(str).str.strip()
                codes = codes[codes != ""].unique().tolist()
                if codes:
                    sheet_map[sheet] = codes
                    log_callback(
                        f"  ✓ Sheet '{sheet}': '図番' at col {col_idx} | {len(codes)} codes.", "ok"
                    )
                else:
                    log_callback(f"  - Sheet '{sheet}': no codes found.", "warn")
            except Exception as e:
                log_callback(f"  [!] Error reading sheet '{sheet}' in {filename}: {e}", "error")

        if sheet_map:
            excel_map[filename] = sheet_map
        else:
            log_callback(f"  [!] No valid sheets in {filename} — Skipped.", "warn")

    return excel_map


# ===========================
# SERVER SCAN HELPERS (fast)
# ===========================
def _build_code_index(all_target_codes):
    """
    Build a dict: { code_length -> frozenset_of_codes }
    Allows O(1) lookup per filename instead of O(N) linear scan.
    """
    idx = defaultdict(set)
    for code in all_target_codes:
        idx[len(code)].add(code)
    # Sort lengths descending so longer (more specific) codes are tried first
    return dict(sorted(idx.items(), key=lambda x: x[0], reverse=True))


def _scan_subtree(subtree_root, exts_set, priority_ext, code_index):
    """
    Walk one directory subtree.
    Returns (pri_files, other_files, scanned_count).
      pri_files   : { code -> (path, mtime) } — priority extension
      other_files : { code -> (path, mtime) } — best fallback extension
    """
    pri   = {}
    other = {}
    n     = 0
    for dirpath, _dirs, files in os.walk(subtree_root):
        for fname in files:
            stem, raw_ext = os.path.splitext(fname)
            ext = raw_ext.lower()
            if ext not in exts_set:
                continue
            n += 1
            # Try each code-length bucket (longest first = most specific)
            matched = None
            for length, codes_set in code_index.items():
                pfx = stem[:length]
                if pfx in codes_set:
                    matched = pfx
                    break
            if matched is None:
                continue
            fpath = os.path.join(dirpath, fname)
            try:
                mtime = os.path.getmtime(fpath)
            except OSError:
                continue
            if ext == priority_ext:
                if matched not in pri or mtime > pri[matched][1]:
                    pri[matched] = (fpath, mtime)
            else:
                if matched not in other or mtime > other[matched][1]:
                    other[matched] = (fpath, mtime)
    return pri, other, n


# ===========================
# MAIN LOGIC (BACKGROUND THREAD)
# ===========================
def run_search(root_dir, data_dir, exts, priority_ext, log_callback, done_callback):
    """
    priority_ext : extension string that gets first pick (e.g. '.icd').
                   For any code that has a priority_ext file, that file is used.
                   Other extensions are only used as fallback.
    """
    try:
        log_callback("=" * 55, "info")
        log_callback("▶  SEARCH & COPY PROCESS STARTED", "ok")
        log_callback("=" * 55, "info")

        # --- STEP 1: Read Excel (all sheets) ---
        log_callback("\n[STEP 1] Reading drawing codes from Excel files (all sheets)...", "info")
        excel_map = get_drawing_codes_from_excels(data_dir, log_callback)
        # excel_map = { excel_filename -> { sheet_name -> [codes] } }

        if not excel_map:
            log_callback("[!] No drawing codes available to search.", "error")
            done_callback(False)
            return

        all_target_codes = set()
        for sheet_map in excel_map.values():
            for codes in sheet_map.values():
                all_target_codes.update(codes)
        log_callback(f"\n>> Total unique drawing codes: {len(all_target_codes)}", "ok")

        # --- STEP 2: Scan Server — parallel + O(1) index lookup ---
        log_callback(f"\n[STEP 2] Scanning server: {root_dir}", "info")
        pri_label   = priority_ext if priority_ext in exts else "(none)"
        other_exts  = [e for e in exts if e != priority_ext]
        log_callback(f"   Priority type : {pri_label}", "info")
        log_callback(f"   Fallback types: {', '.join(other_exts) if other_exts else '(none)'}", "info")

        if not os.path.exists(root_dir):
            log_callback(f"[!] Cannot access server: {root_dir}", "error")
            done_callback(False)
            return

        # Build O(1) lookup index
        code_index = _build_code_index(all_target_codes)
        exts_set   = frozenset(exts)

        # Collect top-level entries to parallelize across
        try:
            top_entries = [
                os.path.join(root_dir, e)
                for e in os.listdir(root_dir)
            ]
        except Exception as e:
            log_callback(f"[!] Cannot list root dir: {e}", "error")
            top_entries = [root_dir]

        if not top_entries:
            top_entries = [root_dir]

        pri_files   = {}  # code -> (path, mtime)  — priority ext
        other_files = {}  # code -> (path, mtime)  — best fallback
        total_scanned = 0
        n_workers = min(8, len(top_entries))
        log_callback(f"   Parallel workers: {n_workers} | Subtrees: {len(top_entries)}", "info")

        with ThreadPoolExecutor(max_workers=n_workers) as pool:
            futures = {
                pool.submit(_scan_subtree, entry, exts_set, priority_ext, code_index): entry
                for entry in top_entries
            }
            for fut in as_completed(futures):
                entry_name = os.path.basename(futures[fut]) or root_dir
                try:
                    pri, other, n = fut.result()
                except Exception as e:
                    log_callback(f"  [!] Worker error in '{entry_name}': {e}", "error")
                    continue

                total_scanned += n

                # Merge priority results
                for code, (path, mtime) in pri.items():
                    if code not in pri_files or mtime > pri_files[code][1]:
                        pri_files[code] = (path, mtime)

                # Merge fallback results
                for code, (path, mtime) in other.items():
                    if code not in other_files or mtime > other_files[code][1]:
                        other_files[code] = (path, mtime)

                log_callback(
                    f"  ✓ [{entry_name}]  {n} files scanned", "info"
                )

        # Final merge: priority wins, fallback only for unmatched codes
        latest_files = {}
        for code in all_target_codes:
            if code in pri_files:
                latest_files[code] = pri_files[code]
            elif code in other_files:
                latest_files[code] = other_files[code]

        log_callback(
            f"\n>> Scan complete: {total_scanned:,} files checked | "
            f"Priority: {len(pri_files)} | Fallback: {len(other_files)} | "
            f"Total matched: {len(latest_files)} codes.", "ok"
        )

        # --- STEP 3: Copy files (per sheet → per folder) ---
        log_callback("\n[STEP 3] Sorting and copying files by sheet...", "info")

        total_copied = 0
        total_failed = 0

        for excel_name, sheet_map in excel_map.items():
            excel_folder = os.path.splitext(excel_name)[0]
            log_callback(f"\n[EXCEL] {excel_name}", "info")

            for sheet_name, codes in sheet_map.items():
                # Create one subfolder per sheet name
                dest_folder = os.path.join(data_dir, excel_folder, sheet_name)
                os.makedirs(dest_folder, exist_ok=True)

                log_callback(f"  [SHEET → FOLDER] {excel_folder}/{sheet_name}", "info")
                count = 0
                for code in codes:
                    if code in latest_files:
                        src_path = latest_files[code][0]
                        dst_path = os.path.join(dest_folder, os.path.basename(src_path))
                        try:
                            shutil.copy2(src_path, dst_path)
                            log_callback(f"    ✓ {code}  →  {os.path.basename(src_path)}", "ok")
                            count += 1
                            total_copied += 1
                        except Exception as e:
                            log_callback(f"    ✗ Copy error [{code}]: {e}", "error")
                            total_failed += 1
                    else:
                        log_callback(f"    - Not found: {code}", "warn")

                log_callback(f"  ══ '{sheet_name}': {count}/{len(codes)} files copied", "info")

        log_callback("\n" + "=" * 55, "info")
        log_callback(f"✅ COMPLETED  |  Copied: {total_copied}  |  Failed: {total_failed}", "ok")
        log_callback("=" * 55, "info")
        done_callback(True)

    except Exception as e:
        log_callback(f"\n[!!] Critical error: {e}", "error")
        done_callback(False)


# ===========================
# GUI
# ===========================
class SearchApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SEARCH DATA")
        self.geometry("820x680")
        self.minsize(700, 560)
        self.configure(bg=BG_DARK)
        self._running = False
        self._build_ui()
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    # --------------------------------------------------
    def _build_ui(self):
        # ── HEADER ──
        hdr = tk.Frame(self, bg=BG_DARK)
        hdr.pack(fill="x", padx=24, pady=(20, 0))

        tk.Label(
            hdr, text="🔍  SEARCH DATA",
            font=("Segoe UI", 20, "bold"),
            bg=BG_DARK, fg=ACCENT
        ).pack(side="left")

        tk.Label(
            hdr, text="NGUYENHAI",
            font=("Segoe UI", 10),
            bg=BG_DARK, fg=TEXT_SUB
        ).pack(side="right", anchor="s", pady=4)

        ttk.Separator(self).pack(fill="x", padx=24, pady=12)

        # ── PANEL SETTINGS ──
        panel = tk.Frame(self, bg=BG_PANEL, bd=0, relief="flat",
                         highlightbackground=BORDER, highlightthickness=1)
        panel.pack(fill="x", padx=24, pady=0)

        inner = tk.Frame(panel, bg=BG_PANEL)
        inner.pack(fill="x", padx=20, pady=16)

        # ROOT_DIR
        self._root_var = tk.StringVar(value=r"Y:\\")
        self._make_dir_row(inner, "📡  Server (ROOT_DIR)", self._root_var, 0, self._browse_root)

        # DATA_DIR
        self._data_var = tk.StringVar(
            value=r"C:\Users\457\Desktop\NGUYEN\HAI_ANTIGRAVITY\DATA"
        )
        self._make_dir_row(inner, "📁  Data Folder (DATA_DIR)", self._data_var, 1, self._browse_data)

        # SEPARATOR
        sep_frame = tk.Frame(inner, bg=BG_PANEL)
        sep_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(10, 4))
        ttk.Separator(sep_frame).pack(fill="x")

        # EXT CHECKBOXES
        ext_label = tk.Label(
            inner, text="File types to search:",
            font=("Segoe UI", 10), bg=BG_PANEL, fg=TEXT_SUB
        )
        ext_label.grid(row=3, column=0, sticky="w", pady=6)

        ext_frame = tk.Frame(inner, bg=BG_PANEL)
        ext_frame.grid(row=3, column=1, columnspan=2, sticky="w", padx=(8, 0))

        self._icd_var = tk.BooleanVar(value=True)
        self._mx2_var = tk.BooleanVar(value=True)
        self._dxf_var = tk.BooleanVar(value=False)
        self._dwg_var = tk.BooleanVar(value=False)

        self._make_checkbox(ext_frame, ".icd  ★", self._icd_var)  # ★ = priority
        self._make_checkbox(ext_frame, ".mx2",    self._mx2_var)
        self._make_checkbox(ext_frame, ".dxf",    self._dxf_var)
        self._make_checkbox(ext_frame, ".dwg",    self._dwg_var)

        # Priority note
        tk.Label(
            inner, text="★ .icd is always prioritized when selected",
            font=("Segoe UI", 8, "italic"), bg=BG_PANEL, fg=TEXT_SUB
        ).grid(row=4, column=1, columnspan=2, sticky="w", padx=(8, 0), pady=(0, 4))

        inner.columnconfigure(1, weight=1)

        # ── RUN BUTTON ──
        btn_frame = tk.Frame(self, bg=BG_DARK)
        btn_frame.pack(fill="x", padx=24, pady=14)

        self._run_btn = tk.Button(
            btn_frame,
            text="▶  START SEARCH",
            font=("Segoe UI", 12, "bold"),
            bg=ACCENT, fg="white",
            activebackground=ACCENT_HOVER, activeforeground="white",
            bd=0, padx=28, pady=10, cursor="hand2",
            command=self._start_search
        )
        self._run_btn.pack(side="left")

        self._clear_btn = tk.Button(
            btn_frame,
            text="🗑  Clear Log",
            font=("Segoe UI", 10),
            bg=BG_PANEL, fg=TEXT_SUB,
            activebackground=BG_INPUT, activeforeground=TEXT_MAIN,
            bd=0, padx=16, pady=10, cursor="hand2",
            command=self._clear_log
        )
        self._clear_btn.pack(side="left", padx=10)

        # Status label
        self._status_var = tk.StringVar(value="Ready.")
        tk.Label(
            btn_frame, textvariable=self._status_var,
            font=("Segoe UI", 9), bg=BG_DARK, fg=TEXT_SUB
        ).pack(side="right", anchor="center")

        # ── PROGRESS BAR ──
        self._progress = ttk.Progressbar(self, mode="indeterminate", length=200)
        self._progress.pack(fill="x", padx=24, pady=(0, 8))

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "TProgressbar",
            troughcolor=BG_PANEL, background=ACCENT,
            thickness=4, borderwidth=0
        )

        # ── LOG AREA ──
        log_header = tk.Frame(self, bg=BG_DARK)
        log_header.pack(fill="x", padx=24)
        tk.Label(
            log_header, text="📋  Output Log",
            font=("Segoe UI", 10, "bold"),
            bg=BG_DARK, fg=TEXT_MAIN
        ).pack(side="left")

        self._log = scrolledtext.ScrolledText(
            self,
            font=("Consolas", 9),
            bg=BG_PANEL, fg=TEXT_MAIN,
            insertbackground=TEXT_MAIN,
            selectbackground=ACCENT,
            bd=0, relief="flat",
            padx=12, pady=10,
            state="disabled",
            wrap="word"
        )
        self._log.pack(fill="both", expand=True, padx=24, pady=(4, 20))

        # Log color tags
        self._log.tag_config("info",  foreground=TEXT_MAIN)
        self._log.tag_config("ok",    foreground=SUCCESS)
        self._log.tag_config("warn",  foreground=WARNING)
        self._log.tag_config("error", foreground=ERROR_COL)

    # --------------------------------------------------
    def _make_dir_row(self, parent, label, var, row, cmd):
        tk.Label(
            parent, text=label,
            font=("Segoe UI", 10), bg=BG_PANEL, fg=TEXT_SUB
        ).grid(row=row, column=0, sticky="w", pady=6, padx=(0, 12))

        entry = tk.Entry(
            parent, textvariable=var,
            font=("Consolas", 9),
            bg=BG_INPUT, fg=TEXT_MAIN,
            insertbackground=TEXT_MAIN,
            relief="flat", bd=0,
            highlightbackground=BORDER, highlightthickness=1
        )
        entry.grid(row=row, column=1, sticky="ew", ipady=6)

        tk.Button(
            parent, text="…",
            font=("Segoe UI", 10),
            bg=ACCENT, fg="white",
            activebackground=ACCENT_HOVER,
            bd=0, padx=10, pady=4, cursor="hand2",
            command=cmd
        ).grid(row=row, column=2, sticky="w", padx=(8, 0))

    def _make_checkbox(self, parent, text, var):
        cb = tk.Checkbutton(
            parent, text=text, variable=var,
            font=("Segoe UI", 10, "bold"),
            bg=BG_PANEL, fg=TEXT_MAIN,
            activebackground=BG_PANEL, activeforeground=ACCENT,
            selectcolor=BG_INPUT,
            bd=0, pady=0, padx=0
        )
        cb.pack(side="left", padx=(0, 20))

    # --------------------------------------------------
    def _browse_root(self):
        d = filedialog.askdirectory(title="Select Server Folder (ROOT_DIR)")
        if d:
            self._root_var.set(d)

    def _browse_data(self):
        d = filedialog.askdirectory(title="Select Data Folder (DATA_DIR)")
        if d:
            self._data_var.set(d)

    # --------------------------------------------------
    def _log_msg(self, msg, tag="info"):
        """Thread-safe log append."""
        def _write():
            self._log.configure(state="normal")
            self._log.insert("end", msg + "\n", tag)
            self._log.see("end")
            self._log.configure(state="disabled")
        self.after(0, _write)

    def _clear_log(self):
        self._log.configure(state="normal")
        self._log.delete("1.0", "end")
        self._log.configure(state="disabled")

    # --------------------------------------------------
    def _start_search(self):
        if self._running:
            return

        root_dir = self._root_var.get().strip()
        data_dir = self._data_var.get().strip()

        if not root_dir or not data_dir:
            messagebox.showwarning("Missing Information",
                                   "Please fill in both ROOT_DIR and DATA_DIR.")
            return

        exts = []
        if self._icd_var.get():
            exts.append(".icd")
        if self._mx2_var.get():
            exts.append(".mx2")
        if self._dxf_var.get():
            exts.append(".dxf")
        if self._dwg_var.get():
            exts.append(".dwg")

        if not exts:
            messagebox.showwarning("No File Type Selected",
                                   "Please select at least one file type (.icd, .mx2, .dxf or .dwg).")
            return

        # .icd is always the priority extension (if selected)
        priority_ext = ".icd" if ".icd" in exts else exts[0]

        self._running = True
        self._run_btn.configure(state="disabled", text="⏳  Running...")
        self._status_var.set("Processing, please wait...")
        self._progress.start(10)

        def done(success):
            self._running = False
            self._progress.stop()
            self.after(0, lambda: self._run_btn.configure(
                state="normal", text="▶  START SEARCH"
            ))
            if success:
                self.after(0, lambda: self._status_var.set("✅ Completed successfully!"))
            else:
                self.after(0, lambda: self._status_var.set("❌ Errors occurred. See log below."))

        t = threading.Thread(
            target=run_search,
            args=(root_dir, data_dir, exts, priority_ext, self._log_msg, done),
            daemon=True
        )
        t.start()


# ===========================
# ENTRY POINT
# ===========================
if __name__ == "__main__":
    app = SearchApp()
    app.mainloop()
