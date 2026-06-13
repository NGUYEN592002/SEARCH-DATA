import os
import sys
import shutil
import glob
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd

# ===========================
# COLORS & STYLE  (ICAD V10.5 palette)
# ===========================
BG          = "#1e1e2e"
SEC_BG      = "#181828"
SEC_BD      = "#2d2d4e"
BAR_BG      = "#13131f"
TITLE_BG    = "#0f3460"
SBAR_BG     = "#0d0d1a"
INPUT_BG    = "#0d1526"
LBL_FG      = "#7dd3fc"
TEXT_MAIN   = "#cdd6f4"
TEXT_SUB    = "#6b8aaa"
ACCENT      = "#0ea5e9"
ACCENT_HOV  = "#38bdf8"
SUCCESS     = "#4ade80"
WARNING     = "#facc15"
ERROR_COL   = "#f87171"
BORDER      = "#2d4a70"

FONT_TITLE  = ("Times New Roman", 15, "bold")
FONT_LBL    = ("Times New Roman", 12, "normal")
FONT_BTN    = ("Times New Roman", 12, "bold")
FONT_MON    = ("Times New Roman", 12, "normal")
FONT_MON_SM = ("Times New Roman", 11, "normal")
FONT_HDR    = ("Times New Roman", 12, "bold")   # section headings

# ── Icon path (next to this script or EXE) ───────────────────────────────────
if getattr(sys, "frozen", False):
    _BASE = os.path.dirname(sys.executable)
else:
    _BASE = os.path.dirname(os.path.abspath(__file__))

_ICON_ICO = os.path.join(_BASE, "icon.ico")
_ICON_PNG = os.path.join(_BASE, "icon.png")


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
# GUI  —  ICAD V10.5 style
# ===========================
class SearchApp(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("🔍 SEARCH DATA")
        self.resizable(True, True)
        self.configure(bg=BG)
        self.overrideredirect(True)          # ẩn title bar Windows
        self.attributes("-topmost", False)

        # Drag support
        self._drag_x = 0
        self._drag_y = 0

        # Running flag
        self._running = False

        # Fix taskbar presence after window is realized
        self.after(100, self._fix_taskbar_presence)

        self._build_titlebar()
        self._build_body()
        self._build_statusbar()

        self._center_window()
        self.protocol("WM_DELETE_WINDOW", self._on_closing)

    # ── Taskbar fix (same as ICAD V10.5) ─────────────────────────────────────
    def _fix_taskbar_presence(self):
        try:
            import ctypes
            GWL_EXSTYLE      = -20
            WS_EX_APPWINDOW  = 0x00040000
            WS_EX_TOOLWINDOW = 0x00000080

            hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
            if not hwnd:
                hwnd = self.winfo_id()

            style = ctypes.windll.user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            style = (style & ~WS_EX_TOOLWINDOW) | WS_EX_APPWINDOW
            ctypes.windll.user32.SetWindowLongW(hwnd, GWL_EXSTYLE, style)

            if os.path.exists(_ICON_ICO):
                self.iconbitmap(_ICON_ICO)

            self.withdraw()
            self.after(50, self.deiconify)
        except Exception as _e:
            print(f"  [DBG] _fix_taskbar_presence error: {type(_e).__name__}: {_e}",
                  file=sys.stderr)

    def _win32_minimize(self):
        """Minimize window via Win32 API (required when overrideredirect=True)."""
        try:
            import ctypes
            SW_MINIMIZE = 6
            hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
            if not hwnd:
                hwnd = self.winfo_id()
            ctypes.windll.user32.ShowWindow(hwnd, SW_MINIMIZE)
        except Exception:
            self.withdraw()

    def _win32_toggle_maximize(self):
        """Toggle maximize / restore via Win32 API."""
        try:
            import ctypes
            SW_MAXIMIZE = 3
            SW_RESTORE  = 9
            hwnd = ctypes.windll.user32.GetParent(self.winfo_id())
            if not hwnd:
                hwnd = self.winfo_id()
            # IsZoomed returns non-zero when window is maximized
            if ctypes.windll.user32.IsZoomed(hwnd):
                ctypes.windll.user32.ShowWindow(hwnd, SW_RESTORE)
            else:
                ctypes.windll.user32.ShowWindow(hwnd, SW_MAXIMIZE)
        except Exception as _e:
            print(f'  [DBG] toggle_maximize error: {_e}', file=sys.stderr)

    # ── Title bar ─────────────────────────────────────────────────────────────
    def _build_titlebar(self):
        bar = tk.Frame(self, bg=TITLE_BG, height=54)
        bar.pack(fill="x")
        bar.pack_propagate(False)

        # macOS-style window buttons (right side)
        btn_frame = tk.Frame(bar, bg=TITLE_BG)
        btn_frame.pack(side="right", padx=(6, 10), anchor="center")

        for color, hover_color, cmd, symbol in [
            ("#28c840", "#1faa35", self._win32_toggle_maximize, "⛶"),
            ("#febc2e", "#ff9500", self._win32_minimize,        "—"),
            ("#ff5f57", "#ff3b30", self._on_closing,            "✕"),
        ]:
            cv = tk.Canvas(btn_frame, width=18, height=18,
                           bg=TITLE_BG, highlightthickness=0, cursor="hand2")
            cv.pack(side="left", padx=4)
            dot = cv.create_oval(1, 1, 17, 17, fill=color, outline="")
            lbl = cv.create_text(9, 9, text="", fill="#4a0000",
                                 font=("Arial", 10, "bold"))

            def _enter(e, c=cv, t=lbl, s=symbol, h=hover_color, d=dot):
                c.itemconfig(t, text=s); c.itemconfig(d, fill=h)
            def _leave(e, c=cv, t=lbl, orig=color, d=dot):
                c.itemconfig(t, text=""); c.itemconfig(d, fill=orig)

            cv.bind("<Enter>",    _enter)
            cv.bind("<Leave>",    _leave)
            cv.bind("<Button-1>", lambda e, c=cmd: c())

        # Title icon (icon.png, 18×18)
        self._title_icon = None
        if os.path.exists(_ICON_PNG):
            try:
                from PIL import Image, ImageTk
                _img = Image.open(_ICON_PNG).resize((18, 18), Image.LANCZOS)
                self._title_icon = ImageTk.PhotoImage(_img)
            except Exception:
                try:
                    _raw = tk.PhotoImage(file=_ICON_PNG)
                    _s   = max(1, _raw.width() // 18)
                    self._title_icon = _raw.subsample(_s, _s)
                except Exception:
                    self._title_icon = None

        if self._title_icon:
            _ico_lbl = tk.Label(bar, image=self._title_icon, bg=TITLE_BG, cursor="fleur")
            _ico_lbl.pack(side="left", padx=(8, 0))
            _ico_lbl.bind("<ButtonPress-1>", self._drag_start)
            _ico_lbl.bind("<B1-Motion>",     self._drag_move)

        title = tk.Label(
            bar, text="🔍 SEARCH DATA",
            bg=TITLE_BG, fg="#e0f0ff",
            font=FONT_TITLE
        )
        title.pack(side="left", padx=(4 if self._title_icon else 10, 4))

        for widget in (bar, title):
            widget.bind("<ButtonPress-1>", self._drag_start)
            widget.bind("<B1-Motion>",     self._drag_move)

    def _drag_start(self, event):
        self._drag_x = event.x_root - self.winfo_x()
        self._drag_y = event.y_root - self.winfo_y()

    def _drag_move(self, event):
        self.geometry(f"+{event.x_root - self._drag_x}+{event.y_root - self._drag_y}")

    # ── Main body ─────────────────────────────────────────────────────────────
    def _build_body(self):
        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True)

        # ── SETTINGS PANEL ────────────────────────────────────────────────────
        pnl = tk.LabelFrame(
            body, text="  設定  /  SETTINGS",
            bg=SEC_BG, fg=LBL_FG,
            bd=1, relief="solid",
            highlightbackground=SEC_BD,
            font=FONT_HDR,
            padx=10, pady=8
        )
        pnl.pack(fill="x", padx=8, pady=(6, 4))

        inner = tk.Frame(pnl, bg=SEC_BG)
        inner.pack(fill="x")

        # ROOT_DIR row
        self._root_var = tk.StringVar(value=r"Y:\\")
        self._make_dir_row(inner, "📡  Server  (ROOT_DIR)", self._root_var, 0, self._browse_root)

        # DATA_DIR row
        self._data_var = tk.StringVar(value=r"C:\NGUYENHAI")
        self._make_dir_row(inner, "📁  Data    (DATA_DIR)", self._data_var, 1, self._browse_data)

        inner.columnconfigure(1, weight=1)

        # ── FILE TYPE SECTION ─────────────────────────────────────────────────
        ext_pnl = tk.LabelFrame(
            body, text="  ファイル種類  /  FILE TYPES",
            bg=SEC_BG, fg=LBL_FG,
            bd=1, relief="solid",
            highlightbackground=SEC_BD,
            font=FONT_HDR,
            padx=10, pady=6
        )
        ext_pnl.pack(fill="x", padx=8, pady=4)

        ext_inner = tk.Frame(ext_pnl, bg=SEC_BG)
        ext_inner.pack(fill="x")

        self._icd_var = tk.BooleanVar(value=True)
        self._mx2_var = tk.BooleanVar(value=True)
        self._dxf_var = tk.BooleanVar(value=True)
        self._dwg_var = tk.BooleanVar(value=True)

        chk_row = tk.Frame(ext_inner, bg=SEC_BG)
        chk_row.pack(anchor="w")

        _chk_cfg = dict(
            bg=SEC_BG, fg=TEXT_MAIN,
            activebackground=SEC_BG, activeforeground=LBL_FG,
            selectcolor=INPUT_BG,
            font=FONT_LBL, anchor="w", bd=0
        )
        tk.Checkbutton(chk_row, text=".icd  ★", variable=self._icd_var, **_chk_cfg).pack(side="left", padx=(0, 16))
        tk.Checkbutton(chk_row, text=".mx2",    variable=self._mx2_var, **_chk_cfg).pack(side="left", padx=(0, 16))
        tk.Checkbutton(chk_row, text=".dxf",    variable=self._dxf_var, **_chk_cfg).pack(side="left", padx=(0, 16))
        tk.Checkbutton(chk_row, text=".dwg",    variable=self._dwg_var, **_chk_cfg).pack(side="left")

        tk.Label(
            ext_inner, text="★ .icd is always prioritized when selected",
            font=("Consolas", 11, "italic"), bg=SEC_BG, fg=TEXT_SUB
        ).pack(anchor="w", pady=(2, 0))

        # ── TOOLBAR (RUN button) ───────────────────────────────────────────────
        bar = tk.Frame(self, bg=BAR_BG, padx=8, pady=4)
        bar.pack(fill="x")

        self._run_btn = tk.Button(
            bar, text="▶  START SEARCH",
            bg=ACCENT, fg="#ffffff",
            activebackground=ACCENT_HOV, activeforeground="#ffffff",
            font=FONT_BTN, relief="flat",
            padx=10, pady=3, cursor="hand2",
            command=self._start_search
        )
        self._run_btn.pack(side="left")

        self._clear_btn = tk.Button(
            bar, text="🗑  Clear",
            bg=SEC_BG, fg=TEXT_SUB,
            activebackground=INPUT_BG, activeforeground=TEXT_MAIN,
            font=FONT_BTN, relief="flat",
            padx=8, pady=3, cursor="hand2",
            command=self._clear_log
        )
        self._clear_btn.pack(side="left", padx=(6, 0))

        # ── PROGRESS BAR ──────────────────────────────────────────────────────
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Search.Horizontal.TProgressbar",
            troughcolor=SEC_BG, background=ACCENT,
            thickness=3, borderwidth=0
        )
        style.configure(
            "TCombobox",
            fieldbackground=INPUT_BG, background=INPUT_BG,
            foreground="#e8f4ff", selectbackground=INPUT_BG,
            selectforeground="#e8f4ff", bordercolor=BORDER,
            arrowcolor="#7ab8e0"
        )
        style.map(
            "TCombobox",
            foreground=[("readonly", "#e8f4ff"), ("disabled", TEXT_SUB)],
            fieldbackground=[("readonly", INPUT_BG)],
            selectforeground=[("readonly", "#e8f4ff")],
            selectbackground=[("readonly", INPUT_BG)]
        )

        self._progress = ttk.Progressbar(
            self, style="Search.Horizontal.TProgressbar",
            mode="indeterminate", length=200
        )
        self._progress.pack(fill="x", padx=0, pady=0)

        # ── LOG AREA ──────────────────────────────────────────────────────────
        log_header = tk.Frame(self, bg=BG, padx=8)
        log_header.pack(fill="x", pady=(4, 0))
        tk.Label(
            log_header, text="📋  Output Log",
            font=FONT_HDR,
            bg=BG, fg=LBL_FG
        ).pack(side="left")

        self._log = scrolledtext.ScrolledText(
            self,
            font=FONT_MON,
            bg=SEC_BG, fg=TEXT_MAIN,
            insertbackground=TEXT_MAIN,
            selectbackground=ACCENT,
            bd=0, relief="flat",
            padx=10, pady=8,
            state="disabled",
            wrap="word"
        )
        self._log.pack(fill="both", expand=True, padx=8, pady=(2, 0))

        # Log color tags
        self._log.tag_config("info",  foreground=TEXT_MAIN)
        self._log.tag_config("ok",    foreground=SUCCESS)
        self._log.tag_config("warn",  foreground=WARNING)
        self._log.tag_config("error", foreground=ERROR_COL)

        # Resize grip
        grip_bar = tk.Frame(self, bg=BG, height=6, cursor="sizing")
        grip_bar.pack(fill="x", side="bottom")
        grip_bar.bind("<ButtonPress-1>",   self._resize_start)
        grip_bar.bind("<B1-Motion>",       self._resize_move)

    # ── Status bar ────────────────────────────────────────────────────────────
    def _build_statusbar(self):
        bar = tk.Frame(self, bg=SBAR_BG, padx=10, pady=3)
        bar.pack(fill="x", side="bottom")

        # Status dot
        self.dot_canvas = tk.Canvas(bar, width=8, height=8,
                                    bg=SBAR_BG, highlightthickness=0)
        self._dot_id = self.dot_canvas.create_oval(1, 1, 7, 7,
                                                   fill=SUCCESS, outline="")
        self.dot_canvas.pack(side="left", padx=(0, 6))

        # Status label
        self._status_var = tk.StringVar(value="READY")
        self.status_lbl = tk.Label(
            bar, textvariable=self._status_var,
            bg=SBAR_BG, fg=TEXT_SUB,
            font=FONT_MON_SM, anchor="w"
        )
        self.status_lbl.pack(side="left")

        # Branding
        tk.Label(
            bar, text="NGUYENHAI",
            bg=SBAR_BG, fg="#2a4a6a",
            font=("Consolas", 7, "italic")
        ).pack(side="right")

    def _set_status(self, msg: str, dot_color: str = SUCCESS):
        self.dot_canvas.itemconfig(self._dot_id, fill=dot_color)
        self._status_var.set(msg)

    # ── Helper: dir row with browse button ────────────────────────────────────
    def _make_dir_row(self, parent, label, var, row, cmd):
        tk.Label(
            parent, text=label,
            font=FONT_LBL, bg=SEC_BG, fg=TEXT_SUB
        ).grid(row=row, column=0, sticky="w", pady=4, padx=(0, 8))

        entry = tk.Entry(
            parent, textvariable=var,
            font=FONT_MON,
            bg=INPUT_BG, fg=TEXT_MAIN,
            insertbackground=TEXT_MAIN,
            relief="flat", bd=0,
            highlightbackground=BORDER, highlightthickness=1
        )
        entry.grid(row=row, column=1, sticky="ew", ipady=4)

        tk.Button(
            parent, text="…",
            font=FONT_LBL,
            bg=ACCENT, fg="white",
            activebackground=ACCENT_HOV,
            bd=0, padx=8, pady=2, cursor="hand2",
            command=cmd
        ).grid(row=row, column=2, sticky="w", padx=(6, 0))

    # ── Browse callbacks ──────────────────────────────────────────────────────
    def _browse_root(self):
        d = filedialog.askdirectory(title="Select Server Folder (ROOT_DIR)")
        if d:
            self._root_var.set(d)

    def _browse_data(self):
        d = filedialog.askdirectory(title="Select Data Folder (DATA_DIR)")
        if d:
            self._data_var.set(d)

    # ── Log helpers ───────────────────────────────────────────────────────────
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
        self._set_status("READY", SUCCESS)

    # ── Search trigger ────────────────────────────────────────────────────────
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
        self._run_btn.configure(state="disabled", bg="#475569", cursor="",
                                text="⏳  Running...")
        self._set_status("RUNNING ...", WARNING)
        self._progress.start(10)

        def done(success):
            self._running = False
            self._progress.stop()
            self.after(0, lambda: self._run_btn.configure(
                state="normal", bg=ACCENT, cursor="hand2",
                text="▶  START SEARCH"
            ))
            if success:
                self.after(0, lambda: self._set_status("DONE  ✅", SUCCESS))
            else:
                self.after(0, lambda: self._set_status("ERROR  ❌  See log below.", ERROR_COL))

        t = threading.Thread(
            target=run_search,
            args=(root_dir, data_dir, exts, priority_ext, self._log_msg, done),
            daemon=True
        )
        t.start()

    # ── Window helpers ────────────────────────────────────────────────────────
    def _center_window(self):
        self.update_idletasks()
        w = max(self.winfo_width(), 760)
        h = max(self.winfo_height(), 620)
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        x  = (sw - w) // 2
        y  = (sh - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _on_closing(self):
        self.destroy()

    # ── Resize grip ───────────────────────────────────────────────────────────
    def _resize_start(self, event):
        self._rs_start_y = event.y_root
        self._rs_start_h = self.winfo_height()

    def _resize_move(self, event):
        delta = event.y_root - self._rs_start_y
        new_h = max(480, self._rs_start_h + delta)
        self.geometry(f"{self.winfo_width()}x{new_h}")


# ===========================
# ENTRY POINT
# ===========================
if __name__ == "__main__":
    app = SearchApp()
    app.mainloop()
