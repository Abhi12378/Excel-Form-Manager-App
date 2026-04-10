"""
Excel Form Manager - Auto-generate forms from Excel files
For non-IT users: Just import your Excel and fill forms!
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import datetime
import csv
from copy import copy
import json
import os
import re
import shutil
import tempfile
import threading
import time
from openpyxl.utils.cell import range_boundaries


# ─────────────────────────────────────────────
# COLOUR PALETTE
# ─────────────────────────────────────────────
C = {
    "bg":           "#F0F4F8",
    "sidebar":      "#1A2433",
    "sidebar_item": "#232F42",
    "header":       "#1E3A5F",
    "accent":       "#2563EB",
    "accent2":      "#10B981",
    "danger":       "#EF4444",
    "warn":         "#F59E0B",
    "white":        "#FFFFFF",
    "card":         "#FFFFFF",
    "border":       "#CBD5E1",
    "text":         "#1E293B",
    "muted":        "#64748B",
    "highlight":    "#EFF6FF",
    "tag_bg":       "#DBEAFE",
    "tag_fg":       "#1D4ED8",
    "input_bg":     "#F8FAFC",
    "form_input_bg": "#FFFFFF",
    "form_input_fg": "#111111",
    "label":        "#334155",
}

FONT_TITLE   = ("Segoe UI", 17, "bold")
FONT_HEAD    = ("Segoe UI", 12, "bold")
FONT_BODY    = ("Segoe UI", 11)
FONT_SMALL   = ("Segoe UI", 9)
FONT_BTN     = ("Segoe UI", 10, "bold")
FONT_MONO    = ("Consolas", 10)


class RoundedButton(tk.Canvas):
    """A polished rounded button widget."""
    def __init__(self, parent, text, command, bg=C["accent"], fg=C["white"],
                 width=130, height=36, radius=8, **kwargs):
        # Get parent background safely
        try:
            parent_bg = parent.cget("bg")
        except:
            parent_bg = C["white"]
        
        super().__init__(parent, width=width, height=height,
                         highlightthickness=0, bg=parent_bg, cursor="hand2")
        self._bg = bg
        self._fg = fg
        self._hover_bg = self._darken(bg)
        self._text = text
        self._command = command
        self._radius = radius
        self._width = width
        self._height = height
        self._draw(self._bg)
        self.bind("<Enter>",    lambda e: self._draw(self._hover_bg))
        self.bind("<Leave>",    lambda e: self._draw(self._bg))
        self.bind("<Button-1>", lambda e: command())

    def _darken(self, hex_color):
        r = int(hex_color[1:3], 16)
        g = int(hex_color[3:5], 16)
        b = int(hex_color[5:7], 16)
        factor = 0.82
        return "#{:02x}{:02x}{:02x}".format(int(r*factor), int(g*factor), int(b*factor))

    def _draw(self, color):
        self.delete("all")
        r, w, h = self._radius, self._width, self._height
        self.create_arc(0,     0,     r*2, r*2, start=90,  extent=90,  fill=color, outline=color)
        self.create_arc(w-r*2, 0,     w,   r*2, start=0,   extent=90,  fill=color, outline=color)
        self.create_arc(0,     h-r*2, r*2, h,   start=180, extent=90,  fill=color, outline=color)
        self.create_arc(w-r*2, h-r*2, w,   h,   start=270, extent=90,  fill=color, outline=color)
        self.create_rectangle(r, 0,   w-r, h,   fill=color, outline=color)
        self.create_rectangle(0, r,   w,   h-r, fill=color, outline=color)
        self.create_text(w//2, h//2, text=self._text, fill=self._fg,
                         font=FONT_BTN, anchor="center")


class StyledEntry(tk.Frame):
    """Entry with a left-icon and styled border."""
    def __init__(self, parent, placeholder="", icon="", **kwargs):
        bg = kwargs.pop("bg", C["card"])
        super().__init__(parent, bg=bg, highlightthickness=1,
                         highlightbackground=C["border"], highlightcolor=C["accent"])
        self._ph = placeholder
        self._active = False
        if icon:
            tk.Label(self, text=icon, bg=bg, fg=C["muted"],
                     font=("Segoe UI", 12)).pack(side=tk.LEFT, padx=(8, 2))
        self.var = tk.StringVar()
        self.entry = tk.Entry(self, textvariable=self.var, bg=bg,
                              fg=C["muted"], font=FONT_BODY, relief=tk.FLAT,
                              insertbackground=C["text"], bd=0)
        self.entry.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, ipady=6, padx=4)
        if placeholder:
            self.entry.insert(0, placeholder)
        self.entry.bind("<FocusIn>",  self._on_focus)
        self.entry.bind("<FocusOut>", self._on_blur)

    def _on_focus(self, _=None):
        self.config(highlightbackground=C["accent"])
        if self.entry.get() == self._ph:
            self.entry.delete(0, tk.END)
            self.entry.config(fg=C["text"])

    def _on_blur(self, _=None):
        self.config(highlightbackground=C["border"])
        if not self.entry.get():
            self.entry.insert(0, self._ph)
            self.entry.config(fg=C["muted"])

    def get(self):
        val = self.var.get()
        return "" if val == self._ph else val

    def set(self, val):
        self.entry.config(fg=C["text"])
        self.var.set(val)

    def delete(self, a, b):
        self.entry.delete(a, b)
        self.entry.config(fg=C["muted"])

    def insert(self, pos, val):
        self.entry.insert(pos, val)
        if val:
            self.entry.config(fg=C["text"])


class ExcelFormApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Excel Form Manager")
        self.root.geometry("1280x760")
        self.root.minsize(900, 600)
        self.root.configure(bg=C["bg"])
        try:
            self.root.iconbitmap(default="")
        except Exception:
            pass

        # ── State ──
        self.excel_path    = None
        self.workbook      = None
        self.current_sheet = None
        self.header_row    = 1
        self.data_start_row = 2
        self.headers       = []
        self.col_types     = {}        # inferred per-column type
        self.records       = []        # list[dict]
        self.record_rows   = []        # Excel row number for each record in self.records
        self.unique_headers = []       # columns with unique non-empty values
        self.custom_col_types = {}     # user-selected form type for added columns
        self.added_column_data_types = {}  # user-selected excel data type for added columns
        self.added_columns = set()     # names of columns added from this app session
        self.schema_rules = {}         # per-column validation/type rules from schema file
        self.filtered_idx  = []        # indices into self.records shown in list
        self.selected_row  = None
        self.form_widgets  = {}
        self.display_header = None
        self.last_modified = None
        self.watching      = False
        self.is_new        = False
        self.form_dirty    = False
        self.max_list_items = 3000
        self.allow_duplicate_ids = tk.BooleanVar(value=False)

        self._build_ui()
        self._start_watcher()

    # ══════════════════════════════════════════
    # UI CONSTRUCTION
    # ══════════════════════════════════════════

    def _build_ui(self):
        # ── Left sidebar ──
        self.sidebar = tk.Frame(self.root, bg=C["sidebar"], width=260)
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar.pack_propagate(False)

        # Logo / App name
        logo_frame = tk.Frame(self.sidebar, bg=C["sidebar"])
        logo_frame.pack(fill=tk.X, padx=18, pady=(22, 10))
        tk.Label(logo_frame, text="📋", bg=C["sidebar"], fg=C["white"],
                 font=("Segoe UI", 26)).pack(side=tk.LEFT)
        name_frame = tk.Frame(logo_frame, bg=C["sidebar"])
        name_frame.pack(side=tk.LEFT, padx=10)
        tk.Label(name_frame, text="Excel Forms", bg=C["sidebar"], fg=C["white"],
                 font=("Segoe UI", 14, "bold")).pack(anchor="w")
        tk.Label(name_frame, text="Smart Data Manager", bg=C["sidebar"], fg=C["muted"],
                 font=FONT_SMALL).pack(anchor="w")

        ttk.Separator(self.sidebar, orient="horizontal").pack(fill=tk.X, padx=16, pady=10)

        # Import button
        imp_frame = tk.Frame(self.sidebar, bg=C["sidebar"])
        imp_frame.pack(fill=tk.X, padx=16, pady=4)
        RoundedButton(imp_frame, "📂  Import Excel", self._import_excel,
                      bg=C["accent"], width=228, height=40).pack()

        # File info card
        self.file_card = tk.Frame(self.sidebar, bg=C["sidebar_item"],
                                   highlightthickness=1, highlightbackground="#2D3F58")
        self.file_card.pack(fill=tk.X, padx=16, pady=(10, 4))
        self.lbl_filename = tk.Label(self.file_card, text="No file loaded",
                                      bg=C["sidebar_item"], fg=C["muted"],
                                      font=FONT_SMALL, wraplength=210, justify="left")
        self.lbl_filename.pack(padx=10, pady=6, anchor="w")

        ttk.Separator(self.sidebar, orient="horizontal").pack(fill=tk.X, padx=16, pady=10)

        # Sheet selector
        tk.Label(self.sidebar, text="SHEET / TAB", bg=C["sidebar"],
                 fg="#4A6080", font=("Segoe UI", 8, "bold")).pack(anchor="w", padx=18)
        self.sheet_var = tk.StringVar()
        self.sheet_combo = ttk.Combobox(self.sidebar, textvariable=self.sheet_var,
                                         state="disabled", width=27, font=FONT_BODY)
        self.sheet_combo.pack(padx=16, pady=6, fill=tk.X)
        self.sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_change)
        self._style_combobox()

        ttk.Separator(self.sidebar, orient="horizontal").pack(fill=tk.X, padx=16, pady=10)

        # Stats
        self.stats_frame = tk.Frame(self.sidebar, bg=C["sidebar"])
        self.stats_frame.pack(fill=tk.X, padx=16, pady=4)
        self._build_stat(self.stats_frame, "📄", "Total Records", "0", "lbl_total")
        self._build_stat(self.stats_frame, "🏷️", "Columns",       "0", "lbl_cols")

        # Auto-refresh indicator
        self.lbl_refresh = tk.Label(self.sidebar, text="", bg=C["sidebar"],
                                     fg=C["accent2"], font=FONT_SMALL)
        self.lbl_refresh.pack(pady=4)

        # ── Main area ──
        main = tk.Frame(self.root, bg=C["bg"])
        main.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Top header bar
        header = tk.Frame(main, bg=C["header"], height=58)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        self.lbl_sheet_title = tk.Label(header, text="Welcome - Import an Excel file to start",
                                         bg=C["header"], fg=C["white"], font=FONT_TITLE)
        self.lbl_sheet_title.pack(side=tk.LEFT, padx=22, pady=10)

        # Action buttons (top-right)
        btn_bar = tk.Frame(header, bg=C["header"])
        btn_bar.pack(side=tk.RIGHT, padx=16, pady=10)
        dup_chk = tk.Checkbutton(
            btn_bar,
            text="Allow Duplicate ID",
            variable=self.allow_duplicate_ids,
            bg=C["header"],
            fg=C["white"],
            activebackground=C["header"],
            activeforeground=C["white"],
            selectcolor=C["header"],
            font=("Segoe UI", 9, "bold"),
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        dup_chk.pack(side=tk.LEFT, padx=(0, 8))
        RoundedButton(btn_bar, "↩  Restore Backup", self._restore_latest_backup,
              bg=C["muted"], width=160, height=36).pack(side=tk.LEFT, padx=4)
        RoundedButton(btn_bar, "➕  Add Column", self._add_column_dialog,
                  bg=C["warn"], width=140, height=36).pack(side=tk.LEFT, padx=4)
        RoundedButton(btn_bar, "➕  New Record", self._new_record,
                      bg=C["accent2"], width=140, height=36).pack(side=tk.LEFT, padx=4)
        RoundedButton(btn_bar, "💾  Save",  self._save_record,
                      bg=C["accent"],  width=100, height=36).pack(side=tk.LEFT, padx=4)
        RoundedButton(btn_bar, "🗑  Delete", self._delete_record,
                      bg=C["danger"],  width=100, height=36).pack(side=tk.LEFT, padx=4)

        # ── Content: list + form ──
        content = tk.Frame(main, bg=C["bg"])
        content.pack(fill=tk.BOTH, expand=True, padx=14, pady=14)

        # Records list panel
        list_panel = tk.Frame(content, bg=C["card"], width=290,
                               highlightthickness=1, highlightbackground=C["border"])
        list_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12))
        list_panel.pack_propagate(False)

        lp_head = tk.Frame(list_panel, bg=C["highlight"])
        lp_head.pack(fill=tk.X)
        tk.Label(lp_head, text="Records", bg=C["highlight"], fg=C["header"],
                 font=FONT_HEAD).pack(side=tk.LEFT, padx=14, pady=10)
        self.lbl_count = tk.Label(lp_head, text="", bg=C["tag_bg"], fg=C["tag_fg"],
                                   font=("Segoe UI", 9, "bold"), padx=8, pady=2)
        self.lbl_count.pack(side=tk.LEFT, pady=10)

        # Search
        search_outer = tk.Frame(list_panel, bg=C["card"])
        search_outer.pack(fill=tk.X, padx=10, pady=8)
        self.search_var = tk.StringVar()
        self.search_var.trace("w", lambda *a: self._filter_records())
        search_frame = tk.Frame(search_outer, bg=C["input_bg"],
                                 highlightthickness=1, highlightbackground=C["border"])
        search_frame.pack(fill=tk.X)
        search_frame.grid_columnconfigure(1, weight=1)

        tk.Label(search_frame, text="🔍", bg=C["input_bg"], fg=C["muted"],
             font=("Segoe UI", 11)).grid(row=0, column=0, padx=(8, 4), pady=4, sticky="w")
        self.search_entry = tk.Entry(search_frame, textvariable=self.search_var, bg=C["input_bg"],
                         fg=C["text"], font=FONT_BODY, relief=tk.FLAT,
                         insertbackground=C["text"], bd=0)
        self.search_entry.grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=4, ipady=7)
        self.search_entry.bind("<Return>", self._open_record_from_search)
        enter_btn = RoundedButton(search_frame, "Enter", self._open_record_from_search,
                      bg=C["accent"], width=82, height=32)
        enter_btn.grid(row=0, column=2, padx=(0, 6), pady=3, sticky="e")

        # Listbox
        lb_frame = tk.Frame(list_panel, bg=C["card"])
        lb_frame.pack(fill=tk.BOTH, expand=True, padx=6, pady=(0, 8))
        self.listbox = tk.Listbox(lb_frame, bg=C["card"], fg=C["text"],
                                   font=("Segoe UI", 10), selectbackground=C["accent"],
                                   selectforeground=C["white"], relief=tk.FLAT, bd=0,
                                   activestyle="none", highlightthickness=0)
        lb_scroll = ttk.Scrollbar(lb_frame, orient=tk.VERTICAL, command=self.listbox.yview)
        self.listbox.config(yscrollcommand=lb_scroll.set)
        lb_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.listbox.bind("<<ListboxSelect>>", self._on_record_select)

        # Form panel
        form_panel = tk.Frame(content, bg=C["card"],
                               highlightthickness=1, highlightbackground=C["border"])
        form_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Form title bar
        fp_head = tk.Frame(form_panel, bg=C["highlight"])
        fp_head.pack(fill=tk.X)
        self.lbl_form_mode = tk.Label(fp_head, text="📝  Select a record or add new",
                                       bg=C["highlight"], fg=C["header"], font=FONT_HEAD)
        self.lbl_form_mode.pack(side=tk.LEFT, padx=16, pady=10)
        self.lbl_record_num = tk.Label(fp_head, text="", bg=C["tag_bg"], fg=C["tag_fg"],
                                        font=("Segoe UI", 9, "bold"), padx=8, pady=2)
        self.lbl_record_num.pack(side=tk.LEFT, pady=10)

        # Scrollable form
        self.form_canvas = tk.Canvas(form_panel, bg=C["card"], highlightthickness=0)
        form_vscroll = ttk.Scrollbar(form_panel, orient=tk.VERTICAL, command=self.form_canvas.yview)
        self.form_canvas.configure(yscrollcommand=form_vscroll.set)
        form_vscroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.form_canvas.pack(fill=tk.BOTH, expand=True)
        self.form_inner = tk.Frame(self.form_canvas, bg=C["card"])
        self._canvas_win = self.form_canvas.create_window((0, 0), window=self.form_inner, anchor="nw")
        self.form_inner.bind("<Configure>",
            lambda e: self.form_canvas.configure(scrollregion=self.form_canvas.bbox("all")))
        self.form_canvas.bind("<Configure>",
            lambda e: self.form_canvas.itemconfig(self._canvas_win, width=e.width))
        self.form_canvas.bind_all("<MouseWheel>",
            lambda e: self.form_canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        # Welcome message
        self._show_welcome()

        # Status bar
        status_bar = tk.Frame(main, bg=C["sidebar"], height=26)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)
        self.lbl_status = tk.Label(status_bar, text="Ready  •  Import an Excel file to begin",
                                    bg=C["sidebar"], fg=C["muted"], font=FONT_SMALL)
        self.lbl_status.pack(side=tk.LEFT, padx=14, pady=4)
        tk.Label(status_bar, text="Excel Form Manager v1.0",
                 bg=C["sidebar"], fg="#2D3F58", font=FONT_SMALL).pack(side=tk.RIGHT, padx=14)

    def _build_stat(self, parent, icon, label, val, attr):
        f = tk.Frame(parent, bg=C["sidebar_item"],
                     highlightthickness=1, highlightbackground="#2D3F58")
        f.pack(fill=tk.X, pady=3)
        tk.Label(f, text=icon, bg=C["sidebar_item"], fg=C["white"],
                 font=("Segoe UI", 14)).pack(side=tk.LEFT, padx=10, pady=6)
        inner = tk.Frame(f, bg=C["sidebar_item"])
        inner.pack(side=tk.LEFT)
        tk.Label(inner, text=label, bg=C["sidebar_item"], fg=C["muted"],
                 font=FONT_SMALL).pack(anchor="w")
        lbl = tk.Label(inner, text=val, bg=C["sidebar_item"], fg=C["white"],
                       font=("Segoe UI", 14, "bold"))
        lbl.pack(anchor="w")
        setattr(self, attr, lbl)

    def _style_combobox(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TCombobox",
                         fieldbackground=C["sidebar_item"],
                         background=C["sidebar_item"],
                         foreground=C["white"],
                         arrowcolor=C["white"],
                         bordercolor="#2D3F58",
                         lightcolor="#2D3F58",
                         darkcolor="#2D3F58")
        style.configure("Form.TCombobox",
                         fieldbackground=C["form_input_bg"],
                         background=C["form_input_bg"],
                         foreground=C["form_input_fg"],
                         arrowcolor=C["text"],
                         bordercolor="#000000",
                         lightcolor="#000000",
                         darkcolor="#000000")

    def _show_welcome(self):
        for w in self.form_inner.winfo_children():
            w.destroy()
        tk.Label(self.form_inner,
                 text="📂\n\nImport your Excel file to begin\n\n"
                      "• Click  Import Excel  in the sidebar\n"
                      "• Your columns become form fields automatically\n"
                      "• Edits here save back to Excel instantly\n"
                      "• If you edit Excel directly, the form auto-refreshes",
                 bg=C["card"], fg=C["muted"], font=("Segoe UI", 13),
                 justify="left").pack(expand=True, pady=80, padx=40, anchor="w")

    # ══════════════════════════════════════════
    # EXCEL LOADING
    # ══════════════════════════════════════════

    def _import_excel(self):
        path = filedialog.askopenfilename(
            title="Select your Excel file",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")]
        )
        if path:
            self.excel_path    = path
            self.last_modified = os.path.getmtime(path)
            self._load_excel()

    def _load_excel(self):
        try:
            self.workbook = load_workbook(self.excel_path, data_only=True)
            self._load_meta_for_file()
            self._load_schema_for_file()
            sheets = self.workbook.sheetnames
            self.sheet_combo["values"]  = sheets
            self.sheet_combo["state"]   = "readonly"
            self.sheet_combo.set(sheets[0])
            self._load_sheet(sheets[0])
            name = os.path.basename(self.excel_path)
            self.lbl_filename.config(text=f"✅  {name}", fg=C["accent2"])
            self._set_status(f"Loaded: {name}")
            self.watching = True
        except Exception as exc:
            messagebox.showerror("Error loading file", str(exc))

    def _normalize_header_text(self, value) -> str:
        if value is None:
            return ""
        return " ".join(str(value).replace("\r", " ").replace("\n", " ").split())

    def _detect_header_row(self, ws, max_scan_rows: int = 20) -> int:
        best_row = 1
        best_count = -1
        best_text_score = -1

        scan_limit = min(ws.max_row, max_scan_rows)
        for row_idx in range(1, scan_limit + 1):
            values = [ws.cell(row_idx, col_idx).value for col_idx in range(1, ws.max_column + 1)]
            non_empty = [v for v in values if v is not None and str(v).strip() != ""]
            count = len(non_empty)
            if count == 0:
                continue

            text_score = 0
            for value in non_empty:
                text = str(value).strip()
                if any(ch.isalpha() for ch in text):
                    text_score += 2
                if len(text) <= 80:
                    text_score += 1
                if text.lower() in {"id", "name", "date", "status", "type"}:
                    text_score += 1

            if count > best_count or (count == best_count and text_score > best_text_score):
                best_row = row_idx
                best_count = count
                best_text_score = text_score

        return best_row

    def _load_sheet(self, sheet_name: str):
        self.current_sheet = sheet_name
        ws = self.workbook[sheet_name]

        if ws.max_row < 1:
            messagebox.showerror("Invalid Sheet", "Selected sheet is empty.")
            return

        self.header_row = self._detect_header_row(ws)
        self.data_start_row = self.header_row + 1

        header_non_empty = [
            ws.cell(self.header_row, col_idx).value
            for col_idx in range(1, ws.max_column + 1)
            if ws.cell(self.header_row, col_idx).value is not None
            and str(ws.cell(self.header_row, col_idx).value).strip() != ""
        ]
        if not header_non_empty:
            messagebox.showerror(
                "Missing Headers",
                "Could not detect a header row. Please put column headers in one row near the top of the sheet."
            )
            return

        # Headers from the detected header row
        self.headers = []
        seen_headers = set()
        for col_idx in range(1, ws.max_column + 1):
            raw_header = self._normalize_header_text(ws.cell(self.header_row, col_idx).value)
            clean_header = raw_header

            if not clean_header:
                clean_header = f"Column {get_column_letter(col_idx)}"

            base = clean_header
            suffix = 2
            while clean_header in seen_headers:
                clean_header = f"{base} ({suffix})"
                suffix += 1

            self.headers.append(clean_header)
            seen_headers.add(clean_header)

        # Keep metadata only for columns that still exist in the sheet.
        current_headers = set(self.headers)
        self.custom_col_types = {k: v for k, v in self.custom_col_types.items() if k in current_headers}
        self.added_column_data_types = {
            k: v for k, v in self.added_column_data_types.items() if k in current_headers
        }
        self.added_columns = {h for h in self.added_columns if h in current_headers}

        # Infer types from header names
        self.col_types = {}
        for h in self.headers:
            if h in self.custom_col_types:
                self.col_types[h] = self.custom_col_types[h]
                continue

            schema_type = str(self.schema_rules.get(h, {}).get("type", "")).strip().lower()
            if schema_type in {"text", "number", "date", "dropdown", "multiline", "gender", "email", "phone"}:
                self.col_types[h] = schema_type
                continue

            if self._is_forced_multiline_header(h):
                self.col_types[h] = "multiline"
                continue

            hl = h.lower()
            if any(k in hl for k in ["date", "dob", "birth", "joining", "expiry"]):
                self.col_types[h] = "date"
            elif any(k in hl for k in ["gender", "sex"]):
                self.col_types[h] = "gender"
            elif any(k in hl for k in ["phone", "mobile", "tel", "contact no"]):
                self.col_types[h] = "phone"
            elif any(k in hl for k in ["email", "e-mail"]):
                self.col_types[h] = "email"
            elif any(k in hl for k in ["address"]):
                self.col_types[h] = "multiline"
            elif any(k in hl for k in ["status", "type", "category", "dept",
                                        "department", "grade", "level", "city",
                                        "state", "country", "blood"]):
                self.col_types[h] = "dropdown"
            elif any(k in hl for k in ["salary", "amount", "price", "cost",
                                        "fee", "age", "year", "qty", "quantity",
                                        "number", "no.", "count", "score", "marks"]):
                self.col_types[h] = "number"
            else:
                self.col_types[h] = "text"

        # Data rows
        loaded_records = []
        loaded_rows = []
        for row_idx, row in enumerate(ws.iter_rows(min_row=self.data_start_row, values_only=True), start=self.data_start_row):
            if any(v is not None for v in row):
                rec = {}
                for i, h in enumerate(self.headers):
                    v = row[i] if i < len(row) else None
                    rec[h] = str(v) if v is not None else ""
                loaded_records.append(rec)
                loaded_rows.append(row_idx)

        self.records = loaded_records
        self.record_rows = loaded_rows
        self.unique_headers = self._infer_unique_headers()
        self.display_header = self._choose_display_header()

        if self.display_header:
            filtered_records = []
            filtered_rows = []
            for rec, row_num in zip(self.records, self.record_rows):
                if rec.get(self.display_header, "").strip():
                    filtered_records.append(rec)
                    filtered_rows.append(row_num)
            self.records = filtered_records
            self.record_rows = filtered_rows
            self.unique_headers = self._infer_unique_headers()

        self._generate_form()
        self._refresh_list()
        self._update_stats()
        self.lbl_sheet_title.config(text=f"📋  {sheet_name}")
        self.lbl_form_mode.config(text="📝  Select a record or click New Record")
        self.lbl_record_num.config(text="")
        self.form_dirty = False

    # ══════════════════════════════════════════
    # FORM GENERATION
    # ══════════════════════════════════════════

    def _generate_form(self):
        for w in self.form_inner.winfo_children():
            w.destroy()
        self.form_widgets = {}
        if not self.headers:
            return

        # Collect unique existing values per dropdown column
        unique_vals = {}
        for h in self.headers:
            if self.col_types[h] == "dropdown":
                unique_vals[h] = sorted(set(
                    r[h] for r in self.records if r.get(h, "")
                ))

        # Build form fields
        for idx, header in enumerate(self.headers):
            row_bg = C["card"] if idx % 2 == 0 else "#F8FAFC"
            row_f = tk.Frame(self.form_inner, bg=row_bg)
            row_f.pack(fill=tk.X, padx=24, pady=0)

            # Label
            lbl_f = tk.Frame(row_f, bg=row_bg, width=220)
            lbl_f.pack(side=tk.LEFT, padx=(0, 12), pady=12, fill=tk.Y)

            ctype = self.col_types[header]

            title_row = tk.Frame(lbl_f, bg=row_bg)
            title_row.pack(fill=tk.X, pady=2)

            tk.Label(title_row, text=header, bg=row_bg, fg=C["label"],
                     font=("Segoe UI", 10, "bold"), anchor="w", wraplength=180,
                     justify="left").pack(side=tk.LEFT, anchor="w")

            if header in self.added_columns:
                tk.Button(title_row, text="X", command=lambda h=header: self._on_added_column_icon(h),
                          bg=C["danger"], fg=C["white"], relief=tk.FLAT,
                          font=("Segoe UI", 8, "bold"), padx=4, pady=0,
                          cursor="hand2").pack(side=tk.RIGHT, padx=(4, 0))

            tk.Label(lbl_f, text=ctype.capitalize(), bg=row_bg, fg=C["muted"],
                     font=FONT_SMALL).pack(anchor="w")

            # Input widget
            input_f = tk.Frame(row_f, bg=row_bg)
            input_f.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=10)

            if ctype == "multiline":
                container = tk.Frame(input_f, bg=C["form_input_bg"],
                                     highlightthickness=1, highlightbackground=C["border"])
                container.pack(fill=tk.X)
                widget = tk.Text(container, font=FONT_BODY, height=3, bg=C["form_input_bg"],
                                 fg=C["form_input_fg"], relief=tk.FLAT, bd=4,
                                 insertbackground=C["form_input_fg"], wrap=tk.WORD)
                widget.pack(fill=tk.X, padx=4, pady=4)
                widget.bind("<FocusIn>",
                    lambda e, c=container: c.config(highlightbackground=C["accent"]))
                widget.bind("<FocusOut>",
                    lambda e, c=container: c.config(highlightbackground=C["border"]))
                widget.bind("<KeyRelease>", self._mark_form_dirty)

            elif ctype == "gender":
                var = tk.StringVar()
                widget = ttk.Combobox(input_f, textvariable=var,
                                      values=["Male", "Female", "Other", "Prefer not to say"],
                                      state="readonly", font=FONT_BODY, width=30,
                                      style="Form.TCombobox")
                widget.pack(fill=tk.X, ipady=4)
                var.trace_add("write", self._mark_form_dirty)
                widget = var   # store the StringVar

            elif ctype == "dropdown":
                var = tk.StringVar()
                combo = ttk.Combobox(input_f, textvariable=var,
                                     values=unique_vals.get(header, []),
                                     font=FONT_BODY, width=30, style="Form.TCombobox")
                combo.pack(fill=tk.X, ipady=4)
                var.trace_add("write", self._mark_form_dirty)
                widget = var

            elif ctype == "date":
                df = tk.Frame(input_f, bg=row_bg)
                df.pack(fill=tk.X)
                entry = tk.Entry(df, font=FONT_BODY, bg=C["form_input_bg"], fg=C["form_input_fg"],
                                 relief=tk.FLAT, bd=0, insertbackground=C["form_input_fg"], width=16)
                entry_container = tk.Frame(df, bg=C["form_input_bg"],
                                           highlightthickness=1, highlightbackground=C["border"])
                entry_container.pack(side=tk.LEFT, padx=(0, 6))
                inner_e = tk.Entry(entry_container, font=FONT_BODY, bg=C["form_input_bg"],
                                   fg=C["form_input_fg"], relief=tk.FLAT, insertbackground=C["form_input_fg"],
                                   width=16)
                inner_e.pack(ipady=6, padx=8)
                inner_e.bind("<FocusIn>",
                    lambda e, c=entry_container: c.config(highlightbackground=C["accent"]))
                inner_e.bind("<FocusOut>",
                    lambda e, c=entry_container: c.config(highlightbackground=C["border"]))
                inner_e.bind("<KeyRelease>", self._mark_form_dirty)
                tk.Label(df, text="DD/MM/YYYY", bg=row_bg, fg=C["muted"],
                         font=FONT_SMALL).pack(side=tk.LEFT)
                widget = inner_e

            else:
                container = tk.Frame(input_f, bg=C["form_input_bg"],
                                     highlightthickness=1, highlightbackground=C["border"])
                container.pack(fill=tk.X)
                widget = tk.Entry(container, font=FONT_BODY, bg=C["form_input_bg"],
                                  fg=C["form_input_fg"], relief=tk.FLAT, insertbackground=C["form_input_fg"],
                                  bd=0)
                widget.pack(fill=tk.X, ipady=6, padx=8)
                widget.bind("<FocusIn>",
                    lambda e, c=container: c.config(highlightbackground=C["accent"]))
                widget.bind("<FocusOut>",
                    lambda e, c=container: c.config(highlightbackground=C["border"]))
                widget.bind("<KeyRelease>", self._mark_form_dirty)

            self.form_widgets[header] = (ctype, widget)

            if self._is_identifier_header(header) and ctype not in ("gender", "dropdown", "multiline"):
                widget.bind("<Return>", self._auto_fetch_record_from_id_input)
                widget.bind("<FocusOut>", self._auto_fetch_record_from_id_input)

            # Separator
            tk.Frame(self.form_inner, bg=C["border"], height=1).pack(
                fill=tk.X, padx=24)

        # Bottom submit area for quick new-record entry.
        submit_wrap = tk.Frame(self.form_inner, bg=C["card"])
        submit_wrap.pack(fill=tk.X, padx=24, pady=(12, 20))
        RoundedButton(submit_wrap, "Submit", self._save_record,
                  bg=C["accent2"], width=170, height=40).pack(anchor="e")

        # Bottom padding
        tk.Frame(self.form_inner, bg=C["card"], height=20).pack()

    # ══════════════════════════════════════════
    # RECORDS LIST
    # ══════════════════════════════════════════

    def _normalize_lookup_value(self, value) -> str:
        if value is None:
            return ""
        text = str(value).strip()
        if not text:
            return ""
        try:
            num = float(text)
            if num.is_integer():
                text = str(int(num))
        except ValueError:
            pass
        return text.lower()

    def _infer_unique_headers(self):
        if not self.records:
            return []

        unique_headers = []
        preferred = []

        for h in self.headers:
            vals = [self._normalize_lookup_value(r.get(h, "")) for r in self.records]
            vals = [v for v in vals if v]
            if not vals:
                continue
            if len(vals) == len(self.records) and len(set(vals)) == len(vals):
                unique_headers.append(h)
                hl = h.lower()
                if any(k in hl for k in ["id", "code", "number", "no", "mobile", "email"]):
                    preferred.append(h)

        return preferred + [h for h in unique_headers if h not in preferred]

    def _choose_display_header(self):
        if not self.headers:
            return None

        def has_any_value(header: str) -> bool:
            return any((rec.get(header, "") or "").strip() for rec in self.records)

        # Keep previously selected display header if still valid for this sheet.
        if self.display_header in self.headers and self._is_identifier_header(self.display_header):
            return self.display_header

        # Prefer identifier-like columns with unique values first.
        for header in self.headers:
            if self._is_identifier_header(header) and has_any_value(header) and self._column_is_unique(header):
                return header

        # If uniqueness is broken after edits, still keep a stable ID-like display column.
        for header in self.headers:
            if self._is_identifier_header(header) and has_any_value(header):
                return header

        # If no identifier-like column exists, do not fall back to Name/other fields.
        return None

    def _column_is_unique(self, header: str) -> bool:
        values = [self._normalize_lookup_value(rec.get(header, "")) for rec in self.records]
        values = [value for value in values if value]
        return bool(values) and len(values) == len(set(values))

    def _is_identifier_header(self, header: str) -> bool:
        hl = header.strip().lower()
        identifier_keywords = [
            "test id", "id", "s.no", "s no", "serial", "serial no", "serial number",
            "record no", "record number", "code", "ref", "reference"
        ]
        return any(keyword in hl for keyword in identifier_keywords)

    def _get_primary_identifier_header(self):
        if self.display_header and self.display_header in self.headers and self._is_identifier_header(self.display_header):
            return self.display_header
        for header in self.headers:
            if self._is_identifier_header(header):
                return header
        return None

    def _find_record_index_by_identifier(self, value: str):
        key = self._normalize_lookup_value(value)
        if not key:
            return None

        id_header = self._get_primary_identifier_header()
        if not id_header:
            return None

        for i, rec in enumerate(self.records):
            if self._normalize_lookup_value(rec.get(id_header, "")) == key:
                return i
        return None

    def _is_forced_multiline_header(self, header: str) -> bool:
        hl = header.strip().lower()
        multiline_keywords = [
            "description", "descriptions",
            "verification step", "verification steps", "verification step(s)",
            "verification", "verifications",
            "step", "steps", "step detail", "step details",
            "test step", "test steps", "test step(s)",
            "procedure", "procedures",
            "expected result", "expected results",
            "actual result", "actual results",
            "result", "results",
            "response", "responses",
            "remarks", "notes", "note",
            "details", "detail",
            "summary", "comment", "comments",
            "observation", "observations",
            "finding", "findings",
            "reason", "failure reason", "pass/fail reason",
            "execution note", "execution notes", "execution detail", "execution details",
            "reproduction step", "reproduction steps",
        ]
        return any(keyword in hl for keyword in multiline_keywords)

    def _display_value_for_record(self, rec: dict, record_index: int):
        if self.display_header:
            value = rec.get(self.display_header, "")
            if value:
                return value

        return f"Record {record_index + 1}"

    def _to_float(self, value):
        try:
            return float(str(value).strip())
        except Exception:
            return None

    def _find_header_by_keywords(self, keywords):
        for header in self.headers:
            hl = header.strip().lower()
            if any(keyword in hl for keyword in keywords):
                return header
        return None

    def _apply_inventory_auto_update(self, data: dict):
        # For existing records, keep sold/remaining in sync and stamp updated time.
        if self.selected_row is None:
            return

        old = self.records[self.selected_row]
        sold_header = self._find_header_by_keywords([
            "quantity out", "quanity out", "qty out", "items out",
            "quantity sold", "quanity sold", "qty sold", "sold qty", "items sold", "sold"
        ])
        remaining_header = self._find_header_by_keywords([
            "remaining", "balance", "left", "available stock", "stock available"
        ])

        # Fallback: use Quantity as the stock-on-hand column when Remaining column is absent.
        if not remaining_header:
            for header in self.headers:
                hl = header.strip().lower()
                is_quantity = ("quantity" in hl or "quanity" in hl or hl == "qty")
                is_out_or_sold = any(k in hl for k in ["out", "sold"])
                if is_quantity and not is_out_or_sold:
                    remaining_header = header
                    break

        if not sold_header or not remaining_header:
            return

        old_sold = self._to_float(old.get(sold_header, ""))
        old_remaining = self._to_float(old.get(remaining_header, ""))
        new_sold = self._to_float(data.get(sold_header, ""))
        # Common case: previous sold field is blank (treat as 0).
        if old_sold is None:
            old_sold = 0.0
        if new_sold is None:
            new_sold = 0.0

        if old_remaining is None:
            return

        delta = new_sold - old_sold
        if abs(delta) <= 1e-9:
            return

        new_remaining = old_remaining - delta
        if new_remaining < 0:
            raise ValueError(f"{remaining_header} cannot go below 0 based on {sold_header} update.")

        if abs(new_remaining - round(new_remaining)) < 1e-9:
            data[remaining_header] = str(int(round(new_remaining)))
        else:
            data[remaining_header] = str(round(new_remaining, 6)).rstrip("0").rstrip(".")

        updated_header = self._find_header_by_keywords([
            "updated_at", "updated at", "updated time", "last updated", "modified"
        ])
        if updated_header:
            data[updated_header] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    def _auto_fetch_record_from_id_input(self, _=None):
        if self.allow_duplicate_ids.get() and self.is_new:
            return

        id_header = self._get_primary_identifier_header()
        if not id_header or id_header not in self.form_widgets:
            return

        ctype, widget = self.form_widgets[id_header]
        value = self._get_widget_value(ctype, widget)
        if not value:
            return

        entered_id = self._normalize_lookup_value(value)
        if self.selected_row is not None:
            current_id = self._normalize_lookup_value(self.records[self.selected_row].get(id_header, ""))
            # Keep focus on currently selected duplicate row when ID matches.
            if current_id and entered_id == current_id:
                return

        idx = self._find_record_index_by_identifier(value)
        if idx is None:
            return

        if self.selected_row == idx and not self.is_new:
            return

        self.selected_row = idx
        self.is_new = False
        self._populate_form(self.records[idx])
        self.lbl_form_mode.config(text="✏️  Editing Record")
        self.lbl_record_num.config(text=f" #{idx + 1} ")
        self._refresh_list(self.search_var.get())
        if idx in self.filtered_idx:
            list_idx = self.filtered_idx.index(idx)
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(list_idx)
            self.listbox.see(list_idx)

    def _find_unique_record_index(self, query: str):
        key = self._normalize_lookup_value(query)
        if not key:
            return None

        # First try the display identifier column for direct lookup.
        if self.display_header:
            for i, rec in enumerate(self.records):
                if self._normalize_lookup_value(rec.get(self.display_header, "")) == key:
                    return i

        id_match_idx = self._find_record_index_by_identifier(query)
        if id_match_idx is not None:
            return id_match_idx

        for h in self.unique_headers:
            for i, rec in enumerate(self.records):
                if self._normalize_lookup_value(rec.get(h, "")) == key:
                    return i
        return None

    def _select_record_by_index(self, real_idx: int):
        if real_idx < 0 or real_idx >= len(self.records):
            return

        if real_idx not in self.filtered_idx:
            self._refresh_list("")

        try:
            list_idx = self.filtered_idx.index(real_idx)
        except ValueError:
            return

        self.listbox.selection_clear(0, tk.END)
        self.listbox.selection_set(list_idx)
        self.listbox.see(list_idx)
        self._on_record_select()

    def _refresh_list(self, filter_text: str = ""):
        self.listbox.delete(0, tk.END)
        self.filtered_idx = []
        ft = filter_text.lower()
        hidden_count = 0
        for i, rec in enumerate(self.records):
            row_str = "  ".join(str(v) for v in rec.values())
            if ft and ft not in row_str.lower():
                continue
            if len(self.filtered_idx) >= self.max_list_items:
                hidden_count += 1
                continue
            display_val = self._display_value_for_record(rec, i)
            self.listbox.insert(tk.END, f"  {i+1:>3}.  {display_val}")
            self.filtered_idx.append(i)

        n = len(self.filtered_idx)
        self.lbl_count.config(text=f" {n} ")
        if hidden_count > 0:
            self._set_status(
                f"Showing first {self.max_list_items} matches. Refine search to view all records."
            )

    def _filter_records(self):
        query = self.search_var.get()
        self._refresh_list(query)

        # Auto-open exact match if query matches a unique column value (e.g., ID).
        real_idx = self._find_unique_record_index(query)
        if real_idx is not None:
            self._select_record_by_index(real_idx)

    def _open_record_from_search(self, _=None):
        query = self.search_var.get().strip()
        if not query:
            return

        # Highest priority: exact match against unique columns.
        real_idx = self._find_unique_record_index(query)
        if real_idx is not None:
            self._select_record_by_index(real_idx)
            return

        # If user types a record number, jump directly to that record.
        if query.isdigit():
            rec_num = int(query)
            if 1 <= rec_num <= len(self.records):
                self._select_record_by_index(rec_num - 1)
            else:
                messagebox.showinfo("Record Not Found",
                                    f"Record number {rec_num} does not exist.")
            return

        # For text search, Enter opens the first visible match.
        if self.filtered_idx:
            self.listbox.selection_clear(0, tk.END)
            self.listbox.selection_set(0)
            self.listbox.see(0)
            self._on_record_select()

    def _on_record_select(self, _=None):
        sel = self.listbox.curselection()
        if not sel:
            return
        real_idx = self.filtered_idx[sel[0]]
        self.selected_row = real_idx
        self.is_new = False
        self._populate_form(self.records[real_idx])
        self.lbl_form_mode.config(text="✏️  Editing Record")
        self.lbl_record_num.config(text=f" #{real_idx + 1} ")

    # ══════════════════════════════════════════
    # FORM OPERATIONS
    # ══════════════════════════════════════════

    def _get_widget_value(self, ctype, widget) -> str:
        if ctype == "multiline":
            return widget.get("1.0", tk.END).strip()
        elif ctype in ("gender", "dropdown"):
            return widget.get()   # StringVar
        else:
            return widget.get().strip()

    def _set_widget_value(self, ctype, widget, value: str):
        if ctype == "multiline":
            widget.delete("1.0", tk.END)
            widget.insert("1.0", value)
        elif ctype in ("gender", "dropdown"):
            widget.set(value)
        else:
            widget.delete(0, tk.END)
            widget.insert(0, value)

    def _populate_form(self, record: dict):
        for header, (ctype, widget) in self.form_widgets.items():
            self._set_widget_value(ctype, widget, record.get(header, ""))
        self.form_dirty = False

    def _clear_form(self):
        for header, (ctype, widget) in self.form_widgets.items():
            self._set_widget_value(ctype, widget, "")
        self.selected_row = None
        self.form_dirty = False

    def _mark_form_dirty(self, *_args):
        self.form_dirty = True

    def _schema_path(self):
        if not self.excel_path:
            return None
        return f"{self.excel_path}.efm_schema.json"

    def _load_schema_for_file(self):
        self.schema_rules = {}
        path = self._schema_path()
        if not path or not os.path.exists(path):
            return

        try:
            with open(path, "r", encoding="utf-8") as fh:
                schema = json.load(fh)
            self.schema_rules = dict(schema.get("columns", {}))
        except Exception:
            self.schema_rules = {}

    def _meta_path(self):
        if not self.excel_path:
            return None
        return f"{self.excel_path}.efm_meta.json"

    def _audit_log_path(self):
        if not self.excel_path:
            return None
        return f"{self.excel_path}.efm_audit.csv"

    def _write_audit_event(self, action: str, details: str = ""):
        path = self._audit_log_path()
        if not path:
            return

        file_exists = os.path.exists(path)
        with open(path, "a", encoding="utf-8", newline="") as fh:
            writer = csv.writer(fh)
            if not file_exists:
                writer.writerow(["timestamp", "excel_file", "sheet", "action", "details"])
            writer.writerow([
                datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                os.path.basename(self.excel_path),
                self.current_sheet or "",
                action,
                details,
            ])

    def _restore_latest_backup(self):
        if not self.excel_path:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        backup_dir = os.path.join(os.path.dirname(self.excel_path), "efm_backups")
        if not os.path.exists(backup_dir):
            messagebox.showinfo("No Backups", "No backups were found yet.")
            return

        backup_files = [
            os.path.join(backup_dir, name)
            for name in os.listdir(backup_dir)
            if name.lower().endswith(".xlsx")
        ]
        if not backup_files:
            messagebox.showinfo("No Backups", "No backups were found yet.")
            return

        latest_backup = max(backup_files, key=os.path.getmtime)
        if not messagebox.askyesno(
            "Restore Backup",
            f"Restore latest backup?\n\n{os.path.basename(latest_backup)}\n\n"
            "Current workbook will be replaced."
        ):
            return

        try:
            shutil.copy2(latest_backup, self.excel_path)
            self.last_modified = os.path.getmtime(self.excel_path)
            self.workbook = load_workbook(self.excel_path, data_only=True)
            self._load_sheet(self.current_sheet or self.workbook.sheetnames[0])
            self._set_status("↩  Backup restored successfully")
            self._write_audit_event("restore_backup", os.path.basename(latest_backup))
        except PermissionError:
            messagebox.showerror("File Locked", "Close the Excel file in Excel first.")
        except Exception as exc:
            messagebox.showerror("Restore Error", str(exc))

    def _load_meta_for_file(self):
        self.custom_col_types = {}
        self.added_column_data_types = {}
        self.added_columns = set()
        path = self._meta_path()
        if not path or not os.path.exists(path):
            return

        try:
            with open(path, "r", encoding="utf-8") as fh:
                meta = json.load(fh)
            self.custom_col_types = dict(meta.get("custom_col_types", {}))
            self.added_column_data_types = dict(meta.get("added_column_data_types", {}))
            self.added_columns = set(meta.get("added_columns", []))
        except Exception:
            self.custom_col_types = {}
            self.added_column_data_types = {}
            self.added_columns = set()

    def _save_meta_for_file(self):
        path = self._meta_path()
        if not path:
            return

        meta = {
            "custom_col_types": self.custom_col_types,
            "added_column_data_types": self.added_column_data_types,
            "added_columns": sorted(self.added_columns),
        }

        with open(path, "w", encoding="utf-8") as fh:
            json.dump(meta, fh, indent=2)

    def _create_backup(self, action: str):
        if not self.excel_path or not os.path.exists(self.excel_path):
            return None

        backup_dir = os.path.join(os.path.dirname(self.excel_path), "efm_backups")
        os.makedirs(backup_dir, exist_ok=True)
        base_name = os.path.splitext(os.path.basename(self.excel_path))[0]
        stamp = time.strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"{base_name}_{action}_{stamp}.xlsx")
        shutil.copy2(self.excel_path, backup_path)
        self._prune_backups(backup_dir, base_name, action, keep=40)
        return backup_path

    def _prune_backups(self, backup_dir: str, base_name: str, action: str, keep: int = 40):
        try:
            prefix = f"{base_name}_{action}_"
            files = [
                os.path.join(backup_dir, name)
                for name in os.listdir(backup_dir)
                if name.startswith(prefix) and name.lower().endswith(".xlsx")
            ]
            if len(files) <= keep:
                return

            files.sort(key=os.path.getmtime, reverse=True)
            for old_file in files[keep:]:
                try:
                    os.remove(old_file)
                except Exception:
                    pass
        except Exception:
            pass

    def _save_workbook_safe(self, wb):
        if not self.excel_path:
            raise ValueError("No Excel file selected")

        target_dir = os.path.dirname(self.excel_path)
        fd, temp_path = tempfile.mkstemp(prefix="efm_", suffix=".xlsx", dir=target_dir)
        os.close(fd)

        try:
            wb.save(temp_path)
            os.replace(temp_path, self.excel_path)
        finally:
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception:
                    pass

    def _copy_row_formatting(self, ws, source_row: int, target_row: int):
        if source_row <= 0 or target_row <= 0 or source_row == target_row:
            return

        # Copy per-cell style so visual formatting remains consistent.
        for ci in range(1, len(self.headers) + 1):
            src = ws.cell(row=source_row, column=ci)
            dst = ws.cell(row=target_row, column=ci)
            dst._style = copy(src._style)
            dst.number_format = src.number_format

        # Preserve row height if customized.
        if source_row in ws.row_dimensions and ws.row_dimensions[source_row].height is not None:
            ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height

    def _copy_conditional_formatting_to_row(self, ws, source_row: int, target_row: int):
        cf = getattr(ws, "conditional_formatting", None)
        if cf is None:
            return

        rules_map = getattr(cf, "_cf_rules", None)
        if not rules_map:
            return

        additions = []
        for key, rules in list(rules_map.items()):
            sqref = getattr(key, "sqref", None)
            if sqref is None:
                continue

            ranges_text = str(sqref).replace(" ", "").split(",")
            for range_text in ranges_text:
                if not range_text:
                    continue
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(range_text)
                except Exception:
                    continue

                if min_row <= source_row <= max_row:
                    target_range = (
                        f"{get_column_letter(min_col)}{target_row}:"
                        f"{get_column_letter(max_col)}{target_row}"
                    )
                    for rule in rules:
                        additions.append((target_range, copy(rule)))

        for target_range, rule in additions:
            try:
                cf.add(target_range, rule)
            except Exception:
                pass

    def _copy_data_validation_to_row(self, ws, source_row: int, target_row: int):
        dvs = getattr(ws, "data_validations", None)
        if dvs is None:
            return

        for dv in list(getattr(dvs, "dataValidation", [])):
            new_ranges = []
            for rng in list(getattr(dv, "ranges", [])):
                try:
                    min_col, min_row, max_col, max_row = range_boundaries(str(rng))
                except Exception:
                    continue

                if min_row <= source_row <= max_row:
                    new_ranges.append(
                        f"{get_column_letter(min_col)}{target_row}:{get_column_letter(max_col)}{target_row}"
                    )

            for target_range in new_ranges:
                try:
                    dv.add(target_range)
                except Exception:
                    pass

    def _apply_new_record_row_formatting(self, ws, target_row: int):
        # Use previous data row as style template for new records.
        source_row = target_row - 1
        if source_row < self.data_start_row:
            return

        self._copy_row_formatting(ws, source_row, target_row)
        self._copy_conditional_formatting_to_row(ws, source_row, target_row)
        self._copy_data_validation_to_row(ws, source_row, target_row)

    def _check_external_change_before_write(self) -> bool:
        if not self.excel_path or self.last_modified is None:
            return False
        try:
            latest = os.path.getmtime(self.excel_path)
        except Exception:
            return False

        if latest <= self.last_modified + 0.5:
            return False

        decision = messagebox.askyesnocancel(
            "Excel Updated Externally",
            "The Excel file changed outside the app.\n"
            "Yes: Reload latest data now (recommended).\n"
            "No: Continue saving anyway.\n"
            "Cancel: Stop this action."
        )

        if decision is None:
            return True

        if decision:
            self.last_modified = latest
            self._auto_reload()
            return True

        return False

    def _validate_form_data(self, data: dict):
        errors = []
        email_re = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

        for h in self.headers:
            rules = self.schema_rules.get(h, {})
            ctype = self.col_types.get(h, "text")
            val = (data.get(h, "") or "").strip()

            if bool(rules.get("required", False)) and not val:
                errors.append(f"{h}: required")
                continue

            if not val:
                continue

            max_len = rules.get("max_length")
            if isinstance(max_len, int) and max_len > 0 and len(val) > max_len:
                errors.append(f"{h}: exceeds maximum length {max_len}")

            allowed = rules.get("allowed")
            if isinstance(allowed, list) and allowed and val not in [str(x) for x in allowed]:
                errors.append(f"{h}: value must be one of {', '.join(str(x) for x in allowed[:8])}")

            regex_rule = rules.get("regex")
            if isinstance(regex_rule, str) and regex_rule:
                try:
                    if re.fullmatch(regex_rule, val) is None:
                        errors.append(f"{h}: invalid format")
                except re.error:
                    pass

            if ctype == "number":
                try:
                    float(val)
                except ValueError:
                    errors.append(f"{h}: expected a numeric value")
            elif ctype == "date":
                try:
                    datetime.datetime.strptime(val, "%d/%m/%Y")
                except ValueError:
                    errors.append(f"{h}: expected date in DD/MM/YYYY format")
            elif ctype == "email":
                if not email_re.match(val):
                    errors.append(f"{h}: invalid email format")
            elif ctype == "phone":
                digits = re.sub(r"\D", "", val)
                if len(digits) < 7 or len(digits) > 15:
                    errors.append(f"{h}: invalid phone number")

        return errors

    def _get_form_data(self) -> dict:
        return {h: self._get_widget_value(ct, w)
                for h, (ct, w) in self.form_widgets.items()}

    def _row_has_data(self, ws, row_num: int) -> bool:
        for ci in range(1, len(self.headers) + 1):
            val = ws.cell(row=row_num, column=ci).value
            if val is not None and str(val).strip() != "":
                return True
        return False

    def _next_insert_row(self, ws) -> int:
        for row_num in range(ws.max_row, 1, -1):
            if self._row_has_data(ws, row_num):
                return row_num + 1
        return self.data_start_row

    # ── CRUD ──

    def _new_record(self):
        if not self.form_widgets:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return
        self._clear_form()
        self.is_new = True
        self.listbox.selection_clear(0, tk.END)
        self.lbl_form_mode.config(text="➕  New Record")
        self.lbl_record_num.config(text=" NEW ")
        # Focus first entry
        for h, (ct, w) in self.form_widgets.items():
            if ct not in ("gender", "dropdown", "multiline"):
                try:
                    w.focus_set()
                except Exception:
                    pass
            break

    def _default_form_type_for_excel(self, excel_dtype: str) -> str:
        dtype = (excel_dtype or "").strip().lower()
        if dtype == "number":
            return "number"
        if dtype == "date":
            return "date"
        if dtype == "boolean":
            return "dropdown"
        return "text"

    def _add_column_dialog(self):
        if not self.excel_path:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Add Column")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.configure(bg=C["white"])
        dlg.resizable(False, False)

        wrap = tk.Frame(dlg, bg=C["white"], padx=16, pady=14)
        wrap.pack(fill=tk.BOTH, expand=True)

        tk.Label(wrap, text="Column Name", bg=C["white"], fg=C["label"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        col_name_var = tk.StringVar()
        name_border = tk.Frame(wrap, bg=C["white"], highlightthickness=1,
                               highlightbackground="#000000", highlightcolor="#000000")
        name_border.pack(fill=tk.X, pady=(4, 10))
        name_entry = tk.Entry(name_border, textvariable=col_name_var, font=FONT_BODY,
                              bg=C["form_input_bg"], fg=C["form_input_fg"], relief=tk.FLAT,
                              insertbackground=C["form_input_fg"], bd=0)
        name_entry.pack(fill=tk.X, ipady=6, padx=8)

        tk.Label(wrap, text="Excel Data Type", bg=C["white"], fg=C["label"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        data_type_var = tk.StringVar(value="Text")
        data_type_border = tk.Frame(wrap, bg=C["white"], highlightthickness=1,
                                    highlightbackground="#000000", highlightcolor="#000000")
        data_type_border.pack(fill=tk.X, pady=(4, 10))
        data_type_combo = ttk.Combobox(
            data_type_border,
            textvariable=data_type_var,
            values=["Text", "Number", "Date", "Boolean"],
            state="readonly",
            font=FONT_BODY,
            style="Form.TCombobox"
        )
        data_type_combo.pack(fill=tk.X, ipady=3, padx=4, pady=2)

        tk.Label(wrap, text="Form Input Type", bg=C["white"], fg=C["label"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        form_type_var = tk.StringVar(value="text")
        form_type_border = tk.Frame(wrap, bg=C["white"], highlightthickness=1,
                                    highlightbackground="#000000", highlightcolor="#000000")
        form_type_border.pack(fill=tk.X, pady=(4, 14))
        form_type_combo = ttk.Combobox(
            form_type_border,
            textvariable=form_type_var,
            values=["text", "number", "date", "dropdown", "multiline", "gender", "email", "phone"],
            state="readonly",
            font=FONT_BODY,
            style="Form.TCombobox"
        )
        form_type_combo.pack(fill=tk.X, ipady=3, padx=4, pady=2)

        def _sync_form_type(*_args):
            form_type_var.set(self._default_form_type_for_excel(data_type_var.get()))

        data_type_var.trace_add("write", _sync_form_type)
        form_type_var.set(self._default_form_type_for_excel(data_type_var.get()))

        btn_row = tk.Frame(wrap, bg=C["white"])
        btn_row.pack(fill=tk.X)
        RoundedButton(btn_row, "Cancel", dlg.destroy,
                      bg=C["muted"], width=100, height=34).pack(side=tk.RIGHT, padx=(8, 0))
        RoundedButton(
            btn_row,
            "Save",
            lambda: self._save_new_column(
                col_name_var.get(), data_type_var.get(), form_type_var.get(), dlg
            ),
            bg=C["accent2"], width=100, height=34
        ).pack(side=tk.RIGHT)

        name_entry.focus_set()

    def _save_new_column(self, col_name: str, data_type: str, form_type: str, dialog=None):
        clean_name = " ".join((col_name or "").replace("\r", " ").replace("\n", " ").split())
        if not clean_name:
            messagebox.showwarning("Invalid Name", "Column name cannot be empty.")
            return

        existing = {h.lower() for h in self.headers}
        if clean_name.lower() in existing:
            messagebox.showwarning("Duplicate Column", "A column with this name already exists.")
            return

        try:
            if self._check_external_change_before_write():
                return
            self._create_backup("add_column")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]
            new_col_idx = ws.max_column + 1
            ws.cell(row=self.header_row, column=new_col_idx, value=clean_name)
            self._save_workbook_safe(wb)

            self.custom_col_types[clean_name] = form_type
            self.added_column_data_types[clean_name] = (data_type or "Text").lower()
            self.added_columns.add(clean_name)
            self._save_meta_for_file()

            self.last_modified = os.path.getmtime(self.excel_path)
            self.workbook = load_workbook(self.excel_path, data_only=True)

            prev_sel = self.selected_row
            self._load_sheet(self.current_sheet)
            if prev_sel is not None and prev_sel < len(self.records):
                self.selected_row = prev_sel
                self._populate_form(self.records[prev_sel])
                self.lbl_form_mode.config(text="✏️  Editing Record")
                self.lbl_record_num.config(text=f" #{prev_sel + 1} ")

            self._update_stats()
            self._set_status(f"✅  Column '{clean_name}' added to Excel.")
            self._write_audit_event("add_column", clean_name)

            if dialog is not None:
                dialog.destroy()

        except PermissionError:
            messagebox.showerror(
                "File Locked",
                "The Excel file is currently open in Microsoft Excel.\n"
                "Please close it in Excel and try again."
            )
        except Exception as exc:
            messagebox.showerror("Add Column Error", str(exc))

    def _on_added_column_icon(self, header: str):
        if header not in self.added_columns:
            messagebox.showinfo("Not Allowed", "Only newly added columns can be removed with this icon.")
            return

        choice = messagebox.askyesnocancel(
            "Column Action",
            f"Column: {header}\n\n"
            "Yes: Delete this column from all records and remove header.\n"
            "No: Clear only this column value for selected record.\n"
            "Cancel: Do nothing."
        )

        if choice is None:
            return
        if choice:
            self._delete_added_column_everywhere(header)
        else:
            self._clear_added_column_for_selected_record(header)

    def _delete_added_column_everywhere(self, header: str):
        if header not in self.headers:
            return

        try:
            if self._check_external_change_before_write():
                return
            self._create_backup("delete_column")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]
            col_idx = self.headers.index(header) + 1
            ws.delete_cols(col_idx)
            self._save_workbook_safe(wb)

            self.custom_col_types.pop(header, None)
            self.added_column_data_types.pop(header, None)
            self.added_columns.discard(header)
            self._save_meta_for_file()

            self.last_modified = os.path.getmtime(self.excel_path)
            self.workbook = load_workbook(self.excel_path, data_only=True)

            prev_sel = self.selected_row
            self._load_sheet(self.current_sheet)
            if prev_sel is not None and prev_sel < len(self.records):
                self.selected_row = prev_sel
                self._populate_form(self.records[prev_sel])
                self.lbl_form_mode.config(text="✏️  Editing Record")
                self.lbl_record_num.config(text=f" #{prev_sel + 1} ")
            else:
                self._clear_form()
                self.lbl_form_mode.config(text="📝  Select a record or click New Record")
                self.lbl_record_num.config(text="")

            self._update_stats()
            self._set_status(f"🗑  Column '{header}' deleted from Excel.")
            self._write_audit_event("delete_column", header)

        except PermissionError:
            messagebox.showerror("File Locked", "Close the Excel file in Excel first.")
        except Exception as exc:
            messagebox.showerror("Delete Column Error", str(exc))

    def _clear_added_column_for_selected_record(self, header: str):
        if self.selected_row is None:
            messagebox.showinfo("Select Record", "Please select a record first.")
            return

        if header not in self.headers:
            return

        try:
            if self._check_external_change_before_write():
                return
            self._create_backup("clear_value")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]
            row_num = self.record_rows[self.selected_row]
            col_idx = self.headers.index(header) + 1
            ws.cell(row=row_num, column=col_idx, value="")
            self._save_workbook_safe(wb)

            self.last_modified = os.path.getmtime(self.excel_path)
            self.records[self.selected_row][header] = ""

            if header in self.form_widgets:
                ctype, widget = self.form_widgets[header]
                self._set_widget_value(ctype, widget, "")

            self._refresh_list(self.search_var.get())
            self._set_status(f"🧹  Cleared '{header}' for selected record.")
            self._write_audit_event("clear_column_value", f"{header} at row {row_num}")

        except PermissionError:
            messagebox.showerror("File Locked", "Close the Excel file in Excel first.")
        except Exception as exc:
            messagebox.showerror("Clear Value Error", str(exc))

    def _save_record(self):
        if not self.excel_path:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return
        data = self._get_form_data()
        if not any(data.values()):
            messagebox.showwarning("Empty Form", "Please fill in at least one field before saving.")
            return

        validation_errors = self._validate_form_data(data)
        if validation_errors:
            msg = "Please correct these fields before saving:\n\n" + "\n".join(validation_errors[:8])
            if len(validation_errors) > 8:
                msg += f"\n... and {len(validation_errors) - 8} more"
            messagebox.showerror("Validation Error", msg)
            return

        id_header = self._get_primary_identifier_header()
        if id_header:
            id_value = (data.get(id_header, "") or "").strip()
            if id_value:
                entered_id = self._normalize_lookup_value(id_value)
                duplicate_idx = self._find_record_index_by_identifier(id_value)
                if not self.allow_duplicate_ids.get():
                    if self.selected_row is None and duplicate_idx is not None:
                        self.selected_row = duplicate_idx
                        self.is_new = False
                        self._set_status(f"ID exists. Updated existing record ({id_header}: {id_value}).")
                    elif (
                        self.selected_row is not None
                        and duplicate_idx is not None
                    ):
                        current_id = self._normalize_lookup_value(
                            self.records[self.selected_row].get(id_header, "")
                        )
                        # If selected row already has the same ID, allow update of this duplicate record.
                        if current_id == entered_id:
                            pass
                        elif duplicate_idx != self.selected_row:
                            messagebox.showwarning(
                                "Duplicate ID Not Allowed",
                                f"{id_header} '{id_value}' already exists.\n"
                                "Enable 'Allow Duplicate ID' to create duplicate records."
                            )
                            return

        # When duplicate mode is enabled, submit should always create a new row
        # and must not overwrite any existing record.
        if self.allow_duplicate_ids.get():
            self.selected_row = None
            self.is_new = True

        try:
            self._apply_inventory_auto_update(data)
            if self._check_external_change_before_write():
                return
            self._create_backup("save_record")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]

            inserted_new = False
            if self.selected_row is not None:
                row_num = self.record_rows[self.selected_row]
                for ci, h in enumerate(self.headers, 1):
                    ws.cell(row=row_num, column=ci, value=data.get(h, ""))
                self.records[self.selected_row] = data
                msg = "✅  Record updated successfully!"
            else:
                next_row = self._next_insert_row(ws)
                self._apply_new_record_row_formatting(ws, next_row)
                for ci, h in enumerate(self.headers, 1):
                    ws.cell(row=next_row, column=ci, value=data.get(h, ""))
                self.records.append(data)
                self.record_rows.append(next_row)
                self.selected_row = len(self.records) - 1
                inserted_new = True
                msg = "✅  New record added successfully!"

            self._save_workbook_safe(wb)
            self.last_modified = os.path.getmtime(self.excel_path)
            self._refresh_list(self.search_var.get())
            self._update_stats()
            saved_row_num = self.record_rows[self.selected_row]

            # Always reset to blank entry form after submit.
            # Users can reopen records via list click or ID fetch in the form.
            self._new_record()
            self._set_status("✅  Saved. Ready for next entry.")
            self.form_dirty = False
            self._write_audit_event("save_record", f"row {saved_row_num}")
            messagebox.showinfo("Saved", msg)

        except PermissionError:
            messagebox.showerror("File Locked",
                "The Excel file is currently open in Microsoft Excel.\n"
                "Please close it in Excel and try saving again.")
        except Exception as exc:
            messagebox.showerror("Save Error", str(exc))

    def _delete_record(self):
        if self.selected_row is None:
            messagebox.showinfo("Nothing selected", "Please click a record in the list first.")
            return
        if not messagebox.askyesno("Confirm Delete",
                "Are you sure you want to permanently delete this record?\n"
                "This cannot be undone."):
            return
        try:
            if self._check_external_change_before_write():
                return
            self._create_backup("delete_record")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]
            row_num = self.record_rows[self.selected_row]
            ws.delete_rows(row_num)
            self._save_workbook_safe(wb)
            self.last_modified = os.path.getmtime(self.excel_path)
            self.records.pop(self.selected_row)
            self.record_rows.pop(self.selected_row)
            self.record_rows = [r - 1 if r > row_num else r for r in self.record_rows]
            self._clear_form()
            self._refresh_list(self.search_var.get())
            self._update_stats()
            self.lbl_form_mode.config(text="📝  Select a record or click New Record")
            self.lbl_record_num.config(text="")
            self._set_status("🗑  Record deleted.")
            self._write_audit_event("delete_record", f"row {row_num}")
        except PermissionError:
            messagebox.showerror("File Locked", "Close the Excel file in Excel first.")
        except Exception as exc:
            messagebox.showerror("Delete Error", str(exc))

    def _on_sheet_change(self, _=None):
        if self.workbook:
            try:
                self.workbook = load_workbook(self.excel_path, data_only=True)
                self._load_sheet(self.sheet_var.get())
                self._clear_form()
            except Exception as exc:
                messagebox.showerror("Error", str(exc))

    # ══════════════════════════════════════════
    # AUTO-REFRESH WATCHER
    # ══════════════════════════════════════════

    def _start_watcher(self):
        def _watch():
            while True:
                time.sleep(2.5)
                if self.excel_path and self.watching:
                    try:
                        mtime = os.path.getmtime(self.excel_path)
                        if self.last_modified and mtime > self.last_modified + 0.5:
                            self.last_modified = mtime
                            self.root.after(0, self._auto_reload)
                    except Exception:
                        pass

        threading.Thread(target=_watch, daemon=True).start()

    def _auto_reload(self):
        try:
            if self.form_dirty:
                self.lbl_refresh.config(text="⚠ Unsaved edits detected. Reload skipped.")
                self.root.after(5000, lambda: self.lbl_refresh.config(text=""))
                return
            self.workbook = load_workbook(self.excel_path, data_only=True)
            prev_sel = self.selected_row
            self._load_sheet(self.current_sheet)
            if prev_sel is not None and prev_sel < len(self.records):
                self.selected_row = prev_sel
                self._populate_form(self.records[prev_sel])
            self.lbl_refresh.config(text="🔄 Auto-refreshed from Excel")
            self.root.after(4000, lambda: self.lbl_refresh.config(text=""))
            self._set_status("🔄  Excel file changed — form auto-updated")
        except Exception:
            pass

    # ══════════════════════════════════════════
    # HELPERS
    # ══════════════════════════════════════════

    def _update_stats(self):
        self.lbl_total.config(text=str(len(self.records)))
        self.lbl_cols.config(text=str(len(self.headers)))

    def _set_status(self, msg: str):
        self.lbl_status.config(text=msg)
        self.root.after(8000, lambda: self.lbl_status.config(
            text="Ready  •  Use the form to add or edit records"))


# ─────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app  = ExcelFormApp(root)
    root.mainloop()
