"""
Excel Form Manager - Auto-generate forms from Excel files
For non-IT users: Just import your Excel and fill forms!
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import sys
import openpyxl
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.formula.translate import Translator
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
import zipfile
from decimal import Decimal, InvalidOperation
import logging
from logging.handlers import RotatingFileHandler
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
FONT_BTN     = ("Segoe UI", 9, "bold")
FONT_ICON    = ("Segoe UI", 11, "bold")
FONT_MONO    = ("Consolas", 10)
APP_VERSION  = "1.1.0"


class RoundedButton(tk.Canvas):
    """A polished rounded button widget."""
    def __init__(self, parent, text, command, bg=C["accent"], fg=C["white"],
                 width=130, height=32, radius=6, compact=False, **kwargs):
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
        self._compact = compact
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
                         font=FONT_ICON if self._compact else FONT_BTN, anchor="center")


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
    def _setup_logger(self):
        logger = logging.getLogger("ExcelFormManager")
        if logger.handlers:
            return logger

        logger.setLevel(logging.INFO)
        log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "efm_app.log")
        handler = RotatingFileHandler(log_path, maxBytes=1_000_000, backupCount=3, encoding="utf-8")
        formatter = logging.Formatter("%(asctime)s %(levelname)s %(message)s")
        handler.setFormatter(formatter)
        logger.addHandler(handler)
        logger.propagate = False
        return logger

    def _on_close(self):
        self._is_closing = True
        self.watching = False
        self._shutdown_event.set()
        self._cancel_pending_after()
        try:
            self.root.destroy()
        except Exception:
            pass

    def __init__(self, root: tk.Tk):
        self.root = root
        self.logger = self._setup_logger()
        self.root.title("Excel Form Manager")
        self.root.geometry("1280x760")
        self.root.minsize(900, 600)
        self.root.configure(bg=C["bg"])
        try:
            self.root.iconbitmap(default="")
        except Exception as exc:
            self.logger.debug(f"Could not set window icon: {exc}")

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
        self.max_records_in_memory = 50000
        self.allow_duplicate_ids = tk.BooleanVar(value=False)
        self._nonfatal_last = {}
        self._shutdown_event = threading.Event()
        self._is_closing = False
        self._busy_io = False
        self.truncated_rows = 0
        self.has_formula_cells = False
        self._pending_after_ids = set()
        self.startup_warnings = []
        self.file_history = []  # Track recently imported files
        self.previous_column_count = 0  # Track column count for auto-sync detection
        self.previous_headers = []  # Track headers for change detection

        self._build_ui()
        self._load_history()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._start_watcher()
        self._run_startup_checks()

    def _safe_after(self, delay_ms: int, callback):
        if self._is_closing:
            return None

        after_id_ref = {"id": None}

        def _wrapped():
            after_id = after_id_ref["id"]
            if after_id in self._pending_after_ids:
                self._pending_after_ids.discard(after_id)
            if self._is_closing:
                return
            try:
                callback()
            except Exception as exc:
                self.logger.warning(f"Scheduled callback failed: {exc}")

        try:
            after_id = self.root.after(delay_ms, _wrapped)
            after_id_ref["id"] = after_id
            self._pending_after_ids.add(after_id)
            return after_id
        except RuntimeError as exc:
            self.logger.warning(f"Unable to schedule callback (UI not ready): {exc}")
            return None

    def _cancel_pending_after(self):
        for after_id in list(self._pending_after_ids):
            try:
                self.root.after_cancel(after_id)
            except Exception:
                pass
            finally:
                self._pending_after_ids.discard(after_id)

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
        RoundedButton(imp_frame, "📂  Import", self._import_excel,
                      bg=C["accent"], width=228, height=38).pack()

        # History section
        ttk.Separator(self.sidebar, orient="horizontal").pack(fill=tk.X, padx=16, pady=8)
        hist_head = tk.Frame(self.sidebar, bg=C["sidebar"])
        hist_head.pack(fill=tk.X, padx=16, pady=(4, 2))
        tk.Label(hist_head, text="HISTORY", bg=C["sidebar"],
                 fg="#4A6080", font=("Segoe UI", 8, "bold")).pack(anchor="w")
        self.history_frame = tk.Frame(
            self.sidebar,
            bg=C["sidebar_item"],
            highlightthickness=1,
            highlightbackground="#2D3F58",
        )
        self.history_frame.pack(fill=tk.BOTH, expand=True, padx=16, pady=(4, 8))
        self.history_canvas = tk.Canvas(
            self.history_frame,
            bg=C["sidebar_item"],
            highlightthickness=0,
            bd=0,
            relief=tk.FLAT,
            height=140,
        )
        self.history_scroll = ttk.Scrollbar(
            self.history_frame,
            orient=tk.VERTICAL,
            command=self.history_canvas.yview,
        )
        self.history_inner = tk.Frame(self.history_canvas, bg=C["sidebar_item"])
        self.history_canvas.configure(yscrollcommand=self.history_scroll.set)
        self.history_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.history_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.history_canvas_window = self.history_canvas.create_window(
            (0, 0),
            window=self.history_inner,
            anchor="nw",
        )
        self.history_inner.bind(
            "<Configure>",
            lambda e: self.history_canvas.configure(scrollregion=self.history_canvas.bbox("all")),
        )
        self.history_canvas.bind(
            "<Configure>",
            lambda e: self.history_canvas.itemconfig(self.history_canvas_window, width=e.width),
        )
        hist_info = tk.Label(self.sidebar, text="Open or Remove history files", bg=C["sidebar"],
                             fg=C["muted"], font=("Segoe UI", 7), justify="center")
        hist_info.pack(fill=tk.X, padx=16, pady=(0, 8))

        tools_frame = tk.Frame(self.sidebar, bg=C["sidebar"])
        tools_frame.pack(fill=tk.X, padx=16, pady=(0, 2))
        RoundedButton(tools_frame, "👁  Preview", self._save_preview,
                  bg="#2563EB", width=228, height=32).pack(pady=(0, 4))
        RoundedButton(tools_frame, "📦  Bundle", self._export_diagnostic_bundle,
                  bg="#475569", width=228, height=32).pack()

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
        btn_bar.pack(side=tk.RIGHT, padx=12, pady=8)
        self.btn_bar = btn_bar
        dup_chk = tk.Checkbutton(
            btn_bar,
            text="Dup ID",
            variable=self.allow_duplicate_ids,
            bg=C["header"],
            fg=C["white"],
            activebackground=C["header"],
            activeforeground=C["white"],
            selectcolor=C["header"],
            font=("Segoe UI", 8, "bold"),
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        dup_chk.pack(side=tk.LEFT, padx=(0, 4))
        self.btn_restore = RoundedButton(btn_bar, "↩  Restore", self._restore_latest_backup,
                  bg=C["muted"], width=85, height=32, compact=True)
        self.btn_restore.pack(side=tk.LEFT, padx=2)
        self.btn_reorder = RoundedButton(btn_bar, "↔  Reorder", self._open_reorder_columns_dialog,
                  bg="#6366F1", width=82, height=32, compact=True)
        self.btn_reorder.pack(side=tk.LEFT, padx=2)
        self.btn_add_col = RoundedButton(btn_bar, "➕  Add", self._add_column_dialog,
                  bg=C["warn"], width=65, height=32, compact=True)
        self.btn_add_col.pack(side=tk.LEFT, padx=2)
        self.btn_new = RoundedButton(btn_bar, "➕  New", self._new_record,
                      bg=C["accent2"], width=65, height=32, compact=True)
        self.btn_new.pack(side=tk.LEFT, padx=2)
        self.btn_save = RoundedButton(btn_bar, "💾",  self._save_record,
                      bg=C["accent"],  width=38, height=32, compact=True)
        self.btn_save.pack(side=tk.LEFT, padx=2)
        self.btn_delete = RoundedButton(btn_bar, "🗑", self._delete_record,
                      bg=C["danger"],  width=38, height=32, compact=True)
        self.btn_delete.pack(side=tk.LEFT, padx=2)
        self._update_button_labels_for_screen()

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
        tk.Label(status_bar, text=f"Excel Form Manager v{APP_VERSION}",
                 bg=C["sidebar"], fg="#2D3F58", font=FONT_SMALL).pack(side=tk.RIGHT, padx=14)

        # Bind window resize to adjust button labels
        self.root.bind("<Configure>", self._on_window_configure)

    def _update_button_labels_for_screen(self):
        """Responsively adjust button labels and sizes based on window width."""
        if not hasattr(self, "btn_bar"):
            return
        
        try:
            window_width = self.root.winfo_width()
            if window_width <= 1:
                return
            
            # Determine display mode based on screen width
            if window_width < 1100:  # Very narrow (minimized)
                labels = {
                    "btn_restore": "↩",
                    "btn_reorder": "↔",
                    "btn_add_col": "➕",
                    "btn_new": "➕",
                    "btn_save": "💾",
                    "btn_delete": "🗑",
                }
                widths = {
                    "btn_restore": 35,
                    "btn_reorder": 35,
                    "btn_add_col": 35,
                    "btn_new": 35,
                    "btn_save": 35,
                    "btn_delete": 35,
                }
            elif window_width < 1300:  # Medium
                labels = {
                    "btn_restore": "↩ Rest",
                    "btn_reorder": "↔ Reord",
                    "btn_add_col": "➕ Col",
                    "btn_new": "➕ New",
                    "btn_save": "💾",
                    "btn_delete": "🗑",
                }
                widths = {
                    "btn_restore": 70,
                    "btn_reorder": 80,
                    "btn_add_col": 65,
                    "btn_new": 65,
                    "btn_save": 38,
                    "btn_delete": 38,
                }
            else:  # Wide (maximized)
                labels = {
                    "btn_restore": "↩ Restore",
                    "btn_reorder": "↔ Reorder",
                    "btn_add_col": "➕ Add",
                    "btn_new": "➕ New",
                    "btn_save": "💾",
                    "btn_delete": "🗑",
                }
                widths = {
                    "btn_restore": 85,
                    "btn_reorder": 82,
                    "btn_add_col": 65,
                    "btn_new": 65,
                    "btn_save": 38,
                    "btn_delete": 38,
                }
            
            for btn_name, (label, width) in zip(
                ["btn_restore", "btn_reorder", "btn_add_col", "btn_new", "btn_save", "btn_delete"],
                zip(labels.values(), widths.values())
            ):
                if hasattr(self, btn_name):
                    btn = getattr(self, btn_name)
                    btn._text = label
                    btn._width = width
                    btn.config(width=width)
                    btn._draw(btn._bg)
        except Exception as exc:
            self.logger.debug(f"Button responsive update failed: {exc}")

    def _on_window_configure(self, event=None):
        """Handle window resize to update button labels responsively."""
        self._safe_after(500, self._update_button_labels_for_screen)

    def _run_startup_checks(self):
        self.startup_warnings = []

        if sys.version_info < (3, 9):
            self.startup_warnings.append("Python 3.9+ is recommended for stability.")

        parts = re.findall(r"\d+", openpyxl.__version__)
        oxl_version = tuple(int(p) for p in parts[:2]) if len(parts) >= 2 else ()
        if oxl_version != (3, 1):
            self.startup_warnings.append(
                f"openpyxl {openpyxl.__version__} detected. Recommended major/minor is 3.1.x."
            )

        log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "efm_app.log")
        try:
            with open(log_path, "a", encoding="utf-8") as _:
                pass
        except Exception as exc:
            self.startup_warnings.append("App log file is not writable.")
            self.logger.warning(f"Startup check failed for log file write: {exc}")

        if self.startup_warnings:
            self._set_status("⚠ Startup checks found warnings. Open Diagnostics for details.")

    def _build_diagnostics_lines(self):
        log_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "efm_app.log")
        loaded_file = self.excel_path or "Not loaded"
        backup_dir = "Not available"
        if self.excel_path:
            backup_dir = os.path.join(os.path.dirname(self.excel_path), "efm_backups")

        lines = [
            f"Excel Form Manager v{APP_VERSION}",
            f"Python: {sys.version.split()[0]}",
            f"openpyxl: {openpyxl.__version__}",
            f"Loaded workbook: {loaded_file}",
            f"Records loaded: {len(self.records)}",
            f"Rows truncated by cap: {self.truncated_rows}",
            f"Formula cells detected: {self.has_formula_cells}",
            f"Columns loaded: {len(self.headers)}",
            f"List cap: {self.max_list_items}",
            f"Memory cap: {self.max_records_in_memory}",
            f"Log file: {log_path}",
            f"Backup dir: {backup_dir}",
            "",
            "Startup warnings:",
        ]

        if self.startup_warnings:
            lines.extend([f"- {w}" for w in self.startup_warnings])
        else:
            lines.append("- None")

        lines.extend([
            "",
            "Runtime checks:",
            f"- Closing state: {self._is_closing}",
            f"- Busy IO: {self._busy_io}",
            f"- Watcher enabled: {self.watching}",
        ])

        return lines

    def _show_diagnostics(self):
        messagebox.showinfo("Diagnostics", "\n".join(self._build_diagnostics_lines()))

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
            self._add_to_history(self.excel_path)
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

    def _load_sheet(self, sheet_name: str, prompt_on_truncate: bool = True):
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
        truncated_rows = 0
        formula_detected = False
        for row_idx, row in enumerate(ws.iter_rows(min_row=self.data_start_row, values_only=True), start=self.data_start_row):
            if any(v is not None for v in row):
                if len(loaded_records) >= self.max_records_in_memory:
                    truncated_rows += 1
                    continue
                rec = {}
                for i, h in enumerate(self.headers):
                    v = row[i] if i < len(row) else None
                    if isinstance(v, str) and v.startswith("="):
                        formula_detected = True
                    rec[h] = self._display_text(v)
                loaded_records.append(rec)
                loaded_rows.append(row_idx)

        self.records = loaded_records
        self.record_rows = loaded_rows
        self.unique_headers = self._infer_unique_headers()
        self.display_header = self._choose_display_header()
        self.truncated_rows = truncated_rows
        self.has_formula_cells = formula_detected

        self._generate_form()
        self._refresh_list()
        self._update_stats()
        suffix = " [PARTIAL]" if truncated_rows > 0 else ""
        self.lbl_sheet_title.config(text=f"📋  {sheet_name}{suffix}")
        self.lbl_form_mode.config(text="📝  Select a record or click New Record")
        self.lbl_record_num.config(text="")
        self.form_dirty = False

        if truncated_rows > 0:
            self._set_status(
                f"Loaded first {self.max_records_in_memory} rows. {truncated_rows} additional rows were skipped for stability."
            )
            if prompt_on_truncate:
                load_all = messagebox.askyesno(
                    "Large Sheet Guardrail",
                    f"This sheet is very large. Loaded first {self.max_records_in_memory} rows.\n"
                    f"Skipped rows: {truncated_rows}.\n\n"
                    "Load all rows now? (May be slower and use more memory.)"
                )
                if load_all:
                    self.max_records_in_memory = len(loaded_records) + truncated_rows
                    self._load_sheet(sheet_name, prompt_on_truncate=False)
                    return

        # Detect if new columns were added externally and auto-sync
        self._detect_and_sync_new_columns()

        if self.has_formula_cells:
            self._set_status(
                "Formula cells detected. Displayed values depend on Excel recalculation cache."
            )

    def _ensure_full_dataset_loaded(self, action_name: str) -> bool:
        if self.truncated_rows <= 0:
            return True

        choice = messagebox.askyesno(
            "Action Requires Full Data",
            f"{action_name} is blocked while only partial rows are loaded.\n\n"
            f"Currently skipped rows: {self.truncated_rows}.\n"
            "Load all rows now and continue?"
        )
        if not choice:
            return False

        self.max_records_in_memory = len(self.records) + self.truncated_rows
        self._load_sheet(self.current_sheet, prompt_on_truncate=False)
        return self.truncated_rows == 0

    def _detect_and_sync_new_columns(self):
        """Detect if new columns were added externally and auto-sync them."""
        current_count = len(self.headers)
        
        # First load: just store the column count
        if self.previous_column_count == 0:
            self.previous_column_count = current_count
            self.previous_headers = list(self.headers)
            return
        
        # Check if columns were added
        if current_count > self.previous_column_count:
            new_headers = [h for h in self.headers if h not in self.previous_headers]
            self.previous_column_count = current_count
            self.previous_headers = list(self.headers)
            
            # Notify user and rebuild form with new columns
            self._safe_after(0, lambda: self._handle_new_columns(new_headers))
        elif current_count < self.previous_column_count:
            # Columns were removed
            self.previous_column_count = current_count
            self.previous_headers = list(self.headers)
            self._safe_after(0, lambda: self._regenerate_form_after_column_change())
        else:
            # Count same but check if columns were reordered or replaced
            if set(self.headers) != set(self.previous_headers):
                self.previous_headers = list(self.headers)
                self._safe_after(0, lambda: self._regenerate_form_after_column_change())

    def _handle_new_columns(self, new_headers: list):
        """Handle newly detected columns and update forms."""
        if not new_headers:
            return
        
        new_cols_str = ", ".join(new_headers[:5])
        if len(new_headers) > 5:
            new_cols_str += f", +{len(new_headers) - 5} more"
        
        # Regenerate the form with new columns
        self._regenerate_form_after_column_change()
        
        # Show notification
        self._set_status(f"✨ Auto-synced {len(new_headers)} new column(s): {new_cols_str}")
        self.lbl_refresh.config(text=f"✨ Added: {new_cols_str}")
        self._safe_after(6000, lambda: self.lbl_refresh.config(text=""))

    def _regenerate_form_after_column_change(self):
        """Regenerate the form when columns change."""
        try:
            # Infer types for any new columns
            for h in self.headers:
                if h not in self.col_types:
                    self.col_types[h] = self._infer_column_type(h)
            
            # Rebuild the form with all columns
            self._generate_form()
            
            # Repopulate if a record is selected
            if self.selected_row is not None and self.selected_row < len(self.records):
                self._populate_form(self.records[self.selected_row])
            
            # Update stats
            self._update_stats()
        except Exception as exc:
            self._log_nonfatal("Form regeneration after column change failed", exc)

    def _infer_column_type(self, header: str) -> str:
        """Infer the form type for a new column."""
        schema_type = str(self.schema_rules.get(header, {}).get("type", "")).strip().lower()
        if schema_type in {"text", "number", "date", "dropdown", "multiline", "gender", "email", "phone"}:
            return schema_type
        
        if self._is_forced_multiline_header(header):
            return "multiline"
        
        hl = header.lower()
        if any(k in hl for k in ["date", "dob", "birth", "joining", "expiry"]):
            return "date"
        elif any(k in hl for k in ["gender", "sex"]):
            return "gender"
        elif any(k in hl for k in ["phone", "mobile", "tel", "contact no"]):
            return "phone"
        elif any(k in hl for k in ["email", "e-mail"]):
            return "email"
        elif any(k in hl for k in ["address"]):
            return "multiline"
        elif any(k in hl for k in ["status", "type", "category", "dept", "department", "grade", "level", "city", "state", "country", "blood"]):
            return "dropdown"
        elif any(k in hl for k in ["salary", "amount", "price", "cost", "fee", "age", "year", "qty", "quantity", "number", "no.", "count", "score", "marks"]):
            return "number"
        else:
            return "text"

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
            num = Decimal(text)
            if num == num.to_integral_value():
                text = str(int(num))
            else:
                text = format(num.normalize(), "f").rstrip("0").rstrip(".") or "0"
        except InvalidOperation:
            pass
        return text.lower()

    def _display_text(self, value) -> str:
        if value is None:
            return ""
        if isinstance(value, datetime.datetime):
            return value.strftime("%d/%m/%Y")
        if isinstance(value, datetime.date):
            return value.strftime("%d/%m/%Y")
        return str(value)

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
        if self.display_header in self.headers and has_any_value(self.display_header):
            return self.display_header

        # Prefer identifier-like columns with unique values first.
        for header in self.headers:
            if self._is_identifier_header(header) and has_any_value(header) and self._column_is_unique(header):
                return header

        # If uniqueness is broken after edits, still keep a stable ID-like display column.
        for header in self.headers:
            if self._is_identifier_header(header) and has_any_value(header):
                return header

        # Fall back to common name/title style columns.
        name_keywords = ["name", "full name", "title", "person", "student", "employee", "customer", "product"]
        for header in self.headers:
            hl = header.strip().lower()
            if any(keyword in hl for keyword in name_keywords) and has_any_value(header):
                return header

        # Last fallback: first non-empty column.
        for header in self.headers:
            if has_any_value(header):
                return header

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

    def _find_record_indices_by_identifier(self, value: str):
        key = self._normalize_lookup_value(value)
        if not key:
            return []

        id_header = self._get_primary_identifier_header()
        if not id_header:
            return []

        matches = []
        for i, rec in enumerate(self.records):
            if self._normalize_lookup_value(rec.get(id_header, "")) == key:
                matches.append(i)
        return matches

    def _choose_record_from_matches(self, indices, title="Select Record", prompt="Multiple matching records found"):
        if not indices:
            return None
        if len(indices) == 1:
            return indices[0]

        chosen = {"index": None}
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.configure(bg=C["white"])
        dlg.resizable(False, False)

        wrap = tk.Frame(dlg, bg=C["white"], padx=12, pady=10)
        wrap.pack(fill=tk.BOTH, expand=True)
        tk.Label(wrap, text=prompt, bg=C["white"], fg=C["text"],
                 font=FONT_BODY, justify="left", anchor="w").pack(fill=tk.X, pady=(0, 8))

        lb = tk.Listbox(wrap, height=min(10, len(indices)), width=62,
                        font=FONT_BODY, activestyle="none")
        lb.pack(fill=tk.BOTH, expand=True)

        for idx in indices:
            rec = self.records[idx]
            label = self._display_value_for_record(rec, idx)
            lb.insert(tk.END, f"#{idx + 1}  -  {label}")

        lb.selection_set(0)

        btn_row = tk.Frame(wrap, bg=C["white"])
        btn_row.pack(fill=tk.X, pady=(10, 0))

        def _select():
            sel = lb.curselection()
            if not sel:
                return
            chosen["index"] = indices[sel[0]]
            dlg.destroy()

        RoundedButton(btn_row, "Cancel", dlg.destroy,
                      bg=C["muted"], width=100, height=34).pack(side=tk.RIGHT, padx=(8, 0))
        RoundedButton(btn_row, "Select", _select,
                      bg=C["accent2"], width=100, height=34).pack(side=tk.RIGHT)

        lb.bind("<Double-Button-1>", lambda _e: _select())
        dlg.wait_window()
        return chosen["index"]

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

        id_header = self._get_primary_identifier_header()
        if id_header:
            value = rec.get(id_header, "")
            if value:
                return value

        for header in self.headers:
            value = rec.get(header, "")
            if value:
                return value

        return "Unnamed"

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

        id_matches = self._find_record_indices_by_identifier(value)
        idx = self._choose_record_from_matches(
            id_matches,
            title="Select Duplicate ID",
            prompt="Multiple records use this ID. Choose the record you want to open:"
        )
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
        if self.display_header and self._column_is_unique(self.display_header):
            for i, rec in enumerate(self.records):
                if self._normalize_lookup_value(rec.get(self.display_header, "")) == key:
                    return i

        id_matches = self._find_record_indices_by_identifier(query)
        if len(id_matches) == 1:
            return id_matches[0]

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

        id_matches = self._find_record_indices_by_identifier(query)
        if len(id_matches) > 1:
            chosen_idx = self._choose_record_from_matches(
                id_matches,
                title="Select Duplicate ID",
                prompt="Multiple records match this ID. Choose one to open:"
            )
            if chosen_idx is not None:
                self._select_record_by_index(chosen_idx)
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
        except Exception as exc:
            self.schema_rules = {}
            self._log_nonfatal("Schema file could not be loaded", exc)

    def _meta_path(self):
        if not self.excel_path:
            return None
        return f"{self.excel_path}.efm_meta.json"

    def _history_path(self):
        app_dir = os.path.dirname(os.path.abspath(__file__))
        return os.path.join(app_dir, ".efm_history.json")

    def _load_history(self):
        """Load previously imported Excel files from history."""
        self.file_history = []
        path = self._history_path()
        if not path or not os.path.exists(path):
            return
        
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            self.file_history = data.get("files", [])
            # Filter out files that no longer exist
            self.file_history = [f for f in self.file_history if os.path.exists(f)]
            if len(self.file_history) != len(data.get("files", [])):
                self._save_history()
            self._refresh_history_display()
        except Exception as exc:
            self._log_nonfatal("History file could not be loaded", exc)

    def _save_history(self):
        """Save current history to file."""
        path = self._history_path()
        if not path:
            return
        
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "w", encoding="utf-8") as fh:
                json.dump({"files": self.file_history}, fh, indent=2)
        except Exception as exc:
            self._log_nonfatal("History file could not be saved", exc)

    def _add_to_history(self, file_path: str):
        """Add a file to the import history."""
        if not file_path or not os.path.exists(file_path):
            return
        
        # Normalize path and remove if already in history
        abs_path = os.path.abspath(file_path)
        self.file_history = [f for f in self.file_history if os.path.abspath(f) != abs_path]
        
        # Add to front of history (most recent first)
        self.file_history.insert(0, abs_path)
        
        # Keep only last 20 entries
        self.file_history = self.file_history[:20]
        
        self._save_history()
        self._refresh_history_display()

    def _remove_from_history(self, file_path: str):
        """Remove a file from history."""
        if not file_path:
            return
        
        self.file_history = [f for f in self.file_history if os.path.abspath(f) != os.path.abspath(file_path)]
        self._save_history()
        self._refresh_history_display()

    def _refresh_history_display(self):
        """Update history rows with Open and Remove buttons."""
        if not hasattr(self, "history_inner"):
            return

        for child in self.history_inner.winfo_children():
            child.destroy()

        existing_files = []
        for file_path in self.file_history:
            if os.path.exists(file_path):
                existing_files.append(file_path)

        self.file_history = existing_files

        if not self.file_history:
            tk.Label(
                self.history_inner,
                text="No recent files",
                bg=C["sidebar_item"],
                fg=C["muted"],
                font=("Segoe UI", 8),
            ).pack(fill=tk.X, padx=8, pady=8)
            return

        for idx, file_path in enumerate(self.file_history):
            row = tk.Frame(self.history_inner, bg=C["sidebar_item"])
            row.pack(fill=tk.X, padx=4, pady=2)

            name_label = tk.Label(
                row,
                text=os.path.basename(file_path),
                bg=C["sidebar_item"],
                fg=C["white"],
                font=("Segoe UI", 8),
                anchor="w",
                justify="left",
            )
            name_label.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 4))

            open_btn = tk.Button(
                row,
                text="Open",
                command=lambda i=idx: self._open_history_item(i),
                bg=C["accent"],
                fg=C["white"],
                activebackground="#1E40AF",
                activeforeground=C["white"],
                relief=tk.FLAT,
                bd=0,
                cursor="hand2",
                font=("Segoe UI", 7, "bold"),
                padx=6,
                pady=1,
            )
            open_btn.pack(side=tk.RIGHT, padx=(2, 0))

            remove_btn = tk.Button(
                row,
                text="X",
                command=lambda i=idx: self._remove_history_item(i),
                bg=C["danger"],
                fg=C["white"],
                activebackground="#B91C1C",
                activeforeground=C["white"],
                relief=tk.FLAT,
                bd=0,
                cursor="hand2",
                font=("Segoe UI", 7, "bold"),
                width=2,
                padx=2,
                pady=1,
            )
            remove_btn.pack(side=tk.RIGHT, padx=(0, 2))

    def _open_history_item(self, index: int):
        if index < 0 or index >= len(self.file_history):
            return

        file_path = self.file_history[index]
        if os.path.exists(file_path):
            self.excel_path = file_path
            self.last_modified = os.path.getmtime(file_path)
            self._load_excel()
        else:
            messagebox.showwarning("File Not Found", f"History file does not exist:\n{file_path}")
            self._remove_from_history(file_path)

    def _remove_history_item(self, index: int):
        if index < 0 or index >= len(self.file_history):
            return

        file_path = self.file_history[index]
        self._remove_from_history(file_path)
        self._set_status(f"Removed from history: {os.path.basename(file_path)}")

    def _audit_log_path(self):
        if not self.excel_path:
            return None
        return f"{self.excel_path}.efm_audit.csv"

    def _write_audit_event(self, action: str, details: str = ""):
        path = self._audit_log_path()
        if not path:
            return

        try:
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
        except Exception as exc:
            self._log_nonfatal("Audit log write failed", exc)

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
        except Exception as exc:
            self.custom_col_types = {}
            self.added_column_data_types = {}
            self.added_columns = set()
            self._log_nonfatal("Metadata file could not be loaded", exc)

    def _save_meta_for_file(self) -> bool:
        path = self._meta_path()
        if not path:
            return False

        meta = {
            "custom_col_types": self.custom_col_types,
            "added_column_data_types": self.added_column_data_types,
            "added_columns": sorted(self.added_columns),
        }

        dir_path = os.path.dirname(path)
        fd, temp_path = tempfile.mkstemp(prefix="efm_meta_", suffix=".json", dir=dir_path)
        os.close(fd)

        success = False
        try:
            for attempt in range(2):
                try:
                    with open(temp_path, "w", encoding="utf-8") as fh:
                        json.dump(meta, fh, indent=2)
                    os.replace(temp_path, path)
                    success = True
                    break
                except Exception as exc:
                    if attempt == 1:
                        raise
                    time.sleep(0.15)
        except Exception as exc:
            self._log_nonfatal("Metadata save failed", exc)
        finally:
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception:
                    pass
        return success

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
                except Exception as exc:
                    self._log_nonfatal(f"Could not delete old backup '{os.path.basename(old_file)}'", exc)
        except Exception as exc:
            self._log_nonfatal("Could not prune backup files", exc)

    def _save_workbook_safe(self, wb):
        if not self.excel_path:
            raise ValueError("No Excel file selected")

        target_dir = os.path.dirname(self.excel_path)
        fd, temp_path = tempfile.mkstemp(prefix="efm_", suffix=".xlsx", dir=target_dir)
        os.close(fd)

        self._busy_io = True
        try:
            wb.save(temp_path)
            os.replace(temp_path, self.excel_path)
        finally:
            self._busy_io = False
            if os.path.exists(temp_path):
                try:
                    os.remove(temp_path)
                except Exception as exc:
                    self._log_nonfatal("Could not remove temp workbook file", exc)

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

        entries = []
        rules_map = getattr(cf, "_cf_rules", None)
        if rules_map:
            entries = list(rules_map.items())
        else:
            # Compatibility fallback for openpyxl versions where _cf_rules is unavailable.
            try:
                for cf_item in list(cf):
                    sqref = getattr(cf_item, "sqref", None)
                    rules = getattr(cf_item, "rules", None)
                    if sqref is not None and rules:
                        entries.append((sqref, rules))
            except Exception as exc:
                self._log_nonfatal("Conditional formatting read failed", exc)

        if not entries:
            self._log_nonfatal("Conditional formatting copy skipped (unsupported workbook format)")
            return

        additions = []
        for key_or_sqref, rules in entries:
            sqref = getattr(key_or_sqref, "sqref", key_or_sqref)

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
            except Exception as exc:
                self._log_nonfatal(f"Conditional formatting copy skipped for range {target_range}", exc)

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
                except Exception as exc:
                    self._log_nonfatal(f"Data validation copy skipped for range {target_range}", exc)

    def _is_formula_value(self, value) -> bool:
        return isinstance(value, str) and value.startswith("=")

    def _translated_formula(self, formula: str, source_row: int, target_row: int, col_idx: int) -> str:
        col_letter = get_column_letter(col_idx)
        origin = f"{col_letter}{source_row}"
        target = f"{col_letter}{target_row}"
        try:
            return Translator(formula, origin=origin).translate_formula(target)
        except Exception:
            return formula

    def _excel_dtype_for_header(self, header: str) -> str:
        dtype = (self.added_column_data_types.get(header) or "").strip().lower()
        if dtype in {"text", "number", "date", "boolean"}:
            return dtype

        ctype = (self.col_types.get(header) or "").strip().lower()
        if ctype in {"number", "date"}:
            return ctype
        return "text"

    def _coerce_value_for_excel(self, header: str, value: str):
        text = "" if value is None else str(value).strip()
        if text == "":
            return ""

        dtype = self._excel_dtype_for_header(header)
        if dtype == "number":
            number = Decimal(text)
            if number == number.to_integral_value():
                return int(number)
            return number

        if dtype == "date":
            for fmt in ("%d/%m/%Y", "%d/%m/%Y %H:%M:%S"):
                try:
                    parsed = datetime.datetime.strptime(text, fmt)
                    return parsed.date()
                except ValueError:
                    continue
            return text

        if dtype == "boolean":
            lowered = text.lower()
            if lowered in {"true", "yes", "y", "1"}:
                return True
            if lowered in {"false", "no", "n", "0"}:
                return False

        return text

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
                    Decimal(val)
                except InvalidOperation:
                    errors.append(f"{h}: expected a numeric value")
            elif ctype == "date":
                valid_date = False
                for fmt in ("%d/%m/%Y", "%d/%m/%Y %H:%M:%S"):
                    try:
                        datetime.datetime.strptime(val, fmt)
                        valid_date = True
                        break
                    except ValueError:
                        continue
                if not valid_date:
                    errors.append(f"{h}: expected date in DD/MM/YYYY format")
            elif ctype == "email":
                if not email_re.match(val):
                    errors.append(f"{h}: invalid email format")
            elif ctype == "phone":
                digits = re.sub(r"\D", "", val)
                if len(digits) < 7 or len(digits) > 15:
                    errors.append(f"{h}: invalid phone number")

        return errors

    def _run_integrity_check(self):
        if not self.excel_path or not self.headers:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        if not self.records:
            messagebox.showinfo("Integrity Check", "No records loaded for validation.")
            return

        id_header = self._get_primary_identifier_header()
        duplicate_values = []
        duplicate_count = 0
        if id_header:
            seen = {}
            for idx, record in enumerate(self.records):
                normalized = self._normalize_lookup_value(record.get(id_header, ""))
                if not normalized:
                    continue
                seen.setdefault(normalized, []).append(idx)
            duplicate_values = [k for k, v in seen.items() if len(v) > 1]
            duplicate_count = len(duplicate_values)

        required_missing = 0
        rows_with_validation_issues = 0
        issue_examples = []
        sample_limit = min(len(self.records), 1500)

        for idx, record in enumerate(self.records[:sample_limit]):
            payload = {h: record.get(h, "") for h in self.headers}
            row_errors = self._validate_form_data(payload)

            req_errors = [err for err in row_errors if err.endswith(": required")]
            required_missing += len(req_errors)

            if row_errors:
                rows_with_validation_issues += 1
                if len(issue_examples) < 5:
                    issue_examples.append(f"Row {idx + 1}: {row_errors[0]}")

        lines = [
            "Integrity Check Summary",
            "",
            f"Workbook: {os.path.basename(self.excel_path)}",
            f"Sheet: {self.current_sheet or 'N/A'}",
            f"Records analyzed: {sample_limit} of {len(self.records)}",
            f"Columns: {len(self.headers)}",
            "",
            f"Duplicate IDs: {duplicate_count}" if id_header else "Duplicate IDs: Not checked (no ID column)",
            f"Required-field misses: {required_missing}",
            f"Rows with validation issues: {rows_with_validation_issues}",
            f"Formula cells detected: {self.has_formula_cells}",
        ]

        if self.truncated_rows > 0:
            lines.append(f"Partial-load warning: {self.truncated_rows} rows not loaded in memory")
        if len(self.records) > sample_limit:
            lines.append(f"Note: Validation sampled first {sample_limit} records for performance")
        if duplicate_values:
            lines.append(f"Duplicate sample: {duplicate_values[0]}")
        if issue_examples:
            lines.append("")
            lines.append("Issue examples:")
            lines.extend([f"- {item}" for item in issue_examples])

        self._write_audit_event(
            "integrity_check",
            f"records={len(self.records)} duplicates={duplicate_count} required_missing={required_missing}"
        )
        messagebox.showinfo("Integrity Check", "\n".join(lines))

    def _save_preview(self):
        if not self.excel_path:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        data = self._get_form_data()
        if not any(data.values()):
            messagebox.showwarning("Empty Form", "Please fill in at least one field to preview save.")
            return

        validation_errors = self._validate_form_data(data)
        id_header = self._get_primary_identifier_header()
        id_value = ""
        candidate_matches = []
        if id_header:
            id_value = (data.get(id_header, "") or "").strip()
            if id_value:
                candidate_matches = self._find_record_indices_by_identifier(id_value)

        target_idx = None
        mode = "new"
        if self.allow_duplicate_ids.get():
            mode = "new"
        elif self.selected_row is not None:
            target_idx = self.selected_row
            mode = "update"
        elif len(candidate_matches) == 1:
            target_idx = candidate_matches[0]
            mode = "update"
        elif len(candidate_matches) > 1:
            mode = "ambiguous"

        changed_headers = []
        if mode == "update" and target_idx is not None and target_idx < len(self.records):
            old = self.records[target_idx]
            for h in self.headers:
                before = self._normalize_lookup_value(old.get(h, ""))
                after = self._normalize_lookup_value(data.get(h, ""))
                if before != after:
                    changed_headers.append(h)
        else:
            for h in self.headers:
                if self._normalize_lookup_value(data.get(h, "")):
                    changed_headers.append(h)

        lines = ["Save Preview", ""]
        if mode == "update":
            lines.append(f"Action: Update existing row #{target_idx + 1}")
        elif mode == "ambiguous":
            lines.append("Action: Ambiguous (multiple existing records share this ID)")
            lines.append("Result: Save would require you to choose a target record")
        else:
            lines.append("Action: Create new row")

        if id_header and id_value:
            lines.append(f"Identifier: {id_header} = {id_value}")

        lines.append(f"Fields that would change: {len(changed_headers)}")
        if changed_headers:
            preview_cols = ", ".join(changed_headers[:10])
            lines.append(f"Changed columns: {preview_cols}")
            if len(changed_headers) > 10:
                lines.append(f"...and {len(changed_headers) - 10} more")

        if self.has_formula_cells:
            lines.append("Formula note: Formula cells remain protected during update operations")
        if self.truncated_rows > 0:
            lines.append("Partial-load note: Save action is blocked until full dataset is loaded")

        if validation_errors:
            lines.append("")
            lines.append("Validation issues to fix before save:")
            lines.extend([f"- {err}" for err in validation_errors[:8]])
            if len(validation_errors) > 8:
                lines.append(f"- ...and {len(validation_errors) - 8} more")
        else:
            lines.append("")
            lines.append("Validation: PASS")

        self._set_status("👁 Save preview generated.")
        messagebox.showinfo("Save Preview", "\n".join(lines))

    def _export_diagnostic_bundle(self):
        if not self.excel_path:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        base_name = datetime.datetime.now().strftime("efm_diagnostics_%Y%m%d_%H%M%S.zip")
        save_path = filedialog.asksaveasfilename(
            title="Save Diagnostic Bundle",
            defaultextension=".zip",
            initialfile=base_name,
            filetypes=[("Zip files", "*.zip")],
        )
        if not save_path:
            return

        app_dir = os.path.dirname(os.path.abspath(__file__))
        log_path = os.path.join(app_dir, "efm_app.log")
        meta_path = self._meta_path()
        audit_path = self._audit_log_path()

        included = []
        try:
            with zipfile.ZipFile(save_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("diagnostics.txt", "\n".join(self._build_diagnostics_lines()))
                included.append("diagnostics.txt")

                files_to_include = [
                    (log_path, "logs/efm_app.log"),
                    (os.path.join(app_dir, "requirements.txt"), "app/requirements.txt"),
                    (os.path.join(app_dir, "README.txt"), "app/README.txt"),
                    (os.path.join(app_dir, "RELEASE_CHECKLIST.txt"), "app/RELEASE_CHECKLIST.txt"),
                    (os.path.join(app_dir, "SMOKE_TEST_PLAN.txt"), "app/SMOKE_TEST_PLAN.txt"),
                    (meta_path, "workbook/workbook.efm_meta.json"),
                    (audit_path, "workbook/workbook.efm_audit.csv"),
                ]

                for src, arcname in files_to_include:
                    if src and os.path.exists(src):
                        zf.write(src, arcname=arcname)
                        included.append(arcname)

            self._write_audit_event("export_bundle", os.path.basename(save_path))
            self._set_status("📦 Diagnostic bundle exported.")
            messagebox.showinfo(
                "Bundle Exported",
                f"Diagnostic bundle created successfully.\n\nFile: {save_path}\nIncluded items: {len(included)}"
            )
        except Exception as exc:
            messagebox.showerror("Export Error", f"Could not export diagnostic bundle:\n{exc}")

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

    def _open_reorder_columns_dialog(self):
        if not self.excel_path or not self.headers:
            messagebox.showinfo("No File", "Please import an Excel file first.")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("Reorder Columns")
        dlg.transient(self.root)
        dlg.grab_set()
        dlg.configure(bg=C["white"])
        dlg.resizable(False, False)

        wrap = tk.Frame(dlg, bg=C["white"], padx=14, pady=12)
        wrap.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            wrap,
            text="Drag columns to reorder. Click Save to apply to Excel.",
            bg=C["white"],
            fg=C["text"],
            font=FONT_BODY,
            anchor="w",
            justify="left",
        ).pack(fill=tk.X, pady=(0, 8))

        list_frame = tk.Frame(wrap, bg=C["white"])
        list_frame.pack(fill=tk.BOTH, expand=True)

        lb = tk.Listbox(
            list_frame,
            height=16,
            width=52,
            bg=C["card"],
            fg=C["text"],
            font=FONT_BODY,
            selectbackground=C["accent"],
            activestyle="none",
            relief=tk.FLAT,
            bd=1,
        )
        lb.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        sb = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=lb.yview)
        lb.config(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)

        for h in self.headers:
            lb.insert(tk.END, h)

        drag_state = {"index": None}

        def _on_press(event):
            drag_state["index"] = lb.nearest(event.y)

        def _on_drag(event):
            if drag_state["index"] is None:
                return
            new_index = lb.nearest(event.y)
            old_index = drag_state["index"]
            if new_index == old_index:
                return

            item = lb.get(old_index)
            lb.delete(old_index)
            lb.insert(new_index, item)
            lb.selection_clear(0, tk.END)
            lb.selection_set(new_index)
            drag_state["index"] = new_index

        def _on_release(_event):
            drag_state["index"] = None

        lb.bind("<Button-1>", _on_press)
        lb.bind("<B1-Motion>", _on_drag)
        lb.bind("<ButtonRelease-1>", _on_release)

        btn_row = tk.Frame(wrap, bg=C["white"])
        btn_row.pack(fill=tk.X, pady=(10, 0))

        def _save_order():
            new_headers = list(lb.get(0, tk.END))
            self._apply_reordered_columns(new_headers)
            dlg.destroy()

        RoundedButton(btn_row, "Cancel", dlg.destroy,
                      bg=C["muted"], width=100, height=34).pack(side=tk.RIGHT, padx=(8, 0))
        RoundedButton(btn_row, "Save", _save_order,
                      bg=C["accent2"], width=100, height=34).pack(side=tk.RIGHT)

    def _move_column(self, ws, from_idx: int, to_idx: int):
        if from_idx == to_idx:
            return

        max_row = max(ws.max_row, self.header_row)
        temp_idx = ws.max_column + 1
        from_letter = get_column_letter(from_idx)
        to_letter = get_column_letter(to_idx)
        temp_letter = get_column_letter(temp_idx)

        src_range = f"{from_letter}1:{from_letter}{max_row}"
        temp_range = f"{temp_letter}1:{temp_letter}{max_row}"

        # Move source column to temporary slot.
        ws.move_range(src_range, rows=0, cols=(temp_idx - from_idx), translate=True)

        if from_idx < to_idx:
            # Shift middle block left.
            block_start = get_column_letter(from_idx + 1)
            block_end = to_letter
            block_range = f"{block_start}1:{block_end}{max_row}"
            ws.move_range(block_range, rows=0, cols=-1, translate=True)
        else:
            # Shift middle block right.
            block_start = to_letter
            block_end = get_column_letter(from_idx - 1)
            block_range = f"{block_start}1:{block_end}{max_row}"
            ws.move_range(block_range, rows=0, cols=1, translate=True)

        # Move temp column into final position.
        ws.move_range(temp_range, rows=0, cols=(to_idx - temp_idx), translate=True)

    def _reorder_column_dimensions(self, ws, old_headers, new_headers):
        old_dim = {}
        for idx, header in enumerate(old_headers, start=1):
            letter = get_column_letter(idx)
            d = ws.column_dimensions[letter]
            old_dim[header] = {
                "width": d.width,
                "hidden": d.hidden,
                "outline": d.outlineLevel,
                "bestFit": getattr(d, "bestFit", None),
            }

        for idx, header in enumerate(new_headers, start=1):
            letter = get_column_letter(idx)
            d = ws.column_dimensions[letter]
            val = old_dim.get(header, {})
            d.width = val.get("width", d.width)
            d.hidden = val.get("hidden", d.hidden)
            d.outlineLevel = val.get("outline", d.outlineLevel)
            if val.get("bestFit") is not None:
                d.bestFit = val.get("bestFit")

    def _worksheet_advanced_objects(self, ws):
        problems = []
        if len(getattr(ws, "_tables", {})) > 0:
            problems.append("Excel Tables")
        if len(getattr(ws, "_charts", [])) > 0:
            problems.append("Charts")
        if len(getattr(ws, "_images", [])) > 0:
            problems.append("Images")
        if len(getattr(ws, "_pivots", [])) > 0:
            problems.append("Pivot references")
        return problems

    def _apply_reordered_columns(self, new_headers):
        if not self._ensure_full_dataset_loaded("Column reorder"):
            return

        old_headers = list(self.headers)
        if new_headers == old_headers:
            self._set_status("Column order unchanged.")
            return

        if sorted(new_headers) != sorted(old_headers):
            messagebox.showerror("Reorder Error", "Column list mismatch detected. Try again.")
            return

        try:
            if self._check_external_change_before_write():
                return

            self._create_backup("reorder_columns")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]

            unsupported = self._worksheet_advanced_objects(ws)
            if unsupported:
                messagebox.showwarning(
                    "Reorder Blocked",
                    "Column drag/reorder is disabled for this sheet because it contains: "
                    + ", ".join(unsupported)
                    + "\n\nThis prevents possible workbook corruption."
                )
                return

            # Work on a live header list and move columns into target positions.
            current_headers = list(old_headers)
            for target_idx, header in enumerate(new_headers, start=1):
                current_idx = current_headers.index(header) + 1
                if current_idx == target_idx:
                    continue

                self._move_column(ws, current_idx, target_idx)
                moved = current_headers.pop(current_idx - 1)
                current_headers.insert(target_idx - 1, moved)

            self._reorder_column_dimensions(ws, old_headers, new_headers)

            self._save_workbook_safe(wb)
            self.last_modified = os.path.getmtime(self.excel_path)
            self.workbook = load_workbook(self.excel_path, data_only=True)

            prev_sel = self.selected_row
            self._load_sheet(self.current_sheet)
            if prev_sel is not None and prev_sel < len(self.records):
                self.selected_row = prev_sel
                self._populate_form(self.records[prev_sel])
                self.lbl_form_mode.config(text="✏️  Editing Record")
                self.lbl_record_num.config(text=f" #{prev_sel + 1} ")

            self._set_status("✅  Columns reordered successfully.")
            self._write_audit_event("reorder_columns", ", ".join(new_headers))
        except PermissionError:
            messagebox.showerror("File Locked", "Close the Excel file in Excel first.")
        except Exception as exc:
            messagebox.showerror("Reorder Error", str(exc))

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

        tk.Label(wrap, text="Formula (Optional)", bg=C["white"], fg=C["label"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        formula_var = tk.StringVar()
        formula_border = tk.Frame(wrap, bg=C["white"], highlightthickness=1,
                                  highlightbackground="#000000", highlightcolor="#000000")
        formula_border.pack(fill=tk.X, pady=(4, 4))
        formula_entry = tk.Entry(
            formula_border,
            textvariable=formula_var,
            font=FONT_BODY,
            bg=C["form_input_bg"],
            fg=C["form_input_fg"],
            relief=tk.FLAT,
            insertbackground=C["form_input_fg"],
            bd=0,
        )
        formula_entry.pack(fill=tk.X, ipady=6, padx=8)
        tk.Label(
            wrap,
            text="Examples: =B2+C2, =D2/E2, =SUM(B2:D2)",
            bg=C["white"],
            fg=C["muted"],
            font=FONT_SMALL,
            anchor="w",
            justify="left",
        ).pack(fill=tk.X, pady=(0, 12))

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
                col_name_var.get(), data_type_var.get(), form_type_var.get(), formula_var.get(), dlg
            ),
            bg=C["accent2"], width=100, height=34
        ).pack(side=tk.RIGHT)

        name_entry.focus_set()

    def _save_new_column(self, col_name: str, data_type: str, form_type: str, formula: str = "", dialog=None):
        if not self._ensure_full_dataset_loaded("Add column"):
            return

        clean_name = " ".join((col_name or "").replace("\r", " ").replace("\n", " ").split())
        if not clean_name:
            messagebox.showwarning("Invalid Name", "Column name cannot be empty.")
            return

        existing = {h.lower() for h in self.headers}
        if clean_name.lower() in existing:
            messagebox.showwarning("Duplicate Column", "A column with this name already exists.")
            return

        formula_text = (formula or "").strip()
        if formula_text and not formula_text.startswith("="):
            formula_text = f"={formula_text}"

        try:
            if self._check_external_change_before_write():
                return
            self._create_backup("add_column")
            wb = load_workbook(self.excel_path)
            ws = wb[self.current_sheet]
            new_col_idx = ws.max_column + 1
            ws.cell(row=self.header_row, column=new_col_idx, value=clean_name)

            # Optional: apply formula to existing data rows. Row references are translated per row.
            if formula_text:
                target_rows = sorted({r for r in self.record_rows if r >= self.data_start_row})
                if target_rows:
                    col_letter = get_column_letter(new_col_idx)
                    origin_row = target_rows[0]
                    origin_cell = f"{col_letter}{origin_row}"
                    for row_num in target_rows:
                        target_cell = f"{col_letter}{row_num}"
                        if row_num == origin_row:
                            translated = formula_text
                        else:
                            try:
                                translated = Translator(formula_text, origin=origin_cell).translate_formula(target_cell)
                            except Exception:
                                translated = formula_text
                        ws.cell(row=row_num, column=new_col_idx, value=translated)

            self._save_workbook_safe(wb)

            self.custom_col_types[clean_name] = form_type
            self.added_column_data_types[clean_name] = (data_type or "Text").lower()
            self.added_columns.add(clean_name)
            if not self._save_meta_for_file():
                messagebox.showerror(
                    "Metadata Warning",
                    "Column was added to Excel, but app metadata could not be saved. "
                    "Please check file permissions for the .efm_meta.json file."
                )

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
            details = clean_name if not formula_text else f"{clean_name} [formula]"
            self._write_audit_event("add_column", details)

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
        if not self._ensure_full_dataset_loaded("Delete column"):
            return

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
            if not self._save_meta_for_file():
                messagebox.showerror(
                    "Metadata Warning",
                    "Column was deleted from Excel, but app metadata could not be saved. "
                    "Please check file permissions for the .efm_meta.json file."
                )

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
        if not self._ensure_full_dataset_loaded("Clear column value"):
            return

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
            current_value = ws.cell(row=row_num, column=col_idx).value
            if self._is_formula_value(current_value):
                messagebox.showinfo(
                    "Formula Protected",
                    f"'{header}' contains a formula for this record and was not cleared."
                )
                return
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
        if not self._ensure_full_dataset_loaded("Save record"):
            return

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
                duplicate_matches = self._find_record_indices_by_identifier(id_value)
                duplicate_idx = duplicate_matches[0] if duplicate_matches else None
                if not self.allow_duplicate_ids.get():
                    if self.selected_row is None and duplicate_idx is not None:
                        if len(duplicate_matches) > 1:
                            chosen = self._choose_record_from_matches(
                                duplicate_matches,
                                title="Select Existing Record",
                                prompt=(
                                    "This ID already exists in multiple rows. "
                                    "Choose which record should be updated:"
                                )
                            )
                            if chosen is None:
                                return
                            self.selected_row = chosen
                        else:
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
            saved_row_num = None
            if self.selected_row is not None:
                row_num = self.record_rows[self.selected_row]
                old_record = dict(self.records[self.selected_row])
                for ci, h in enumerate(self.headers, 1):
                    existing_cell_value = ws.cell(row=row_num, column=ci).value
                    if self._is_formula_value(existing_cell_value):
                        # Never overwrite formula cells while editing rows.
                        continue
                    new_text = data.get(h, "")
                    old_text = old_record.get(h, "")
                    if self._normalize_lookup_value(new_text) == self._normalize_lookup_value(old_text):
                        # Keep untouched cells as-is to preserve formulas and native Excel types.
                        continue
                    ws.cell(row=row_num, column=ci, value=self._coerce_value_for_excel(h, new_text))
                self.records[self.selected_row] = data
                saved_row_num = row_num
                msg = "✅  Record updated successfully!"
            else:
                next_row = self._next_insert_row(ws)
                self._apply_new_record_row_formatting(ws, next_row)
                for ci, h in enumerate(self.headers, 1):
                    source_row = next_row - 1
                    source_formula = None
                    if source_row >= self.data_start_row:
                        source_formula = ws.cell(row=source_row, column=ci).value

                    if self._is_formula_value(source_formula):
                        ws.cell(
                            row=next_row,
                            column=ci,
                            value=self._translated_formula(source_formula, source_row, next_row, ci)
                        )
                        continue

                    ws.cell(row=next_row, column=ci, value=self._coerce_value_for_excel(h, data.get(h, "")))
                self.records.append(data)
                self.record_rows.append(next_row)
                self.selected_row = len(self.records) - 1
                inserted_new = True
                saved_row_num = next_row
                msg = "✅  New record added successfully!"

            self._save_workbook_safe(wb)
            self.last_modified = os.path.getmtime(self.excel_path)
            search_text = self.search_var.get()

            # Reload from data_only workbook so formula/result fields stay in sync with actual sheet values.
            self.workbook = load_workbook(self.excel_path, data_only=True)
            self._load_sheet(self.current_sheet)
            self._refresh_list(search_text)
            self._update_stats()

            # Keep context on the saved record to prevent accidental duplicate entry.
            if saved_row_num in self.record_rows:
                self.selected_row = self.record_rows.index(saved_row_num)
                self.is_new = False
                self._populate_form(self.records[self.selected_row])
                self.lbl_form_mode.config(text="✏️  Editing Record")
                self.lbl_record_num.config(text=f" #{self.selected_row + 1} ")
            else:
                self._clear_form()
                self.lbl_form_mode.config(text="📝  Select a record or click New Record")
                self.lbl_record_num.config(text="")
            self._set_status("✅  Record saved successfully.")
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
        if not self._ensure_full_dataset_loaded("Delete record"):
            return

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
            while not self._shutdown_event.wait(2.5):
                if self._is_closing:
                    break
                if self.excel_path and self.watching and not self._busy_io:
                    try:
                        mtime = os.path.getmtime(self.excel_path)
                        if self.last_modified and mtime > self.last_modified + 0.5:
                            self.last_modified = mtime
                            if not self._is_closing:
                                try:
                                    self._safe_after(0, self._auto_reload)
                                except RuntimeError as exc:
                                    self.logger.warning(f"Watcher callback skipped (UI not ready): {exc}")
                    except Exception as exc:
                        if self._is_closing:
                            continue
                        try:
                            self._safe_after(0, lambda e=exc: self._log_nonfatal("File watcher could not read modification time", e))
                        except RuntimeError as callback_exc:
                            self.logger.warning(
                                f"Watcher error callback skipped (UI not ready): {callback_exc}; original: {exc}"
                            )

        threading.Thread(target=_watch, daemon=True).start()

    def _auto_reload(self):
        try:
            if self._is_closing or self._busy_io:
                return
            if self.form_dirty:
                self.lbl_refresh.config(text="⚠ Unsaved edits detected. Reload skipped.")
                self._safe_after(5000, lambda: self.lbl_refresh.config(text=""))
                return
            self.workbook = load_workbook(self.excel_path, data_only=True)
            prev_sel = self.selected_row
            self._load_sheet(self.current_sheet)
            if prev_sel is not None and prev_sel < len(self.records):
                self.selected_row = prev_sel
                self._populate_form(self.records[prev_sel])
            self.lbl_refresh.config(text="🔄 Auto-refreshed from Excel")
            self._safe_after(4000, lambda: self.lbl_refresh.config(text=""))
            self._set_status("🔄  Excel file changed — form auto-updated")
        except Exception as exc:
            self._log_nonfatal("Auto-reload failed", exc)

    # ══════════════════════════════════════════
    # HELPERS
    # ══════════════════════════════════════════

    def _update_stats(self):
        self.lbl_total.config(text=str(len(self.records)))
        self.lbl_cols.config(text=str(len(self.headers)))

    def _log_nonfatal(self, context: str, exc=None):
        if self._is_closing:
            return
        now = time.time()
        last_seen = self._nonfatal_last.get(context, 0)
        if now - last_seen < 4:
            return
        self._nonfatal_last[context] = now

        details = context if exc is None else f"{context}: {exc}"
        self.logger.warning(details)

        def _update_refresh_label():
            self.lbl_refresh.config(text=f"⚠ {context}")
            self._safe_after(4000, lambda: self.lbl_refresh.config(text=""))

        try:
            if threading.current_thread() is threading.main_thread():
                _update_refresh_label()
            else:
                self._safe_after(0, _update_refresh_label)
        except Exception:
            pass

    def _set_status(self, msg: str):
        if self._is_closing:
            return
        self.lbl_status.config(text=msg)
        self._safe_after(8000, lambda: self.lbl_status.config(
            text="Ready  •  Use the form to add or edit records"))


# ─────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app  = ExcelFormApp(root)
    root.mainloop()
