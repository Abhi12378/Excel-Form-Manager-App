import os
import shutil
import tempfile
import time
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import messagebox
from openpyxl import load_workbook

from main import ExcelFormApp


def patch_messagebox():
    def _showinfo(title, message, **kwargs):
        print(f"INFO: {title}: {message}")
        return None

    def _showwarning(title, message, **kwargs):
        print(f"WARN: {title}: {message}")
        return None

    def _showerror(title, message, **kwargs):
        print(f"ERROR: {title}: {message}")
        return None

    def _askyesno(title, message, **kwargs):
        print(f"ASKYESNO: {title}: returning Yes")
        return True

    def _askyesnocancel(title, message, **kwargs):
        print(f"ASKYESNOCANCEL: {title}: returning No")
        return False

    messagebox.showinfo = _showinfo
    messagebox.showwarning = _showwarning
    messagebox.showerror = _showerror
    messagebox.askyesno = _askyesno
    messagebox.askyesnocancel = _askyesnocancel


def set_widget_value(app, ctype, widget, value):
    if ctype == "multiline":
        widget.delete("1.0", tk.END)
        widget.insert("1.0", value)
    elif ctype in ("gender", "dropdown"):
        widget.set(value)
    else:
        widget.delete(0, tk.END)
        widget.insert(0, value)


def choose_test_value(ctype, existing_values):
    if ctype == "number":
        return "12345"
    if ctype == "date":
        return time.strftime("%d/%m/%Y")
    if ctype == "email":
        return "autotest@example.com"
    if ctype == "phone":
        return "9999999999"
    if ctype == "gender":
        return "Other"
    if ctype == "dropdown":
        if existing_values:
            return existing_values[0]
        return "AutoValue"
    if ctype == "multiline":
        return "Automated smoke test entry"
    return "AutoValue"


def find_editable_header(app):
    for h in app.headers:
        if not app._is_identifier_header(h):
            return h
    return app.headers[0] if app.headers else None


def run_for_workbook(xlsx_path: Path):
    print(f"\n--- Testing workbook: {xlsx_path.name} ---")
    root = tk.Tk()
    root.withdraw()
    app = ExcelFormApp(root)
    app._choose_record_from_matches = lambda indices, title="", prompt="": (indices[0] if indices else None)

    try:
        app.excel_path = str(xlsx_path)
        app.last_modified = os.path.getmtime(str(xlsx_path))
        app._load_excel()
        if not app.current_sheet:
            raise RuntimeError("No sheet loaded")

        # Add record
        app.allow_duplicate_ids.set(True)
        app._new_record()
        for header, (ctype, widget) in app.form_widgets.items():
            values = []
            if ctype == "dropdown":
                values = sorted(set(r.get(header, "") for r in app.records if r.get(header, "")))
            set_widget_value(app, ctype, widget, choose_test_value(ctype, values))
        app._save_record()

        # Edit first record
        if app.records:
            app.selected_row = 0
            app.is_new = False
            app._populate_form(app.records[0])
            target_header = find_editable_header(app)
            if target_header and target_header in app.form_widgets:
                ctype, widget = app.form_widgets[target_header]
                set_widget_value(app, ctype, widget, "EditedBySmoke")
            app._save_record()

        # Search and open
        query_value = ""
        if app.records:
            id_header = app._get_primary_identifier_header()
            if id_header:
                query_value = app.records[0].get(id_header, "")
            else:
                query_value = app.records[0].get(app.headers[0], "")
        if query_value:
            app.search_var.set(str(query_value))
            app._open_record_from_search()

        # Add and clear a new column value
        new_col = "AUTO_TEST_COL"
        if new_col not in [h.lower() for h in app.headers]:
            app._save_new_column(new_col, "Text", "text", None)
        if app.records and new_col in app.headers:
            app.selected_row = 0
            app.is_new = False
            app._populate_form(app.records[0])
            app._clear_added_column_for_selected_record(new_col)

        # External edit and auto reload
        wb = load_workbook(str(xlsx_path))
        ws = wb[app.current_sheet]
        edit_row = max(app.data_start_row, app.data_start_row)
        edit_col = 1
        ws.cell(row=edit_row, column=edit_col, value=f"ExternalEdit_{int(time.time())}")
        wb.save(str(xlsx_path))
        app._auto_reload()

        # Delete last record (cleanup path)
        if app.records:
            app.selected_row = len(app.records) - 1
            app.is_new = False
            app._delete_record()

        # Restore latest backup
        app._restore_latest_backup()

        # Short soak cycles
        for i in range(3):
            wb2 = load_workbook(str(xlsx_path))
            ws2 = wb2[app.current_sheet]
            ws2.cell(row=app.data_start_row, column=1, value=f"Soak_{i}_{int(time.time())}")
            wb2.save(str(xlsx_path))
            app._auto_reload()
            time.sleep(0.2)

        print("RESULT: PASS")
        return True
    except Exception as exc:
        print(f"RESULT: FAIL ({exc})")
        traceback.print_exc()
        return False
    finally:
        try:
            app._on_close()
        except Exception:
            pass
        try:
            root.destroy()
        except Exception:
            pass


def main():
    patch_messagebox()

    root_dir = Path(__file__).resolve().parent
    xlsx_files = sorted(root_dir.glob("*.xlsx"), key=lambda p: p.stat().st_size, reverse=True)
    if not xlsx_files:
        print("No xlsx files found.")
        return 1

    temp_dir = Path(tempfile.mkdtemp(prefix="efm_smoke_"))
    print(f"Using temporary test directory: {temp_dir}")

    copied = []
    for src in xlsx_files[:2]:
        dst = temp_dir / src.name
        shutil.copy2(src, dst)
        copied.append(dst)

    all_ok = True
    for path in copied:
        ok = run_for_workbook(path)
        all_ok = all_ok and ok

    print("\nSummary")
    print("-------")
    print(f"Workbooks tested: {len(copied)}")
    print(f"Overall: {'PASS' if all_ok else 'FAIL'}")

    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
