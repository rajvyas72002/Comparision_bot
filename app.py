"""
Master Delta Tool — DearPyGui app
----------------------------------
Drag the 3 input files onto the window (or use Browse), click Run, then
Save/Download the two output Excel files.

Works for any division's master file (Balotra, or any other) — just drop
it into the "Division master file" slot.

Requires (pip install):
    dearpygui
    DearPyGui-DragAndDrop      (Windows-only OS drag & drop from Explorer)
If DearPyGui-DragAndDrop isn't installed, the app still works — just use
the Browse buttons instead of dragging.

Run:
    python app.py
"""
import os
import sys
import threading
import traceback
from datetime import datetime

import dearpygui.dearpygui as dpg
from openpyxl import load_workbook

import engine

try:
    import DearPyGui_DragAndDrop as dpg_dnd
    HAS_DND = True
except ImportError:
    HAS_DND = False

try:
    import tkinter as tk
    from tkinter import filedialog
    HAS_TK = True
except ImportError:
    HAS_TK = False


# ---------------------------------------------------------------- state ----
class State:
    master_path = None
    wc_path = None
    template_path = None
    output_dir = None
    running = False
    upload_out = None
    changes_out = None


S = State()

SLOT_MASTER = "slot_master"
SLOT_WC = "slot_wc"
SLOT_TEMPLATE = "slot_template"
STATUS_TEXT = "status_text"
RUN_BUTTON = "run_button"
RESULT_GROUP = "result_group"
RESULT_TEXT = "result_text"
OPEN_FOLDER_BTN = "open_folder_btn"


# ------------------------------------------------------------ utilities ----
def _xlsx_sheet_names(path):
    try:
        wb = load_workbook(path, read_only=True)
        names = wb.sheetnames
        wb.close()
        return names
    except Exception:
        return []


def _xlsx_header_row(path, sheet_name=None):
    try:
        wb = load_workbook(path, read_only=True)
        ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]
        header = next(ws.iter_rows(max_row=1, values_only=True), ())
        wb.close()
        return [str(h).strip().lower() if h else "" for h in header]
    except Exception:
        return []


def classify_path(path):
    """Guess which of the 3 inputs a dropped/browsed file is, by content + extension.
    Works for any division's master file — no filename/division assumptions."""
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        return "wc"

    if ext in (".xlsx", ".xlsm"):
        sheets = _xlsx_sheet_names(path)
        # The WFM upload template has this distinctive lookup sheet — reliable fingerprint
        if "ref_project_masters_lov" in sheets:
            return "template"
        # Division master files (Balotra-style) have a 'kno' column up front
        header = _xlsx_header_row(path, sheets[0] if sheets else None)
        if "kno" in header:
            return "master"
        # Fallback: unrecognised xlsx — let the user assign it manually
        return None

    return None


def set_slot_text(slot_tag, path):
    label = os.path.basename(path) if path else "(drop file here or click Browse)"
    dpg.set_value(slot_tag, label)
    color = (140, 230, 140) if path else (160, 160, 160)
    dpg.configure_item(slot_tag, color=color)


def update_run_button_state():
    ready = all([S.master_path, S.wc_path, S.template_path]) and not S.running
    dpg.configure_item(RUN_BUTTON, enabled=ready)


def set_status(msg):
    dpg.set_value(STATUS_TEXT, msg)


def assign_file(path):
    kind = classify_path(path)
    if kind == "master":
        S.master_path = path
        set_slot_text(SLOT_MASTER, path)
    elif kind == "wc":
        S.wc_path = path
        set_slot_text(SLOT_WC, path)
    elif kind == "template":
        S.template_path = path
        set_slot_text(SLOT_TEMPLATE, path)
    else:
        set_status(f"Couldn't tell what '{os.path.basename(path)}' is — use a Browse button instead.")
        return
    update_run_button_state()


# ------------------------------------------------------------- handlers ----
def on_drop(data, keys):
    if not data:
        return
    paths = data if isinstance(data, list) else [data]
    for p in paths:
        if os.path.isfile(p):
            assign_file(p)


def browse_for(kind):
    if not HAS_TK:
        set_status("tkinter not available — cannot open file browser.")
        return
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askopenfilename(
        title=f"Select {kind} file",
        filetypes=[("Excel/CSV files", "*.xlsx *.xlsm *.csv"), ("All files", "*.*")]
    )
    root.destroy()
    if path:
        if kind == "Division master":
            S.master_path = path
            set_slot_text(SLOT_MASTER, path)
        elif kind == "WC Consumer Master":
            S.wc_path = path
            set_slot_text(SLOT_WC, path)
        elif kind == "Template":
            S.template_path = path
            set_slot_text(SLOT_TEMPLATE, path)
        update_run_button_state()


def browse_output_dir():
    if not HAS_TK:
        return
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    path = filedialog.askdirectory(title="Choose folder to save output files")
    root.destroy()
    if path:
        S.output_dir = path
        dpg.set_value("output_dir_text", path)


def run_pipeline_thread():
    S.running = True
    update_run_button_state()
    dpg.configure_item(RESULT_GROUP, show=False)
    try:
        out_dir = S.output_dir or os.path.dirname(S.wc_path)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        upload_out = os.path.join(out_dir, f"WC_Consumer_Master_Delta_Upload_{ts}.xlsx")
        changes_out = os.path.join(out_dir, f"Master_Change_Report_{ts}.xlsx")

        def progress(msg):
            dpg.set_value(STATUS_TEXT, msg)

        matched, unmatched, delta_count = engine.run_pipeline(
            S.master_path, S.wc_path, S.template_path,
            upload_out, changes_out, progress_cb=progress,
        )
        S.upload_out = upload_out
        S.changes_out = changes_out

        dpg.set_value(RESULT_TEXT,
                      f"Matched: {matched:,}   Unmatched (skipped): {unmatched:,}\n"
                      f"Rows with changes: {delta_count:,}\n\n"
                      f"Saved:\n  {upload_out}\n  {changes_out}")
        dpg.configure_item(RESULT_GROUP, show=True)
        set_status("Done.")
    except engine.EngineError as e:
        set_status(f"Error: {e}")
    except Exception:
        set_status("Unexpected error — see details below.")
        dpg.set_value(RESULT_TEXT, traceback.format_exc())
        dpg.configure_item(RESULT_GROUP, show=True)
    finally:
        S.running = False
        update_run_button_state()


def on_run_clicked():
    if S.running:
        return
    threading.Thread(target=run_pipeline_thread, daemon=True).start()


def open_output_folder():
    out_dir = S.output_dir or (os.path.dirname(S.wc_path) if S.wc_path else None)
    if not out_dir:
        return
    if sys.platform.startswith("win"):
        os.startfile(out_dir)
    elif sys.platform == "darwin":
        os.system(f'open "{out_dir}"')
    else:
        os.system(f'xdg-open "{out_dir}"')


# ------------------------------------------------------------------- UI ----
def build_ui():
    dpg.create_context()

    with dpg.font_registry():
        pass  # default font is fine; swap in a .ttf here if you want a custom look

    with dpg.window(tag="main_window", label="Master Delta Tool"):
        dpg.add_text("Division Master → WC Consumer Master Delta Tool", color=(230, 230, 230))
        dpg.add_text("Drag files onto a slot below, or click Browse. Then Run.",
                      color=(160, 160, 160))
        dpg.add_separator()

        with dpg.group(horizontal=True):
            with dpg.child_window(width=260, height=110, border=True):
                dpg.add_text("1. Division master file (.xlsx)")
                dpg.add_text("(drop file here or click Browse)", tag=SLOT_MASTER, wrap=240)
                dpg.add_button(label="Browse...", callback=lambda: browse_for("Division master"))

            with dpg.child_window(width=260, height=110, border=True):
                dpg.add_text("2. WC Consumer Master (.csv)")
                dpg.add_text("(drop file here or click Browse)", tag=SLOT_WC, wrap=240)
                dpg.add_button(label="Browse...", callback=lambda: browse_for("WC Consumer Master"))

            with dpg.child_window(width=260, height=110, border=True):
                dpg.add_text("3. WFM upload template (.xlsx)")
                dpg.add_text("(drop file here or click Browse)", tag=SLOT_TEMPLATE, wrap=240)
                dpg.add_button(label="Browse...", callback=lambda: browse_for("Template"))

        dpg.add_spacer(height=8)
        with dpg.group(horizontal=True):
            dpg.add_text("Save outputs to:")
            dpg.add_text("(same folder as WC file, by default)", tag="output_dir_text", color=(160, 160, 160))
            dpg.add_button(label="Choose folder...", callback=browse_output_dir)

        dpg.add_spacer(height=8)
        dpg.add_button(label="Run Comparison", tag=RUN_BUTTON, callback=on_run_clicked,
                        enabled=False, width=200, height=36)

        dpg.add_spacer(height=6)
        dpg.add_text("", tag=STATUS_TEXT, color=(200, 200, 100))

        dpg.add_spacer(height=10)
        with dpg.group(tag=RESULT_GROUP, show=False):
            dpg.add_separator()
            dpg.add_text("Result", color=(140, 230, 140))
            dpg.add_text("", tag=RESULT_TEXT, wrap=780)
            dpg.add_button(label="Open output folder", tag=OPEN_FOLDER_BTN, callback=open_output_folder)

    if HAS_DND:
        dpg_dnd.initialize()
        dpg_dnd.set_drop(on_drop)
    else:
        dpg.set_value(STATUS_TEXT,
                       "Note: drag-and-drop from Explorer needs 'pip install DearPyGui-DragAndDrop'. "
                       "Use Browse for now.")

    dpg.create_viewport(title="Master Delta Tool", width=850, height=560)
    dpg.setup_dearpygui()
    dpg.show_viewport()
    dpg.set_primary_window("main_window", True)
    dpg.start_dearpygui()
    dpg.destroy_context()


if __name__ == "__main__":
    build_ui()