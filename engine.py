"""
engine.py — Core comparison logic for Balotra vs WC Consumer Master delta detection.
Kept separate from the GUI so it can be tested/run headless and reused.
"""
import csv
import uuid
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment

# ---- Lookup UUIDs (from ref_project_masters_lov in the WFM upload template) ----
CONSUMER_STATUS_UUID = {
    "N": "4186cb8a-641f-4dbd-87c9-42a6be65bc69",
    "R": "e6afae81-ae20-4f3e-9108-fadad6ea69c1",
    "P": "1d664be7-46b6-4e36-ace9-8487f4f927b3",
    "D": "6bce0e8f-d906-4ef2-8ded-c54210be9886",
    "T": "ffc94f70-baea-4e20-bb7b-a5d7dd2f62d5",
}
SANLOAD_UNIT_UUID = {
    "KW": "fca7faf2-fa04-443b-94af-8ad404c87cbb",
    "HP": "a358b536-8e14-4254-bc89-ccca2f13fbe3",
}
METER_STATUS_UUID = {
    "R": "5339df35-f8d6-44ad-a362-644260ad888e",   # OK
    "B": "4ce9b6ad-0874-4a2f-9a8e-4550e1ec4ef0",   # Meter Burnt
    "D": "e5a628b8-d1c4-4932-830f-48e3bfb88c52",   # Defective
    "S": "a7b972f7-3541-41b2-8375-809863fc60d6",   # Meter Dead Stop
    "1": "0a9f419d-1461-42c1-9417-206f6480d23e",   # Other
}
# Balotra codes with no direct WFM match -> collapsed to Defective (D)
METER_STATUS_FALLBACK_TO_D = {"L", "W", "A", "F", "N"}

METER_STATUS_LABEL = {"R": "OK", "B": "Meter Burnt", "D": "Defective", "S": "Meter Dead Stop", "1": "Other"}
CONSUMER_STATUS_LABEL = {"N": "New Consumer", "R": "Regular", "P": "Permanent Disconnect",
                          "D": "Disconnected", "T": "Temporary Disconnect"}

WC_STATUS_TEXT_TO_CODE = {
    "New Consumer": "N", "Regular": "R",
    "Permanent Disconnect": "P", "Disconnected": "D",
}
WC_METER_STATUS_TEXT_TO_CODE = {
    "OK": "R", "Meter Burnt": "B", "Defective": "D",
    "Meter Dead Stop": "S", "Other": "1",
}

FIELD_LABELS = {
    "account_number": "Account Number",
    "consumer_status": "Consumer Status",
    "sanctioned_load_unit": "Sanctioned Load Unit",
    "sanctioned_load": "Sanctioned Load",
    "meter_serial_no": "Old Meter Number",
    "meter_status": "Meter Status",
}


class EngineError(Exception):
    pass


def load_balotra(path, progress_cb=None):
    """Return dict: kno (str) -> dict of relevant Balotra fields."""
    wb = load_workbook(path, read_only=True)
    if "Sheet1" in wb.sheetnames:
        ws = wb["Sheet1"]
    else:
        ws = wb[wb.sheetnames[0]]
    data = {}
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True)):
        kno = row[1]
        if kno is None:
            continue
        kno = str(kno).strip()
        data[kno] = {
            "accno": str(row[3]).strip() if row[3] is not None else "",
            "consumerstatus": (row[8] or "").strip(),
            "sanload": row[10],
            "kworhp": (row[14] or "").strip().upper(),
            "meterno": str(row[16]).strip() if row[16] is not None else "",
            "mtrstatus": (row[19] or "").strip().upper(),
        }
        if progress_cb and i % 20000 == 0:
            progress_cb(f"Loading Balotra... {i:,} rows")
    wb.close()
    return data


def normalize_load(val):
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return str(val).strip()


def meter_status_code_for(raw_code):
    raw_code = (raw_code or "").strip().upper()
    if raw_code in METER_STATUS_FALLBACK_TO_D:
        return "D"
    return raw_code


def compare_and_collect(balotra_data, wc_csv_path, progress_cb=None):
    """Walk WC csv, compare each matched row against Balotra, collect deltas + change detail."""
    deltas = []          # rows for the WFM upload file
    change_details = []  # rows for the "what changed" report (old vs new per field)
    seen_kno = set()
    matched = 0
    unmatched = 0

    with open(wc_csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        required = {"Consumer Number", "Account Number", "Consumer Status",
                    "Sanctioned Load", "Sanctioned Load Unit", "Meter Serial Number", "Meter Status"}
        missing = required - set(reader.fieldnames or [])
        if missing:
            raise EngineError(f"WC file is missing expected columns: {', '.join(sorted(missing))}")

        for i, row in enumerate(reader):
            if progress_cb and i % 20000 == 0:
                progress_cb(f"Comparing... {i:,} rows")

            kno = (row.get("Consumer Number") or "").strip()
            if not kno or kno in seen_kno:
                continue
            seen_kno.add(kno)

            b = balotra_data.get(kno)
            if b is None:
                unmatched += 1
                continue
            matched += 1

            wc_account = (row.get("Account Number") or "").strip()
            wc_status_text = (row.get("Consumer Status") or "").strip()
            wc_status_code = WC_STATUS_TEXT_TO_CODE.get(wc_status_text, "")
            wc_sanload = row.get("Sanctioned Load")
            wc_sanload_unit = (row.get("Sanctioned Load Unit") or "").strip().upper()
            wc_meterno = (row.get("Meter Serial Number") or "").strip()
            wc_meter_status_text = (row.get("Meter Status") or "").strip()
            wc_mtrstatus_code = WC_METER_STATUS_TEXT_TO_CODE.get(wc_meter_status_text, "")

            b_mtrstatus_code = meter_status_code_for(b["mtrstatus"])

            field_changes = []  # list of (field_key, old_display, new_display)

            if b["accno"] and wc_account != b["accno"]:
                field_changes.append(("account_number", wc_account, b["accno"]))
            if b["consumerstatus"] and wc_status_code != b["consumerstatus"]:
                field_changes.append(("consumer_status", wc_status_text,
                                       CONSUMER_STATUS_LABEL.get(b["consumerstatus"], b["consumerstatus"])))
            if normalize_load(wc_sanload) != normalize_load(b["sanload"]):
                field_changes.append(("sanctioned_load", wc_sanload, b["sanload"]))
            if b["kworhp"] and wc_sanload_unit != b["kworhp"]:
                field_changes.append(("sanctioned_load_unit", wc_sanload_unit, b["kworhp"]))
            if b["meterno"] and wc_meterno != b["meterno"]:
                field_changes.append(("meter_serial_no", wc_meterno, b["meterno"]))
            if b_mtrstatus_code and wc_mtrstatus_code != b_mtrstatus_code:
                field_changes.append(("meter_status", wc_meter_status_text,
                                       METER_STATUS_LABEL.get(b_mtrstatus_code, b_mtrstatus_code)))

            if not field_changes:
                continue

            row_id = str(uuid.uuid4())
            deltas.append({
                "id": row_id,
                "kno": kno,
                "account_number": b["accno"],
                "consumer_status": CONSUMER_STATUS_UUID.get(b["consumerstatus"], ""),
                "sanctioned_load_unit": SANLOAD_UNIT_UUID.get(b["kworhp"], ""),
                "sanctioned_load": b["sanload"],
                "meter_serial_no": b["meterno"],
                "meter_status": METER_STATUS_UUID.get(b_mtrstatus_code, METER_STATUS_UUID["D"]),
            })
            change_details.append({
                "id": row_id,
                "kno": kno,
                "consumer_name": (row.get("Consumer Name") or "").strip(),
                "changes": field_changes,
            })

    return deltas, change_details, matched, unmatched


def write_upload_file(deltas, template_path, output_path):
    template_wb = load_workbook(template_path, read_only=True)
    lov_rows = list(template_wb["ref_project_masters_lov"].iter_rows(values_only=True)) \
        if "ref_project_masters_lov" in template_wb.sheetnames else None
    template_wb.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "WC Consumer Master"
    headers = ["id", "account_number", "consumer_status", "sanctioned_load_unit",
               "sanctioned_load", "meter_serial_no", "meter_status"]
    ws.append(headers)
    ws.append(["uuid", "text", "uuid[] (ref_project_masters_lov) i.e {ABC, XYZ}",
               "uuid[] (ref_project_masters_lov) i.e {ABC, XYZ}", "double precision",
               "text", "uuid[] (ref_project_masters_lov) i.e {ABC, XYZ}"])

    for d in deltas:
        ws.append([
            d["id"], d["account_number"],
            "{" + d["consumer_status"] + "}" if d["consumer_status"] else "",
            "{" + d["sanctioned_load_unit"] + "}" if d["sanctioned_load_unit"] else "",
            d["sanctioned_load"], d["meter_serial_no"],
            "{" + d["meter_status"] + "}" if d["meter_status"] else "",
        ])

    for col, width in zip("ABCDEFG", [38, 16, 40, 40, 16, 18, 40]):
        ws.column_dimensions[col].width = width

    if lov_rows:
        lov_ws = wb.create_sheet("ref_project_masters_lov")
        for r in lov_rows:
            lov_ws.append(r)

    wb.save(output_path)


def write_changes_report(change_details, matched, unmatched, output_path):
    """Two sheets: per-row Old vs New detail, and a summary count per field."""
    wb = Workbook()

    detail = wb.active
    detail.title = "Change Detail"
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color="305496")
    old_fill = PatternFill("solid", start_color="FFE5E5")
    new_fill = PatternFill("solid", start_color="E2EFDA")

    detail.append(["Row ID", "Consumer Number (kno)", "Consumer Name", "Field Changed",
                    "Old Value (WC)", "New Value (Balotra)"])
    for cell in detail[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    field_counts = {k: 0 for k in FIELD_LABELS}
    row_idx = 1  # header is row 1
    for d in change_details:
        for field_key, old_val, new_val in d["changes"]:
            field_counts[field_key] += 1
            row_idx += 1
            detail.append([d["id"], d["kno"], d["consumer_name"],
                            FIELD_LABELS[field_key], old_val, new_val])
            detail.cell(row=row_idx, column=5).fill = old_fill
            detail.cell(row=row_idx, column=6).fill = new_fill

    widths = [38, 18, 22, 22, 28, 28]
    for col, w in zip("ABCDEF", widths):
        detail.column_dimensions[col].width = w
    detail.freeze_panes = "A2"

    summary = wb.create_sheet("Summary")
    summary.append(["Metric", "Count"])
    for cell in summary[1]:
        cell.font = header_font
        cell.fill = header_fill
    summary.append(["Matched consumers (Balotra ↔ WC)", matched])
    summary.append(["Unmatched consumers (skipped)", unmatched])
    summary.append(["Total consumers with at least 1 change", len({d['kno'] for d in change_details})])
    summary.append(["", ""])
    summary.append(["Changes by field", ""])
    for field_key, label in FIELD_LABELS.items():
        summary.append([label, field_counts[field_key]])
    summary.column_dimensions["A"].width = 38
    summary.column_dimensions["B"].width = 14

    wb.save(output_path)


def run_pipeline(balotra_path, wc_csv_path, template_path,
                  upload_output_path, changes_output_path, progress_cb=None):
    """Full pipeline. Returns (matched, unmatched, delta_count)."""
    if progress_cb:
        progress_cb("Loading Balotra master file...")
    balotra_data = load_balotra(balotra_path, progress_cb)

    if progress_cb:
        progress_cb("Comparing against WC Consumer Master...")
    deltas, change_details, matched, unmatched = compare_and_collect(
        balotra_data, wc_csv_path, progress_cb)

    if progress_cb:
        progress_cb(f"Writing upload file ({len(deltas):,} rows)...")
    write_upload_file(deltas, template_path, upload_output_path)

    if progress_cb:
        progress_cb("Writing change report...")
    write_changes_report(change_details, matched, unmatched, changes_output_path)

    if progress_cb:
        progress_cb("Done.")
    return matched, unmatched, len(deltas)
