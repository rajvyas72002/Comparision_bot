"""
Compare Balotra.xlsx (source of truth) against WC_Consumer_Master(2).csv (current WFM data)
on 6 fields, keyed by Balotra.kno == WC.'Consumer Number'.
Any row with at least one changed field is written out in the WC_Consumer_Master(1).xlsx
upload-template format, ready for bulk upload to WFM.
"""
import csv
import uuid
import openpyxl
from openpyxl import load_workbook, Workbook

BALOTRA_PATH = "/mnt/user-data/uploads/Balotra.xlsx"
WC_CSV_PATH = "/mnt/user-data/uploads/WC_Consumer_Master__3_.csv"
TEMPLATE_PATH = "/mnt/user-data/uploads/WC_Consumer_Master__1_.xlsx"
OUTPUT_PATH = "/home/claude/work/WC_Consumer_Master_Delta_Upload.xlsx"

# ---- Lookup UUIDs (from ref_project_masters_lov, hardcoded since template is fixed) ----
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
# Balotra mtrstatus codes with no direct match in WFM lookup -> forced to Defective (D), per user instruction
METER_STATUS_FALLBACK_TO_D = {"L", "W", "A", "F", "N"}

# WC "Consumer Status" text -> Balotra single-letter code, so both sides compare on the same code
WC_STATUS_TEXT_TO_CODE = {
    "New Consumer": "N",
    "Regular": "R",
    "Permanent Disconnect": "P",
    "Disconnected": "D",
}

# WC "Meter Status" text -> single-letter code (same code space as Balotra's mtrstatus,
# after the L/W/A/F/N fallback-to-D collapse described below)
WC_METER_STATUS_TEXT_TO_CODE = {
    "OK": "R",
    "Meter Burnt": "B",
    "Defective": "D",
    "Meter Dead Stop": "S",
    "Other": "1",
}


def load_balotra(path):
    """Return dict: kno (str) -> dict of relevant Balotra fields."""
    wb = load_workbook(path, read_only=True)
    ws = wb["Sheet1"]
    data = {}
    rows_iter = ws.iter_rows(min_row=2, values_only=True)
    for row in rows_iter:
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
    wb.close()
    return data


def normalize_load(val):
    """Numeric compare-friendly form for sanctioned load (handles '1' vs 1 vs 1.0)."""
    if val is None or val == "":
        return None
    try:
        return float(val)
    except (TypeError, ValueError):
        return str(val).strip()


def meter_status_uuid_for(code):
    code = (code or "").strip().upper()
    if code in METER_STATUS_FALLBACK_TO_D:
        code = "D"
    return METER_STATUS_UUID.get(code, METER_STATUS_UUID["D"])


def compare_and_collect(balotra_data, wc_csv_path):
    """Walk WC csv, compare each matched row against Balotra, collect deltas."""
    deltas = []
    seen_kno = set()
    matched = 0
    unmatched = 0

    with open(wc_csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            kno = (row.get("Consumer Number") or "").strip()
            if not kno:
                continue
            if kno in seen_kno:
                continue  # keep first occurrence only, mirrors how WC numbers are ~unique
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

            # Balotra's mtrstatus code, collapsed through the L/W/A/F/N -> D fallback,
            # so both sides are compared on the exact same code space.
            b_mtrstatus_raw = b["mtrstatus"]
            b_mtrstatus_code = "D" if b_mtrstatus_raw in METER_STATUS_FALLBACK_TO_D else b_mtrstatus_raw

            changed = False
            if wc_account != b["accno"] and b["accno"]:
                changed = True
            if wc_status_code != b["consumerstatus"] and b["consumerstatus"]:
                changed = True
            if normalize_load(wc_sanload) != normalize_load(b["sanload"]):
                changed = True
            if wc_sanload_unit != b["kworhp"] and b["kworhp"]:
                changed = True
            if wc_meterno != b["meterno"] and b["meterno"]:
                changed = True
            if wc_mtrstatus_code != b_mtrstatus_code and b_mtrstatus_code:
                changed = True

            if not changed:
                continue

            deltas.append({
                "id": str(uuid.uuid4()),
                "account_number": b["accno"],
                "consumer_status": CONSUMER_STATUS_UUID.get(b["consumerstatus"], ""),
                "sanctioned_load_unit": SANLOAD_UNIT_UUID.get(b["kworhp"], ""),
                "sanctioned_load": b["sanload"],
                "meter_serial_no": b["meterno"],
                "meter_status": meter_status_uuid_for(b["mtrstatus"]),
            })

    return deltas, matched, unmatched


def write_output(deltas, template_path, output_path):
    template_wb = load_workbook(template_path, read_only=True)
    lov_ws = template_wb["ref_project_masters_lov"]
    lov_rows = list(lov_ws.iter_rows(min_row=1, values_only=True))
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
            d["id"],
            d["account_number"],
            "{" + d["consumer_status"] + "}" if d["consumer_status"] else "",
            "{" + d["sanctioned_load_unit"] + "}" if d["sanctioned_load_unit"] else "",
            d["sanctioned_load"],
            d["meter_serial_no"],
            "{" + d["meter_status"] + "}" if d["meter_status"] else "",
        ])

    for col, width in zip("ABCDEFG", [38, 16, 40, 40, 16, 18, 40]):
        ws.column_dimensions[col].width = width

    lov_ws2 = wb.create_sheet("ref_project_masters_lov")
    for r in lov_rows:
        lov_ws2.append(r)

    wb.save(output_path)


if __name__ == "__main__":
    print("Loading Balotra...")
    balotra_data = load_balotra(BALOTRA_PATH)
    print(f"Balotra records loaded: {len(balotra_data)}")

    print("Comparing against WC Consumer Master...")
    deltas, matched, unmatched = compare_and_collect(balotra_data, WC_CSV_PATH)
    print(f"Matched: {matched}, Unmatched (skipped): {unmatched}, Deltas found: {len(deltas)}")

    print("Writing output...")
    write_output(deltas, TEMPLATE_PATH, OUTPUT_PATH)
    print(f"Done -> {OUTPUT_PATH}")