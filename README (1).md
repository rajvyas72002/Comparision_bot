# Balotra Delta Tool

Compares your Balotra master file against the WC Consumer Master export and
produces two Excel files: one ready for bulk upload to WFM, and one that
shows exactly what changed.

## Setup (one time)

```
pip install --user -r requirements.txt
```

`DearPyGui-DragAndDrop` is Windows-only and optional — if it fails to
install, the app still runs fine, you just use the "Browse..." buttons
instead of dragging files in.

## Run

```
python app.py
```

## Using it

1. Drag (or Browse) your three files into the three slots:
   - **Balotra master** (.xlsx) — the source of truth
   - **WC Consumer Master** (.csv) — the current WFM export
   - **WFM upload template** (.xlsx) — the file with the `ref_project_masters_lov`
     lookup sheet (this defines the UUID codes for statuses)
2. (Optional) Choose a folder to save outputs — defaults to the same folder
   as the WC file.
3. Click **Run Comparison**.
4. When done, you'll see a summary (matched / unmatched / rows changed) and
   two file paths:
   - `WC_Consumer_Master_Delta_Upload_<timestamp>.xlsx` — upload this to WFM
   - `Balotra_Change_Report_<timestamp>.xlsx` — has a `Change Detail` sheet
     (old value vs new value, per field) and a `Summary` sheet (counts per
     field, matched/unmatched totals)
5. Click **Open output folder** to grab the files.

## Files

- `app.py` — the GUI (DearPyGui)
- `engine.py` — the actual comparison logic, no GUI code in here at all.
  You can also run this from a plain script or test it in isolation:

  ```python
  from engine import run_pipeline
  run_pipeline(balotra_path, wc_csv_path, template_path,
               upload_output_path, changes_output_path)
  ```

## How file-type detection works

When you drop or browse a file, it's auto-assigned to a slot by name/extension:
- contains "balotra" in the filename → Balotra slot
- `.csv` → WC Consumer Master slot
- other `.xlsx` → template slot (since the template is also .xlsx, name it
  something containing "consumer_master" or just drop it in the right slot
  manually if auto-detect guesses wrong — you can always re-drop a file to
  correct it)

## Notes on the comparison logic

- Match key: Balotra's `kno` column ↔ WC's `Consumer Number` column.
- Six fields compared: Account Number, Consumer Status, Sanctioned Load,
  Sanctioned Load Unit, Old Meter Number (Meter Serial Number), Meter Status.
- Balotra meter-status codes `L/W/A/F/N` (no equivalent in the WFM lookup)
  are treated as `Defective` (`D`).
- A WC row only appears in the upload file if at least one of the six
  fields differs from Balotra.
- WC rows with no matching Balotra `kno` are skipped entirely (not
  included in either output).
