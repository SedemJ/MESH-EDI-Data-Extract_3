# MESH EDI Data Extract Converter

Converts paired `.dat` / `.ctl` file sets from a MESH EDI extract into
human-readable `.xlsx` files, organised into dated subfolders.

---

## What It Does

1. **Discovers** all `.ctl` (XML control) and `.dat` (CSV-like data) files
   recursively under a root folder.
2. **Parses** each `.ctl` file to extract the `<LocalId>` — used as the output
   filename.
3. **Resolves** a batch date from the first 8 characters of each filename
   (`YYYYMMDD`), with optional overrides (see [Configuration](https://claude.ai/chat/8c057cb9-df11-417d-a3ae-8083319c524d#configuration)).
4. **Deduplicates** — where the same `LocalId` appears in multiple batches
   within the same month, only the latest batch date is kept.
5. **Converts** each winning `.dat` file to a formatted `.xlsx` workbook
   (frozen header row, auto-fitted columns, Arial font).
6. **Copies** the matching `.ctl` alongside each `.xlsx`, renamed to `.xml`.
7. **Organises** all output under `output/YYYY_MM/YYYY_MM_DD/`.
8. **Reports** unpaired files and a full conversion summary.

---

## Output Structure

```
<root folder>/
└── output/
    └── 2025_07/
        └── 2025_07_14/
            ├── SomeDataset.xlsx
            ├── SomeDataset.xml
            ├── AnotherDataset.xlsx
            └── AnotherDataset.xml
```

Each `.xlsx` contains the data rows from the corresponding `.dat` file.
Each `.xml` is a copy of the original `.ctl` control file.

---

## Requirements

```
Python 3.8+
openpyxl
```

Install dependencies:

```bash
pip install openpyxl
```

---

## Usage

1. Open the script and update the `folder` variable at the bottom to point at
   your extract root:
   ```python
   folder = r"C:\Users\you\Downloads\Name"

   ```
2. Run the script:
   ```bash
   python mesh_edi_converter.py
   ```
3. Converted files will appear in `<folder>\output\`.

> **Note:** The `output` folder is **wiped and recreated** on every run.
> Do not store anything important inside it between runs.

---

## Configuration

### Batch Date Overrides

Some files may carry an incorrect date prefix. Add entries to `BATCH_DATE_OVERRIDES`
near the top of the script to remap them:

```python
BATCH_DATE_OVERRIDES = {
    "20260508": "20260507",   # treat 8 May files as belonging to the 7 May batch
}
```

Format: `"YYYYMMDD" (raw prefix in filename)` → `"YYYYMMDD" (intended batch date)`

---

## Console Output

The script prints a log line for every file processed:

| Tag              | Meaning                                                            |
| ---------------- | ------------------------------------------------------------------ |
| `[OK]`         | File converted and written successfully                            |
| `[SUPERSEDED]` | A newer batch for the same `LocalId`exists; this file is skipped |
| `[PARSE ERR]`  | The `.ctl`file could not be parsed as XML                        |
| `[OVERRIDE]`   | A date override was applied to this file                           |

At the end, a summary table shows counts for converted, superseded,
unmatched, and missing-`LocalId` files, plus a per-day breakdown of output.

---

## Edge Cases Handled

* **Wrapped lines in `.dat` files** — physical lines that belong to the same
  logical CSV row are rejoined before parsing.
* **Unpaired files** — `.ctl` without a `.dat` (and vice versa) are listed in
  the report but do not cause the script to fail.
* **Missing `<LocalId>`** — the file is skipped and counted separately.
* **Unknown dates** — files whose stems are shorter than 8 characters are
  placed under `unknown_date/unknown_date/`.

---

## Key Functions

| Function                                 | Purpose                                                    |
| ---------------------------------------- | ---------------------------------------------------------- |
| `get_batch_date(ctl_stem)`             | Extracts and overrides the batch date from a filename stem |
| `batch_date_to_folders(batch_date)`    | Returns `(month_subfolder, day_subfolder)`strings        |
| `unwrap_dat_to_logical_rows(src_path)` | Reads a `.dat`file and repairs wrapped CSV lines         |
| `write_xlsx(rows, dst_path)`           | Writes a list of rows to a formatted `.xlsx`file         |
| `rename_dat_ctl_pairs(folder_path)`    | Main orchestration function                                |
