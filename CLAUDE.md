# CLAUDE.md — ExcelToImage Automation Project

## Project Overview
Batch-converts garment measurement charts from Excel workbooks (`.xlsx`, `.xlsm`) into 700 px wide JPEG images. Each sheet is one size chart; rows are sizes (XS–XXL), columns are measurements (sleeve, body width, etc.).

## Implementation — DONE

**Stack:** `openpyxl` (cell values + bold flags + column/row dimensions) + `Pillow` (image drawing).
Playwright/imgkit were considered but rejected — no system binaries needed with Pillow, and the tables are simple enough.

**Entry point:** `main.py` — run with `.venv/bin/python main.py`

**Install:** `.venv/bin/pip install -r requirements.txt` (openpyxl + Pillow only)

## Key Design Decisions

- **Column scaling:** Excel char-unit widths → scaled proportionally to sum exactly to `--width` (default 700 px). Scale factor = `output_width / (sum_char_units × 7)`.
- **Row scaling:** Excel row heights (points) converted to px using the same scale factor (`pts × 96/72 × scale`). All rows in current data are uniform (34.9 pts → ~80 px at 700 px wide).
- **Text wrapping:** Header cells wrap at word boundaries to fit the column width; row height expands automatically if wrapped text needs more space than the Excel height provides.
- **Bold:** Read from `cell.font.b` (not `.bold` — alias can fail on some openpyxl versions).
- **Fonts:** DejaVu Sans (Linux), Arial (macOS/Windows). Five candidate paths tried in order; falls back to PIL bitmap font with an install hint if none found.
- **Empty/trailing columns:** `find_data_range` trims to the last cell with a non-None value — drops empty trailing columns (G, H, I present in all example sheets).

## Data Structure (observed in example files)
- Files: `Blazers.xlsx`, `Swimsuits.xlsx`, `T-SHIRTS.xlsm`
- Sheets per file: 4–26 (Sheet1 / BOX / MEPU are empty or auxiliary — skipped)
- Typical sheet: 7 rows × 5–6 columns, all row heights 34.9 pts
- Row 1 + Col A: always bold; data cells: not bold
- Borders: thin, shared between adjacent cells; rendered as full rectangles per cell
- Some sheets use custom fonts (e.g. Poppins in MEPU) — ignored, output always uses system font

## Resilience Handling
- Corrupt/password-protected files: caught per-file, logged, continues
- Missing/zero column widths or row heights: falls back to Excel defaults (8.43 chars, 15 pts)
- Merged cells: warned, top-left rendered only, no crash
- Any render exception: caught per-sheet, logged, continues to next sheet
- Missing font paths: tries 5 OS-specific candidates, degrades to bitmap with install hint
- `--data` dir missing or no Excel files found: clear error + exit

## CLI Options
```
python main.py [FILE ...] [-d DIR] [-o DIR] [-w PX] [-q 1-95]
               [--font-size PX] [--font-reg PATH] [--font-bold PATH] [-v]
```
See `python main.py --help` or README.md for full reference.

## Project Structure
```
.
├── CLAUDE.md
├── main.py
├── requirements.txt
├── data_example/    # Input .xlsx / .xlsm files
└── output_example/  # Generated JPEGs (sub-folder per workbook)
```
