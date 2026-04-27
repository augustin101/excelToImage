# Excel → JPEG Chart Renderer

Batch-converts garment measurement sheets from Excel workbooks (`.xlsx`, `.xlsm`)
into 700 px wide JPEG images, preserving bold text, column proportions, and cell layout.

## Requirements

- Python 3.10+
- A TrueType sans-serif font (DejaVu Sans recommended — see below)

## Installation

```bash
python -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```

**Font (Linux — if not already present):**
```bash
sudo apt-get install fonts-dejavu-core
```

**Font (macOS):**
The script falls back to Arial automatically. To use DejaVu:
```bash
brew install font-dejavu
```

## Usage

### Process all files in `data_example/`

```bash
python main.py
```

### Process specific files

```bash
python main.py data_example/Blazers.xlsx data_example/T-SHIRTS.xlsm
```

### Custom output folder and image width

```bash
python main.py -d my_sheets -o my_images -w 900
```

### Verbose (prints image dimensions per sheet)

```bash
python main.py -v
```

## Options

| Flag | Default | Description |
|------|---------|-------------|
| `FILE ...` | *(all in --data)* | Specific Excel files to process |
| `-d, --data DIR` | `data_example` | Source directory scanned for `.xlsx`/`.xlsm` |
| `-o, --output DIR` | `output_example` | Root output directory |
| `-w, --width PX` | `700` | Image width in pixels |
| `-q, --quality N` | `95` | JPEG quality (1–95) |
| `--font-size PX` | `16` | Font size in pixels |
| `--font-reg PATH` | *(auto)* | Path to a regular-weight `.ttf` font |
| `--font-bold PATH` | *(auto)* | Path to a bold-weight `.ttf` font |
| `-v, --verbose` | off | Print per-sheet image dimensions |

## Output structure

```
output_example/
├── Blazers/
│   ├── SV045.jpg
│   ├── SV057.jpg
│   └── ...
├── Swimsuits/
│   └── ...
└── T-SHIRTS/
    └── ...
```

One JPEG per sheet, organised in a sub-folder named after the workbook.
Empty sheets are skipped automatically.

## Custom font example

```bash
python main.py \
  --font-reg /path/to/MyFont-Regular.ttf \
  --font-bold /path/to/MyFont-Bold.ttf
```

## Project layout

```
.
├── main.py          # Script
├── requirements.txt # pip dependencies
├── data_example/    # Input Excel files
└── output_example/  # Generated JPEGs
```
