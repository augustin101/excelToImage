#!/usr/bin/env python3
"""Convert Excel measurement charts to fixed-width JPEG images."""

import argparse
import sys
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw, ImageFont

# ── Font search paths (regular, bold) — tried in order ───────────────────────
_FONT_CANDIDATES: list[tuple[str, str]] = [
    # Debian / Ubuntu
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    # Fedora / RHEL
    ("/usr/share/fonts/dejavu-sans-fonts/DejaVuSans.ttf",
     "/usr/share/fonts/dejavu-sans-fonts/DejaVuSans-Bold.ttf"),
    # Arch Linux
    ("/usr/share/fonts/TTF/DejaVuSans.ttf",
     "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),
    # macOS (system + user fonts)
    ("/Library/Fonts/Arial.ttf",
     "/Library/Fonts/Arial Bold.ttf"),
    ("/System/Library/Fonts/Supplemental/Arial.ttf",
     "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    # Windows
    ("C:/Windows/Fonts/arial.ttf",
     "C:/Windows/Fonts/arialbd.ttf"),
]

# Excel unit constants
_CHARS_TO_PX = 7.0        # 1 Excel char-unit ≈ 7 px at 96 DPI (Calibri 11)
_PTS_TO_PX = 96.0 / 72.0  # 1 Excel point → px at 96 DPI
_DEFAULT_COL_WIDTH = 8.43  # Excel default column width (char units)
_DEFAULT_ROW_HEIGHT = 15.0 # Excel default row height (points)


# ── Font loading ──────────────────────────────────────────────────────────────

def _load_fonts(
    font_size: int,
    reg_path: str | None = None,
    bold_path: str | None = None,
) -> tuple[ImageFont.FreeTypeFont | ImageFont.ImageFont,
           ImageFont.FreeTypeFont | ImageFont.ImageFont]:
    """
    Return (font_regular, font_bold).
    Searches candidate paths; warns and falls back to the PIL built-in bitmap
    font if no TrueType file is found.
    """
    candidates: list[tuple[str, str]] = []

    if reg_path and bold_path:
        candidates.append((reg_path, bold_path))
    elif reg_path:
        candidates.append((reg_path, reg_path))  # use regular as bold fallback

    candidates.extend(_FONT_CANDIDATES)

    for reg, bold in candidates:
        try:
            return (ImageFont.truetype(reg, font_size),
                    ImageFont.truetype(bold, font_size))
        except (OSError, IOError):
            continue

    print(
        "WARNING: No TrueType font found — text quality will be degraded.\n"
        "  Fix: sudo apt-get install fonts-dejavu-core   (Debian/Ubuntu)\n"
        "       brew install font-dejavu                  (macOS + Homebrew)\n"
        "  Or pass --font-reg / --font-bold with explicit .ttf paths."
    )
    fallback = ImageFont.load_default()
    return fallback, fallback


# ── Text helpers ──────────────────────────────────────────────────────────────

def _text_width(font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
                text: str) -> int:
    """Pixel width of *text* rendered with *font* (handles both font types)."""
    if not text:
        return 0
    try:
        bbox = font.getbbox(text)
        return bbox[2] - bbox[0]
    except AttributeError:
        # bitmap font (load_default) uses getsize
        return font.getsize(text)[0]  # type: ignore[attr-defined]


def _wrap(text: str, font, max_px: int) -> list[str]:
    """
    Split *text* into lines that each fit within *max_px* pixels.
    A single word wider than *max_px* is kept on its own line (no infinite loop).
    """
    if not text:
        return [""]
    words = str(text).split()
    lines: list[str] = []
    current = ""
    for word in words:
        candidate = f"{current} {word}".strip() if current else word
        if _text_width(font, candidate) <= max_px or not current:
            current = candidate
        else:
            lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines or [""]


# ── Sheet data helpers ────────────────────────────────────────────────────────

def _find_data_range(ws) -> tuple[int, int]:
    """Return (max_row, max_col) of the last cell with a non-None value."""
    max_row, max_col = 0, 0
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                if cell.row > max_row:
                    max_row = cell.row
                if cell.column > max_col:
                    max_col = cell.column
    return max_row, max_col


def _is_bold(cell) -> bool:
    """Safely read the bold attribute from a cell (openpyxl style may be None)."""
    try:
        return bool(cell.font and cell.font.b)
    except Exception:
        return False


def _col_widths_px(ws, max_col: int, output_width: int) -> tuple[list[int], float]:
    """
    Return (pixel_widths, scale) where pixel_widths sums exactly to *output_width*
    and *scale* is px / native-px (used to scale row heights proportionally).
    """
    chars: list[float] = []
    for i in range(1, max_col + 1):
        try:
            cd = ws.column_dimensions.get(get_column_letter(i))
            w = float(cd.width) if (cd and cd.width and cd.width > 0) else _DEFAULT_COL_WIDTH
        except (TypeError, ValueError):
            w = _DEFAULT_COL_WIDTH
        chars.append(w)

    total_native_px = sum(chars) * _CHARS_TO_PX
    if total_native_px <= 0:
        # Fallback: equal-width columns
        total_native_px = max_col * _DEFAULT_COL_WIDTH * _CHARS_TO_PX

    scale = output_width / total_native_px
    widths = [max(1, round(c * _CHARS_TO_PX * scale)) for c in chars]

    # Fix rounding drift so widths sum exactly to output_width
    diff = output_width - sum(widths)
    if diff != 0:
        # Apply the correction to the widest column (least visible impact)
        widths[widths.index(max(widths))] += diff

    return widths, scale


def _row_height_px(ws, row_idx: int, scale: float) -> float:
    """Convert Excel row height (points) to pixels via the column *scale*."""
    try:
        rd = ws.row_dimensions.get(row_idx)
        h_pts = float(rd.height) if (rd and rd.height and rd.height > 0) else _DEFAULT_ROW_HEIGHT
    except (TypeError, ValueError):
        h_pts = _DEFAULT_ROW_HEIGHT
    return h_pts * _PTS_TO_PX * scale


# ── Core renderer ─────────────────────────────────────────────────────────────

def render_sheet(
    ws,
    output_path: Path,
    *,
    output_width: int = 700,
    jpeg_quality: int = 95,
    font_size: int = 16,
    padding_x: int = 10,
    padding_y: int = 12,
    fonts: tuple | None = None,
    border_color: tuple[int, int, int] = (0, 0, 0),
    bg_color: tuple[int, int, int] = (255, 255, 255),
    text_color: tuple[int, int, int] = (0, 0, 0),
    verbose: bool = False,
) -> bool:
    """
    Render *ws* to a JPEG at *output_path*.  Returns True on success.
    Never raises — errors are printed and False is returned.
    """
    try:
        max_row, max_col = _find_data_range(ws)
        if max_row == 0 or max_col == 0:
            if verbose:
                print(f"    skip (empty): {ws.title}")
            return False

        if ws.merged_cells:
            print(f"    note: {ws.title} has merged cells — "
                  "only top-left of each merge is rendered")

        col_widths, scale = _col_widths_px(ws, max_col, output_width)

        fnt_reg, fnt_bold = fonts or _load_fonts(font_size)
        line_h = font_size + 4  # baseline-to-baseline gap (px)

        # ── First pass: layout ────────────────────────────────────────────
        grid: list[list[tuple]] = []   # (value_str, is_bold, lines)
        row_heights: list[int] = []

        for r in range(1, max_row + 1):
            row_cells = []
            base_h = _row_height_px(ws, r, scale)
            needed_h = base_h

            for c in range(1, max_col + 1):
                try:
                    cell = ws.cell(row=r, column=c)
                    value = "" if cell.value is None else str(cell.value)
                    bold = _is_bold(cell)
                except Exception:
                    value, bold = "", False

                fnt = fnt_bold if bold else fnt_reg
                inner_w = max(1, col_widths[c - 1] - 2 * padding_x)
                lines = _wrap(value, fnt, inner_w)
                row_cells.append((value, bold, lines))
                content_h = len(lines) * line_h + 2 * padding_y
                if content_h > needed_h:
                    needed_h = content_h

            grid.append(row_cells)
            row_heights.append(max(1, round(needed_h)))

        total_h = sum(row_heights)
        if total_h <= 0:
            print(f"    skip (zero height): {ws.title}")
            return False

        # ── Second pass: draw ─────────────────────────────────────────────
        img = Image.new("RGB", (output_width, total_h), bg_color)
        draw = ImageDraw.Draw(img)

        y = 0
        for row_cells, row_h in zip(grid, row_heights):
            x = 0
            for col_idx, (value, bold, lines) in enumerate(row_cells):
                cell_w = col_widths[col_idx]
                fnt = fnt_bold if bold else fnt_reg

                draw.rectangle(
                    [x, y, x + cell_w - 1, y + row_h - 1],
                    outline=border_color,
                )

                block_h = len(lines) * line_h
                text_y = y + (row_h - block_h) // 2
                for i, line in enumerate(lines):
                    tw = _text_width(fnt, line)
                    text_x = x + (cell_w - tw) // 2
                    draw.text(
                        (text_x, text_y + i * line_h),
                        line, font=fnt, fill=text_color,
                    )

                x += cell_w
            y += row_h

        output_path.parent.mkdir(parents=True, exist_ok=True)
        img.save(str(output_path), "JPEG", quality=jpeg_quality)
        if verbose:
            print(f"    → {output_path}  ({output_width}×{total_h})")
        else:
            print(f"  {ws.title} → {output_path.name}")
        return True

    except Exception as exc:
        print(f"    ERROR rendering {ws.title}: {exc}")
        return False


# ── File / directory processing ───────────────────────────────────────────────

def process_file(
    xlsx_path: Path,
    output_dir: Path,
    render_kwargs: dict,
) -> tuple[int, int]:
    """Process one workbook.  Returns (ok_count, skip_count)."""
    print(f"\n{xlsx_path.name}")
    try:
        wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    except Exception as exc:
        print(f"  ERROR loading file: {exc}")
        return 0, 0

    stem = xlsx_path.stem
    ok, skip = 0, 0

    # Pre-load fonts once per file (avoids repeated disk access)
    fonts = _load_fonts(
        render_kwargs["font_size"],
        render_kwargs.get("font_reg_path"),
        render_kwargs.get("font_bold_path"),
    )

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        safe = "".join(c if c.isalnum() or c in "-_" else "_" for c in sheet_name)
        dest = output_dir / stem / f"{safe}.jpg"
        success = render_sheet(ws, dest, fonts=fonts, **{
            k: v for k, v in render_kwargs.items()
            if k not in ("font_reg_path", "font_bold_path")
        })
        if success:
            ok += 1
        else:
            skip += 1

    return ok, skip


# ── CLI ───────────────────────────────────────────────────────────────────────

def _build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="main.py",
        description="Render every sheet of Excel measurement workbooks to JPEG.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    p.add_argument(
        "files", nargs="*", type=Path, metavar="FILE",
        help="Excel files to process. Omit to process every .xlsx/.xlsm in --data.",
    )
    p.add_argument(
        "-d", "--data", type=Path, default=Path("data_example"), metavar="DIR",
        help="Source directory scanned for Excel files.",
    )
    p.add_argument(
        "-o", "--output", type=Path, default=Path("output_example"), metavar="DIR",
        help="Root output directory; sub-folders are created per workbook.",
    )
    p.add_argument(
        "-w", "--width", type=int, default=700, metavar="PX",
        help="Output image width in pixels.",
    )
    p.add_argument(
        "-q", "--quality", type=int, default=95, metavar="1-95",
        help="JPEG compression quality.",
    )
    p.add_argument(
        "--font-size", type=int, default=16, metavar="PX",
        help="Font size in pixels.",
    )
    p.add_argument(
        "--font-reg", type=str, default=None, metavar="PATH",
        help="Path to a regular-weight .ttf font file.",
    )
    p.add_argument(
        "--font-bold", type=str, default=None, metavar="PATH",
        help="Path to a bold-weight .ttf font file.",
    )
    p.add_argument(
        "-v", "--verbose", action="store_true",
        help="Print image dimensions for each sheet.",
    )
    return p


def main() -> None:
    parser = _build_parser()
    args = parser.parse_args()

    # ── Validate args ─────────────────────────────────────────────────────
    if args.width < 50:
        parser.error("--width must be at least 50 px")
    if not (1 <= args.quality <= 95):
        parser.error("--quality must be between 1 and 95")
    if args.font_size < 6:
        parser.error("--font-size must be at least 6 px")

    # ── Resolve file list ─────────────────────────────────────────────────
    if args.files:
        excel_files = []
        for p in args.files:
            if not p.exists():
                print(f"WARNING: file not found, skipping: {p}")
            elif p.suffix.lower() not in (".xlsx", ".xlsm"):
                print(f"WARNING: not an Excel file, skipping: {p}")
            else:
                excel_files.append(p)
    else:
        if not args.data.is_dir():
            print(f"ERROR: data directory not found: {args.data}", file=sys.stderr)
            sys.exit(1)
        excel_files = sorted(args.data.glob("*.xlsx")) + sorted(args.data.glob("*.xlsm"))

    if not excel_files:
        print("No Excel files to process.")
        sys.exit(0)

    print(f"Processing {len(excel_files)} file(s) → {args.output}/")

    render_kwargs = {
        "output_width": args.width,
        "jpeg_quality": args.quality,
        "font_size": args.font_size,
        "font_reg_path": args.font_reg,
        "font_bold_path": args.font_bold,
        "verbose": args.verbose,
    }

    total_ok, total_skip = 0, 0
    for f in excel_files:
        ok, skip = process_file(f, args.output, render_kwargs)
        total_ok += ok
        total_skip += skip

    print(f"\nDone — {total_ok} image(s) saved, {total_skip} sheet(s) skipped.")


if __name__ == "__main__":
    main()
