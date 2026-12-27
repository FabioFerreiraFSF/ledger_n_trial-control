"""Excel helpers shared by the three workbooks: styles, bilingual tables, variation arrows,
backup before saving and detection of a file that is open in Excel."""

from __future__ import annotations

import re
import shutil
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import NumberFormat
from openpyxl.utils import get_column_letter as col_letter

from . import config
from .labels import COLUMNS, KEY_OF_HEADER

# Excel shows these with the separators of the user's own locale
FMT_NUM = '#,##0.00;-#,##0.00;"-"'
FMT_PCT = '0.0%;-0.0%;"-"'
FMT_DC = '#,##0.00" D";#,##0.00" C";"-"'        # balances: positive = debit
FMT_DELTA = '+#,##0.00;-#,##0.00;"-"'
FMT_DATE = "yyyy-mm-dd"


def _fill(color: str) -> PatternFill:
    return PatternFill("solid", fgColor=color)


FILL_HEADER, FILL_LEVEL0 = _fill(config.BRAND), _fill(config.BRAND_LIGHT)
FILL_LEVEL1, FILL_TOTAL, FILL_INPUT = _fill("F2F2F2"), _fill("F7F7F7"), _fill("FFF2CC")
FILL_LEDGER = _fill("E4DFEC")
FILL_OK, FILL_FAIL, FILL_WARN, FILL_INFO = map(_fill, ("C6EFCE", "F8CBAD", "FFE699", "DDEBF7"))
THIN = Side(style="thin", color="D9D9D9")
MEDIUM_LINE = Side(style="medium", color=config.DARK)
BORDER_BOTTOM = Border(bottom=THIN)
GREEN, RED, GREY, BLUE = "1E7A2C", "C00000", "A6A6A6", "0000FF"
CENTER = Alignment(horizontal="center", vertical="top")
RIGHT = Alignment(horizontal="right")
CENTERED = {"code", "counterpart", "month", "ok", "status", "kind", "entries", "accounts", "read_ok",
            "synthetic", "date", "missing_month", "id", "closing_entries", "closing", "severity"}


def font(size: float = 9, bold: bool = False, color: str = "000000", italic: bool = False) -> Font:
    return Font(name="Arial", size=size, bold=bold, color=color, italic=italic)


# --- writing -------------------------------------------------------------------
def put(ws, row: int, col: int, value, fmt: str | None = None, **style):
    c = ws.cell(row, col, float(value) if isinstance(value, Decimal) else value)
    if fmt:
        c.number_format = fmt
    c.font = style.pop("font", font())
    for k, v in style.items():
        setattr(c, k, v)
    return c


def put_header(ws, row: int, col: int, text: str, width: float | None = None, active: bool = True) -> None:
    """Header cell: English in bold, Portuguese below it in italics."""
    main, second = ("FFFFFF", config.BRAND_LIGHT) if active else ("7F7F7F", "A6A6A6")
    en, _, pt = text.partition("\n")
    c = ws.cell(row, col)
    if pt:
        c.value = CellRichText(
            TextBlock(InlineFont(rFont="Arial", sz=9, b=True, color=main), en + "\n"),
            TextBlock(InlineFont(rFont="Arial", sz=8, i=True, color=second), pt))
    else:
        c.value = en
    c.font = font(9, bold=True, color=main)
    c.fill = FILL_HEADER if active else FILL_LEVEL1
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if width:
        ws.column_dimensions[col_letter(col)].width = width


def header_row(ws, row: int, texts: list[str], widths: list[float] | None = None, start: int = 1) -> None:
    for i, text in enumerate(texts):
        put_header(ws, row, start + i, text, widths[i] if widths else None)
    ws.row_dimensions[row].height = 36


def title_block(ws, title: str, *lines: str) -> None:
    put(ws, 1, 1, title, font=font(14, bold=True, color=config.BRAND))
    ws.row_dimensions[1].height = 22
    for r, text in enumerate(lines, start=2):
        put(ws, r, 1, text, font=font(8.5, color="595959", italic=r > 2))


def note(cell, text: str) -> None:
    cell.comment = Comment(text, "Finance")
    cell.comment.width, cell.comment.height = 330, 130


def page_setup(ws) -> None:
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.sheet_view.showGridLines = False


def write_table(ws, columns: dict[str, float], rows: list[dict], formats: dict[str, str] | None = None,
                row: int = 1, freeze: str | None = None, wrap: bool = False) -> int:
    """`columns`: key -> width. Returns the last row written."""
    keys, formats = list(columns), formats or {}
    header_row(ws, row, [COLUMNS[k] for k in keys], list(columns.values()))
    last = row
    for last, values in enumerate(rows, start=row + 1):
        for c, k in enumerate(keys, start=1):
            v = values.get(k)
            cell = put(ws, last, c, v, formats.get(k) or (FMT_DATE if isinstance(v, date) else None))
            cell.border = BORDER_BOTTOM
            cell.alignment = Alignment(vertical="top", wrap_text=wrap and columns[k] >= 30,
                                       horizontal="center" if k in CENTERED else None)
    ws.auto_filter.ref = f"A{row}:{col_letter(len(keys))}{max(last, row + 1)}"
    ws.freeze_panes = freeze or f"A{row + 1}"
    page_setup(ws)
    return last


def read_table(wb, sheet: str) -> list[dict]:
    """Rows of a table as dicts with the English keys; the header row is found by content."""
    if wb is None or sheet not in wb.sheetnames:
        return []
    rows = wb[sheet].iter_rows(values_only=True)
    keys: list[str | None] = []
    for _, values in zip(range(15), rows):
        found = [KEY_OF_HEADER.get(str(v).replace("\r", "")) if v else None for v in values]
        if found[0] and sum(1 for k in found if k) >= 3:
            keys = found
            break
    return [{k: v for k, v in zip(keys, values) if k} for values in rows
            if keys and values[0] not in (None, "")]


# --- variation arrows ------------------------------------------------------------
_next_format_id = [300]


def _style(fmt: str | None = None, color: str | None = None) -> DifferentialStyle:
    kw = {"font": Font(color=color, bold=color != GREY)} if color else {}
    if fmt:
        _next_format_id[0] += 1
        kw["numFmt"] = NumberFormat(numFmtId=_next_format_id[0], formatCode=fmt)
    return DifferentialStyle(**kw)


def _add_rule(ws, cells: str, formula: str, style: DifferentialStyle) -> None:
    ws.conditional_formatting.add(cells, Rule(type="expression", formula=[formula], stopIfTrue=True,
                                              dxf=style))


def _arrow(symbol: str, percent: bool) -> str:
    body = "#,##0.0%" if percent else "#,##0.00"
    zero = "0.0%" if percent else "-"
    return f'"{symbol} "{body};"{symbol} "-{body};"{symbol} {zero}"'


def _fixed(text: str) -> str:
    return f'"{text}";"{text}"'     # two equal sections: no extra minus sign


def add_arrows(ws, cells: str, current: str, previous: str, pct: str, value: str,
               percent: bool = False) -> None:
    """▲ up, ▼ down, ► unchanged, drawn with number formats so the cells stay numeric.
    Green/red when the change reaches both limits (`pct` and `value` are cells). With
    percent=True the cells hold the Δ %, and the same rules are tested on the two months."""
    both = f"AND(ISNUMBER({current}),ISNUMBER({previous}))"
    big = (f"AND({both},ABS({current}-{previous})>={value},"
           f"OR({previous}=0,ABS({current}-{previous})>={pct}*ABS({previous})))")
    up, down = f"{current}>{previous}", f"{current}<{previous}"
    if percent:
        cell = cells.split(":")[0]
        over = f"AND(ISNUMBER({cell}),{cell}>{config.PCT_CAP})"
        under = f"AND(ISNUMBER({cell}),{cell}<-{config.PCT_CAP})"
        for test, text, color in ((over, "▲ +999%", GREEN), (under, "▼ -999%", RED)):
            _add_rule(ws, cells, f"AND({big},{test})", _style(_fixed(text), color))
            _add_rule(ws, cells, test, _style(_fixed(text)))
    _add_rule(ws, cells, f"AND({big},{up})", _style(_arrow("▲", percent), GREEN))
    _add_rule(ws, cells, f"AND({big},{down})", _style(_arrow("▼", percent), RED))
    _add_rule(ws, cells, f"AND({both},{up})", _style(_arrow("▲", percent)))
    _add_rule(ws, cells, f"AND({both},{down})", _style(_arrow("▼", percent)))
    _add_rule(ws, cells, f"AND({both},{current}={previous})", _style(_arrow("►", percent), GREY))


def add_delta_colors(ws, cells: str, delta: str, base: str, pct: str, value: str) -> None:
    """Green/red on a Δ column when it reaches both limits."""
    big = (f"ISNUMBER({delta}),ISNUMBER({base}),ABS({delta})>={value},"
           f"OR({base}=0,ABS({delta})>={pct}*ABS({base}))")
    _add_rule(ws, cells, f"AND({big},{delta}>0)", _style(color=GREEN))
    _add_rule(ws, cells, f"AND({big},{delta}<0)", _style(color=RED))


def hidden_columns(wb, sheet: str) -> set[str]:
    """Letters of the columns the user left hidden, to keep them hidden after a new run."""
    if wb is None or sheet not in wb.sheetnames:
        return set()
    return {letter for letter, d in wb[sheet].column_dimensions.items() if d.hidden}


def group_columns(ws, columns: list[int], hidden: set[str]) -> None:
    """Groups the given columns (the Δ % ones): Excel's buttons 1 / 2 above the columns
    hide / show all of them at once, and the +/- over a month does it for that month."""
    for c in columns:
        letter = col_letter(c)
        ws.column_dimensions[letter].outlineLevel = 1
        if letter in hidden:
            ws.column_dimensions[letter].hidden = True
            ws.column_dimensions[col_letter(c - 1)].collapsed = True
    # Excel sizes the area of the outline buttons from these two values
    ws.column_dimensions.max_outline = 1
    ws.sheet_format.outlineLevelRow = max((d.outlineLevel or 0 for d in ws.row_dimensions.values()), default=0)


def add_percent_cap(ws, cells: str, cell: str) -> None:
    _add_rule(ws, cells, f"AND(ISNUMBER({cell}),{cell}>{config.PCT_CAP})", _style(_fixed("+999%")))
    _add_rule(ws, cells, f"AND(ISNUMBER({cell}),{cell}<-{config.PCT_CAP})", _style(_fixed("-999%")))


# --- files -------------------------------------------------------------------------
def company_code(tax_id: str) -> str:
    return config.COMPANIES.get(tax_id) or re.sub(r"\D", "", tax_id or "") or "NO_TAX_ID"


def is_locked(path: Path) -> bool:
    """True while the workbook is open in Excel."""
    if not path.exists():
        return False
    if (path.parent / f"~${path.name}").exists():
        return True
    try:
        with open(path, "r+b"):
            return False
    except OSError:
        return True


def open_existing(path: Path):
    return load_workbook(path) if path.exists() else None


def input_value(wb, sheet: str, cell: str, default: float) -> float:
    """A limit typed by the user in a yellow cell (kept between runs)."""
    if wb is None or sheet not in wb.sheetnames:
        return default
    value = wb[sheet][cell.replace("$", "")].value
    return value if isinstance(value, (int, float)) else default


def save_with_backup(wb: Workbook, path: Path) -> None:
    """Copies the current file to backup/ and only then replaces it."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.exists():
        folder = path.parent / "backup"
        folder.mkdir(exist_ok=True)
        shutil.copy2(path, folder / f"{path.stem}_{datetime.now():%Y%m%d_%H%M%S_%f}{path.suffix}")
        for old in sorted(folder.glob(f"{path.stem}_*{path.suffix}"))[:-config.BACKUPS_KEPT]:
            old.unlink(missing_ok=True)
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    tmp.replace(path)


def now_text() -> str:
    return f"{datetime.now():%Y-%m-%d %H:%M}"
