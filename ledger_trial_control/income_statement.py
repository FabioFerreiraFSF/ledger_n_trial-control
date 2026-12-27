"""Income Statement sheet: the months, Δ % and Total of the Control sheet, with the P&L
accounts arranged from gross revenue to net income (structure in config.INCOME_STATEMENT).

Every value is a formula that points to the Control sheet, so the two never disagree, and
the last row checks the net income against it.
"""

from __future__ import annotations

from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border
from openpyxl.worksheet.properties import Outline

from . import config
from .labels import COLUMNS, S_CONTROL, bi, month_header
from .layout import COL_TOTAL, FIRST_ROW, HEADER_ROW, PCT_CELL, VALUE_CELL, delta_col, month_col
from .pdf_text import class_key, strip_accents
from .workbook import (BORDER_BOTTOM, FILL_FAIL, FILL_LEDGER, FILL_LEVEL0, FILL_LEVEL1, FILL_TOTAL, FMT_NUM,
                       FMT_PCT, MEDIUM_LINE, THIN, add_arrows, col_letter, font, header_row, note, page_setup,
                       put, put_header, title_block)


def group_of_account(classification: str, name: str) -> int:
    """Index in config.INCOME_STATEMENT of the group that receives the account."""
    key, text = class_key(classification), strip_accents(name).upper()
    depreciation = key.startswith("4") and any(w in text for w in config.DEPRECIATION_WORDS)
    best, size = -1, 0
    for i, item in enumerate(config.INCOME_STATEMENT):
        for prefix in item[4] if item[0] == "group" else []:
            if prefix == config.DEPRECIATION:
                if depreciation:
                    return i
            elif key.startswith(class_key(prefix)) and len(class_key(prefix)) > size:
                best, size = i, len(class_key(prefix))
    return best


def arrange(lines: list) -> list[tuple]:
    """(kind, title, sign, accounts) for each row block. Groups without accounts are left out,
    and so is a total that would only repeat the previous one."""
    accounts: dict[int, list] = {}
    for ln in lines:
        if not ln.synthetic and class_key(ln.classification)[:1] in config.PNL_GROUPS:
            accounts.setdefault(group_of_account(ln.classification, ln.account), []).append(ln)
    out, something_new = [], False
    for i, (kind, en, pt, *rest) in enumerate(config.INCOME_STATEMENT):
        if kind == "group" and i in accounts:
            out.append((kind, bi(en, pt), rest[0], accounts[i]))
            something_new = True
        elif kind == "total" and (something_new or i == len(config.INCOME_STATEMENT) - 1):
            out.append((kind, bi(en, pt), "", []))
            something_new = False
    return out


def build(ws, lines: list, loaded: list[int], rows: dict, year: int, company: str) -> None:
    title_block(ws, bi(f"Income Statement by Month {year}", f"DRE por Mês {year}"), company)
    legend = font(8, italic=True, color="595959")
    put(ws, 3, 1, "Rows with (−) are shown as positive numbers and subtracted. Arrows, colors and limits are those of "
                  "the Control sheet. Buttons 1 and 2 on the left: summary or all accounts; above the columns: hide or show every Δ %.", font=legend)
    put(ws, 4, 1, "Linhas com (−) aparecem positivas e são subtraídas. Setas, cores e limites são os da aba "
                  "Controle. Botões 1 e 2 à esquerda: resumo ou todas as contas; acima das colunas: ocultar ou mostrar todos os Δ %.", font=legend)
    header_row(ws, HEADER_ROW, [COLUMNS[k] for k in ("code", "classification", "account")], [8, 17, 64])
    for m in range(1, 13):
        put_header(ws, HEADER_ROW, month_col(m), month_header(year, m), 14.5, active=m in loaded)
        if m > 1:
            put_header(ws, HEADER_ROW, delta_col(m), "Δ %", 11, active=m in loaded)
    put_header(ws, HEADER_ROW, COL_TOTAL, "Total", 16)

    sheet, bold = f"'{S_CONTROL}'!", font(9, bold=True)
    value_cols = [month_col(m) for m in loaded] + [COL_TOTAL]

    def finish(r: int, is_bold: bool, fill) -> None:
        for m in loaded:
            if m > 1 and m - 1 in loaded:
                cur, prev = (f"{col_letter(month_col(x))}{r}" for x in (m, m - 1))
                put(ws, r, delta_col(m), f'=IF(AND(ISNUMBER({cur}),ISNUMBER({prev})),'
                                         f'IF({prev}=0,"",({cur}-{prev})/ABS({prev})),"")',
                    FMT_PCT, font=font(8, bold=is_bold, color="595959"))
        for c in range(1, COL_TOTAL + 1):
            ws.cell(r, c).border = BORDER_BOTTOM
            if fill and ws.cell(r, c).fill.fill_type is None:
                ws.cell(r, c).fill = fill

    r, previous_total, groups = FIRST_ROW - 1, None, []     # groups = (row, sign) since the last total
    for kind, title, sign, accounts in arrange(lines):
        r += 1
        head = r
        put(ws, head, 3, title, font=bold)
        if kind == "total":
            for c in value_cols:
                L = col_letter(c)
                terms = (f"+{L}{previous_total}" if previous_total else "") + "".join(f"{s}{L}{g}" for g, s in groups)
                put(ws, head, c, "=" + terms.lstrip("+"), FMT_NUM, font=bold)
            previous_total, groups = head, []
            finish(head, True, FILL_LEVEL0)
            continue
        for ln in accounts:
            r += 1
            put(ws, r, 1, int(ln.code), alignment=Alignment(horizontal="center"))
            put(ws, r, 2, ln.classification)
            put(ws, r, 3, ln.account, alignment=Alignment(indent=2))
            # Control shows revenue and expenses as positive; a deduction is a negative revenue
            minus = "" if (class_key(ln.classification)[0] == "3") == (sign == "+") else "-"
            for m in loaded:
                if ln.values.get(m) is not None:
                    L = col_letter(month_col(m))
                    cell = put(ws, r, month_col(m), f"={minus}{sheet}{L}{rows['rows'][ln.code]}", FMT_NUM)
                    if m in ln.ledger_only:
                        cell.fill = FILL_LEDGER
                        note(cell, ln.ledger_only[m])
            put(ws, r, COL_TOTAL, "=SUM(" + ",".join(f"{col_letter(month_col(m))}{r}" for m in loaded) + ")",
                FMT_NUM, font=bold, fill=FILL_TOTAL)
            ws.row_dimensions[r].outline_level = 1
            finish(r, False, None)
        for c in value_cols:
            L = col_letter(c)
            put(ws, head, c, f"=SUM({L}{head + 1}:{L}{r})", FMT_NUM, font=bold)
        groups.append((head, sign))
        finish(head, True, FILL_LEVEL1)

    last, check = r, r + 2
    for c in range(1, COL_TOTAL + 1):
        ws.cell(last, c).border = Border(top=MEDIUM_LINE, bottom=THIN)
    put(ws, check, 3, bi("Check with Control (must be zero)", "Conferência (deve ser zero)"), font=bold)
    for c in value_cols:
        L = col_letter(c)
        put(ws, check, c, f"=ROUND({L}{last}-{sheet}{L}{rows['result']},2)", FMT_NUM, font=bold)
        ws.conditional_formatting.add(f"{L}{check}", CellIsRule(operator="notEqual", formula=["0"], fill=FILL_FAIL))

    for m in range(2, 13):
        cur, prev = col_letter(month_col(m)), col_letter(month_col(m - 1))
        for col, percent in ((cur, False), (col_letter(delta_col(m)), True)):
            add_arrows(ws, f"{col}{FIRST_ROW}:{col}{last}", f"{cur}{FIRST_ROW}", f"{prev}{FIRST_ROW}",
                       sheet + PCT_CELL, sheet + VALUE_CELL, percent)
    ws.freeze_panes = ws.cell(FIRST_ROW, 4)
    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=False)
    page_setup(ws)
    ws.print_title_rows = f"{HEADER_ROW}:{HEADER_ROW}"
