"""Function 2, Monthly Control: one workbook per company and year, with one column per month.

The Data_* sheets hold what was read from every PDF. On each run the new months are merged
into them and the other sheets are rebuilt, so new accounts appear by themselves, accounts
that are zero in every month disappear, and running a month again replaces it.
Only the two yellow limit cells and the data sheets survive a run.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border
from openpyxl.worksheet.properties import Outline

from . import config, income_statement
from .compare import compare_accounts
from .labels import (INFO, MONTHLY, NO, S_CONTROL, S_DATA_ACCOUNTS, S_DATA_MONTHS, S_DATA_TB,
                     S_INCOME, S_LEDGER_CHECK, S_LOG, S_VALIDATION, S_VARIATIONS, YES, YTD, COLUMNS, bi, header,
                     month_header, month_name, num_en, num_pt, yes_no)
from .layout import (COL_NOTES, COL_TOTAL, FIRST_ROW, HEADER_ROW, PCT_CELL, VALUE_CELL, delta_col,
                     month_col)
from .pdf_text import ZERO, class_key, month_key, to_decimal
from .trial_balance import Account, TrialBalance, integrity_checks
from .workbook import (BLUE, BORDER_BOTTOM, FILL_FAIL, FILL_INFO, FILL_INPUT, FILL_LEDGER, FILL_LEVEL0,
                       FILL_LEVEL1, FILL_OK, FILL_TOTAL, FMT_NUM, FMT_PCT, MEDIUM_LINE, RIGHT, THIN,
                       add_arrows, add_delta_colors, add_percent_cap, col_letter, font, group_columns,
                       header_row, hidden_columns, input_value, note, now_text, open_existing, page_setup, put, put_header,
                       read_table, save_with_backup, title_block, write_table)

TB_COLUMNS = {"month": 10, "code": 8, "classification": 18, "account": 50, "synthetic": 12,
              "previous": 16, "debit": 16, "credit": 16, "current": 16, "file": 36}
MONTH_COLUMNS = {"month": 10, "period": 24, "kind": 24, "consolidation": 30, "company": 40,
                 "tax_id": 20, "accounts": 10, "file": 36, "processed_at": 17, "read_ok": 12}
VALID_COLUMNS = {"month": 10, "file": 36, "check": 74, "ok": 11, "detail": 70}
LOG_COLUMNS = {"when": 17, "month": 10, "action": 38, "account": 50, "detail": 80, "file": 36}
MONEY = {k: FMT_NUM for k in ("previous", "debit", "credit", "current")}


# --- small helpers -----------------------------------------------------------------
def group_of(classification: str) -> str:
    return (classification or "").split(".")[0]


def is_balance_sheet(classification: str) -> bool:
    return group_of(classification) in config.BALANCE_SHEET_GROUPS


def sign_of(classification: str) -> int:
    """Management view: liabilities, equity and revenue are shown as positive numbers."""
    return -1 if group_of(classification) in config.CREDIT_NATURE_GROUPS else 1


def _to_account(r: dict) -> Account:
    return Account(str(r["code"]), r["classification"] or "", r["account"] or "",
                   to_decimal(r["previous"]), to_decimal(r["debit"]), to_decimal(r["credit"]),
                   to_decimal(r["current"]), r["synthetic"] == YES)


# --- entry point ---------------------------------------------------------------------
def update(path: Path, ledger_path: Path, tax_id: str, year: int,
           new: list[TrialBalance] = (), log=None) -> Path:
    """Merges the new trial balances into the stored data and rebuilds the workbook."""
    old = open_existing(path)
    data = read_table(old, S_DATA_TB)
    months = {m["month"]: m for m in read_table(old, S_DATA_MONTHS)}
    checks, history = read_table(old, S_VALIDATION), read_table(old, S_LOG)
    pct = input_value(old, S_CONTROL, PCT_CELL, config.VARIATION_PCT)
    value = input_value(old, S_CONTROL, VALUE_CELL, config.VARIATION_VALUE)
    hidden = {name: hidden_columns(old, name) for name in (S_CONTROL, S_INCOME, S_VARIATIONS)}
    stamp = now_text()

    for tb in sorted(new, key=lambda t: t.period.end):
        p, file = tb.period, tb.path.name
        rows = [{"month": p.key, "code": int(a.code), "classification": a.classification,
                 "account": a.name, "synthetic": yes_no(a.synthetic), "previous": a.previous,
                 "debit": a.debit, "credit": a.credit, "current": a.current, "file": file}
                for a in tb.accounts.values()]
        before = [r for r in data if r["month"] == p.key]

        def add_log(action, detail, account=""):
            history.append({"when": stamp, "month": p.key, "action": action, "account": account,
                            "detail": detail, "file": file})

        if before:
            earlier = TrialBalance(Path("before"), accounts={str(r["code"]): _to_account(r) for r in before})
            diffs = [d for d in compare_accounts(earlier, tb) if d.severity != INFO]
            add_log(bi("Month replaced", "Mês substituído"),
                    bi(f"{len(diffs)} change(s)", f"{len(diffs)} alteração(ões)"))
            for d in sorted(diffs, key=lambda d: class_key(d.classification))[:300]:
                add_log(d.category, f"{d.field}: {d.value_a if d.value_a is not None else ''} → "
                                    f"{d.value_b if d.value_b is not None else ''}",
                        f"{d.code} {d.classification} {d.account}")
            message = f"month replaced ({len(diffs)} changes)"
        else:
            add_log(bi("Month added", "Mês incluído"), bi(f"{len(rows)} accounts", f"{len(rows)} contas"))
            message = f"month added ({len(rows)} accounts, {p.kind})"
        if log:
            log.info("  %s: %s", p.key, message)

        results = integrity_checks(tb)
        data = [r for r in data if r["month"] != p.key] + rows
        checks = [c for c in checks if c["month"] != p.key] + [
            {"month": p.key, "file": file, "check": c.name, "ok": yes_no(c.ok), "detail": c.detail}
            for c in results]
        months[p.key] = {"month": p.key, "period": tb.header.get("period"),
                         "kind": MONTHLY if p.kind == "monthly" else YTD,
                         "consolidation": tb.header.get("consolidation"),
                         "company": tb.header.get("company"), "tax_id": tax_id, "accounts": len(rows),
                         "file": file, "processed_at": stamp,
                         "read_ok": yes_no(all(c.ok for c in results))}

    ledger = _load_ledger(ledger_path)
    save_with_backup(_build(year, tax_id, data, months, checks, history, ledger, pct, value, hidden),
                     path)
    return path


def _load_ledger(path: Path) -> dict[str, dict[str, dict]]:
    """month -> account code -> totals, from the Ledger Control workbook when it exists."""
    out: dict[str, dict[str, dict]] = defaultdict(dict)
    for r in read_table(open_existing(path), S_DATA_ACCOUNTS):
        out[r["month"]][str(r["code"])] = r
    return dict(out)


# --- month values ------------------------------------------------------------------------
@dataclass
class Line:
    code: str
    classification: str
    account: str
    synthetic: bool
    values: dict[int, Decimal | None] = field(default_factory=dict)
    ledger_only: dict[int, str] = field(default_factory=dict)
    notes: list[str] = field(default_factory=list)

    @property
    def depth(self) -> int:
        return self.classification.count(".")

    @property
    def visible(self) -> bool:
        return bool(self.ledger_only) or any(self.values.values())


def compute_lines(data: list[dict], months: dict[str, dict], year: int,
                  ledger: dict[str, dict[str, dict]]) -> tuple[list[Line], list[int]]:
    """Value of every account in every month loaded: closing balance for balance sheet
    accounts, the month's own result for P&L accounts (also from year-to-date reports)."""
    loaded = sorted(int(k[5:7]) for k in months if k.startswith(f"{year}-"))
    by_month: dict[int, dict[str, dict]] = defaultdict(dict)
    for r in data:
        if r["month"].startswith(f"{year}-"):
            by_month[int(r["month"][5:7])][str(r["code"])] = r
    info: dict[str, tuple[str, str, bool]] = {}
    for m in loaded:            # the latest name and classification win
        for code, r in by_month[m].items():
            info[code] = (r["classification"] or "", r["account"] or "", r["synthetic"] == YES)

    # The trial balance leaves out accounts that open and close the month at zero, even when
    # they had movement. The ledger, when loaded, fills them in.
    extra: dict[tuple[int, str], dict] = {}
    for m in loaded:
        for code, r in ledger.get(month_key(year, m), {}).items():
            if code not in by_month[m] and r["entries"] != r["closing_entries"]:
                extra[m, code] = r
                info.setdefault(code, (r["classification"] or "", r["account"] or "", False))

    lines = []
    for code, (cls, name, synthetic) in info.items():
        line, sign, bs = Line(code, cls, name, synthetic), sign_of(cls), is_balance_sheet(cls)
        so_far: Decimal | None = ZERO       # P&L accumulated until the previous month
        for m in range(1, 13):
            if m not in loaded:
                so_far = None
                continue
            r, x = by_month[m].get(code), extra.get((m, code))
            if x:
                d, c = to_decimal(x["debit_net"]), to_decimal(x["credit_net"])
                line.values[m] = (to_decimal(x["current"]) if bs else d - c) * sign
                line.ledger_only[m] = bi(
                    f"{month_name(m)}: not in the trial balance; ledger D {num_en(d)} | C {num_en(c)}",
                    f"ausente no balancete; razão D {num_pt(d)} | C {num_pt(c)}")
                so_far = None if so_far is None else so_far + d - c
            elif bs:
                line.values[m] = (to_decimal(r["current"]) if r else ZERO) * sign
            else:
                moved = to_decimal(r["current"]) - to_decimal(r["previous"]) if r else ZERO
                if months[month_key(year, m)]["kind"] == YTD:
                    if so_far is None:
                        line.values[m] = None
                        line.notes.append(bi(
                            f"{month_name(m)}: year-to-date report, but an earlier month is missing",
                            "balancete acumulado, mas falta um mês anterior"))
                    else:
                        line.values[m] = (moved - so_far) * sign
                    so_far = moved
                else:
                    line.values[m] = moved * sign
                    so_far = None if so_far is None else so_far + moved
        lines.append(line)
    lines.sort(key=lambda ln: (class_key(ln.classification), not ln.synthetic, int(ln.code)))
    return lines, loaded


# --- workbook -------------------------------------------------------------------------------
def _build(year, tax_id, data, months, checks, history, ledger, pct, value,
           hidden: dict[str, set[str]]) -> Workbook:
    lines, loaded = compute_lines(data, months, year, ledger)
    lines = [ln for ln in lines if ln.visible]
    company = months[max(months)]["company"] if months else ""
    wb = Workbook()
    wb.active.title = S_CONTROL
    rows = _control(wb.active, lines, loaded, year, f"{company}   ·   {tax_id}", pct, value)
    income_statement.build(wb.create_sheet(S_INCOME), lines, loaded, rows, year, company)
    _variations(wb.create_sheet(S_VARIATIONS), lines, rows, year, company)
    _ledger_check(wb.create_sheet(S_LEDGER_CHECK), data, months, ledger, year, company)
    ws = wb.create_sheet(S_VALIDATION)
    last = write_table(ws, VALID_COLUMNS, sorted(checks, key=lambda c: c["month"]))
    for r in range(2, last + 1):
        ws.cell(r, 4).fill = FILL_OK if ws.cell(r, 4).value == YES else FILL_FAIL
    write_table(wb.create_sheet(S_LOG), LOG_COLUMNS, history)
    write_table(wb.create_sheet(S_DATA_TB), TB_COLUMNS, sorted(data, key=lambda r: (
        r["month"], class_key(r["classification"]), int(r["code"]))), MONEY)
    write_table(wb.create_sheet(S_DATA_MONTHS), MONTH_COLUMNS, [m for _, m in sorted(months.items())])
    for name in (S_CONTROL, S_INCOME):
        group_columns(wb[name], [delta_col(m) for m in range(2, 13)], hidden[name])
    group_columns(wb[S_VARIATIONS], [2 * m + 1 for m in range(2, 13)], hidden[S_VARIATIONS])
    for name in (S_DATA_TB, S_DATA_MONTHS):
        wb[name].sheet_properties.tabColor = "A6A6A6"
    return wb


def _level_fill(ln: Line):
    if not ln.synthetic:
        return None
    return {0: FILL_LEVEL0, 1: FILL_LEVEL1}.get(ln.depth)


def _account_cells(ws, r: int, ln: Line) -> None:
    f = font(9, bold=ln.synthetic)
    put(ws, r, 1, int(ln.code), font=f, alignment=Alignment(horizontal="center"))
    put(ws, r, 2, ln.classification, font=f)
    put(ws, r, 3, ln.account, font=f, alignment=Alignment(indent=min(ln.depth, 6)))
    ws.row_dimensions[r].outline_level = min(ln.depth, 7)


def _finish_row(ws, r: int, last_col: int, fill) -> None:
    for c in range(1, last_col + 1):
        ws.cell(r, c).border = BORDER_BOTTOM
        if fill and ws.cell(r, c).fill.fill_type is None:
            ws.cell(r, c).fill = fill


def _control(ws, lines: list[Line], loaded: list[int], year: int, company: str, pct, value) -> dict:
    title_block(ws, bi(f"Monthly Trial Balance Control {year}", f"Controle de Balancetes por Mês {year}"),
                f"{company}   ·   " + bi(f"Updated at {now_text()}", f"Atualizado em {now_text()}"))
    bold, legend = font(9, bold=True), font(8, italic=True, color="595959")
    yellow = {"font": font(9, bold=True, color=BLUE), "fill": FILL_INPUT}
    put(ws, 3, 3, bi("Highlight when the change is ≥", "Destacar quando a variação for ≥"), font=bold,
        alignment=RIGHT)
    put(ws, 3, 4, pct, FMT_PCT, **yellow)
    put(ws, 3, 5, value, '"and / e ≥ "#,##0', **yellow)
    for cell in ("D3", "E3"):
        note(ws[cell], bi("You can change this limit (type only the number). Both must be reached for the green/red color.",
                          "Pode alterar (digite só o número). Os dois limites precisam ser atingidos para a cor verde/vermelha."))
    put(ws, 3, 7, "▲ " + bi("up", "subiu") + "    ▼ " + bi("down", "caiu") + "    ► " +
        bi("unchanged", "igual") + "    ·    " + bi("purple = value taken from the ledger",
                                                    "lilás = valor tirado do razão"), font=legend)
    put(ws, 4, 1, "Balance sheet (groups 1-2): balance at the end of each month; Total = last month.    "
                  "P&L (groups 3-4): result of each month; Total = sum of the year.    "
                  "Buttons 1 and 2 above the columns: hide or show every Δ %.", font=legend)
    put(ws, 5, 1, "Contas patrimoniais (grupos 1-2): saldo no fim de cada mês; Total = último mês.    "
                  "Contas de resultado (grupos 3-4): resultado de cada mês; Total = soma do ano.    "
                  "Botões 1 e 2 acima das colunas: ocultar ou mostrar todos os Δ %.", font=legend)

    header_row(ws, HEADER_ROW, [COLUMNS[k] for k in ("code", "classification", "account")], [8, 17, 64])
    for m in range(1, 13):
        put_header(ws, HEADER_ROW, month_col(m), month_header(year, m), 14.5, active=m in loaded)
        if m > 1:
            put_header(ws, HEADER_ROW, delta_col(m), "Δ %", 11, active=m in loaded)
    put_header(ws, HEADER_ROW, COL_TOTAL, "Total", 16)
    put_header(ws, HEADER_ROW, COL_NOTES, COLUMNS["notes"], 90)
    note(ws.cell(HEADER_ROW, delta_col(2)), bi(
        "(month − previous month) ÷ |previous month|. Blank when the previous month is zero. "
        "Beyond ±999% the cell shows +999% / -999% and keeps the exact value.",
        "(mês − mês anterior) ÷ |mês anterior|. Em branco quando o mês anterior é zero. "
        "Além de ±999% a célula mostra +999% / -999% e guarda o valor exato."))

    def put_delta(r: int, m: int, is_bold: bool) -> None:
        if m in loaded and m - 1 in loaded:
            cur, prev = (f"{col_letter(month_col(x))}{r}" for x in (m, m - 1))
            put(ws, r, delta_col(m),
                f'=IF(AND(ISNUMBER({cur}),ISNUMBER({prev})),IF({prev}=0,"",({cur}-{prev})/ABS({prev})),"")',
                FMT_PCT, font=font(8, bold=is_bold, color="595959"))

    row_of: dict[str, int] = {}
    r = FIRST_ROW - 1
    for r, ln in enumerate(lines, start=FIRST_ROW):
        row_of[ln.code] = r
        _account_cells(ws, r, ln)
        for m in loaded:
            cell = put(ws, r, month_col(m), ln.values.get(m), FMT_NUM, font=font(9, bold=ln.synthetic))
            if m in ln.ledger_only:
                cell.fill = FILL_LEDGER
                note(cell, ln.ledger_only[m])
            if m > 1:
                put_delta(r, m, ln.synthetic)
        # the Total adds the month columns only: the Δ % ones must stay out
        cells = [f"{col_letter(month_col(m))}{r}" for m in range(1, 13)]
        total = f"={cells[max(loaded) - 1]}" if is_balance_sheet(ln.classification) else f"=SUM({','.join(cells)})"
        put(ws, r, COL_TOTAL, total, FMT_NUM, font=bold, fill=_level_fill(ln) or FILL_TOTAL)
        put(ws, r, COL_NOTES, " | ".join([*ln.ledger_only.values(), *ln.notes]) or None,
            font=font(8, color="595959"))
        _finish_row(ws, r, COL_NOTES, _level_fill(ln))
    last = r

    # result and check rows, as formulas on the group rows
    top = {ln.classification: row_of[ln.code] for ln in lines if ln.synthetic and ln.depth == 0}
    result, check = last + 2, last + 3
    put(ws, result, 3, bi("RESULT OF THE MONTH", "RESULTADO DO MÊS"), font=bold)
    put(ws, check, 3, bi("Check (must be zero)", "Conferência (deve ser zero)"), font=bold)
    note(ws.cell(check, 3), bi("Assets − liabilities − result of the month", "Ativo − passivo − resultado do mês"))
    ref = lambda col, g: f"{col}{top[g]}" if g in top else "0"
    for m in [*loaded, None]:
        L = col_letter(COL_TOTAL if m is None else month_col(m))
        put(ws, result, COL_TOTAL if m is None else month_col(m), f"={ref(L, '3')}-{ref(L, '4')}", FMT_NUM,
            font=bold)
        if m is not None:
            put(ws, check, month_col(m), f"=ROUND({ref(L, '1')}-{ref(L, '2')}-{L}{result},2)", FMT_NUM, font=bold)
            ws.conditional_formatting.add(f"{L}{check}", CellIsRule(
                operator="notEqual", formula=["0"], fill=FILL_FAIL))
            if m > 1:
                put_delta(result, m, True)
    for c in range(1, COL_NOTES + 1):
        ws.cell(result, c).border = Border(top=MEDIUM_LINE, bottom=THIN)
        ws.cell(check, c).border = Border(bottom=THIN)

    for m in range(2, 13):
        cur, prev = col_letter(month_col(m)), col_letter(month_col(m - 1))
        for col, percent in ((cur, False), (col_letter(delta_col(m)), True)):
            for a, b in ((FIRST_ROW, last), (result, result)):
                add_arrows(ws, f"{col}{a}:{col}{b}", f"{cur}{a}", f"{prev}{a}", PCT_CELL, VALUE_CELL, percent)
    ws.freeze_panes = ws.cell(FIRST_ROW, 4)
    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=False)
    ws.auto_filter.ref = f"A{HEADER_ROW}:{col_letter(COL_NOTES)}{last}"
    page_setup(ws)
    ws.print_title_rows = f"{HEADER_ROW}:{HEADER_ROW}"
    return {"rows": row_of, "last": last, "result": result}


def _variations(ws, lines: list[Line], rows: dict, year: int, company: str) -> None:
    """Δ value and Δ % side by side; every row is on the same row as in the Control sheet."""
    title_block(ws, bi(f"Month over Month Variations {year}", f"Variações Mês a Mês {year}"), company)
    put(ws, 3, 1, bi("Colors follow the limits of the Control sheet", "As cores seguem os limites da aba Controle"),
        font=font(8, italic=True, color="595959"))
    header_row(ws, HEADER_ROW, [COLUMNS[k] for k in ("code", "classification", "account")], [8, 17, 64])
    pairs = [(m, 2 * m) for m in range(2, 13)]
    for m, c in pairs:
        en, _, pt = month_header(year, m).partition("\n")
        put_header(ws, HEADER_ROW, c, header(f"Δ {en}", f"Δ {pt or en}"), 14)
        put_header(ws, HEADER_ROW, c + 1, "Δ %", 10)
    sheet = f"'{S_CONTROL}'!"
    targets = [(rows["rows"][ln.code], ln) for ln in lines] + [(rows["result"], None)]
    for r, ln in targets:
        if ln:
            _account_cells(ws, r, ln)
        else:
            put(ws, r, 3, bi("RESULT OF THE MONTH", "RESULTADO DO MÊS"), font=font(9, bold=True))
        is_bold = ln is None or ln.synthetic
        for m, c in pairs:
            cur, prev = (f"{sheet}{col_letter(month_col(x))}{r}" for x in (m, m - 1))
            both = f"AND(ISNUMBER({cur}),ISNUMBER({prev}))"
            put(ws, r, c, f'=IF({both},{cur}-{prev},"")', FMT_NUM, font=font(9, bold=is_bold))
            put(ws, r, c + 1, f'=IF({both},IF({prev}=0,"",({cur}-{prev})/ABS({prev})),"")', FMT_PCT,
                font=font(8, bold=is_bold, color="595959"))
        _finish_row(ws, r, pairs[-1][1] + 1, _level_fill(ln) if ln else None)
    for m, c in pairs:
        L, D, prev = col_letter(c), col_letter(c + 1), col_letter(month_col(m - 1))
        for a, b in ((FIRST_ROW, rows["last"]), (rows["result"], rows["result"])):
            add_delta_colors(ws, f"{L}{a}:{L}{b}", f"{L}{a}", f"{sheet}{prev}{a}", sheet + PCT_CELL,
                             sheet + VALUE_CELL)
            add_percent_cap(ws, f"{D}{a}:{D}{b}", f"{D}{a}")
    ws.freeze_panes = ws.cell(FIRST_ROW, 4)
    ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=False)
    page_setup(ws)


def _ledger_check(ws, data, months, ledger, year, company) -> None:
    """Trial balance × ledger, account by account, without the month-end closing entries."""
    title_block(ws, bi(f"Trial Balance × Ledger {year}", f"Conferência Balancete × Razão {year}"), company)
    by_month: dict[str, dict[str, dict]] = defaultdict(dict)
    for r in data:
        if r["synthetic"] == NO:
            by_month[r["month"]][str(r["code"])] = r
    rows, summary = [], []
    diverges = bi("Divergent", "Divergente")
    absent = bi("Not in the trial balance (opens and closes at zero)", "Ausente no balancete (abre e fecha em zero)")
    closing = bi("Informative: receives closing entries", "Informativo: recebe lançamentos de encerramento")
    for mk in sorted(months):
        if mk not in ledger:
            summary.append({"month": mk, "status": bi("Ledger not processed yet", "Razão ainda não processado")})
            continue
        count = {absent: 0, diverges: 0, closing: 0}
        tb, gl = by_month[mk], ledger[mk]
        for code in sorted(tb.keys() | gl.keys(), key=lambda c: (class_key((tb.get(c) or gl[c])["classification"]), int(c))):
            t, g = tb.get(code), gl.get(code)
            ref = t or g
            bs = is_balance_sheet(ref["classification"])
            tv = [to_decimal(t[k]) for k in ("debit", "credit", "current")] if t else [None] * 3
            gv = [to_decimal(g[k]) for k in ("debit_net", "credit_net", "current")] if g else [None] * 3
            if t and g:
                if tv[:2] == gv[:2] and (not bs or tv[2] == gv[2]):
                    continue
                status = closing if g["closing_entries"] else diverges
            elif g:
                status = closing if g["entries"] == g["closing_entries"] else absent
            elif not (tv[0] or tv[1]):
                continue        # no movement: the ledger does not list it
            else:
                status = diverges
            count[status] += 1
            rows.append({"month": mk, "code": int(code), "classification": ref["classification"],
                         "account": ref["account"], "tb_debit": tv[0], "gl_debit": gv[0], "tb_credit": tv[1],
                         "gl_credit": gv[1], "tb_balance": tv[2], "gl_balance": gv[2] if bs else None,
                         "status": status})
        summary.append({"month": mk, "status": bi("Compared", "Comparado"), "ledger_only": count[absent],
                        "divergences": count[diverges], "informative": count[closing]})

    columns = ["month", "status", "ledger_only", "divergences", "informative"]
    header_row(ws, 4, [COLUMNS[k] for k in columns])
    r = 4
    for r, row in enumerate(summary, start=5):
        for c, k in enumerate(columns, start=1):
            put(ws, r, c, row.get(k), border=BORDER_BOTTOM)
        if "divergences" in row:
            ws.cell(r, 4).fill = FILL_FAIL if row["divergences"] else FILL_OK
    start = r + 3
    money = ("tb_debit", "gl_debit", "tb_credit", "gl_credit", "tb_balance", "gl_balance")
    last = write_table(ws, {"month": 12, "code": 30, "classification": 18, "account": 50,
                            **{k: 16 for k in money}, "status": 80}, rows, {k: FMT_NUM for k in money}, row=start)
    for i in range(start + 1, last + 1):
        ws.cell(i, 11).fill = {diverges: FILL_FAIL, absent: FILL_LEDGER}.get(ws.cell(i, 11).value, FILL_INFO)
