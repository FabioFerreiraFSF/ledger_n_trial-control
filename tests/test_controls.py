"""The three functions, the correction loop and what the user can edit."""

from decimal import Decimal
from pathlib import Path

import pytest
from conftest import SAMPLES, TAX_ID
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from ledger_trial_control import config, labels as L
from ledger_trial_control.analysis import supplier_name
from ledger_trial_control.app import Inbox, WrongFile, run_compare, run_ledger, run_monthly, run_rebuild
from ledger_trial_control.income_statement import arrange, group_of_account
from ledger_trial_control.layout import COL_TOTAL, PCT_CELL, VALUE_CELL, delta_col, month_col
from ledger_trial_control.monthly_workbook import Line, compute_lines
from ledger_trial_control.trial_balance import parse_trial_balance
from ledger_trial_control.workbook import open_existing, read_table

FIXED = SAMPLES / "corrected"


def sheet_rows(ws_path, sheet=L.S_CONTROL):
    ws = load_workbook(ws_path)[sheet]
    return ws, {ws.cell(r, 1).value: r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value}


def issues(path):
    return {(i["kind"], i["label"], i["months"]): i for i in read_table(open_existing(path), L.S_ISSUES)}


# --- 1. version comparison --------------------------------------------------------
def test_compare_versions(ws):
    out, = run_compare(ws, SAMPLES / "trial_balance_2026-03.pdf", FIXED / "trial_balance_2026-03.pdf")
    rows = read_table(open_existing(out), L.S_DIFFERENCES)
    found = {(r["category"].split(" / ")[0], r["code"]) for r in rows}
    assert found == {("Account removed", 399), ("Account added", 356), ("Account added", 366),
                     ("Value changed", 364)}


def test_same_file_has_no_differences(ws):
    f = SAMPLES / "trial_balance_2026-03.pdf"
    out, = run_compare(ws, f, f)
    assert load_workbook(out)[L.S_DIFFERENCES]["A2"].value.startswith("No differences")


# --- 2. monthly control --------------------------------------------------------------
def test_months_can_arrive_in_any_order(ws, trial_balances):
    for f in reversed(trial_balances):
        path, = run_monthly(ws, [f])
    sheet, rows = sheet_rows(path)
    march = parse_trial_balance(trial_balances[2]).accounts
    assert sheet.cell(rows[8], month_col(3)).value == float(march["8"].current)
    assert sheet.cell(rows[405], month_col(3)).value == -float(march["405"].current)    # revenue is positive


def test_total_leaves_the_percent_columns_out(ws, trial_balances):
    path, = run_monthly(ws, trial_balances)
    sheet, rows = sheet_rows(path)
    total = sheet.cell(rows[355], COL_TOTAL).value
    assert total.count(",") == 11 and "F" not in total and "H" not in total
    assert sheet.cell(rows[8], COL_TOTAL).value == f"=Y{rows[8]}"       # balance sheet: December
    assert "/ABS(" in sheet.cell(rows[355], delta_col(2)).value


def test_wrong_account_disappears_after_the_correction(ws, trial_balances):
    path, = run_monthly(ws, trial_balances)
    assert 399 in sheet_rows(path)[1]
    run_monthly(ws, [FIXED / "trial_balance_2026-03.pdf"])
    assert 399 not in sheet_rows(path)[1]


def test_percent_columns_can_be_hidden_and_stay_hidden(ws, trial_balances):
    path, = run_monthly(ws, trial_balances[:2])
    wb = load_workbook(path)
    for name in (L.S_CONTROL, L.S_INCOME):
        dims = wb[name].column_dimensions
        grouped = {c for c, d in dims.items() if d.outlineLevel}
        assert grouped == {get_column_letter(delta_col(m)) for m in range(2, 13)}
        assert not any(d.hidden for d in dims.values())
        assert wb[name].sheet_format.outlineLevelCol == 1       # Excel shows the 1 / 2 buttons
        for c in grouped:           # what Excel's button 1 does
            dims[c].hidden = True
    wb.save(path)
    run_monthly(ws, trial_balances[2:3])
    wb = load_workbook(path)
    for name in (L.S_CONTROL, L.S_INCOME):
        dims = wb[name].column_dimensions
        assert all(dims[get_column_letter(delta_col(m))].hidden for m in range(2, 13))
        assert not any(dims[get_column_letter(month_col(m))].hidden for m in range(1, 13))
    assert not any(d.hidden for d in wb[L.S_VARIATIONS].column_dimensions.values())
    # both limits are in month columns, so they stay visible
    assert {PCT_CELL, VALUE_CELL} == {"$D$3", "$E$3"}


def test_supplier_balances(trial_balances):
    """Every supplier has a balance at every month end, except one in November and two in December."""
    empty = []
    for month, f in enumerate(trial_balances, start=1):
        accounts = parse_trial_balance(f).accounts
        empty += [(month, code) for code in range(201, 215)
                  if str(code) not in accounts or accounts[str(code)].current == 0]
    assert empty == [(11, 201), (12, 210), (12, 211)]


def test_income_statement_structure():
    title = lambda cls, name="X": config.INCOME_STATEMENT[group_of_account(cls, name)][1]
    assert title("3.1.10.100.001") == "GROSS REVENUE"
    assert title("4.2.20.100.001") == "(−) PAYROLL"
    assert title("4.2.20.400.005") == "(−) SELLING EXPENSES"       # marketing
    assert title("4.2.20.400.002") == "(−) GENERAL AND ADMINISTRATIVE"
    assert title("4.2.20.400.014", "DEPRECIAÇÕES") == "(−) DEPRECIATION"
    assert title("4.9.10.100.001") == "(−) OTHER EXPENSES"       # unknown group: never left out
    assert title("3.2.10.100.001") == "(+) OTHER INCOME"
    # without costs, GROSS PROFIT would repeat NET REVENUE
    rows = arrange([Line("1", "3.1.10.100.001", "FEES", False), Line("2", "4.2.20.100.001", "SALARIES", False)])
    assert [r[1].split(" / ")[0] for r in rows] == [
        "GROSS REVENUE", "(=) NET REVENUE", "(−) PAYROLL", "(=) EBITDA", "(=) NET INCOME"]


def test_income_statement_links_every_account_to_the_control_sheet(ws, trial_balances):
    path, = run_monthly(ws, trial_balances)
    control, rows = sheet_rows(path)
    dre, dre_rows = sheet_rows(path, L.S_INCOME)
    pnl = {c for c, r in rows.items() if str(control.cell(r, 2).value)[:1] in ("3", "4")
           and not control.cell(r, 3).font.b}
    assert {c for c in dre_rows if isinstance(c, int)} == pnl
    assert dre.cell(dre_rows[355], month_col(3)).value == f"='{L.S_CONTROL}'!G{rows[355]}"
    assert dre.cell(dre_rows[421], month_col(3)).value == f"=-'{L.S_CONTROL}'!G{rows[421]}"    # deduction


def test_year_to_date_reports_give_the_same_month():
    """P&L from January 1st: the month is the difference to the previous one."""
    def row(month, current):
        return {"month": month, "code": 355, "classification": "4.2.20.400.002", "account": "RENT",
                "synthetic": L.NO, "previous": 0, "debit": current, "credit": 0, "current": current}
    data = [row("2026-01", 100), row("2026-02", 250), row("2026-03", 450)]
    months = {f"2026-0{m}": {"kind": L.YTD} for m in (1, 2, 3)}
    line, = compute_lines(data, months, 2026, {})[0]
    assert line.values == {1: Decimal(100), 2: Decimal(150), 3: Decimal(200)}


def test_ledger_fills_in_accounts_missing_from_the_trial_balance(ws, trial_balances, ledgers):
    path, = run_monthly(ws, trial_balances)
    assert 9 not in sheet_rows(path)[1]     # money in transit: opens and closes the month at zero
    run_ledger(ws, ledgers)
    assert 9 in sheet_rows(path)[1]
    assert not [r for r in read_table(open_existing(path), L.S_VALIDATION) if r["ok"] != L.YES]
    check = load_workbook(path)[L.S_LEDGER_CHECK]
    assert [check.cell(r, 4).value for r in range(5, 17)] == [0] * 12        # no divergences


def test_limits_typed_by_the_user_are_kept(ws, trial_balances):
    path, = run_monthly(ws, trial_balances[:1])
    wb = load_workbook(path)
    wb[L.S_CONTROL][PCT_CELL.replace("$", "")] = 0.35
    wb.save(path)
    run_monthly(ws, trial_balances[1:2])
    assert load_workbook(path)[L.S_CONTROL][PCT_CELL.replace("$", "")].value == 0.35
    assert len(list((ws.controls / "backup").iterdir())) == 1


# --- 3. ledger control ------------------------------------------------------------------
def test_planted_mistakes_are_found(ws, ledgers):
    path, = run_ledger(ws, ledgers)
    assert set(issues(path)) == {
        (L.SUPPLIER, "BLUEWAVE TELECOM SA", "2026-03"),
        (L.SUPPLIER, "METROCAB TRANSPORT LTDA", "2026-02, 2026-04, 2026-08"),
        (L.SUPPLIER, "OAKLINE LEGAL PARTNERS", "2026-04, 2026-05"),
        (L.SUPPLIER, "RIVERSIDE VENUE LTDA", "2026-03"),
        (L.SUPPLIER, "CLOUDDESK SOFTWARE INC", "2026-09"),
        (L.SUPPLIER, "EVERGREEN HEALTH PLANS SA", "2026-02"),
        (L.DESCRIPTION, "COFFEE SNACKS OFFICE KITCHEN", "2026-04"),
        (L.RECURRING, "OAKLINE LEGAL PARTNERS", "2026-04"),
        (L.RECURRING, "SUMMIT CLEANING SERVICES LTDA", "2026-05"),
        (L.RECURRING, "SKYLINE PROPERTIES LTDA", "2026-11"),
    }


def set_status(path, label, status, notes=None):
    wb = load_workbook(path)
    sheet = wb[L.S_ISSUES]
    for r in range(5, sheet.max_row + 1):
        if sheet.cell(r, 3).value == label:
            sheet.cell(r, 9).value, sheet.cell(r, 10).value = status, notes
    wb.save(path)


def test_issue_life_cycle(ws, ledgers):
    path, = run_ledger(ws, ledgers)
    evergreen = (L.SUPPLIER, "EVERGREEN HEALTH PLANS SA", "2026-02")
    bluewave = (L.SUPPLIER, "BLUEWAVE TELECOM SA", "2026-03")

    set_status(path, evergreen[1], "Aceito", "Interest is a separate account")   # one language is enough
    set_status(path, bluewave[1], L.RESOLVED)       # typed by hand, but still wrong in the ledger
    run_rebuild(ws)
    now = issues(path)
    assert now[evergreen]["status"] == L.ACCEPTED and now[evergreen]["notes"] == "Interest is a separate account"
    assert now[bluewave]["status"] == L.OPEN
    alerts = {r["label"] for r in read_table(open_existing(path), L.S_ALERT_SUPPLIER)}
    assert evergreen[1] not in alerts and bluewave[1] in alerts

    run_ledger(ws, [FIXED / "ledger_2026-03.pdf"])
    now = issues(path)
    assert now[bluewave]["status"] == L.RESOLVED and now[bluewave]["resolved_at"]
    assert now[evergreen]["status"] == L.ACCEPTED


@pytest.mark.parametrize("history, expected", [
    ("SERVIÇO TOMADO CFE NF 1042 BLUEWAVE TELECOM SA", "BLUEWAVE TELECOM SA"),
    ("PAGAMENTO NF 1042 PARC 001/003 ACME OFFICE SUPPLIES", "ACME OFFICE SUPPLIES"),
    ("PAGAMENTO CLOUDDESK - MONTHLY PLAN 02/2026", "CLOUDDESK"),
    ("RENDIMENTO APLICAÇÃO FINANCEIRA", ""),
])
def test_supplier_is_read_from_the_description(history, expected):
    assert supplier_name(history) == expected


# --- files -----------------------------------------------------------------------------------
def test_wrong_report_is_refused(ws, ledgers, trial_balances):
    with pytest.raises(WrongFile):
        run_monthly(ws, ledgers[:1])
    with pytest.raises(WrongFile):
        run_ledger(ws, trial_balances[:1])


def test_inbox_moves_files_and_waits_for_an_open_workbook(ws, trial_balances):
    inbox = Inbox(ws, ws.monthly_in, lambda files: run_monthly(ws, files))
    drop = lambda f: (ws.monthly_in / f.name).write_bytes(f.read_bytes())
    drop(trial_balances[0])
    inbox.tick()
    assert list(ws.monthly_in.iterdir())            # first look: the file may still be copying
    inbox.tick()
    assert not list(ws.monthly_in.iterdir()) and len(list(ws.processed.iterdir())) == 1

    lock = ws.controls / f"~${ws.monthly_path(TAX_ID, 2026).name}"      # Excel's owner file
    lock.touch()
    drop(trial_balances[1])
    for _ in range(3):
        inbox.tick()
    assert list(ws.monthly_in.iterdir())            # still waiting
    lock.unlink()
    inbox.tick(), inbox.tick()
    assert not list(ws.monthly_in.iterdir())


def test_inbox_sends_a_wrong_file_to_errors(ws):
    (ws.monthly_in / "x.pdf").write_bytes((SAMPLES / "ledger_2026-01.pdf").read_bytes())
    inbox = Inbox(ws, ws.monthly_in, lambda files: run_monthly(ws, files))
    inbox.tick(), inbox.tick()
    folder, = ws.errors.iterdir()
    assert "not a trial balance" in (folder / "error.txt").read_text(encoding="utf-8")


def test_every_header_has_both_languages():
    same = {k for k, v in L.COLUMNS.items() if "\n" not in v}
    assert same == {"ok", "id", "total", "nature"}
    assert all(len(v) <= 31 and "/" not in v for k, v in vars(L).items() if k.startswith("S_"))
    assert config.COMPANIES[TAX_ID] == "NWA"
