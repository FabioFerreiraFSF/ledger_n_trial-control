"""Function 3, Ledger Control: one workbook per company and year with every entry of every
month, the alerts found in them and the status that the user gave to each issue.

Issue life cycle
  Open      the program found it;
  Resolved  set by the program when a corrected ledger no longer has it;
  Accepted  set by the user for a legitimate case: it leaves the alert sheets.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from . import config
from .analysis import Issue, Item, analyse, supplier_name
from .labels import (ACCEPTED, COLUMNS, DESCRIPTION, NO, OPEN, RECURRING, RESOLVED, S_ACCOUNT_MONTH,
                     S_ALERT_DESCRIPTION, S_ALERT_RECURRING, S_ALERT_SUPPLIER, S_DATA_ACCOUNTS,
                     S_DATA_MONTHS, S_ENTRIES, S_ISSUES, S_LOG, S_SUMMARY, S_VALIDATION, SUPPLIER, YES, bi,
                     header, month_header, num_en, num_pt, parse_status, yes_no)
from .ledger import Ledger, validate
from .monthly_workbook import LOG_COLUMNS, VALID_COLUMNS, sign_of
from .pdf_text import ZERO, class_key, month_key, to_decimal
from .workbook import (BLUE, BORDER_BOTTOM, FILL_FAIL, FILL_INFO, FILL_INPUT, FILL_OK, FILL_TOTAL, FILL_WARN,
                       FMT_NUM, FMT_PCT, RIGHT, add_arrows, col_letter, font, header_row, input_value, note,
                       now_text, open_existing, page_setup, put, put_header, read_table, save_with_backup,
                       title_block, write_table)

PCT_CELL, VALUE_CELL = "$B$4", "$B$5"      # limits, on the Summary sheet
STATUS_FILL = {OPEN: FILL_WARN, RESOLVED: FILL_OK, ACCEPTED: FILL_INFO}

ENTRY_COLUMNS = {"month": 10, "date": 12, "code": 8, "classification": 17, "account": 44, "history": 60,
                 "supplier": 30, "counterpart": 13, "counterpart_name": 32, "debit": 14, "credit": 14,
                 "value": 14, "closing": 14, "file": 34}
ACCOUNT_COLUMNS = {"month": 10, "code": 8, "classification": 18, "account": 46, "previous": 16, "debit": 16,
                   "credit": 16, "current": 16, "debit_net": 16, "credit_net": 16, "entries": 13,
                   "closing_entries": 16, "file": 34}
MONTH_COLUMNS = {"month": 10, "period": 24, "company": 40, "tax_id": 20, "accounts": 10, "entries": 13,
                 "debits": 16, "credits": 16, "file": 34, "processed_at": 17, "read_ok": 12}
ISSUE_COLUMNS = {"id": 11, "kind": 24, "label": 32, "posted_to": 42, "suggested": 42, "months": 22,
                 "entries": 13, "value": 14, "status": 21, "notes": 34, "first_seen": 17, "last_seen": 17,
                 "resolved_at": 17, "detail": 74}
ALERT_COLUMNS = {"id": 11, "label": 32, "posted_to": 42, "suggested": 42, "month": 10, "date": 12,
                 "history": 60, "debit": 14, "credit": 14, "counterpart_name": 32}


# --- entry point --------------------------------------------------------------------
def update(path: Path, tax_id: str, year: int, new: list[Ledger] = (), log=None) -> Path:
    """Merges the new ledgers into the stored entries, runs the alerts again and rebuilds."""
    old = open_existing(path)
    entries, accounts = read_table(old, S_ENTRIES), read_table(old, S_DATA_ACCOUNTS)
    months = {m["month"]: m for m in read_table(old, S_DATA_MONTHS)}
    checks, history = read_table(old, S_VALIDATION), read_table(old, S_LOG)
    known = {i["id"]: i for i in read_table(old, S_ISSUES)}
    pct = input_value(old, S_SUMMARY, PCT_CELL, config.VARIATION_PCT)
    value = input_value(old, S_SUMMARY, VALUE_CELL, config.VARIATION_VALUE)
    for r in entries:
        r["date"] = r["date"].date() if isinstance(r["date"], datetime) else r["date"]
    stamp = now_text()

    for gl in sorted(new, key=lambda g: g.period.end):
        mk, file = gl.period.key, gl.path.name

        def add_log(action, detail, account=""):
            history.append({"when": stamp, "month": mk, "action": action, "account": account,
                            "detail": detail, "file": file})

        new_entries, new_accounts = _rows(gl, mk)
        before = {str(a["code"]): a for a in accounts if a["month"] == mk}
        n = len(new_entries)
        if before:
            changes = _account_changes(before, {str(a["code"]): a for a in new_accounts})
            add_log(bi("Month replaced", "Mês substituído"),
                    bi(f"{len(changes)} account(s) changed", f"{len(changes)} conta(s) mudaram"))
            for account, detail in changes[:300]:
                add_log(bi("Account changed", "Conta alterada"), detail, account)
            message = f"month replaced ({len(changes)} accounts changed)"
        else:
            add_log(bi("Month added", "Mês incluído"), bi(f"{n} entries", f"{n} lançamentos"))
            message = f"month added ({n} entries)"
        if log:
            log.info("  %s: %s", mk, message)

        results = validate(gl)
        entries = [r for r in entries if r["month"] != mk] + new_entries
        accounts = [a for a in accounts if a["month"] != mk] + new_accounts
        checks = [c for c in checks if c["month"] != mk] + [
            {"month": mk, "file": file, "check": c.name, "ok": yes_no(c.ok), "detail": c.detail}
            for c in results]
        months[mk] = {"month": mk, "period": gl.header.get("period"), "company": gl.header.get("company"),
                      "tax_id": tax_id, "accounts": len(new_accounts), "entries": n,
                      "debits": sum((a.debit for a in gl.accounts.values()), ZERO),
                      "credits": sum((a.credit for a in gl.accounts.values()), ZERO), "file": file,
                      "processed_at": stamp, "read_ok": yes_no(all(c.ok for c in results))}

    loaded = sorted(m for m in months if m.startswith(f"{year}-"))
    found = analyse(_items(entries), loaded)
    issues, changes = merge_issues(found, known, stamp)
    history += [{"when": stamp, "action": action, "account": i, "detail": text} for action, i, text in changes]
    if log:
        count = {s: sum(1 for i in issues if i["status"] == s) for s in STATUS_FILL}
        log.info("  Issues: %d open, %d accepted, %d resolved", *(count[s] for s in (OPEN, ACCEPTED, RESOLVED)))
    save_with_backup(_build(year, tax_id, entries, accounts, months, checks, history, issues, found, loaded,
                            pct, value), path)
    return path


def _rows(gl: Ledger, mk: str) -> tuple[list[dict], list[dict]]:
    entries, accounts = [], []
    for a in gl.accounts.values():
        base = {"month": mk, "code": int(a.code), "classification": a.classification, "account": a.name,
                "file": gl.path.name}
        for e in a.entries:
            cp = gl.accounts.get(e.counterpart)
            entries.append({**base, "date": e.date, "history": e.history,
                            "supplier": supplier_name(e.history, cp.classification if cp else "",
                                                      cp.name if cp else ""),
                            "counterpart": int(e.counterpart) if e.counterpart else None,
                            "counterpart_name": cp.name if cp else "", "debit": e.debit, "credit": e.credit,
                            "value": e.debit - e.credit, "closing": yes_no(e.closing)})
        own = [e for e in a.entries if not e.closing]
        accounts.append({**base, "previous": a.opening, "debit": a.debit, "credit": a.credit,
                         "current": a.closing_balance, "debit_net": sum((e.debit for e in own), ZERO),
                         "credit_net": sum((e.credit for e in own), ZERO), "entries": len(a.entries),
                         "closing_entries": len(a.entries) - len(own)})
    return entries, accounts


def _items(entries: list[dict]) -> list[Item]:
    return [Item(i, r["month"], r["date"], str(r["code"]), r["classification"] or "", r["account"] or "",
                 r["history"] or "", r["counterpart_name"] or "", to_decimal(r["debit"]),
                 to_decimal(r["credit"]), r["supplier"] or "")
            for i, r in enumerate(entries) if r["closing"] == NO]


def _account_changes(old: dict[str, dict], new: dict[str, dict]) -> list[tuple[str, str]]:
    """What changed in each account when a corrected ledger replaces a month."""
    out = []
    for code in sorted(old.keys() | new.keys(), key=lambda c: class_key((new.get(c) or old[c])["classification"])):
        a, b = old.get(code), new.get(code)
        va, vb = ([to_decimal(x[k]) for k in ("debit", "credit")] if x else [ZERO, ZERO] for x in (a, b))
        if va != vb or (a or {}).get("entries") != (b or {}).get("entries"):
            ref = b or a
            text = lambda f: f"D {f(va[0])} → {f(vb[0])} | C {f(va[1])} → {f(vb[1])}"
            out.append((f"{code} {ref['classification']} {ref['account']}", bi(text(num_en), text(num_pt))))
    return out


def merge_issues(found: list[Issue], known: dict[str, dict], stamp: str) -> tuple[list[dict], list[tuple]]:
    """Keeps the user's 'Accepted' and notes, reopens what came back and marks as resolved
    what is gone."""
    rows, changes, current = [], [], {i.id for i in found}
    for i in found:
        before = known.get(i.id, {})
        status = parse_status(before.get("status"))
        text = f"{i.label}: {i.posted_to}"
        if not before:
            changes.append((bi("New issue", "Pendência nova"), i.id, text))
        elif status == RESOLVED:
            changes.append((bi("Issue reopened", "Pendência reaberta"), i.id, text))
        recurring = i.kind == RECURRING
        rows.append({"id": i.id, "kind": i.kind, "label": i.label, "posted_to": i.posted_to,
                     "suggested": i.suggested or "—", "months": ", ".join(i.months),
                     "entries": 0 if recurring else len(i.items), "value": None if recurring else i.total,
                     "status": ACCEPTED if status == ACCEPTED else OPEN, "notes": before.get("notes"),
                     "first_seen": before.get("first_seen") or stamp, "last_seen": stamp, "detail": i.detail})
    for iid, before in known.items():
        if iid in current:
            continue
        row = {**before, "status": parse_status(before.get("status"))}
        if row["status"] == OPEN:
            row.update(status=RESOLVED, resolved_at=stamp)
            changes.append((bi("Issue resolved", "Pendência resolvida"), iid,
                            f"{before['label']}: {before['posted_to']}"))
        rows.append(row)
    order = [OPEN, ACCEPTED, RESOLVED]
    rows.sort(key=lambda r: (order.index(r["status"]), r["kind"], -abs(to_decimal(r["value"]))))
    return rows, changes


# --- workbook ---------------------------------------------------------------------------
def _build(year, tax_id, entries, accounts, months, checks, history, issues, found, loaded, pct, value):
    company = months[max(months)]["company"] if months else ""
    accepted = {i["id"] for i in issues if i["status"] == ACCEPTED}
    active = [i for i in found if i.id not in accepted]
    wb = Workbook()
    wb.active.title = S_SUMMARY
    _summary(wb.active, year, company, tax_id, months, pct, value)
    _issues(wb.create_sheet(S_ISSUES), issues, year, company)
    _alerts(wb.create_sheet(S_ALERT_SUPPLIER), [i for i in active if i.kind == SUPPLIER], year,
            bi("Same supplier posted to different accounts", "Mesmo fornecedor lançado em contas diferentes"))
    _alerts(wb.create_sheet(S_ALERT_DESCRIPTION), [i for i in active if i.kind == DESCRIPTION], year,
            bi("Similar descriptions posted to different accounts",
               "Históricos parecidos lançados em contas diferentes"))
    _recurring(wb.create_sheet(S_ALERT_RECURRING), [i for i in active if i.kind == RECURRING], year)
    ws = wb.create_sheet(S_ACCOUNT_MONTH)
    last = write_table(wb.create_sheet(S_ENTRIES), ENTRY_COLUMNS, sorted(entries, key=lambda r: (
        r["month"], class_key(r["classification"]), int(r["code"]), r["date"])),
        {k: FMT_NUM for k in ("debit", "credit", "value")}, freeze="F2")
    _account_by_month(ws, accounts, loaded, year, company, last)
    ws = wb.create_sheet(S_VALIDATION)
    for r in range(2, write_table(ws, VALID_COLUMNS, sorted(checks, key=lambda c: c["month"])) + 1):
        ws.cell(r, 4).fill = FILL_OK if ws.cell(r, 4).value == YES else FILL_FAIL
    write_table(wb.create_sheet(S_LOG), LOG_COLUMNS, history)
    write_table(wb.create_sheet(S_DATA_ACCOUNTS), ACCOUNT_COLUMNS, sorted(accounts, key=lambda a: (
        a["month"], class_key(a["classification"]), int(a["code"]))),
        {k: FMT_NUM for k in ("previous", "debit", "credit", "current", "debit_net", "credit_net")})
    write_table(wb.create_sheet(S_DATA_MONTHS), MONTH_COLUMNS, [m for _, m in sorted(months.items())],
                {"debits": FMT_NUM, "credits": FMT_NUM})
    for name in (S_DATA_ACCOUNTS, S_DATA_MONTHS):
        wb[name].sheet_properties.tabColor = "A6A6A6"
    return wb


def _summary(ws, year, company, tax_id, months, pct, value) -> None:
    title_block(ws, bi(f"Ledger Control {year}", f"Controle do Razão {year}"),
                f"{company}   ·   {tax_id}   ·   " + bi(f"Updated at {now_text()}", f"Atualizado em {now_text()}"))
    for col, width in zip("ABCDEFGH", (86, 16, 16, 16, 18, 18, 14, 18)):
        ws.column_dimensions[col].width = width
    yellow = {"font": font(9, bold=True, color=BLUE), "fill": FILL_INPUT}
    put(ws, 4, 1, bi("Highlight in 'Account x Month' when the change is ≥",
                     "Destacar em 'Conta x Mês' quando a variação for ≥"), alignment=RIGHT)
    put(ws, 4, 2, pct, FMT_PCT, **yellow)
    put(ws, 5, 1, bi("and ≥", "e ≥"), alignment=RIGHT)
    put(ws, 5, 2, value, "#,##0", **yellow)
    note(ws["B4"], bi("You can change both limits.", "Pode alterar os dois limites."))

    header_row(ws, 7, [header("Issues", "Pendências"), header("Open", "Abertas"),
                       header("Accepted", "Aceitas"), header("Resolved", "Resolvidas")])
    kinds = {SUPPLIER: bi("Same supplier in different accounts", "Mesmo fornecedor em contas diferentes"),
             DESCRIPTION: bi("Similar description in different accounts", "Histórico parecido em contas diferentes"),
             RECURRING: bi("Recurring entry missing this month", "Lançamento recorrente ausente no mês")}
    center = Alignment(horizontal="center")
    for r, (kind, text) in enumerate(kinds.items(), start=8):
        put(ws, r, 1, text, border=BORDER_BOTTOM)
        for c, status in enumerate((OPEN, ACCEPTED, RESOLVED), start=2):
            put(ws, r, c, f"=COUNTIFS('{S_ISSUES}'!$B:$B,\"{kind}\",'{S_ISSUES}'!$I:$I,\"{status}\")", "0",
                border=BORDER_BOTTOM, alignment=center)
    put(ws, 11, 1, "Total", font=font(9, bold=True))
    for c in "BCD":
        put(ws, 11, "ABCD".index(c) + 1, f"=SUM({c}8:{c}10)", "0", font=font(9, bold=True), alignment=center)

    keys = ["file", "month", "accounts", "entries", "debits", "credits", "read_ok", "processed_at"]
    header_row(ws, 13, [COLUMNS[k] for k in keys])
    r = 13
    for r, (_, m) in enumerate(sorted(months.items()), start=14):
        for c, k in enumerate(keys, start=1):
            v = to_decimal(m[k]) if k in ("debits", "credits") else m[k]
            put(ws, r, c, v, FMT_NUM if k in ("debits", "credits") else None, border=BORDER_BOTTOM,
                alignment=center if c in (2, 3, 4, 7) else None)
        ws.cell(r, 7).fill = FILL_OK if m["read_ok"] == YES else FILL_FAIL
    tips = ("Wrong posting: have it corrected in the accounting system and process that month's ledger again. "
            "The issue becomes Resolved by itself.",
            "Correct posting: set the status to Accepted in the Issues sheet.",
            "Lançamento errado: peça a correção no sistema contábil e processe o razão do mês de novo. "
            "A pendência vira Resolvido sozinha.",
            "Lançamento certo: mude a situação para Aceito na aba Pendências.")
    for i, text in enumerate(tips, start=r + 2):
        put(ws, i, 1, text, font=font(8, italic=True, color="595959"))
    page_setup(ws)


def _issues(ws, issues, year, company) -> None:
    title_block(ws, bi(f"Classification Issues {year}", f"Pendências de Classificação {year}"), company)
    put(ws, 3, 1, bi("You can edit Status and Notes; both are kept on the next runs",
                     "Você pode editar Situação e Observação; as duas são mantidas nas próximas execuções"),
        font=font(8, italic=True, color="595959"))
    last = write_table(ws, ISSUE_COLUMNS, issues, {"value": FMT_NUM}, row=4, freeze="D5", wrap=True)
    options = DataValidation(type="list", formula1=f'"{OPEN},{RESOLVED},{ACCEPTED}"', allow_blank=False)
    ws.add_data_validation(options)
    options.add(f"I5:I{max(last, 5)}")
    for r in range(5, last + 1):
        ws.cell(r, 9).fill = STATUS_FILL[ws.cell(r, 9).value]
        ws.cell(r, 10).fill = FILL_INPUT


def _empty(ws, rows) -> None:
    if not rows:
        put(ws, 5, 1, bi("No open alerts", "Nenhum alerta aberto"), font=font(9, italic=True))


def _alerts(ws, issues: list[Issue], year, subtitle) -> None:
    title_block(ws, f"{ws.title} {year}", subtitle)
    rows = [{"id": i.id, "label": i.label, "posted_to": i.posted_to, "suggested": i.suggested, "month": e.month,
             "date": e.date, "history": e.history, "debit": e.debit or None, "credit": e.credit or None,
             "counterpart_name": e.counterpart_name}
            for i in sorted(issues, key=lambda i: (i.label, i.posted_to)) for e in i.items]
    write_table(ws, ALERT_COLUMNS, rows, {"debit": FMT_NUM, "credit": FMT_NUM}, row=4, freeze="C5", wrap=True)
    _empty(ws, rows)


def _recurring(ws, issues: list[Issue], year) -> None:
    n = config.RECURRING_MIN_MONTHS
    title_block(ws, f"{ws.title} {year}", bi(f"Posted {n} months in a row to the account and missing in the next one",
                                             f"Lançado {n} meses seguidos na conta e ausente no mês seguinte"))
    rows = [{"id": i.id, "label": i.label, "posted_to": i.posted_to, "missing_month": i.months[0],
             "where_now": i.suggested or "—", "detail": i.detail}
            for i in sorted(issues, key=lambda i: (i.months, i.label))]
    write_table(ws, {"id": 11, "label": 32, "posted_to": 46, "missing_month": 13, "where_now": 46, "detail": 90},
                rows, row=4, freeze="C5", wrap=True)
    _empty(ws, rows)


def _account_by_month(ws, accounts, loaded, year, company, last_entry) -> None:
    title_block(ws, bi(f"Movement by Account and Month {year}", f"Movimento por Conta e Mês {year}"), company)
    put(ws, 3, 1, bi("Debit − credit without closing entries; accounts of credit nature with the sign reversed",
                     "Débito − crédito sem lançamentos de encerramento; contas de natureza credora com sinal invertido"),
        font=font(8, italic=True, color="595959"))
    header_row(ws, 4, [COLUMNS[k] for k in ("code", "classification", "account", "nature")], [8, 17, 64, 6])
    for m in range(1, 13):
        put_header(ws, 4, 4 + m, month_header(year, m), 13.5, active=month_key(year, m) in loaded)
    header_row(ws, 4, [COLUMNS["total"], COLUMNS["entries"]], [15, 13], start=17)
    moved = {int(a["code"]): a for a in accounts if to_decimal(a["debit_net"]) or to_decimal(a["credit_net"])}
    column = {k: f"'{S_ENTRIES}'!${col_letter(i)}$2:${col_letter(i)}${max(last_entry, 2)}"
              for i, k in enumerate(ENTRY_COLUMNS, start=1)}
    r = 4
    for r, (code, a) in enumerate(sorted(moved.items(), key=lambda kv: (class_key(kv[1]["classification"]), kv[0])),
                                  start=5):
        values = [code, a["classification"], a["account"], "C" if sign_of(a["classification"]) < 0 else "D"]
        for c, v in enumerate(values, start=1):
            put(ws, r, c, v, alignment=Alignment(horizontal="center") if c in (1, 4) else None)
        for m in range(1, 13):
            mk = month_key(year, m)
            if mk in loaded:
                put(ws, r, 4 + m, f'=IF($D{r}="C",-1,1)*SUMIFS({column["value"]},{column["code"]},$A{r},'
                                  f'{column["month"]},"{mk}",{column["closing"]},"{NO}")', FMT_NUM)
        put(ws, r, 17, f"=SUM(E{r}:P{r})", FMT_NUM, font=font(9, bold=True), fill=FILL_TOTAL)
        put(ws, r, 18, f'=COUNTIFS({column["code"]},$A{r},{column["closing"]},"{NO}")', "0")
        for c in range(1, 19):
            ws.cell(r, c).border = BORDER_BOTTOM
    if moved:
        sheet = f"'{S_SUMMARY}'!"
        add_arrows(ws, f"F5:P{r}", "F5", "E5", sheet + PCT_CELL, sheet + VALUE_CELL)
        ws.auto_filter.ref = f"A4:R{r}"
    ws.freeze_panes = "E5"
    page_setup(ws)
