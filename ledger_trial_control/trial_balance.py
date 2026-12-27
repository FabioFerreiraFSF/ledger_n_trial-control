"""Reads a trial balance PDF ("Balancete") into Python objects.

- Column positions come from the header row of EACH page, so scale differences between two
  exports do not matter.
- An account is identified by its code. The classification is not unique: every supplier can
  share the same one.
- When a cell cuts a long account name, the full name is recovered from the hidden copy the
  system prints on the left margin.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import Decimal
from pathlib import Path
from statistics import mean

import pymupdf

from .labels import OK_ALL, bi, num_en, num_pt
from .pdf_text import (AMOUNT_RE, CLASS_RE, CODE_RE, FOOTER_PREFIX, ZERO, Period, find_prefix,
                       group_rows, parse_amount, parse_header, parse_period, spans)

SUMMARY_TITLE = "RESUMO DO BALANCETE"


@dataclass
class Account:
    """Balances are signed: debit = +, credit = −."""
    code: str
    classification: str
    name: str
    previous: Decimal
    debit: Decimal
    credit: Decimal
    current: Decimal
    synthetic: bool         # group (total) account, printed in bold

    @property
    def level(self) -> int:
        return self.classification.count(".") + 1


@dataclass
class TrialBalance:
    path: Path
    header: dict[str, str] = field(default_factory=dict)
    accounts: dict[str, Account] = field(default_factory=dict)
    summary: dict[str, list[Decimal]] = field(default_factory=dict)
    signatures: list[str] = field(default_factory=list)
    duplicate_codes: list[str] = field(default_factory=list)
    pages: int = 0

    @property
    def period(self) -> Period:
        return parse_period(self.header.get("period", ""))


@dataclass
class Check:
    name: str
    ok: bool
    detail: str


def parse_trial_balance(path: str | Path) -> TrialBalance:
    tb = TrialBalance(path=Path(path))
    with pymupdf.open(tb.path) as doc:
        tb.pages = doc.page_count
        for page_no, page in enumerate(doc, start=1):
            everything = spans(page)
            items = [s for s in everything if not s["hidden"]]
            hidden = [s for s in everything if s["hidden"]]
            if page_no == 1:
                tb.header = parse_header(items)
            heads = {k: find_prefix(items, t) for k, t in (
                ("class", "Classificação"), ("previous", "Saldo Anterior"), ("debit", "Débito"),
                ("credit", "Crédito"), ("current", "Saldo Atual"))}
            if not all(heads.values()):
                continue    # not a table page
            h_class = heads.pop("class")
            columns = {k: s["x1"] for k, s in heads.items()}
            summary = find_prefix(items, SUMMARY_TITLE)
            footer = find_prefix(items, FOOTER_PREFIX)
            bottom = min(s["y0"] for s in (summary, footer, {"y0": page.rect.height}) if s)
            for row in group_rows([s for s in items if h_class["y1"] < s["y0"] < bottom]):
                acc = _account_from_row(row, h_class, columns)
                if acc is None:
                    continue
                acc.name = _full_name(acc.name, row, hidden)
                if acc.code in tb.accounts:
                    tb.duplicate_codes.append(acc.code)
                tb.accounts[acc.code] = acc
            if summary:
                tb.summary, tb.signatures = _parse_summary(
                    [s for s in items if s["y0"] > summary["y1"]
                     and not s["text"].startswith(FOOTER_PREFIX)])
    return tb


def _account_from_row(row: list[dict], h_class: dict, columns: dict[str, float]) -> Account | None:
    code = classification = None
    bold, name, values = False, [], {}
    for s in row:
        t = s["text"]
        if code is None and CODE_RE.match(t) and s["x1"] <= h_class["x0"] + 1:
            code, bold = t, s["bold"]
        elif classification is None and CLASS_RE.match(t) and abs(s["x0"] - h_class["x0"]) < 6:
            classification = t
        elif AMOUNT_RE.match(t) and s["x0"] > h_class["x1"] + 150:
            col = min(columns, key=lambda c: abs(columns[c] - s["x1"]))
            if abs(columns[col] - s["x1"]) <= 15:
                values[col] = parse_amount(t)
        elif s["x0"] > h_class["x1"]:
            name.append(t)
    if not (code and classification) or len(values) != 4:
        return None
    return Account(code=code, classification=classification, name=" ".join(" ".join(name).split()),
                   synthetic=bold, **values)


def _full_name(name: str, row: list[dict], hidden: list[dict]) -> str:
    yc = mean(s["yc"] for s in row)
    for g in hidden:
        full = " ".join(g["text"].split())
        if abs(g["yc"] - yc) < 4 and len(full) > len(name) and full.startswith(name):
            return full
    return name


def _parse_summary(items: list[dict]) -> tuple[dict[str, list[Decimal]], list[str]]:
    """The 'RESUMO DO BALANCETE' block and the signature lines below it."""
    summary, signatures = {}, []
    for row in group_rows(items):
        amounts = [s for s in row if AMOUNT_RE.match(s["text"])]
        labels = [s for s in row if not AMOUNT_RE.match(s["text"])]
        label = " ".join(s["text"] for s in labels).strip()
        if amounts and label:
            summary[label] = [parse_amount(s["text"]) for s in amounts]
        else:
            signatures += [s for s in labels if set(s["text"]) != {"_"}]
    # signature blocks are printed side by side: read each one top-down
    signatures.sort(key=lambda s: (round(s["x0"] / 50), s["y0"]))
    return summary, [s["text"] for s in signatures]


def integrity_checks(tb: TrialBalance) -> list[Check]:
    """Checks that prove the PDF was read correctly and is consistent."""
    accounts = list(tb.accounts.values())
    top = [a for a in accounts if a.level == 1]
    bad = [a.code for a in accounts if a.previous + a.debit - a.credit != a.current]
    total = sum((a.current for a in top), ZERO)
    deb, cred = sum((a.debit for a in top), ZERO), sum((a.credit for a in top), ZERO)
    n, p = len(accounts), tb.pages
    return [
        Check(bi("Accounts read", "Contas lidas"), n > 0,
              bi(f"{n} accounts on {p} pages", f"{n} contas em {p} páginas")),
        Check(bi("Opening + debit − credit = closing (each account)",
                 "Saldo anterior + débito − crédito = saldo atual (por conta)"),
              not bad, OK_ALL if not bad else ", ".join(bad[:15])),
        Check(bi("Assets = liabilities + result (groups add up to 0)",
                 "Ativo = passivo + resultado (soma dos grupos = 0)"),
              total == 0 and len(top) >= 2,
              bi(f"Difference: {num_en(total)}", f"Diferença: {num_pt(total)}")),
        Check(bi("Total debits = total credits", "Total de débitos = total de créditos"),
              deb == cred, bi(f"{num_en(deb)} | {num_en(cred)}", f"{num_pt(deb)} | {num_pt(cred)}")),
        Check(bi("Account codes are unique", "Códigos de conta únicos"), not tb.duplicate_codes,
              "OK" if not tb.duplicate_codes else ", ".join(tb.duplicate_codes)),
        Check(bi("Summary block found", "Resumo do balancete encontrado"), bool(tb.summary),
              bi(f"{len(tb.summary)} lines", f"{len(tb.summary)} linhas")),
    ]
