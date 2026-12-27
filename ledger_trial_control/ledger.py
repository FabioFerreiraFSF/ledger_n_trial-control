"""Reads a general ledger PDF ("Razão") into Python objects: one LedgerAccount per account
block, with opening balance, entries and the totals printed by the accounting system.

- A description can take two or three lines; the first sits slightly above the date.
- An account that continues on the next page repeats its "Conta:" line.
- The "Saldo" and "Lote" columns are optional: they depend on the version of the report.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pymupdf

from . import config
from .labels import NONE_FOUND, OK_ALL, bi, num_en, num_pt
from .pdf_text import (AMOUNT_RE, CLASS_RE, CODE_RE, DATE_RE, FOOTER_PREFIX, ZERO, Period,
                       find_exact, find_prefix, group_rows, parse_amount, parse_header,
                       parse_period, spans, strip_accents)
from .trial_balance import Check


@dataclass
class Entry:
    account: str
    date: date
    history: str            # full description, all lines joined
    counterpart: str        # counterpart account code ("" when there are several)
    debit: Decimal = ZERO
    credit: Decimal = ZERO
    closing: bool = False   # month-end closing entry


@dataclass
class LedgerAccount:
    code: str
    classification: str
    name: str
    opening: Decimal = ZERO
    entries: list[Entry] = field(default_factory=list)
    printed_debit: Decimal | None = None
    printed_credit: Decimal | None = None
    last_running: Decimal | None = None     # last running balance printed

    @property
    def debit(self) -> Decimal:
        return sum((e.debit for e in self.entries), ZERO)

    @property
    def credit(self) -> Decimal:
        return sum((e.credit for e in self.entries), ZERO)

    @property
    def closing_balance(self) -> Decimal:
        return self.opening + self.debit - self.credit

    @property
    def group(self) -> str:
        return self.classification.split(".")[0]


@dataclass
class Ledger:
    path: Path
    header: dict[str, str] = field(default_factory=dict)
    accounts: dict[str, LedgerAccount] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    pages: int = 0

    @property
    def period(self) -> Period:
        return parse_period(self.header.get("period", ""))

    @property
    def entries(self) -> list[Entry]:
        return [e for a in self.accounts.values() for e in a.entries]


def _columns(items: list[dict]) -> dict | None:
    """Positions of this page's table header, or None when it is not a table page."""
    required = {"date": "Data", "history": "Histórico", "counterpart": "Cta.C.Part.",
                "debit": "Débito", "credit": "Crédito", "running": "Saldo-Exercício"}
    heads = {k: find_exact(items, t) for k, t in required.items()}
    if not all(heads.values()):
        return None
    balance = find_exact(items, "Saldo")
    if balance:
        heads["balance"] = balance
    return heads


def _amount_column(span: dict, heads: dict) -> str | None:
    """Amounts are right-aligned: the column is the one with the closest right edge."""
    names = [n for n in ("debit", "credit", "balance", "running") if n in heads]
    best = min(names, key=lambda n: abs(span["x1"] - heads[n]["x1"]))
    return best if abs(span["x1"] - heads[best]["x1"]) <= 18 else None


def parse_ledger(path: str | Path) -> Ledger:
    gl = Ledger(path=Path(path))
    current: LedgerAccount | None = None
    entry: Entry | None = None

    with pymupdf.open(gl.path) as doc:
        gl.pages = doc.page_count
        for page_no, page in enumerate(doc, start=1):
            items = [s for s in spans(page) if not s["hidden"]]
            if page_no == 1:
                gl.header = parse_header(items)
            heads = _columns(items)
            if heads is None:
                continue
            footer = find_prefix(items, FOOTER_PREFIX)
            bottom = footer["y0"] if footer else page.rect.height
            hist_x0 = heads["history"]["x0"]

            for row in group_rows([s for s in items if heads["history"]["y1"] < s["y0"] < bottom]):
                texts = [s["text"] for s in row]
                amounts = [s for s in row if AMOUNT_RE.match(s["text"])]

                if texts[0] == "Conta:":                # "Conta: 8 - 1.1.10.200.001  NAME"
                    current, entry = _account_block(gl, row, hist_x0, page_no), None
                    continue
                if current is None:
                    continue
                if "Total da conta:" in texts:
                    for s in amounts:
                        col = _amount_column(s, heads)
                        if col in ("debit", "credit"):
                            setattr(current, f"printed_{col}", parse_amount(s["text"]))
                    entry = None
                    continue
                if "SALDO ANTERIOR" in texts:
                    current.opening = parse_amount(amounts[-1]["text"]) if amounts else ZERO
                    entry = None
                    continue

                day = next((s for s in row if DATE_RE.match(s["text"]) and s["x1"] < hist_x0), None)
                history = [s["text"] for s in row if abs(s["x0"] - hist_x0) < 3 and s not in amounts]
                if day:
                    cp = next((s["text"] for s in row if CODE_RE.match(s["text"])
                               and abs(s["x1"] - heads["counterpart"]["x1"]) < 8), "")
                    entry = Entry(current.code, datetime.strptime(day["text"], "%d/%m/%Y").date(),
                                  " ".join(history), cp)
                    current.entries.append(entry)
                elif entry is not None and history:
                    entry.history += " " + " ".join(history)
                elif history:
                    gl.warnings.append(f"p. {page_no}: text without an entry: {' '.join(history)}")
                for s in amounts:
                    col = _amount_column(s, heads)
                    if col == "running":
                        current.last_running = parse_amount(s["text"])
                    elif col in ("debit", "credit") and day:
                        setattr(entry, col, parse_amount(s["text"]))
                    elif col in ("debit", "credit"):
                        gl.warnings.append(f"p. {page_no}: amount {s['text']} outside an entry")

    for e in gl.entries:
        e.history = " ".join(e.history.split())
        e.closing = _is_closing(e, gl.accounts)
    return gl


def _account_block(gl: Ledger, row: list[dict], hist_x0: float, page_no: int) -> LedgerAccount | None:
    code = next((s for s in row if CODE_RE.match(s["text"]) and s["x1"] < hist_x0 + 8), None)
    if code is None:
        gl.warnings.append(f"p. {page_no}: account line without a code")
        return None
    cls = next((s for s in row if CLASS_RE.match(s["text"]) and "." in s["text"]
                and s["x0"] > code["x1"]), None)
    after = (cls or code)["x1"] + 2
    name = " ".join(s["text"] for s in row if s["x0"] > after and s["text"] != "-")
    return gl.accounts.setdefault(
        code["text"], LedgerAccount(code["text"], cls["text"] if cls else "", " ".join(name.split())))


def _is_closing(entry: Entry, accounts: dict[str, LedgerAccount]) -> bool:
    text = strip_accents(entry.history).upper()
    if any(w in text for w in config.CLOSING_WORDS):
        return True
    return any(code in accounts and accounts[code].group in config.CLOSING_GROUPS
               for code in (entry.account, entry.counterpart))


def validate(gl: Ledger) -> list[Check]:
    accounts = list(gl.accounts.values())
    n = len(gl.entries)
    bad = [a.code for a in accounts if (a.debit, a.credit) != (a.printed_debit, a.printed_credit)]
    running = [a.code for a in accounts
               if a.last_running is not None and a.last_running != a.closing_balance]
    deb, cred = sum((a.debit for a in accounts), ZERO), sum((a.credit for a in accounts), ZERO)
    several = sum(1 for e in gl.entries if not e.counterpart)
    return [
        Check(bi("Accounts and entries read", "Contas e lançamentos lidos"), n > 0,
              bi(f"{len(accounts)} accounts, {n} entries, {gl.pages} pages",
                 f"{len(accounts)} contas, {n} lançamentos, {gl.pages} páginas")),
        Check(bi("Sum of entries = account total printed in the PDF",
                 "Soma dos lançamentos = total da conta impresso no PDF"),
              not bad, OK_ALL if not bad else ", ".join(bad[:15])),
        Check(bi("Opening + debit − credit = last running balance",
                 "Saldo anterior + débito − crédito = último saldo"),
              not running, OK_ALL if not running else ", ".join(running[:15])),
        Check(bi("Total debits = total credits", "Total de débitos = total de créditos"),
              deb == cred, bi(f"{num_en(deb)} | {num_en(cred)}", f"{num_pt(deb)} | {num_pt(cred)}")),
        Check(bi("Entries with several counterparts (informative)",
                 "Lançamentos com várias contrapartidas (informativo)"), True, str(several)),
        Check(bi("Reading warnings", "Avisos de leitura"), not gl.warnings,
              NONE_FOUND if not gl.warnings else " | ".join(gl.warnings[:5])),
    ]
