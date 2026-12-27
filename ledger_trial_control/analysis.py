"""The three ledger alerts, computed from the entries of every month loaded (P&L accounts
only, never the month-end closing entries):

  1. Supplier     the same supplier/payee posted to different accounts;
  2. Description  similar descriptions posted to different accounts (only what alert 1 missed);
  3. Recurring    a supplier that hit an account N months in a row and is missing now.

The supplier is the counterpart account's name when that is a supplier account. Otherwise it
is read from the description. The regular expressions follow the Portuguese texts that the
accounting system writes ("SERVIÇO TOMADO CFE NF 123 NAME", "PAGAMENTO NAME - ...").
"""

from __future__ import annotations

import hashlib
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from difflib import SequenceMatcher

from . import config
from .labels import DESCRIPTION, RECURRING, SUPPLIER, bi, num_en, num_pt
from .pdf_text import ZERO, class_key, strip_accents

STOP = {"DE", "DA", "DO", "DAS", "DOS", "E", "A", "O", "AS", "OS", "EM", "PARA", "COM", "NA", "NO",
        "OF", "THE", "AND", "FOR"}
SUFFIXES = {"LTDA", "SA", "S", "ME", "EPP", "EIRELI", "MEI", "LTD", "CIA", "INC", "LLC", "CORP", "CO"}
# first words too common to prove that two names are the same supplier
GENERIC = {"PREFEITURA", "MUNICIPIO", "MUNICIPAL", "BANCO", "CONSORCIO", "COOPERATIVA", "EMPRESA",
           "SERVICOS", "SERVICO", "COMERCIO", "VALOR", "TAXA", "TAXAS", "PAGAMENTO", "DESPESA",
           "DESPESAS", "INSS", "FGTS", "IRRF", "ISS", "PIS", "COFINS", "PROVISAO", "CARTAO",
           "SUPERMERCADO", "POSTO", "FARMACIA", "RESTAURANTE", "LOJA", "HOTEL", "BANK", "CITY"}
# words that describe the document, not what was bought
NOISE = {"VALOR", "REF", "VL", "VR", "REFERENTE", "PAGAMENTO", "PAGTO", "CFE", "CONF", "CONFORME",
         "NF", "NFS", "NFE", "COMPETENCIA", "MES", "PARC", "SERVICO", "TOMADO", "PRESTACAO",
         "SERVICOS", "PIX", "ENVIADO", "CP", "DOC", "TED"}
# descriptions of an operation, not of a purchase
OPERATIONS = ("BAIXA ", "TRANSFERENCIA ENTRE CONTAS", "TRANSF. REALIZADA", "TRANSF REALIZADA",
              "DESCONTO ", "ESTORNO ", "RENDIMENTO", "JUROS S/", "IOF ", "IRRF ", "ENCARGOS ",
              "DEPRECIACAO")

PREFIX_RE = re.compile(r"^(VALOR REF\.?|VL REF\.?|VR\.?|VALOR|REFERENTE|PAGAMENTO|PAGTO|PAG\.|"
                       r"PIX ENVIADO:?|CP\s*:\s*\d+-|A\s|NF\s+\S+|NOTA FISCAL( ELETRONICA)?\s+\S+|"
                       r"CT-E\s+\S+|PARC\s+\d+/\d+|/\s*\d+|[\d./]+\s|[-:.,/\s])\s*")
INVOICE_RE = re.compile(r"(?:CFE|CONF\.?|CONFORME)\s*NF\S*\s+\S+\s+(.+)$")
PERIOD_NAME_RE = re.compile(r"(?:COMPETENCIA|MES)\s+\d{2}/\d{4}\s+-\s+(.+)$")


# --- names and keys ------------------------------------------------------------
def normalize(text: str) -> str:
    return " ".join(re.sub(r"[\"'*\\|]", " ", strip_accents(text or "").upper()).split())


def _clean_name(name: str) -> str:
    """Drops dates and loose numbers ('INTERNSHIP GRANT 02/2026' -> 'INTERNSHIP GRANT')."""
    name = re.sub(r"\b\d{2}/\d{2}/\d{4}\b|\b\d{2}/\d{4}\b|\bPARC\s+\d+/\d+\b", " ", name)
    name = re.sub(r"(?<![A-Z0-9])\d+(?![A-Z0-9])", " ", name)
    return " ".join(name.split()).strip(" -:/")


def is_supplier_account(classification: str) -> bool:
    return any(class_key(classification).startswith(class_key(p)) for p in config.SUPPLIER_CLASSES)


def supplier_name(history: str, counterpart_cls: str = "", counterpart_name: str = "") -> str:
    """Best guess of the supplier/payee of an entry ("" when it is an internal operation)."""
    if counterpart_name and is_supplier_account(counterpart_cls):
        return _clean_name(normalize(counterpart_name))
    h = normalize(history)
    m = INVOICE_RE.search(h)
    if m:
        return _clean_name(m.group(1))
    if h.startswith(OPERATIONS) or PREFIX_RE.sub("", h, count=1).startswith(OPERATIONS):
        return ""
    m = PERIOD_NAME_RE.search(h)
    if m:
        return _clean_name(m.group(1))
    before = None
    while before != h:
        before, h = h, PREFIX_RE.sub("", h, count=1)
    return _clean_name(h.split(" - ")[0])


def supplier_key(name: str) -> str:
    """First three significant words of the name."""
    words = [t for t in re.findall(r"[A-Z0-9]+", name)
             if t not in STOP and t not in SUFFIXES and not t.isdigit()]
    return " ".join(words[:3])


def description_key(history: str) -> str:
    h = re.sub(r"\d{2}/\d{2}/\d{4}|\d{2}/\d{4}|\d+/\d+", " ", normalize(history))
    h = re.sub(r"\bNF\S*\s+\S+", " ", h)
    words = [t for t in re.findall(r"[A-Z]+", h)
             if len(t) > 1 and t not in STOP and t not in NOISE and t not in SUFFIXES]
    key = " ".join(words[:6])
    return "" if key.startswith(OPERATIONS) else key


# --- clustering ------------------------------------------------------------------
class _Groups:
    """Union-find: keys joined directly or through others end up in the same group."""

    def __init__(self, keys):
        self.parent = {k: k for k in keys}

    def find(self, k: str) -> str:
        while self.parent[k] != k:
            self.parent[k] = self.parent[self.parent[k]]
            k = self.parent[k]
        return k

    def join(self, a: str, b: str) -> None:
        a, b = sorted((self.find(a), self.find(b)))
        self.parent[b] = a

    def as_dict(self) -> dict[str, str]:
        return {k: self.find(k) for k in self.parent}


def cluster_suppliers(keys) -> dict[str, str]:
    """A short name that starts a longer one is the same supplier (CLOUDDESK = CLOUDDESK
    SOFTWARE), unless its first word is generic."""
    unique = sorted({k for k in keys if k}, key=lambda k: (len(k.split()), k))
    groups = _Groups(unique)
    for i, a in enumerate(unique):
        words = a.split()
        if words[0] in GENERIC or len(words[0]) < 4:
            continue
        for b in unique[i + 1:]:
            if b.split()[:len(words)] == words:
                groups.join(a, b)
    return groups.as_dict()


def cluster_descriptions(keys) -> dict[str, str]:
    unique = sorted({k for k in keys if len(k) >= 4})
    groups, limit = _Groups(unique), config.DESCRIPTION_SIMILARITY
    for i, a in enumerate(unique):
        sm = SequenceMatcher(None, "", a, autojunk=False)
        for b in unique[i + 1:]:
            if abs(len(a) - len(b)) > max(len(a), len(b)) * (1 - limit) + 2:
                continue
            sm.set_seq1(b)
            if sm.real_quick_ratio() >= limit and sm.quick_ratio() >= limit and sm.ratio() >= limit:
                groups.join(a, b)
    return groups.as_dict()


# --- issues ------------------------------------------------------------------------
@dataclass
class Item:
    """One ledger entry, as the alerts see it."""
    idx: int
    month: str
    date: date
    code: str
    classification: str
    account: str
    history: str
    counterpart_name: str
    debit: Decimal
    credit: Decimal
    supplier: str = ""
    supplier_group: str = ""
    description_group: str = ""

    @property
    def value(self) -> Decimal:
        return self.debit - self.credit

    @property
    def account_text(self) -> str:
        return f"{self.classification} {self.account} ({self.code})"


@dataclass
class Issue:
    id: str
    kind: str
    label: str
    posted_to: str
    suggested: str
    items: list[Item] = field(default_factory=list)
    months: list[str] = field(default_factory=list)
    detail: str = ""

    @property
    def total(self) -> Decimal:
        return _total(self.items)


def _total(items) -> Decimal:
    return sum((i.value for i in items), ZERO)


def _issue_id(prefix: str, *parts: str) -> str:
    """Same issue, same ID on every run: this is how the user's status is kept."""
    return f"{prefix}-{hashlib.sha1('|'.join(parts).encode()).hexdigest()[:6].upper()}"


def _prepare(items: list[Item]) -> None:
    keys = [supplier_key(i.supplier) for i in items]
    groups = cluster_suppliers(keys)
    names: dict[str, Counter] = defaultdict(Counter)
    for i, k in zip(items, keys):
        i.supplier_group = groups.get(k, "")
        names[i.supplier_group][i.supplier] += 1
    for i in items:
        if i.supplier_group:
            i.supplier = names[i.supplier_group].most_common(1)[0][0]
    keys = [description_key(i.history) for i in items]
    groups = cluster_descriptions(keys)
    for i, k in zip(items, keys):
        i.description_group = groups.get(k, "")


def _account_issues(items: list[Item], attr: str, kind: str, prefix: str,
                    covered: set[int] = frozenset()) -> list[Issue]:
    """Entries of the same supplier (or description) outside the account it uses most."""
    groups: dict[tuple[str, str], list[Item]] = defaultdict(list)
    for i in items:
        if getattr(i, attr):    # revenue is compared with revenue, expenses with expenses
            groups[getattr(i, attr), i.classification.split(".")[0]].append(i)
    out = []
    for (key, _), group in groups.items():
        by_account: dict[str, list[Item]] = defaultdict(list)
        for i in group:
            by_account[i.code].append(i)
        # an account where the supplier nets to zero was already reversed
        accounts = {c: its for c, its in by_account.items() if _total(its) != 0}
        if len(accounts) < 2:
            continue
        ranked = sorted(accounts, key=lambda c: (-len(accounts[c]), -len({i.month for i in accounts[c]}),
                                                 -abs(_total(accounts[c])),
                                                 class_key(accounts[c][0].classification)))
        main = accounts[ranked[0]]
        for code in ranked[1:]:
            flagged = [i for i in accounts[code] if i.idx not in covered]
            if flagged:
                n = len(main)
                out.append(Issue(
                    _issue_id(prefix, key, *sorted((code, ranked[0]))), kind,
                    flagged[0].supplier if attr == "supplier_group" else key,
                    flagged[0].account_text, main[0].account_text,
                    sorted(flagged, key=lambda i: i.date), sorted({i.month for i in flagged}),
                    bi(f"{n} entries in the most used account", f"{n} lançamentos na conta mais usada")))
    return out


def _recurring_issues(items: list[Item], loaded: list[str]) -> list[Issue]:
    n = config.RECURRING_MIN_MONTHS
    seen: dict[tuple[str, str], dict[str, list[Item]]] = defaultdict(lambda: defaultdict(list))
    for i in items:
        if i.supplier_group:
            seen[i.supplier_group, i.code][i.month].append(i)
    out = []
    for (supplier, code), months in seen.items():
        for pos in range(n, len(loaded)):
            month, previous = loaded[pos], loaded[pos - n:pos]
            if month in months or not all(p in months for p in previous) \
                    or not _consecutive(previous + [month]):
                continue
            past = [i for p in previous for i in months[p]]
            average = _total(past) / n
            elsewhere = [ms[month] for (s, c), ms in seen.items()
                         if s == supplier and c != code and month in ms]
            if elsewhere:
                found = max(elsewhere, key=len)
                where, value = found[0].account_text, _total(found)
                now = bi(f"Now in {where}: {num_en(value)}, possible reclassification",
                         f"Agora em {where}: {num_pt(value)}, possível reclassificação")
            else:
                where = ""
                now = bi("Not found in any account this month", "Não encontrado em nenhuma conta neste mês")
            out.append(Issue(
                _issue_id("R", supplier, code, month), RECURRING, past[0].supplier,
                past[0].account_text, where, past, [month],
                bi(f"Present in {', '.join(previous)}; average {num_en(average)}",
                   f"Presente em {', '.join(previous)}; média {num_pt(average)}") + ". " + now))
    return out


def _consecutive(months: list[str]) -> bool:
    n = [int(m[:4]) * 12 + int(m[5:7]) for m in months]
    return all(b - a == 1 for a, b in zip(n, n[1:]))


def analyse(items: list[Item], loaded: list[str]) -> list[Issue]:
    items = [i for i in items if i.classification.split(".")[0] in config.PNL_GROUPS]
    _prepare(items)
    by_supplier = _account_issues(items, "supplier_group", SUPPLIER, "S")
    covered = {i.idx for issue in by_supplier for i in issue.items}
    return (by_supplier + _account_issues(items, "description_group", DESCRIPTION, "D", covered)
            + _recurring_issues(items, loaded))
