"""Compares two versions of the same trial balance (A = earlier, B = later).
Accounts are matched by code, so page breaks and line order do not matter."""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

from .labels import HIGH, INFO, MEDIUM, NO, YES, bi
from .pdf_text import class_key, strip_accents
from .trial_balance import TrialBalance

BALANCE_FIELDS = ("previous", "current")
FIELD_LABELS = {
    "previous": bi("Opening balance", "Saldo anterior"), "debit": bi("Debit", "Débito"),
    "credit": bi("Credit", "Crédito"), "current": bi("Closing balance", "Saldo atual"),
}
HEADER_LABELS = {
    "report": bi("Report", "Relatório"), "company": bi("Company", "Empresa"),
    "tax_id": bi("Tax ID", "CNPJ"), "period": bi("Period", "Período"),
    "consolidation": bi("Consolidation", "Consolidação"),
}


@dataclass
class Difference:
    severity: str
    category: str
    code: str = ""
    classification: str = ""
    account: str = ""
    field: str = ""
    value_a: object = None
    value_b: object = None
    delta: Decimal | None = None
    notes: str = ""
    is_balance: bool = False


def _text_change(a: str, b: str) -> tuple[str, str]:
    if strip_accents(a).upper() == strip_accents(b).upper():
        return INFO, bi("Only accents or upper/lower case", "Só acentuação/maiúsculas")
    short, long_ = sorted((a, b), key=len)
    if len(short) >= 35 and long_.startswith(short):
        return INFO, bi("Probably cut by the PDF layout", "Provável corte do layout do PDF")
    return MEDIUM, ""


def compare_accounts(a: TrialBalance, b: TrialBalance) -> list[Difference]:
    out: list[Difference] = []
    for x in (x for c, x in a.accounts.items() if c not in b.accounts):
        out.append(Difference(HIGH, bi("Account removed", "Conta excluída"), x.code, x.classification,
                              x.name, FIELD_LABELS["current"], x.current, None, -x.current,
                              bi("Only in file A", "Existe só no arquivo A"), True))
    for y in (y for c, y in b.accounts.items() if c not in a.accounts):
        out.append(Difference(HIGH, bi("Account added", "Conta incluída"), y.code, y.classification,
                              y.name, FIELD_LABELS["current"], None, y.current, y.current,
                              bi("Only in file B", "Existe só no arquivo B"), True))
    for code in a.accounts.keys() & b.accounts.keys():
        x, y = a.accounts[code], b.accounts[code]
        ident = (code, y.classification, y.name)
        for attr, label in FIELD_LABELS.items():
            va, vb = getattr(x, attr), getattr(y, attr)
            if va != vb:
                flipped = va and vb and (va > 0) != (vb > 0)
                out.append(Difference(HIGH, bi("Value changed", "Valor alterado"), *ident, label, va, vb,
                                      vb - va, bi("Changed side (D/C)", "Inversão de natureza (D/C)")
                                      if flipped else "", attr in BALANCE_FIELDS))
        if x.name != y.name:
            severity, notes = _text_change(x.name, y.name)
            out.append(Difference(severity, bi("Name changed", "Descrição alterada"), *ident,
                                  bi("Name", "Descrição"), x.name, y.name, None, notes))
        if x.classification != y.classification:
            out.append(Difference(MEDIUM, bi("Classification changed", "Classificação alterada"), *ident,
                                  bi("Classification", "Classificação"), x.classification,
                                  y.classification))
        if x.synthetic != y.synthetic:
            out.append(Difference(MEDIUM, bi("Account type changed", "Tipo de conta alterado"), *ident,
                                  bi("Group account", "Sintética"),
                                  YES if x.synthetic else NO, YES if y.synthetic else NO))
    return out


def compare_document(a: TrialBalance, b: TrialBalance) -> list[Difference]:
    """Header, summary block and signature lines."""
    out: list[Difference] = []
    for key, label in HEADER_LABELS.items():
        va, vb = a.header.get(key, ""), b.header.get(key, "")
        if va != vb:
            severity = HIGH if key in ("tax_id", "period", "company") else MEDIUM
            out.append(Difference(severity, bi("Header changed", "Cabeçalho alterado"), field=label,
                                  value_a=va, value_b=vb))
    columns = list(FIELD_LABELS.values())
    for key in dict.fromkeys([*a.summary, *b.summary]):
        ra, rb = a.summary.get(key), b.summary.get(key)
        if ra is None or rb is None:
            out.append(Difference(HIGH, bi("Summary line added/removed", "Linha do resumo incluída/excluída"),
                                  account=key, notes=bi("Only in A", "Só em A") if rb is None
                                  else bi("Only in B", "Só em B")))
            continue
        for i, (va, vb) in enumerate(zip(ra, rb)):
            if va != vb:
                out.append(Difference(HIGH, bi("Summary changed", "Resumo alterado"), account=key,
                                      field=columns[i] if i < 4 else str(i + 1), value_a=va,
                                      value_b=vb, delta=vb - va, is_balance=i in (0, 3)))
    category = bi("Signature changed", "Assinatura alterada")
    out += [Difference(MEDIUM, category, value_a=t, notes=bi("Only in A", "Só em A"))
            for t in a.signatures if t not in b.signatures]
    out += [Difference(MEDIUM, category, value_b=t, notes=bi("Only in B", "Só em B"))
            for t in b.signatures if t not in a.signatures]
    return out


def compare(a: TrialBalance, b: TrialBalance) -> list[Difference]:
    order = {HIGH: 0, MEDIUM: 1, INFO: 2}
    return sorted(compare_document(a, b) + compare_accounts(a, b),
                  key=lambda d: (order[d.severity], class_key(d.classification), int(d.code or 0), d.field))
