"""Bilingual labels (English / Portuguese) for everything written to Excel.

The code uses short English keys ("month", "debit"). COLUMNS turns a key into the header
shown in the sheet, and the same table is used to read the sheet back, so a header can be
reworded here without touching any other file.
"""

from __future__ import annotations

from decimal import Decimal

MONTHS_EN = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
MONTHS_PT = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]


def bi(en: str, pt: str) -> str:
    """One line with both languages: 'Yes / Sim' (or just one text when they are equal)."""
    return en if en == pt else f"{en} / {pt}"


def header(en: str, pt: str) -> str:
    """Column header: English on the first line, Portuguese on the second."""
    return en if en == pt else f"{en}\n{pt}"


def month_header(year: int, month: int) -> str:
    yy = f"{year % 100:02d}"
    return header(f"{MONTHS_EN[month - 1]}/{yy}", f"{MONTHS_PT[month - 1]}/{yy}")


def month_name(month: int) -> str:
    return bi(MONTHS_EN[month - 1], MONTHS_PT[month - 1])


def num_en(value) -> str:
    """1234567.8 -> '1,234,567.80'"""
    return f"{Decimal(value):,.2f}"


def num_pt(value) -> str:
    """1234567.8 -> '1.234.567,80'"""
    return num_en(value).replace(",", "X").replace(".", ",").replace("X", ".")


# --- fixed values -----------------------------------------------------------
YES, NO = bi("Yes", "Sim"), bi("No", "Não")
HIGH, MEDIUM, INFO = bi("High", "Alta"), bi("Medium", "Média"), "Info"
MONTHLY, YTD = bi("Monthly", "Mensal"), bi("Year to date", "Acumulado")
OPEN, RESOLVED, ACCEPTED = bi("Open", "Aberto"), bi("Resolved", "Resolvido"), bi("Accepted", "Aceito")
SUPPLIER, DESCRIPTION, RECURRING = (bi("Supplier", "Fornecedor"), bi("Description", "Descrição"),
                                    bi("Recurring", "Recorrente"))
OK_ALL = bi("OK on every account", "OK em todas as contas")
NONE_FOUND = bi("None", "Nenhum")


def yes_no(value: bool) -> str:
    return YES if value else NO


def parse_status(text) -> str:
    """Accepts either language ('Aceito', 'accepted') when a user types the status."""
    t = str(text or "").strip().lower()
    for status in (RESOLVED, ACCEPTED):
        if t and any(t == part.lower() for part in (status, *status.split(" / "))):
            return status
    return OPEN


# --- sheet names (Excel limit: 31 characters, no "/") -------------------------
S_CONTROL = "Control - Controle"
S_INCOME = "Income Statement - DRE"
S_VARIATIONS = "Variations - Variações"
S_LEDGER_CHECK = "Ledger Check - Conferência"
S_VALIDATION = "Validation - Validação"
S_LOG = "Log"
S_DATA_TB = "Data_TrialBalances"
S_DATA_MONTHS = "Data_Months"
S_DATA_ACCOUNTS = "Data_Accounts"
S_SUMMARY = "Summary - Resumo"
S_ISSUES = "Issues - Pendências"
S_ALERT_SUPPLIER = "Supplier - Fornecedor"
S_ALERT_DESCRIPTION = "Description - Descrição"
S_ALERT_RECURRING = "Missing - Ausentes"
S_ACCOUNT_MONTH = "Account x Month - Conta x Mês"
S_ENTRIES = "Entries - Lançamentos"
S_DIFFERENCES = "Differences - Diferenças"
S_SIDE = "Side by Side - Lado a Lado"

# --- column headers -----------------------------------------------------------
COLUMNS = {k: header(*v) for k, v in {
    "month": ("Month", "Mês"),
    "code": ("Code", "Código"),
    "classification": ("Classification", "Classificação"),
    "account": ("Account", "Conta"),
    "synthetic": ("Group account", "Sintética"),
    "previous": ("Opening balance", "Saldo anterior"),
    "debit": ("Debit", "Débito"),
    "credit": ("Credit", "Crédito"),
    "current": ("Closing balance", "Saldo atual"),
    "file": ("File", "Arquivo"),
    "period": ("Period", "Período"),
    "kind": ("Type", "Tipo"),
    "consolidation": ("Consolidation", "Consolidação"),
    "company": ("Company", "Empresa"),
    "tax_id": ("Tax ID", "CNPJ"),
    "accounts": ("Accounts", "Contas"),
    "entries": ("Entries", "Lançamentos"),
    "closing_entries": ("Closing entries", "Lanç. de encerramento"),
    "debits": ("Debits", "Débitos"),
    "credits": ("Credits", "Créditos"),
    "processed_at": ("Processed at", "Processado em"),
    "read_ok": ("Read OK", "Leitura OK"),
    "check": ("Check", "Verificação"),
    "ok": ("OK", "OK"),
    "detail": ("Detail", "Detalhe"),
    "when": ("Date/time", "Data/hora"),
    "action": ("Action", "Ação"),
    "date": ("Date", "Data"),
    "history": ("Description", "Histórico"),
    "supplier": ("Supplier/payee", "Fornecedor/favorecido"),
    "counterpart": ("Counterpart code", "Cta. contrapartida"),
    "counterpart_name": ("Counterpart", "Contrapartida"),
    "value": ("Value (D−C)", "Valor (D−C)"),
    "closing": ("Closing entry", "Encerramento"),
    "debit_net": ("Debit excl. closing", "Débito s/ encerr."),
    "credit_net": ("Credit excl. closing", "Crédito s/ encerr."),
    "id": ("ID", "ID"),
    "label": ("Supplier / description", "Fornecedor / descrição"),
    "posted_to": ("Posted to", "Conta lançada"),
    "suggested": ("Most used account (suggestion)", "Conta mais usada (sugestão)"),
    "months": ("Months", "Meses"),
    "status": ("Status", "Situação"),
    "notes": ("Notes", "Observação"),
    "first_seen": ("First detected", "Primeira detecção"),
    "last_seen": ("Last detected", "Última detecção"),
    "resolved_at": ("Resolved at", "Resolvido em"),
    "missing_month": ("Missing month", "Mês ausente"),
    "where_now": ("Where it went", "Onde apareceu"),
    "tb_debit": ("Debit, trial balance", "Débito, balancete"),
    "gl_debit": ("Debit, ledger", "Débito, razão"),
    "tb_credit": ("Credit, trial balance", "Crédito, balancete"),
    "gl_credit": ("Credit, ledger", "Crédito, razão"),
    "tb_balance": ("Balance, trial balance", "Saldo, balancete"),
    "gl_balance": ("Balance, ledger", "Saldo, razão"),
    "ledger_only": ("Only in the ledger", "Só no razão"),
    "divergences": ("Divergences", "Divergências"),
    "informative": ("Informative", "Informativos"),
    "severity": ("Severity", "Severidade"),
    "category": ("Category", "Categoria"),
    "field": ("Field", "Campo"),
    "value_a": ("Value A", "Valor A"),
    "value_b": ("Value B", "Valor B"),
    "delta": ("Difference (B − A)", "Diferença (B − A)"),
    "total": ("Total", "Total"),
    "nature": ("D/C", "D/C"),
}.items()}
KEY_OF_HEADER = {text: key for key, text in COLUMNS.items()}
assert len(KEY_OF_HEADER) == len(COLUMNS), "two columns share the same header"
