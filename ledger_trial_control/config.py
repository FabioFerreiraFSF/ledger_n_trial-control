"""All settings in one place."""

# ---------------------------------------------------------------------------
# Watcher
# ---------------------------------------------------------------------------
POLL_SECONDS = 3            # how often the inbox folders are checked
OPEN_WHEN_DONE = True       # open the workbook when it is ready (Windows only)
BACKUPS_KEPT = 15           # backups kept per control workbook

# ---------------------------------------------------------------------------
# Companies: tax ID (CNPJ, as printed in the PDF) -> short code for file names.
# A tax ID that is not listed uses its digits.
# ---------------------------------------------------------------------------
COMPANIES = {
    "12.345.678/0001-00": "NWA",    # Northwind Advisory Group (fictional)
}

# ---------------------------------------------------------------------------
# Monthly variation: a change is highlighted in green/red only when it passes BOTH
# limits. After the first run they live in yellow cells of each workbook.
# ---------------------------------------------------------------------------
VARIATION_PCT = 0.20
VARIATION_VALUE = 5000
PCT_CAP = 9.99              # Δ % beyond ±999% is displayed as +999% / -999%

# ---------------------------------------------------------------------------
# Chart of accounts (first digit of the classification)
# ---------------------------------------------------------------------------
BALANCE_SHEET_GROUPS = ("1", "2")   # shown as the closing balance of each month
CREDIT_NATURE_GROUPS = ("2", "3")   # liabilities, equity and revenue: credit shown as positive
PNL_GROUPS = ("3", "4")             # checked by the ledger alerts
CLOSING_GROUPS = ("5",)             # accounts used only to close the period
SUPPLIER_CLASSES = ("2.1.1",)       # accounts whose NAME is the supplier (digit prefix)

# ---------------------------------------------------------------------------
# Income statement (DRE), from top to bottom
#   ("group", English, Portuguese, "+" adds / "-" subtracts, classifications)
#   ("total", English, Portuguese): result of everything above it
# An account goes to the group with the longest matching classification, so "3" and "4"
# collect whatever no other group takes: no account can be left out.
# ---------------------------------------------------------------------------
DEPRECIATION = "DEPRECIATION"       # found by the account's name, not by its classification
DEPRECIATION_WORDS = ("DEPRECIAC", "AMORTIZAC", "DEPRECIATION", "AMORTIZATION")
INCOME_STATEMENT = [
    ("group", "GROSS REVENUE", "RECEITA BRUTA", "+", ["3.1.1"]),
    ("group", "(−) SALES TAXES AND DEDUCTIONS", "(−) DEDUÇÕES DA RECEITA", "-", ["3.1.2"]),
    ("total", "(=) NET REVENUE", "(=) RECEITA LÍQUIDA"),
    ("group", "(−) COST OF SERVICES", "(−) CUSTO DOS SERVIÇOS", "-", ["4.1"]),
    ("total", "(=) GROSS PROFIT", "(=) LUCRO BRUTO"),
    ("group", "(−) SELLING EXPENSES", "(−) DESPESAS COM VENDAS", "-",
     ["4.2.1", "4.2.20.400.005"]),       # + Marketing and advertising
    ("group", "(−) PAYROLL", "(−) DESPESAS COM PESSOAL", "-", ["4.2.20.1"]),
    ("group", "(−) GENERAL AND ADMINISTRATIVE", "(−) GERAIS E ADMINISTRATIVAS", "-", ["4.2.2"]),
    ("group", "(−) TAXES AND FEES", "(−) IMPOSTOS E TAXAS", "-", ["4.2.20.3"]),
    ("group", "(−) OTHER EXPENSES", "(−) OUTRAS DESPESAS", "-", ["4"]),
    ("group", "(+) OTHER INCOME", "(+) OUTRAS RECEITAS", "+", ["3"]),
    ("total", "(=) EBITDA", "(=) EBITDA"),
    ("group", "(−) DEPRECIATION", "(−) DEPRECIAÇÃO E AMORTIZAÇÃO", "-", [DEPRECIATION]),
    ("total", "(=) EBIT", "(=) RESULTADO OPERACIONAL"),
    ("group", "(+) FINANCIAL INCOME", "(+) RECEITAS FINANCEIRAS", "+", ["3.1.3"]),
    ("group", "(−) FINANCIAL EXPENSES", "(−) DESPESAS FINANCEIRAS", "-", ["4.2.20.5"]),
    ("total", "(=) INCOME BEFORE TAX", "(=) RESULTADO ANTES DO IRPJ/CSLL"),
    ("group", "(−) INCOME TAX", "(−) IRPJ E CSLL", "-", ["4.4"]),
    ("total", "(=) NET INCOME", "(=) RESULTADO LÍQUIDO"),
]

# ---------------------------------------------------------------------------
# Ledger alerts
# ---------------------------------------------------------------------------
# Month-end closing entries (upper case, no accents). They zero the P&L accounts, so the
# alerts and the reconciliation ignore them.
CLOSING_WORDS = ("APURACAO DO RESULTADO", "COMPENSACAO LUCRO/PREJUIZO",
                 "COMPENSACAO DE AJUSTE", "ENCERRAMENTO DO EXERCICIO", "ORA SE TRANSFERE")
RECURRING_MIN_MONTHS = 3            # months in a row before "missing" is flagged
DESCRIPTION_SIMILARITY = 0.88       # 0-1: how close two descriptions must be

# ---------------------------------------------------------------------------
# Colors
# ---------------------------------------------------------------------------
BRAND = "1F4E79"
BRAND_LIGHT = "DCE6F1"
DARK = "2D2D2D"
