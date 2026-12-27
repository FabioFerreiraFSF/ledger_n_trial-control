"""Creates the fictional PDFs in samples/ (Northwind Advisory Group, January to December 2026).

A small double-entry simulator posts the entries of twelve months, and two printers write them
in the layout of a Brazilian accounting system: column titles and posting texts in
Portuguese, amounts as 1.234,56 with D/C, plus the traps of the real exports (hidden grey
copies of the text, descriptions on several lines, names cut by the column).

Mistakes planted on purpose, for the program to find:
  1. March     BlueWave Telecom posted to an account that should not exist (corrected later)
  2. March     Riverside Venue posted to Travel instead of Events (corrected later)
  3. Feb, Apr, Aug   MetroCab rides posted to Travel instead of Local transport
  4. Apr, May  Oakline Legal posted to Consulting instead of Legal fees
  5. May       Summit Cleaning, billed every month, is missing
  6. April     coffee for the office posted to Office supplies instead of Pantry
  7. February  late-payment interest of the health plan: correct, a case to accept
  8. September extra CloudDesk licenses posted to Marketing instead of Software
  9. November  the rent was not posted (December has two)

Ordinary events of the year: equipment bought in July, a client event in October, the
thirteenth salary in November and December, income tax at the end of each quarter.

Suppliers are paid in the following month, so each one has a balance at every month end, with
three exceptions: Skyline in November (mistake 9), and Corner Market and Riverside Venue in
December (paid in full before the year end).

samples/corrected/ has March again, after the accountant fixed 1 and 2.
"""

from __future__ import annotations

import calendar
from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from pathlib import Path

import pymupdf

OUT = Path(__file__).resolve().parent.parent / "samples"
COMPANY, TAX_ID, YEAR = "NORTHWIND ADVISORY GROUP LTDA", "12.345.678/0001-00", 2026
FOOTER = "Sistema licenciado para DEMONSTRAÇÃO  -  DADOS FICTÍCIOS / FICTIONAL DATA"
ZERO = Decimal("0.00")

# code, classification, English name, Portuguese name. Group (total) accounts end with "*".
CHART = """
1    1               ASSETS | ATIVO *
2    1.1             CURRENT ASSETS | ATIVO CIRCULANTE *
3    1.1.1           CASH AND BANKS | DISPONÍVEL *
7    1.1.10.2        BANK ACCOUNTS | BANCOS CONTA MOVIMENTO *
8    1.1.10.200.001  HARBOR BANK
9    1.1.10.200.002  TRANSFERS IN TRANSIT | NUMERÁRIO EM TRÂNSITO
10   1.1.10.3        SHORT-TERM INVESTMENTS | APLICAÇÕES FINANCEIRAS *
11   1.1.10.300.001  HARBOR BANK MONEY MARKET
12   1.1.2           RECEIVABLES | CLIENTES *
13   1.1.20.1        TRADE RECEIVABLES | DUPLICATAS A RECEBER *
14   1.1.20.100.001  CUSTOMERS | CLIENTES NACIONAIS
60   1.2             NON-CURRENT ASSETS | ATIVO NÃO CIRCULANTE *
61   1.2.3           FIXED ASSETS | IMOBILIZADO *
62   1.2.30.100.001  COMPUTERS AND EQUIPMENT | COMPUTADORES E EQUIPAMENTOS
63   1.2.30.900.001  (-) ACCUMULATED DEPRECIATION | (-) DEPRECIAÇÃO ACUMULADA
149  2               LIABILITIES AND EQUITY | PASSIVO *
150  2.1             CURRENT LIABILITIES | PASSIVO CIRCULANTE *
151  2.1.1           SUPPLIERS | FORNECEDORES *
201  2.1.10.100.000  SKYLINE PROPERTIES LTDA
202  2.1.10.100.000  BLUEWAVE TELECOM SA
203  2.1.10.100.000  CLOUDDESK SOFTWARE INC
204  2.1.10.100.000  BRIGHTSIDE MARKETING LTDA
205  2.1.10.100.000  OAKLINE LEGAL PARTNERS
206  2.1.10.100.000  SUMMIT CLEANING SERVICES LTDA
207  2.1.10.100.000  ACME OFFICE SUPPLIES LTDA
208  2.1.10.100.000  EVERGREEN HEALTH PLANS SA
209  2.1.10.100.000  METROCAB TRANSPORT LTDA
210  2.1.10.100.000  CORNER MARKET LTDA
211  2.1.10.100.000  RIVERSIDE VENUE LTDA
212  2.1.10.100.000  JETSTREAM TRAVEL AGENCY LTDA
213  2.1.10.100.000  LIGHTHOUSE INSURANCE SA
214  2.1.10.100.000  FIELDSTONE CONSULTING LTDA
180  2.1.2           TAXES PAYABLE | OBRIGAÇÕES TRIBUTÁRIAS *
181  2.1.20.100.001  SERVICE TAX PAYABLE (ISS) | ISS A RECOLHER
182  2.1.20.100.002  PAYROLL TAXES PAYABLE (INSS) | INSS A RECOLHER
183  2.1.20.100.003  INCOME TAX PAYABLE (IRPJ/CSLL) | IRPJ E CSLL A RECOLHER
190  2.1.3           PAYROLL PAYABLE | OBRIGAÇÕES TRABALHISTAS *
191  2.1.30.100.001  SALARIES PAYABLE | SALÁRIOS A PAGAR
240  2.3             EQUITY | PATRIMÔNIO LÍQUIDO *
241  2.3.10.100.001  SHARE CAPITAL | CAPITAL SOCIAL
266  2.3.50.100.001  RETAINED EARNINGS | LUCROS ACUMULADOS
402  3               REVENUE | RECEITAS *
403  3.1             OPERATING REVENUE | RECEITAS OPERACIONAIS *
404  3.1.1           SERVICE REVENUE | RECEITA DE SERVIÇOS *
405  3.1.10.100.001  ADVISORY FEES | HONORÁRIOS DE ASSESSORIA
406  3.1.10.100.002  CORPORATE TRAINING | TREINAMENTOS CORPORATIVOS
420  3.1.2           (-) SALES TAXES | (-) IMPOSTOS SOBRE SERVIÇOS *
421  3.1.20.100.001  (-) SERVICE TAX (ISS) | (-) ISS SOBRE SERVIÇOS
430  3.1.3           FINANCIAL INCOME | RECEITAS FINANCEIRAS *
431  3.1.30.100.001  INTEREST INCOME | RENDIMENTOS DE APLICAÇÕES
269  4               COSTS AND EXPENSES | CUSTOS E DESPESAS *
280  4.1             COST OF SERVICES | CUSTO DOS SERVIÇOS PRESTADOS *
281  4.1.10.100.001  PROJECT CONTRACTORS | CONSULTORES TERCEIRIZADOS
270  4.2             OPERATING EXPENSES | DESPESAS OPERACIONAIS *
330  4.2.20.1        PAYROLL | DESPESAS COM PESSOAL *
331  4.2.20.100.001  SALARIES | SALÁRIOS E ORDENADOS
332  4.2.20.100.002  THIRTEENTH SALARY | 13º SALÁRIO
339  4.2.20.100.009  HEALTH INSURANCE | ASSISTÊNCIA MÉDICA
353  4.2.20.4        GENERAL EXPENSES | DESPESAS GERAIS *
355  4.2.20.400.002  OFFICE RENT | ALUGUEL
356  4.2.20.400.003  TELEPHONE AND INTERNET | TELEFONE E INTERNET
357  4.2.20.400.004  SOFTWARE SUBSCRIPTIONS | SOFTWARES E SISTEMAS
358  4.2.20.400.005  MARKETING AND ADVERTISING | PROPAGANDA E PUBLICIDADE
359  4.2.20.400.006  LEGAL FEES | HONORÁRIOS ADVOCATÍCIOS
360  4.2.20.400.007  CONSULTING SERVICES | SERVIÇOS DE CONSULTORIA
361  4.2.20.400.008  CLEANING AND MAINTENANCE | LIMPEZA E CONSERVAÇÃO
362  4.2.20.400.009  OFFICE SUPPLIES | MATERIAL DE ESCRITÓRIO
363  4.2.20.400.010  LOCAL TRANSPORT | CONDUÇÕES E TÁXI
364  4.2.20.400.011  TRAVEL | VIAGENS E ESTADAS
365  4.2.20.400.012  PANTRY | COPA E COZINHA
366  4.2.20.400.013  EVENTS | EVENTOS
367  4.2.20.400.014  DEPRECIATION | DEPRECIAÇÃO
368  4.2.20.400.015  INSURANCE | SEGUROS
399  4.2.20.400.099  MISCELLANEOUS EXPENSES (DO NOT USE) | DESPESAS DIVERSAS (NÃO USAR)
370  4.2.20.5        FINANCIAL EXPENSES | DESPESAS FINANCEIRAS *
371  4.2.20.500.001  BANK FEES | TARIFAS BANCÁRIAS
372  4.2.20.500.002  LATE-PAYMENT INTEREST | JUROS DE MORA
476  4.4             INCOME TAX | PROVISÃO PARA IRPJ E CSLL *
477  4.4.10.100.001  SOCIAL CONTRIBUTION (CSLL) | CONTRIBUIÇÃO SOCIAL
478  4.4.10.100.002  CORPORATE INCOME TAX (IRPJ) | IMPOSTO DE RENDA
473  5.1.40.100.001  RESULT FOR THE PERIOD | RESULTADO DO EXERCÍCIO
"""

BANK, TRANSIT, FUND, CUSTOMERS, RESULT, EARNINGS = 8, 9, 11, 14, 473, 266
SKYLINE, BLUEWAVE, CLOUDDESK, BRIGHTSIDE, OAKLINE, SUMMIT, ACME, EVERGREEN, METROCAB, CORNER, \
    RIVERSIDE, JETSTREAM, LIGHTHOUSE, FIELDSTONE = range(201, 215)
# invoices of December 2025, still unpaid when the year starts
UNPAID = {SKYLINE: 14500, BLUEWAVE: 1878.4, CLOUDDESK: 5600, BRIGHTSIDE: 7400, OAKLINE: 6300,
          SUMMIT: 2750, ACME: 655.2, EVERGREEN: 4310, METROCAB: 248.9, CORNER: 171.3,
          JETSTREAM: 1120, LIGHTHOUSE: 1460, FIELDSTONE: 20900}
INSTALLMENT = 1500      # Riverside Venue: 2025 event in 12 installments


@dataclass
class Acc:
    code: int
    cls: str
    name: str
    group: bool

    @property
    def digits(self) -> str:
        return self.cls.replace(".", "")


def load_chart() -> dict[int, Acc]:
    chart = {}
    for line in CHART.strip().splitlines():
        code, cls, name = line.split(None, 2)
        group = name.endswith("*")
        chart[int(code)] = Acc(int(code), cls, name.rstrip(" *").replace(" | ", " / "), group)
    return chart


CHART_ACCOUNTS = load_chart()
SORTED = sorted(CHART_ACCOUNTS.values(), key=lambda a: (a.digits, not a.group, a.code))


@dataclass
class Posting:
    account: int
    day: date
    text: str
    counterpart: int | None
    debit: Decimal
    credit: Decimal


# ---------------------------------------------------------------------------
# Simulator
# ---------------------------------------------------------------------------
class Month:
    def __init__(self, month: int, opening: dict[int, Decimal], unpaid: list[tuple[int, str, float]]):
        self.month, self.opening = month, dict(opening)
        self.postings: list[Posting] = []
        self.closing_postings: list[Posting] = []
        self.invoice = 1000 + month * 100
        self.to_pay, self.unpaid = unpaid, []       # invoices of last month / of this month

    def post(self, day: int, text: str, debits: dict[int, float], credits: dict[int, float],
             closing: bool = False) -> None:
        when = date(YEAR, self.month, min(day, calendar.monthrange(YEAR, self.month)[1]))
        legs = [(a, Decimal(str(v)).quantize(ZERO), True) for a, v in debits.items()] + \
               [(a, Decimal(str(v)).quantize(ZERO), False) for a, v in credits.items()]
        assert sum(v if d else -v for _, v, d in legs) == 0, text
        for account, value, is_debit in legs:
            other = credits if is_debit else debits
            cp = next(iter(other)) if len(other) == 1 else None    # several: the system prints none
            (self.closing_postings if closing else self.postings).append(
                Posting(account, when, text, cp, value if is_debit else ZERO, ZERO if is_debit else value))

    def pay_suppliers(self, hold: tuple[int, ...] = ()) -> None:
        """Pays last month's invoices, except those of the suppliers in `hold`."""
        for supplier, invoice, value in self.to_pay:
            if supplier in hold:
                self.unpaid.append((supplier, invoice, value))
            else:
                self.pay(4 + supplier % 20, supplier, invoice, value)

    def pay(self, day: int, supplier: int, invoice: str, value: float) -> None:
        self.post(day, f"PAGAMENTO NF {invoice} {CHART_ACCOUNTS[supplier].name}", {supplier: value}, {BANK: value})

    def bill(self, supplier: int, expense: int, value: float, day: int = 5, pay: int | None = None,
             text: str = "SERVIÇO TOMADO CFE NF") -> None:
        """Supplier invoice, paid in the following month (or on day `pay` of this one)."""
        self.invoice += 1
        name = CHART_ACCOUNTS[supplier].name
        history = f"{text} {self.invoice} {name}" if "NF" in text else text
        self.post(day, history, {expense: value}, {supplier: value})
        if pay:
            self.pay(pay, supplier, str(self.invoice), value)
        else:
            self.unpaid.append((supplier, str(self.invoice), value))

    def balances(self, include_closing: bool) -> dict[int, tuple[Decimal, Decimal, Decimal, Decimal]]:
        """account -> opening, debit, credit, closing."""
        d, c = defaultdict(lambda: ZERO), defaultdict(lambda: ZERO)
        for p in self.postings + (self.closing_postings if include_closing else []):
            d[p.account] += p.debit
            c[p.account] += p.credit
        used = sorted(set(self.opening) | set(d) | set(c))
        return {a: (self.opening.get(a, ZERO), d[a], c[a], self.opening.get(a, ZERO) + d[a] - c[a])
                for a in used}

    def close(self) -> dict[int, Decimal]:
        """Month-end closing entries: P&L to zero, result to retained earnings."""
        text = f"APURAÇÃO DO RESULTADO {self.month:02d}/{YEAR}"
        total = ZERO
        for a, (_, _, _, value) in self.balances(False).items():
            if CHART_ACCOUNTS[a].cls[0] in "34" and value:
                total += value
                side = ({RESULT: value}, {a: value}) if value > 0 else ({a: -value}, {RESULT: -value})
                self.post(31, text, *side, closing=True)
        side = ({EARNINGS: total}, {RESULT: total}) if total > 0 else ({RESULT: -total}, {EARNINGS: -total})
        self.post(31, text, *side, closing=True)
        return {a: v[3] for a, v in self.balances(True).items() if v[3]}


def simulate(corrected: bool = False) -> list[Month]:
    opening = {BANK: 182450.32, FUND: 410000, CUSTOMERS: 128500, 62: 148000, 63: -37000,
               181: -6425, 183: -29600, RIVERSIDE: -12 * INSTALLMENT, 182: -11160, 191: -40240, 241: -500000}
    opening |= {supplier: -value for supplier, value in UNPAID.items()}
    opening = {a: Decimal(str(v)).quantize(ZERO) for a, v in opening.items()}
    opening[EARNINGS] = -sum(opening.values())
    customers = ["HARBOR LOGISTICS LTDA", "LAKESIDE RETAIL SA", "ORCHARD FOODS LTDA"]
    fees = {1: (103700, 61200, 24600), 2: (108400, 61200, 28200), 3: (99500, 65800, 23800),
            4: (121300, 65800, 32700), 5: (118200, 69400, 16500), 6: (132200, 69400, 36300),
            7: (125200, 72900, 13000), 8: (129800, 72900, 30200), 9: (144000, 72900, 41900),
            10: (150200, 76500, 37800), 11: (157200, 76500, 47300), 12: (168500, 76500, 18900)}
    salaries = {1: 62000, 2: 62000, 3: 64500, 4: 64500, 5: 71800, 6: 71800,
                7: 71800, 8: 76400, 9: 76400, 10: 76400, 11: 79900, 12: 79900}
    marketing = {1: 8200, 2: 9400, 3: 7900, 4: 15800, 5: 9100, 6: 21500,
                 7: 10300, 8: 11200, 9: 12600, 10: 18900, 11: 24800, 12: 13700}
    travel = {1: 240, 2: 3980, 3: 1260, 4: 5870, 5: 980, 6: 7340,
              7: 1890, 8: 2450, 9: 8120, 10: 6480, 11: 3260, 12: 890}
    months, unpaid = [], [(s, str(900 + i), v) for i, (s, v) in enumerate(UNPAID.items())]
    quarter = 0.0
    for m in range(1, 13):
        x = Month(m, opening, unpaid)
        receivable, taxes, payable = opening[CUSTOMERS], -opening[181], -opening[191]
        x.pay_suppliers(hold=(SUMMIT,) if m == 5 else ())      # Summit is paid late in May
        x.post(12, f"PAGAMENTO NF 877 PARC {m:03d}/012 RIVERSIDE VENUE LTDA", {RIVERSIDE: INSTALLMENT},
               {BANK: INSTALLMENT})
        x.post(3, f"PAGAMENTO SALARIOS COMPETÊNCIA {(m - 2) % 12 + 1:02d}/{YEAR if m > 1 else YEAR - 1} - PAYROLL",
               {191: payable}, {BANK: payable})
        x.post(10, "RECEBIMENTO CLIENTES - BOLETOS LIQUIDADOS", {BANK: receivable}, {CUSTOMERS: receivable})
        x.post(15, "PAGAMENTO GUIA ISS", {181: taxes}, {BANK: taxes})
        x.post(20, "PAGAMENTO GUIA INSS", {182: -opening[182]}, {BANK: -opening[182]})

        # revenue, with the service tax on it
        for i, (name, value) in enumerate(zip(customers, fees[m])):
            x.invoice += 1
            x.post(12 + 5 * i, f"SERVIÇOS PRESTADOS CFE NF {x.invoice} {name}", {CUSTOMERS: value},
                   {406 if i == 2 else 405: value})
        tax = round(sum(fees[m]) * 0.05, 2)
        x.post(30, f"VALOR REF. ISS COMPETÊNCIA {m:02d}/{YEAR} - SERVICE TAX", {421: tax}, {181: tax})
        x.post(30, "RENDIMENTO APLICAÇÃO FINANCEIRA", {FUND: 3280.5 + 41.7 * m}, {431: 3280.5 + 41.7 * m})

        # income tax: provision at the end of each quarter, paid in the next month
        quarter += sum(fees[m])
        if m % 3 == 0:
            irpj, csll = round(quarter * 0.048, 2), round(quarter * 0.0288, 2)
            x.post(30, "PROVISÃO IRPJ DO TRIMESTRE", {478: irpj}, {183: irpj})
            x.post(30, "PROVISÃO CSLL DO TRIMESTRE", {477: csll}, {183: csll})
            quarter = 0.0
            x.post(24, "TRANSFERENCIA ENTRE CONTAS", {TRANSIT: 20000}, {BANK: 20000})
            x.post(25, "TRANSFERENCIA ENTRE CONTAS", {FUND: 20000}, {TRANSIT: 20000})
        if 183 in opening:
            x.post(28, "PAGAMENTO DARF IRPJ E CSLL", {183: -opening[183]}, {BANK: -opening[183]})
        x.bill(FIELDSTONE, 281, round(sum(fees[m]) * 0.13, 2), day=27)

        # payroll: one debit, two credits
        gross = salaries[m]
        x.post(30, f"VALOR REF. FOLHA COMPETÊNCIA {m:02d}/{YEAR} - PAYROLL", {331: gross},
               {191: round(gross * 0.82, 2), 182: round(gross * 0.18, 2)})
        x.bill(EVERGREEN, 339, 4310 + 95 * m)
        if m == 2:
            x.post(17, "VALOR REF. JUROS POR ATRASO", {372: 28.4}, {EVERGREEN: 28.4})
            x.post(17, "PAGAMENTO JUROS EVERGREEN HEALTH PLANS SA", {EVERGREEN: 28.4}, {BANK: 28.4})

        # recurring suppliers
        if m in (11, 12):
            x.post(20, "VALOR REF. THIRTEENTH SALARY INSTALLMENT", {332: gross / 2}, {BANK: gross / 2})
        for _ in range({11: 0, 12: 2}.get(m, 1)):       # November forgotten, posted in December
            x.bill(SKYLINE, 355, 14500 if m < 4 else 15370, day=28)
        mistake = m == 3 and not corrected
        x.bill(BLUEWAVE, 399 if mistake else 356, 1890 + 12.35 * m, day=6)
        x.bill(CLOUDDESK, 357, 5600 if m < 5 else 8450, day=2)
        x.bill(BRIGHTSIDE, 358, marketing[m], day=11)
        x.bill(OAKLINE, 360 if m in (4, 5) else 359, 6300, day=9)
        if m != 5:
            x.bill(SUMMIT, 361, 2750, day=7)
        if m == 9:
            x.bill(CLOUDDESK, 358, 1980, day=18)
        x.bill(LIGHTHOUSE, 368, 1460, day=10)
        x.bill(ACME, 362, 610 + 87.4 * (m % 3), day=13)

        # smaller expenses
        for i, value in enumerate((86.4, 54.9, 112.3)):
            wrong = m in (2, 4, 8) and i == 2
            x.bill(METROCAB, 364 if wrong else 363, value + 3.1 * m, day=4 + 8 * i)
        x.bill(JETSTREAM, 364, travel[m], day=16)
        x.bill(CORNER, 365, 184.7 + 6.3 * (m % 4), day=14, pay=22 if m == 12 else None,
               text="VALOR REF. COFFEE AND SNACKS FOR THE OFFICE KITCHEN")
        if m == 4:
            x.bill(ACME, 362, 96.5, day=14, text="VALOR REF. COFFEE AND SNACKS FOR THE OFFICE KITCHEN")
        if m == 3:
            x.bill(RIVERSIDE, 364 if mistake else 366, 7800, day=19)
        if m == 10:
            x.bill(RIVERSIDE, 366, 9200, day=22)
        if m == 7:
            x.post(14, "COMPRA DE COMPUTADORES CFE NF 5521 MAPLETON HARDWARE LTDA", {62: 24000}, {BANK: 24000})
        wear = 2466.67 if m < 7 else 2866.67
        x.post(30, "DEPRECIAÇÃO DO MÊS", {367: wear}, {63: wear})
        fee = 389.6 if m == 4 else 31.5 + m
        x.post(28, "VALOR REF. TARIFA BANCARIA", {371: fee}, {BANK: fee})
        opening, unpaid = x.close(), x.unpaid
        months.append(x)
    return months


# ---------------------------------------------------------------------------
# Printers
# ---------------------------------------------------------------------------
GREY = (0.91, 0.91, 0.91)
FONTS = {False: "helv", True: "hebo"}


def money(value: Decimal, side: bool = True) -> str:
    text = f"{abs(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return text + ("D" if value > 0 else "C" if value < 0 else "") if side else text


class Printer:
    """A4 pages with the report header; coordinates in points, y = top of the text."""

    def __init__(self, title: str, month: int, size: float):
        self.doc, self.title, self.month, self.size = pymupdf.open(), title, month, size
        self.page = None

    def text(self, x: float, y: float, text: str, size: float | None = None, bold=False, right=False,
             color=(0, 0, 0)) -> None:
        size = size or self.size
        if right:
            x -= pymupdf.get_text_length(text, FONTS[bold], size)
        self.page.insert_text((x, y + size), text, fontsize=size, fontname=FONTS[bold], color=color)

    def new_page(self, value_x: float) -> None:
        self.page = self.doc.new_page(width=595.27, height=841.89)
        last = calendar.monthrange(YEAR, self.month)[1]
        for i, (label, value) in enumerate((
                ("Empresa:", COMPANY), ("C.N.P.J.:", TAX_ID),
                ("Período:", f"01/{self.month:02d}/{YEAR} - {last}/{self.month:02d}/{YEAR}"))):
            self.text(0, 1 + 9.5 * i, label, 7.1, bold=i == 0)
            self.text(value_x, 1 + 9.5 * i, value, 7.1, bold=i == 0)
        self.text(0, 29.5, "CONSOLIDADO (Empresas: 1)", 7.1)
        self.text(491, 1, "Folha:", 7.1)
        self.text(552, 1, f"{self.doc.page_count:04d}", 7.1)
        self.text(277, 46, self.title, 7.6, bold=True)
        self.text(150, 825, FOOTER, 6.2)

    def save(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        for page in self.doc:
            page.clean_contents()       # one stream per page: much smaller files
        self.doc.set_metadata({"title": f"{self.title} - fictional sample data"})
        self.doc.save(path, garbage=4, deflate=True, no_new_id=True)


def print_trial_balance(month: Month, path: Path) -> None:
    # accounts that open and close at zero are left out, as in the real report
    rows = {a: v for a, v in month.balances(False).items() if v[0] or v[3]}
    p, y = Printer("BALANCETE", month.month, 6.2), 1e9

    def page() -> float:
        p.new_page(44)
        for x, text, right in ((0.8, "Código", False), (30.1, "Classificação", False),
                               (108.2, "Descrição da conta", False), (368.8, "Saldo Anterior", True),
                               (437.7, "Débito", True), (503.9, "Crédito", True), (568.6, "Saldo Atual", True)):
            p.text(x, 65, text, 7.1, bold=True, right=right)
        return 77

    totals = {}
    for i, a in enumerate(SORTED):
        if a.group:
            kids = [v for c, v in rows.items() if CHART_ACCOUNTS[c].digits.startswith(a.digits)]
            values = [sum((k[j] for k in kids), ZERO) for j in range(4)] if kids else None
            if len(a.cls) == 1:
                totals[a.name] = values
        else:
            values = rows.get(a.code)
        if not values:
            continue
        if y > 800:
            y = page()
        x, name = 109 + 5.1 * a.cls.count("."), a.name
        while pymupdf.get_text_length(name, FONTS[a.group], 6.2) > 318 - x:
            name = name[:-1]                                    # cut by the column...
        if name != a.name or i % 2:
            p.text(0.7, y - 1, a.name, 8.9, color=GREY)         # ...the hidden copy is complete
        p.text(25.4, y, str(a.code), bold=a.group, right=True)
        p.text(30.1, y, a.cls, bold=a.group)
        p.text(x, y, name.strip(), bold=a.group)
        for right, value, side in zip((368.8, 437.7, 503.9, 568.6), values, (True, False, False, True)):
            p.text(right, y, money(value, side), bold=a.group, right=True)
        y += 9.3
    if y > 700:
        y = page()
    p.text(240, y + 14, "RESUMO DO BALANCETE", 7.1, bold=True)
    y += 30
    for name, values in totals.items():
        p.text(30, y, name)
        for right, value, side in zip((368.8, 437.7, 503.9, 568.6), values, (True, False, False, True)):
            p.text(right, y, money(value, side), right=True)
        y += 9.3
    for x, lines in ((90, ("FINANCE DEPARTMENT / SETOR FINANCEIRO", COMPANY)),
                     (360, ("ACCOUNTING / CONTABILIDADE", "DEMONSTRAÇÃO"))):
        p.text(x, y + 40, "_" * 36)
        for i, line in enumerate(lines):
            p.text(x, y + 50 + 9 * i, line)
    p.save(path)


def wrap(text: str, width: float, size: float) -> list[str]:
    lines = [""]
    for word in text.split():
        candidate = f"{lines[-1]} {word}".strip()
        if lines[-1] and pymupdf.get_text_length(candidate, "helv", size) > width:
            lines.append(word)
        else:
            lines[-1] = candidate
    return lines


def print_ledger(month: Month, path: Path) -> None:
    size = 6.7
    p, y = Printer("RAZÃO", month.month, size), 1e9
    by_account = defaultdict(list)
    for x in month.postings + month.closing_postings:
        by_account[x.account].append(x)

    def page() -> float:
        p.new_page(70)
        for x, text, right in ((10, "Data", False), (61.2, "Histórico", False), (307.6, "Cta.C.Part.", True),
                               (359.4, "Débito", True), (413.4, "Crédito", True), (489.8, "Saldo", True),
                               (565.4, "Saldo-Exercício", True)):
            p.text(x, 70, text, 7.7, bold=True, right=right)
        return 84

    def account_line(a: Acc) -> None:
        for x, text in ((0, "Conta:"), (76.4, a.cls), (71, "-"), (210, a.name)):
            p.text(x, y, text)
        p.text(66, y, str(a.code), right=True)

    for a in SORTED:
        postings = sorted(by_account.get(a.code, []), key=lambda x: x.day)
        balance = month.opening.get(a.code, ZERO)
        if a.group or not postings and not balance:
            continue
        if y > 780:
            y = page()
        account_line(a)
        y += 10
        p.text(61.2, y, "SALDO ANTERIOR")
        p.text(565.4, y, money(balance), right=True)
        y += 10.8
        for x in postings:
            lines = wrap(x.text, 145, size)
            if y + 8.2 * len(lines) > 800:
                y = page()
                account_line(a)      # the account continues on this page
                y += 10.8
            for i, line in enumerate(lines):
                p.text(61.2, y - 0.9 + 8.2 * i, line)
                for hidden_x in (0.7, 416.3):
                    p.text(hidden_x, y - 0.9 + 8.2 * i, line, color=GREY)
            balance += x.debit - x.credit
            p.text(0, y, f"{x.day:%d/%m/%Y}")
            if x.counterpart:
                p.text(307.6, y, str(x.counterpart), right=True)
            p.text(359.4 if x.debit else 413.4, y, money(x.debit or x.credit, False), right=True)
            p.text(489.8, y + 0.7, money(balance), right=True)
            p.text(565.4, y, money(balance), right=True)
            y += 10.8 + 8.2 * (len(lines) - 1)
        p.text(200, y, "Total da conta:")
        p.text(359.4, y, money(sum((x.debit for x in postings), ZERO), False), right=True)
        p.text(413.4, y, money(sum((x.credit for x in postings), ZERO), False), right=True)
        y += 16
    p.save(path)


def main(out: Path = OUT) -> None:
    for month in simulate():
        print_trial_balance(month, out / f"trial_balance_{YEAR}-{month.month:02d}.pdf")
        print_ledger(month, out / f"ledger_{YEAR}-{month.month:02d}.pdf")
    march = simulate(corrected=True)[2]
    print_trial_balance(march, out / "corrected" / f"trial_balance_{YEAR}-03.pdf")
    print_ledger(march, out / "corrected" / f"ledger_{YEAR}-03.pdf")
    print(f"Samples written to {out}")


if __name__ == "__main__":
    main()
