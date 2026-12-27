"""Reading text from the accounting system's PDFs: spans with position, lines, amounts,
report header and period. The PDFs are in Portuguese, so the words searched for are too."""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import date
from decimal import Decimal

import pymupdf

ZERO = Decimal("0.00")
AMOUNT_RE = re.compile(r"^\d{1,3}(?:\.\d{3})*,\d{2}[DC]?$")
DATE_RE = re.compile(r"^\d{2}/\d{2}/\d{4}$")
CODE_RE = re.compile(r"^\d+$")
CLASS_RE = re.compile(r"^\d+(?:\.\d+)*$")
PERIOD_RE = re.compile(r"(\d{2})/(\d{2})/(\d{4})\s*-\s*(\d{2})/(\d{2})/(\d{4})")
TAX_ID_RE = re.compile(r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}")
FOOTER_PREFIX = "Sistema licenciado"


# --- amounts and text ---------------------------------------------------------
def parse_amount(text: str) -> Decimal:
    """'5.840.136,31D' -> 5840136.31; a 'C' suffix (credit) makes it negative."""
    text = text.strip()
    sign = -1 if text.endswith("C") else 1
    return Decimal(text.rstrip("DC").replace(".", "").replace(",", ".")) * sign


def to_decimal(value) -> Decimal:
    """Excel cell value -> Decimal with 2 places (empty = 0)."""
    return ZERO if value in (None, "") else Decimal(str(value)).quantize(Decimal("0.01"))


def strip_accents(text: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", text) if not unicodedata.combining(c))


# --- chart of accounts hierarchy ------------------------------------------------
def class_key(classification: str) -> str:
    """'1.1.10.200.001' -> '1110200001'. A group's digits are a PREFIX of the digits of its
    accounts ('1.1.1' contains 1.1.10.200.001), so sorting these strings places every group
    right above its own accounts."""
    return re.sub(r"\D", "", classification or "")


def is_ancestor(group: str, account: str) -> bool:
    g, a = class_key(group), class_key(account)
    return bool(g) and a != g and a.startswith(g)


# --- page reading ---------------------------------------------------------------
def _is_hidden(color: int) -> bool:
    """The system prints invisible light-grey copies of some texts."""
    return min((color >> 16) & 255, (color >> 8) & 255, color & 255) >= 0xC8


def spans(page: pymupdf.Page) -> list[dict]:
    """Text pieces with their position. Hidden copies are marked, exact duplicates (the same
    text drawn twice at the same place) are dropped."""
    out, seen = [], set()
    for block in page.get_text("dict")["blocks"]:
        for line in block.get("lines", []):
            for s in line["spans"]:
                text = s["text"].strip()
                if not text:
                    continue
                x0, y0, x1, y1 = s["bbox"]
                hidden = _is_hidden(s.get("color", 0))
                key = (text, round(x0), round(y0), hidden)
                if key in seen:
                    continue
                seen.add(key)
                out.append({"text": text, "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                            "yc": (y0 + y1) / 2, "bold": "Bold" in s["font"], "hidden": hidden})
    return out


def group_rows(items: list[dict], tol: float = 2.0) -> list[list[dict]]:
    """Groups spans that share (almost) the same vertical position, top to bottom."""
    rows: list[list[dict]] = []
    for s in sorted(items, key=lambda s: s["yc"]):
        if rows and abs(rows[-1][0]["yc"] - s["yc"]) <= tol:
            rows[-1].append(s)
        else:
            rows.append([s])
    return [sorted(r, key=lambda s: s["x0"]) for r in rows]


def find_exact(items: list[dict], text: str) -> dict | None:
    return next((s for s in items if s["text"] == text), None)


def find_prefix(items: list[dict], text: str) -> dict | None:
    return next((s for s in items if s["text"].startswith(text)), None)


def parse_header(items: list[dict]) -> dict[str, str]:
    """Report type, company, tax ID, period and consolidation from the top of page 1."""
    out: dict[str, str] = {}
    for title in ("BALANCETE", "RAZÃO"):
        if find_exact(items, title):
            out["report"] = title
    for row in group_rows([s for s in items if s["y0"] < 60]):
        texts = [s["text"] for s in row]
        line = " ".join(texts)
        if "Empresa:" in texts:
            out["company"] = " ".join(t for t in texts
                                      if t not in ("Empresa:", "Folha:") and not t.isdigit())
        elif "C.N.P.J.:" in texts:
            m = TAX_ID_RE.search(line)
            out["tax_id"] = m.group(0) if m else ""
        elif "Período:" in texts:
            out["period"] = " ".join(t for t in texts if t != "Período:")
        elif line.startswith("CONSOLIDADO"):
            out["consolidation"] = line
    return out


# --- period -----------------------------------------------------------------------
@dataclass(frozen=True)
class Period:
    start: date
    end: date

    @property
    def year(self) -> int:
        return self.end.year

    @property
    def month(self) -> int:
        return self.end.month

    @property
    def key(self) -> str:
        return month_key(self.year, self.month)

    @property
    def kind(self) -> str:
        """'monthly', 'ytd' (from January 1st) or 'other'."""
        if self.start.year != self.end.year:
            return "other"
        if self.start.month == self.end.month:
            return "monthly"
        return "ytd" if (self.start.month, self.start.day) == (1, 1) else "other"


def parse_period(text: str) -> Period:
    m = PERIOD_RE.search(text or "")
    if not m:
        raise ValueError(f"Period not found in the PDF header: '{text}'")
    d1, m1, y1, d2, m2, y2 = map(int, m.groups())
    return Period(date(y1, m1, d1), date(y2, m2, d2))


def month_key(year: int, month: int) -> str:
    return f"{year}-{month:02d}"
