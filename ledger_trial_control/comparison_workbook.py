"""Report of function 1: what changed between two versions of the same trial balance."""

from __future__ import annotations

from collections import Counter
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment

from . import config
from .compare import BALANCE_FIELDS, FIELD_LABELS, HEADER_LABELS, Difference
from .labels import (HIGH, INFO, MEDIUM, S_DIFFERENCES, S_SIDE, S_SUMMARY, S_VALIDATION, bi, header,
                     yes_no)
from .pdf_text import class_key
from .trial_balance import TrialBalance, integrity_checks
from .workbook import (BORDER_BOTTOM, FILL_FAIL, FILL_INFO, FILL_OK, FILL_WARN, FMT_DC, FMT_DELTA,
                       FMT_NUM, col_letter, font, header_row, now_text, page_setup, put, title_block,
                       write_table)

SEVERITY_FILL = {HIGH: FILL_FAIL, MEDIUM: FILL_WARN, INFO: FILL_INFO}


def write_report(a: TrialBalance, b: TrialBalance, diffs: list[Difference], path: Path) -> Path:
    checks = [{"file": f"{name}: {tb.path.name}", "check": c.name, "ok": yes_no(c.ok), "detail": c.detail}
              for name, tb in (("A", a), ("B", b)) for c in integrity_checks(tb)]
    wb = Workbook()
    _summary(wb.active, a, b, diffs, checks)
    _differences(wb.create_sheet(S_DIFFERENCES), diffs)
    _side_by_side(wb.create_sheet(S_SIDE), a, b)
    ws = wb.create_sheet(S_VALIDATION)
    last = write_table(ws, {"file": 38, "check": 74, "ok": 12, "detail": 60}, checks)
    for r in range(2, last + 1):
        ws.cell(r, 3).fill = FILL_OK if ws.cell(r, 3).value == yes_no(True) else FILL_FAIL
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def _summary(ws, a, b, diffs, checks) -> None:
    ws.title = S_SUMMARY
    title_block(ws, bi("Trial Balance Comparison", "Comparação de Balancetes"),
                bi(f"Created at {now_text()}", f"Gerado em {now_text()}"))
    for col, width in zip("ABC", (46, 52, 52)):
        ws.column_dimensions[col].width = width
    n = sum(1 for d in diffs if d.severity != INFO)
    verdict = bi(f"{n} CHANGE(S) FOUND", f"{n} ALTERAÇÃO(ÕES) ENCONTRADA(S)") if n else \
        bi("NO RELEVANT CHANGES", "SEM ALTERAÇÕES RELEVANTES")
    ws.merge_cells("A4:C4")
    put(ws, 4, 1, verdict, font=font(13, bold=True), fill=FILL_FAIL if n else FILL_OK,
        alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[4].height = 30

    header_row(ws, 6, ["", header("File A (earlier)", "Arquivo A (anterior)"),
                       header("File B (later)", "Arquivo B (mais recente)")])
    info = [(bi("File", "Arquivo"), a.path.name, b.path.name),
            (bi("Pages", "Páginas"), a.pages, b.pages),
            (bi("Accounts read", "Contas lidas"), len(a.accounts), len(b.accounts))]
    info += [(label, a.header.get(k, ""), b.header.get(k, "")) for k, label in HEADER_LABELS.items()]
    r = 6
    for r, (label, va, vb) in enumerate(info, start=7):
        put(ws, r, 1, label, font=font(9, bold=True), border=BORDER_BOTTOM)
        for c, v in ((2, va), (3, vb)):
            put(ws, r, c, v, border=BORDER_BOTTOM, alignment=Alignment(horizontal="left"))

    r += 2
    header_row(ws, r, [header("Type of change", "Tipo de alteração"), header("Severity", "Severidade"),
                       header("Count", "Quantidade")])
    counts = Counter((d.severity, d.category) for d in diffs)
    order = list(SEVERITY_FILL)
    for (severity, category), count in sorted(counts.items(), key=lambda t: (order.index(t[0][0]), t[0][1])):
        r += 1
        put(ws, r, 1, category, border=BORDER_BOTTOM)
        put(ws, r, 2, severity, border=BORDER_BOTTOM, fill=SEVERITY_FILL[severity])
        put(ws, r, 3, count, border=BORDER_BOTTOM, alignment=Alignment(horizontal="left"))
    failed = sum(1 for c in checks if c["ok"] != yes_no(True))
    r += 2
    put(ws, r, 1, bi("PDF reading checks", "Validação da leitura"), font=font(9, bold=True))
    put(ws, r, 2, bi("All passed", "Todas passaram") if not failed else
        bi(f"{failed} failed", f"{failed} falharam"), fill=FILL_FAIL if failed else FILL_OK)
    page_setup(ws)


def _differences(ws, diffs) -> None:
    rows = [{"severity": d.severity, "category": d.category, "code": int(d.code) if d.code else None,
             "classification": d.classification, "account": d.account, "field": d.field,
             "value_a": d.value_a, "value_b": d.value_b, "delta": d.delta, "notes": d.notes}
            for d in diffs]
    write_table(ws, {"severity": 13, "category": 34, "code": 8, "classification": 16, "account": 48,
                     "field": 30, "value_a": 20, "value_b": 20, "delta": 18, "notes": 42}, rows, wrap=True)
    for r, d in enumerate(diffs, start=2):
        ws.cell(r, 1).fill = SEVERITY_FILL[d.severity]
        for c in (7, 8):
            ws.cell(r, c).number_format = FMT_DC if d.is_balance else FMT_NUM
        ws.cell(r, 9).number_format = FMT_DELTA
    if not diffs:
        put(ws, 2, 1, bi("No differences", "Nenhuma diferença"), font=font(9, italic=True))


def _side_by_side(ws, a, b) -> None:
    titles = [header("Status", "Situação"), header("Code", "Código"),
              header("Classification", "Classificação"), header("Name A", "Descrição A"),
              header("Name B", "Descrição B")]
    widths = [24, 8, 16, 44, 44]
    for label in FIELD_LABELS.values():
        en, _, pt = label.partition(" / ")
        titles += [header(f"{en} {x}", f"{pt} {x}") for x in "AB"]
        widths += [16, 16]
    header_row(ws, 1, titles, widths)
    either = {**a.accounts, **b.accounts}
    r = 1
    for r, (code, ref) in enumerate(sorted(either.items(), key=lambda kv: (
            class_key(kv[1].classification), not kv[1].synthetic, int(kv[0]))), start=2):
        x, y = a.accounts.get(code), b.accounts.get(code)
        changed = []
        base = font(9, bold=ref.synthetic)
        put(ws, r, 2, int(code), font=base)
        put(ws, r, 3, ref.classification, font=base)
        for c, acc in ((4, x), (5, y)):
            put(ws, r, c, acc.name if acc else None, font=base,
                alignment=Alignment(indent=min(ref.level - 1, 6)))
        if x and y:
            changed += [4, 5] if x.name != y.name else []
            changed += [3] if x.classification != y.classification else []
        for i, attr in enumerate(FIELD_LABELS):
            values = [getattr(acc, attr) if acc else None for acc in (x, y)]
            for c, v in enumerate(values, start=6 + 2 * i):
                put(ws, r, c, v, FMT_DC if attr in BALANCE_FIELDS else FMT_NUM, font=base)
            if x and y and values[0] != values[1]:
                changed += [6 + 2 * i, 7 + 2 * i]
        if x and y:
            status, fill, cells = (bi("Changed", "Alterada"), FILL_WARN, [1, *changed]) if changed \
                else (bi("Same", "Igual"), None, [])
        elif y:
            status, fill, cells = bi("Added", "Incluída"), FILL_OK, range(1, len(titles) + 1)
        else:
            status, fill, cells = bi("Removed", "Excluída"), FILL_FAIL, range(1, len(titles) + 1)
        put(ws, r, 1, status)
        for c in cells:
            ws.cell(r, c).fill = fill
        for c in range(1, len(titles) + 1):
            ws.cell(r, c).border = BORDER_BOTTOM
    ws.auto_filter.ref = f"A1:{col_letter(len(titles))}{max(r, 2)}"
    ws.freeze_panes = "D2"
    page_setup(ws)
