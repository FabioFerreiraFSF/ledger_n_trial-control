"""The three functions and the folder watcher."""

from __future__ import annotations

import logging
import os
import shutil
import time
import traceback
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from . import config, ledger_workbook, monthly_workbook
from .compare import compare
from .comparison_workbook import write_report
from .labels import INFO, S_DATA_MONTHS
from .ledger import Ledger, parse_ledger
from .trial_balance import TrialBalance, parse_trial_balance
from .workbook import company_code, is_locked, open_existing, read_table

log = logging.getLogger("ledger_trial_control")


class WrongFile(Exception):
    """The PDF cannot be used by this function; the message tells the user what to do."""


class WorkbookOpen(Exception):
    """A control workbook is open in Excel: try again when it is closed."""

    def __init__(self, paths):
        self.paths = list(paths)
        super().__init__(", ".join(p.name for p in self.paths))


class Workspace:
    """Folders used by the program, all inside one root folder."""

    def __init__(self, root: str | Path):
        self.root = Path(root)
        self.compare_in = self.root / "inbox" / "1_compare_versions"
        self.monthly_in = self.root / "inbox" / "2_monthly_control"
        self.ledger_in = self.root / "inbox" / "3_ledger_control"
        self.reports = self.root / "reports"
        self.controls = self.root / "controls"
        self.processed = self.root / "processed"
        self.errors = self.root / "errors"

    def create(self) -> "Workspace":
        for folder in (self.compare_in, self.monthly_in, self.ledger_in, self.reports, self.controls,
                       self.processed, self.errors):
            folder.mkdir(parents=True, exist_ok=True)
        return self

    def monthly_path(self, tax_id: str, year: int) -> Path:
        return self.controls / f"Trial_Balance_Control_{company_code(tax_id)}_{year}.xlsx"

    def ledger_path(self, tax_id: str, year: int) -> Path:
        return self.controls / f"Ledger_Control_{company_code(tax_id)}_{year}.xlsx"


# --- reading with friendly errors ------------------------------------------------------
def read_trial_balance(path: Path) -> TrialBalance:
    log.info("Reading trial balance: %s", path.name)
    tb = parse_trial_balance(path)
    if tb.header.get("report") != "BALANCETE" or not tb.accounts:
        raise WrongFile(f"{path.name} is not a trial balance (for a ledger use 3_ledger_control).")
    if tb.period.kind == "other":
        raise WrongFile(f"{path.name}: the period must be one month or start on January 1st.")
    pnl = [a for a in tb.accounts.values() if not a.synthetic
           and a.classification[:1] in config.PNL_GROUPS and (a.debit or a.credit)]
    if pnl and all(a.current == 0 for a in pnl):
        raise WrongFile(f"{path.name} was exported AFTER the closing entries: every P&L account is zero. "
                        f"Export the same month before closing.")
    return tb


def read_ledger(path: Path) -> Ledger:
    log.info("Reading ledger: %s", path.name)
    gl = parse_ledger(path)
    if gl.header.get("report") != "RAZÃO" or not gl.accounts:
        raise WrongFile(f"{path.name} is not a general ledger (for a trial balance use 2_monthly_control).")
    if gl.period.kind != "monthly":
        raise WrongFile(f"{path.name}: the ledger must cover a single month.")
    return gl


# --- the three functions ---------------------------------------------------------------------
def run_compare(ws: Workspace, file_a: Path, file_b: Path) -> list[Path]:
    a, b = read_trial_balance(file_a), read_trial_balance(file_b)
    diffs = compare(a, b)
    out = write_report(a, b, diffs, ws.reports / f"Comparison_{b.period.key}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    log.info("  %d change(s) found", sum(1 for d in diffs if d.severity != INFO))
    log.info("Report: %s", out)
    return [out]


def _by_workbook(docs: list) -> dict[tuple[str, int], list]:
    groups = defaultdict(list)
    for d in docs:
        groups[d.header.get("tax_id", ""), d.period.year].append(d)
    return groups


def _require_closed(paths) -> None:
    locked = [p for p in paths if is_locked(p)]
    if locked:
        raise WorkbookOpen(locked)


def run_monthly(ws: Workspace, files: list[Path]) -> list[Path]:
    groups = _by_workbook([read_trial_balance(f) for f in files])
    _require_closed(ws.monthly_path(*key) for key in groups)
    out = [monthly_workbook.update(ws.monthly_path(*key), ws.ledger_path(*key), *key, docs, log)
           for key, docs in groups.items()]
    for path in out:
        log.info("Monthly control updated: %s", path)
    return out


def run_ledger(ws: Workspace, files: list[Path]) -> list[Path]:
    groups = _by_workbook([read_ledger(f) for f in files])
    _require_closed(ws.ledger_path(*key) for key in groups)
    out = []
    for key, docs in groups.items():
        out.append(ledger_workbook.update(ws.ledger_path(*key), *key, docs, log))
        log.info("Ledger control updated: %s", out[-1])
        monthly = ws.monthly_path(*key)      # it uses the ledger to fill in and reconcile
        if monthly.exists() and is_locked(monthly):
            log.warning("  %s is open: run 'rebuild' later to refresh it.", monthly.name)
        elif monthly.exists():
            monthly_workbook.update(monthly, ws.ledger_path(*key), *key)
            log.info("  Monthly control refreshed with the ledger: %s", monthly.name)
    return out


def run_rebuild(ws: Workspace) -> list[Path]:
    """Rebuilds the control workbooks from their own data (after a settings or status change)."""
    out = []
    for path in [*sorted(ws.controls.glob("Ledger_Control_*.xlsx")),
                 *sorted(ws.controls.glob("Trial_Balance_Control_*.xlsx"))]:
        months = read_table(open_existing(path), S_DATA_MONTHS)
        if not months:
            continue
        _require_closed([path])
        key = months[0]["tax_id"], int(months[0]["month"][:4])
        if path == ws.ledger_path(*key):
            ledger_workbook.update(path, *key, log=log)
        else:
            monthly_workbook.update(path, ws.ledger_path(*key), *key, log=log)
        log.info("Rebuilt: %s", path)
        out.append(path)
    return out


# --- watcher -------------------------------------------------------------------------------------
def open_files(paths) -> None:
    if config.OPEN_WHEN_DONE and hasattr(os, "startfile"):
        for p in paths:
            os.startfile(p)


class Inbox:
    """One watched folder. A batch runs only when every PDF stopped growing, and it waits
    quietly while a workbook it needs is open in Excel."""

    def __init__(self, ws: Workspace, folder: Path, runner, exact: int | None = None):
        self.ws, self.folder, self.runner, self.exact = ws, folder, runner, exact
        self.sizes: dict[Path, int] = {}
        self.waiting_for: list[Path] = []
        self.last_message = ""

    def _say(self, text: str) -> None:
        if text != self.last_message:
            log.info(text)
        self.last_message = text

    def _ready(self) -> list[Path]:
        # by date, so in a comparison A is the earlier file
        files = sorted((p for p in self.folder.iterdir() if p.suffix.lower() == ".pdf"),
                       key=lambda p: (p.stat().st_mtime, p.name))
        sizes = {p: p.stat().st_size for p in files}
        stable, self.sizes = sizes == self.sizes and all(sizes.values()), sizes
        if files and self.exact and len(files) != self.exact:
            self._say(f"[{self.folder.name}] {len(files)} PDF(s) here, waiting for exactly {self.exact}.")
            return []
        return files if stable else []

    def tick(self) -> None:
        if any(is_locked(p) for p in self.waiting_for):
            return
        self.waiting_for = []
        files = self._ready()
        if not files:
            return
        try:
            out = self.runner(files)
        except WorkbookOpen as e:
            self.waiting_for = e.paths
            self._say(f"Close in Excel: {e}. The run continues as soon as it is closed.")
            return
        except Exception as e:
            expected = isinstance(e, WrongFile)
            folder = self._move(files, self.ws.errors)
            (folder / "error.txt").write_text(str(e) if expected else traceback.format_exc(), encoding="utf-8")
            log.error("ERROR: %s", e if expected else traceback.format_exc())
            log.error("Files moved to %s", folder)
        else:
            log.info("PDFs moved to %s", self._move(files, self.ws.processed))
            open_files(out)
        self.sizes, self.last_message = {}, ""

    def _move(self, files: list[Path], root: Path) -> Path:
        target = root / f"{datetime.now():%Y-%m-%d_%H%M%S}_{self.folder.name}"
        target.mkdir(parents=True, exist_ok=True)
        for f in files:
            shutil.move(str(f), target / f.name)
        return target


def watch(ws: Workspace) -> None:
    ws.create()
    # the ledger goes first: the monthly control uses it
    inboxes = [Inbox(ws, ws.ledger_in, lambda files: run_ledger(ws, files)),
               Inbox(ws, ws.monthly_in, lambda files: run_monthly(ws, files)),
               Inbox(ws, ws.compare_in, lambda files: run_compare(ws, *files), exact=2)]
    log.info("Watching %s (Ctrl+C to stop)", ws.root / "inbox")
    try:
        while True:
            for inbox in inboxes:
                inbox.tick()
            time.sleep(config.POLL_SECONDS)
    except KeyboardInterrupt:
        log.info("Stopped.")
