"""Command line: python -m ledger_trial_control [command]"""

from __future__ import annotations

import argparse
import logging
import sys
import warnings
from pathlib import Path

from . import __version__
from .app import (Workspace, WorkbookOpen, WrongFile, run_compare, run_ledger, run_monthly, run_rebuild,
                  watch)

SAMPLES = Path(__file__).resolve().parent.parent / "samples"


def demo(ws: Workspace) -> None:
    """Runs the three functions on the fictional PDFs, then the correction loop."""
    log = logging.getLogger("ledger_trial_control")
    tbs, gls = sorted(SAMPLES.glob("trial_balance_*.pdf")), sorted(SAMPLES.glob("ledger_*.pdf"))
    if not tbs:
        raise WrongFile("Sample PDFs not found. Create them with: python scripts/make_samples.py")
    fixed = SAMPLES / "corrected"
    fixed_tb, fixed_gl = next(fixed.glob("trial_balance_*.pdf")), next(fixed.glob("ledger_*.pdf"))
    log.info("--- 1. Two versions of the same month")
    run_compare(ws, SAMPLES / fixed_tb.name, fixed_tb)
    log.info("--- 2. Monthly control")
    run_monthly(ws, tbs)
    log.info("--- 3. Ledger control")
    run_ledger(ws, gls)
    log.info("--- 4. The accountant corrected one month: process it again")
    run_monthly(ws, [fixed_tb])
    run_ledger(ws, [fixed_gl])


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="python -m ledger_trial_control", description=(
        "Trial balance and general ledger control. Without a command, it watches the inbox folders."))
    p.add_argument("command", nargs="?", default="watch",
                   choices=["watch", "compare", "monthly", "ledger", "rebuild", "demo"])
    p.add_argument("files", nargs="*", type=Path, help="PDF files (compare: exactly two, earlier one first)")
    p.add_argument("--workspace", type=Path, help="root folder for inbox, controls and reports")
    p.add_argument("--version", action="version", version=__version__)
    a = p.parse_args(argv)
    if a.command == "compare" and len(a.files) != 2:
        p.error("compare needs two PDF files")
    if a.command in ("monthly", "ledger") and not a.files:
        p.error(f"{a.command} needs at least one PDF file")

    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(message)s", datefmt="%H:%M:%S",
                        stream=sys.stdout)
    # Excel adds an extension to the arrows when it saves; the program redraws them anyway
    warnings.filterwarnings("ignore", message="Conditional Formatting extension", module="openpyxl")
    ws = Workspace(a.workspace or ("demo_output" if a.command == "demo" else "workspace")).create()
    try:
        if a.command == "watch":
            watch(ws)
        elif a.command == "compare":
            run_compare(ws, *a.files)
        elif a.command == "monthly":
            run_monthly(ws, a.files)
        elif a.command == "ledger":
            run_ledger(ws, a.files)
        elif a.command == "rebuild":
            run_rebuild(ws)
        else:
            demo(ws)
    except (WrongFile, WorkbookOpen) as e:
        print(f"ERROR: {e}" if isinstance(e, WrongFile) else f"Close in Excel and run again: {e}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
