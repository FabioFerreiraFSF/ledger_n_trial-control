import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT))

from ledger_trial_control.app import Workspace  # noqa: E402

SAMPLES = ROOT / "samples"
TAX_ID = "12.345.678/0001-00"


@pytest.fixture
def ws(tmp_path):
    return Workspace(tmp_path).create()


@pytest.fixture
def trial_balances():
    return sorted(SAMPLES.glob("trial_balance_*.pdf"))


@pytest.fixture
def ledgers():
    return sorted(SAMPLES.glob("ledger_*.pdf"))
