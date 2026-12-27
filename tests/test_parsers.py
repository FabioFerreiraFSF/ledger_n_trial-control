"""The PDFs are read exactly as the simulator posted them."""

from datetime import date
from decimal import Decimal

import pytest
from conftest import SAMPLES

import make_samples as sim
from ledger_trial_control.ledger import parse_ledger, validate
from ledger_trial_control.pdf_text import Period, is_ancestor, parse_amount
from ledger_trial_control.trial_balance import integrity_checks, parse_trial_balance

MONTHS = sim.simulate()


@pytest.mark.parametrize("month", MONTHS, ids=lambda m: f"month{m.month}")
def test_trial_balance_matches_the_simulator(month):
    tb = parse_trial_balance(SAMPLES / f"trial_balance_2026-{month.month:02d}.pdf")
    expected = {str(a): v for a, v in month.balances(False).items() if v[0] or v[3]}
    got = {c: (a.previous, a.debit, a.credit, a.current) for c, a in tb.accounts.items() if not a.synthetic}
    assert got == expected
    # names cut by the column are recovered from the hidden copy
    assert all(a.name == sim.CHART_ACCOUNTS[int(c)].name for c, a in tb.accounts.items())
    assert all(c.ok for c in integrity_checks(tb))


@pytest.mark.parametrize("month", MONTHS, ids=lambda m: f"month{m.month}")
def test_ledger_matches_the_simulator(month):
    gl = parse_ledger(SAMPLES / f"ledger_2026-{month.month:02d}.pdf")
    key = lambda x: tuple(map(str, x))
    expected = sorted(((str(p.account), p.day, p.text, str(p.counterpart or ""), p.debit, p.credit, closing)
                       for closing, posts in ((False, month.postings), (True, month.closing_postings))
                       for p in posts), key=key)
    got = sorted(((e.account, e.date, e.history, e.counterpart, e.debit, e.credit, e.closing)
                  for e in gl.entries), key=key)
    assert got == expected
    assert all(c.ok for c in validate(gl))


def test_amounts():
    assert parse_amount("5.840.136,31D") == Decimal("5840136.31")
    assert parse_amount("12,50C") == Decimal("-12.50")
    assert parse_amount("0,00") == 0


def test_group_contains_its_accounts_by_digit_prefix():
    assert is_ancestor("1.1.1", "1.1.10.200.001")
    assert not is_ancestor("1.1.2", "1.1.10.200.001")
    assert not is_ancestor("1.1.1", "1.1.1")


def test_period_kind():
    assert Period(date(2026, 3, 1), date(2026, 3, 31)).kind == "monthly"
    assert Period(date(2026, 1, 1), date(2026, 3, 31)).kind == "ytd"
    assert Period(date(2026, 2, 1), date(2026, 3, 31)).kind == "other"
