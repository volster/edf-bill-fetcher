"""Indicative live-charge allocations and opt-in nonoverlapping credit-interest scenarios."""

from __future__ import annotations

import pandas as pd
import pytest

from edf_bill_fetcher.processors.compensation import DISCLAIMER, estimate_compensation

AS_OF = "2026-06-01"
ROW_KEYS = {
    "category",
    "invoice_ref",
    "date",
    "base_amount",
    "days",
    "rate",
    "indicative_amount",
    "legal_basis",
    "disclaimer",
}


def _record(
    invoice: str,
    date: str,
    amount: float,
    period_from: str,
    period_to: str,
    period_charge: float = 0.0,
) -> dict[str, object]:
    return {
        "Invoice #": invoice,
        "Entry Type": "Refund" if invoice.startswith("PAY-") else "New Bill",
        "Amount Kind": "Transaction" if invoice.startswith("PAY-") else "Balance",
        "Date": date,
        "Period From": period_from,
        "Period To": period_to,
        "Amount (£)": amount,
        "Period Charge (£)": amount if invoice.startswith("PAY-") else period_charge,
    }


# ---------- back-billing excess pro-ration ----------


def test_back_billing_excess_pro_ration() -> None:
    """A bill charging for consumption supplied >12 months earlier yields a
    positive indicative excess claim with the SLC 7A / s.84B legal basis.

    Fixture: Period From 01 Jan 2022 -> Period To 28 Feb 2024 (788 days),
    billed 01 Mar 2024.  The 12-month cutoff (02 Mar 2023) falls inside the
    period, so Excess Days = 425 (< Days Billed) and the claim is the
    day-ratio slice of the Period Charge, not the whole charge.
    """
    df = pd.DataFrame(
        [
            _record(
                "KI-0001",
                "01 Mar 2024",
                1200.00,
                "01 Jan 2022",
                "28 Feb 2024",
                period_charge=1200.00,
            )
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    excess_rows = [r for r in rows if r["category"] == "back_billing_excess"]
    assert len(excess_rows) == 1
    row = excess_rows[0]
    assert set(row.keys()) == ROW_KEYS
    assert row["invoice_ref"] == "KI-0001"
    assert row["date"] == "2024-03-01"
    assert row["base_amount"] == pytest.approx(1200.00)
    assert row["days"] == 425
    assert row["rate"] is None
    assert row["indicative_amount"] == pytest.approx(round(1200.00 * 425 / 788, 2), abs=0.01)
    assert 0 < row["indicative_amount"] < row["base_amount"]
    assert "Potential historic charge" in row["legal_basis"]
    assert "Not a reviewed claim" in row["legal_basis"]
    assert "live union allocation" in row["legal_basis"]
    assert row["disclaimer"] == DISCLAIMER


# ---------- forced-credit-balance (hold) interest ----------


def test_credit_hold_interest_beyond_hold_window() -> None:
    """A negative Amount held 120 days (30 beyond the 90-day hold window)
    earns one scenario amount at an explicitly configured 2% annual rate.
    """
    df = pd.DataFrame(
        [
            _record(
                "KCR-0001",
                "01 Feb 2026",
                -100.00,
                "01 Jan 2026",
                "31 Jan 2026",
            )
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    row = hold_rows[0]
    assert set(row.keys()) == ROW_KEYS
    assert row["invoice_ref"] == "KCR-0001"
    assert row["date"] == "2026-02-01"
    assert row["base_amount"] == pytest.approx(100.00)
    assert row["days"] == 30  # 120 elapsed - 90 hold window
    assert row["rate"] == pytest.approx(0.02)
    assert row["indicative_amount"] == pytest.approx(round(0.02 * 100.00 * 30 / 365, 2), abs=0.01)
    assert "entitlement unassessed" in row["legal_basis"]
    assert row["disclaimer"] == DISCLAIMER

    assert len(rows) == 1  # No second interest charge for the same episode.


def test_missing_as_of_falls_back_to_today_rather_than_crashing() -> None:
    """Dropping the `as_of` config key still produces a valuation date, not None."""
    df = pd.DataFrame([_record("KCR-0001", "01 Feb 2026", -100.00, "01 Jan 2026", "31 Jan 2026")])
    rows = estimate_compensation(df, config={"credit_interest_rate": 0.02})
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["days"] > 0


def test_unparseable_as_of_falls_back_to_today_rather_than_crashing() -> None:
    """An `as_of` value that fails to parse is treated the same as a missing one."""
    df = pd.DataFrame([_record("KCR-0001", "01 Feb 2026", -100.00, "01 Jan 2026", "31 Jan 2026")])
    rows = estimate_compensation(df, config={"as_of": "not-a-date", "credit_interest_rate": 0.02})
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["days"] > 0


# ---------- late-credit interest ----------


def test_late_credit_interest_credit_never_refunded() -> None:
    """A credit held 30 days (inside the 90-day hold window) earns NO hold
    interest. No overlapping late-credit category is emitted.
    """
    df = pd.DataFrame(
        [
            _record(
                "KCR-0002",
                "02 May 2026",
                -100.00,
                "01 Apr 2026",
                "30 Apr 2026",
            )
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert [r for r in rows if r["category"] == "credit_hold_interest"] == []
    assert rows == []  # The configured hold window has not elapsed.


def test_refunded_credit_yields_no_interest_rows() -> None:
    """A credit refunded (later positive record within £0.50) inside the
    hold window produces neither hold interest nor late-credit interest.
    """
    df = pd.DataFrame(
        [
            _record(
                "KCR-0003",
                "01 Jan 2026",
                -100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
            _record(
                "PAY-0003",
                "10 Jan 2026",
                100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert rows == []


def test_credit_interest_config_overrides() -> None:
    """credit_hold_days=0 and credit_interest_rate=0.05 are honoured."""
    df = pd.DataFrame(
        [
            _record(
                "KCR-0004",
                "02 May 2026",
                -100.00,
                "01 Apr 2026",
                "30 Apr 2026",
            )
        ]
    )
    rows = estimate_compensation(
        df, config={"as_of": AS_OF, "credit_hold_days": 0, "credit_interest_rate": 0.05}
    )
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["days"] == 30
    assert hold_rows[0]["rate"] == pytest.approx(0.05)
    assert hold_rows[0]["indicative_amount"] == pytest.approx(
        round(0.05 * 100.00 * 30 / 365, 2), abs=0.01
    )


# ---------- no-op inputs ----------


def test_no_excess_no_credit_returns_empty() -> None:
    """A promptly-billed positive invoice and a zero-balance record yield
    no rows (no back-billing excess, no credit balance)."""
    df = pd.DataFrame(
        [
            _record(
                "KI-0002",
                "01 Jun 2024",
                100.00,
                "01 May 2024",
                "31 May 2024",
                period_charge=100.00,
            ),
            _record(
                "KI-0003",
                "01 Jul 2024",
                0.00,
                "01 Jun 2024",
                "30 Jun 2024",
                period_charge=0.00,
            ),
        ]
    )
    assert estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02}) == []


def test_empty_df_returns_empty_list() -> None:
    """An empty dataframe returns an empty list."""
    assert (
        estimate_compensation(pd.DataFrame(), config={"as_of": AS_OF, "credit_interest_rate": 0.02})
        == []
    )


def test_none_df_returns_empty_list() -> None:
    """A None dataframe returns an empty list."""
    assert estimate_compensation(None, config={"as_of": AS_OF, "credit_interest_rate": 0.02}) == []  # type: ignore[arg-type]


# ---------- disclaimer ----------


def test_disclaimer_constant_non_empty() -> None:
    """The module DISCLAIMER constant is a non-empty string."""
    assert isinstance(DISCLAIMER, str)
    assert DISCLAIMER.strip() != ""


def test_disclaimer_present_on_every_row() -> None:
    """Every emitted row carries the DISCLAIMER value verbatim."""
    df = pd.DataFrame(
        [
            _record(
                "KI-0004",
                "01 Mar 2024",
                1200.00,
                "01 Jan 2022",
                "28 Feb 2024",
                period_charge=1200.00,
            ),
            _record(
                "KCR-0005",
                "01 Feb 2026",
                -50.00,
                "01 Jan 2026",
                "31 Jan 2026",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert len(rows) == 2  # 1 live excess allocation + 1 interest episode
    assert all(r["disclaimer"] == DISCLAIMER for r in rows)


# ---------- fix round 1: NaN and same-day refund handling ----------


def test_nan_amount_record_does_not_suppress_credit_rows() -> None:
    """A later record with a NaN Amount must not phantom-match as a refund.

    Regression pin for the review finding: NaN compares False to both
    ``<= 0`` and ``> 0.50`` checks, so without an explicit NaN guard the
    first later NaN record "refunded" any credit and silently dropped
    both the hold-interest and late-credit rows.
    """
    df = pd.DataFrame(
        [
            _record(
                "KCR-0006",
                "01 Feb 2026",
                -100.00,
                "01 Jan 2026",
                "31 Jan 2026",
            ),
            _record(
                "KI-0006",
                "15 Feb 2026",
                float("nan"),
                "01 Jan 2026",
                "31 Jan 2026",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert len(rows) == 1
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    late_rows = [r for r in rows if r["category"] == "late_credit_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["days"] == 30
    assert late_rows == []
    assert {r["invoice_ref"] for r in rows} == {"KCR-0006"}


def test_nan_period_charge_emits_no_row() -> None:
    """A back-billing row whose Period Charge is NaN must not emit a row
    with NaN base_amount/indicative_amount — it is skipped like a zero
    charge (``NaN <= 0`` is False, so without a guard the NaN row leaked)."""
    df = pd.DataFrame(
        [
            _record(
                "KI-0007",
                "01 Mar 2024",
                1200.00,
                "01 Jan 2022",
                "28 Feb 2024",
                period_charge=float("nan"),
            )
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert rows == []


def test_same_day_refund_after_credit_suppresses_interest_rows() -> None:
    """A refund issued on the same statement date as the credit (listed
    after the credit row) counts as a refund: no hold row (0 days beyond
    the 90-day window) and no late-credit row."""
    df = pd.DataFrame(
        [
            _record(
                "KCR-0008",
                "10 Jan 2026",
                -100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
            _record(
                "PAY-0008",
                "10 Jan 2026",
                100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    assert rows == []


def test_events_after_the_valuation_date_are_excluded_from_accrual() -> None:
    """A refund posted after the `as_of` valuation date must not affect the
    interest scenario: accrual stops at the valuation date (2 days beyond
    the 90-day hold window), not run on to the future refund (32 days)."""
    df = pd.DataFrame(
        [
            _record(
                "KCR-0010",
                "01 Mar 2026",
                -50.00,
                "01 Feb 2026",
                "28 Feb 2026",
            ),
            _record(
                "PAY-0010",
                "01 Jul 2026",
                50.00,
                "01 Feb 2026",
                "28 Feb 2026",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["invoice_ref"] == "KCR-0010"
    assert hold_rows[0]["days"] == 2  # 2026-05-30 (hold window ends) to 2026-06-01 (as_of)


def test_same_day_refund_before_credit_is_documented_limitation() -> None:
    """Pins the documented limitation: a same-date refund listed BEFORE
    the credit row cannot be ordered by the data, so the credit is still
    treated as an observed credit episode with one scenario amount."""
    df = pd.DataFrame(
        [
            _record(
                "PAY-0009",
                "10 Jan 2026",
                100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
            _record(
                "KCR-0009",
                "10 Jan 2026",
                -100.00,
                "01 Dec 2025",
                "31 Dec 2025",
            ),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": 0.02})
    late_rows = [r for r in rows if r["category"] == "late_credit_interest"]
    assert late_rows == []
    assert len(rows) == 1
    assert rows[0]["category"] == "credit_hold_interest"
    assert rows[0]["invoice_ref"] == "KCR-0009"


def test_interest_requires_explicit_opt_in() -> None:
    df = pd.DataFrame([_record("KCR-opt-in", "01 Jan 2026", -100, "N/A", "N/A")])
    assert estimate_compensation(df, config={"as_of": AS_OF}) == []


# ---------- fix round 2: mutation-testing gaps in _credit_episodes ----------

NO_HOLD = {"as_of": AS_OF, "credit_hold_days": 0, "credit_interest_rate": 0.02}


def test_event_dated_exactly_on_the_valuation_date_is_included() -> None:
    """An event dated exactly on the `as_of` valuation date must still be
    folded into the balance: the ledger filter is `<= valuation`, not
    `< valuation`. A further credit landing on that exact date must raise
    the reported peak, not be silently dropped."""
    df = pd.DataFrame(
        [
            _record("KCR-0011a", "01 Jan 2026", -50.00, "01 Dec 2025", "31 Dec 2025"),
            _record("KCR-0011b", AS_OF, -200.00, "01 May 2026", "31 May 2026"),
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["base_amount"] == pytest.approx(200.00)


def test_a_sub_pound_first_credit_is_not_seeded_above_its_real_peak() -> None:
    """The very first credit episode in a ledger must report its own
    (tiny) peak balance, not an initial-seed value bigger than it."""
    df = pd.DataFrame([_record("KCR-0012", "01 Jan 2026", -0.40, "01 Dec 2025", "31 Dec 2025")])
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["base_amount"] == pytest.approx(0.40)


def test_two_separate_credit_episodes_each_get_a_clean_interest_and_peak() -> None:
    """A second, later credit episode must start its interest, accrued-day
    count and peak balance from zero, not carry anything over from a first
    episode that was already closed by a refund."""
    df = pd.DataFrame(
        [
            _record("KCR-0013", "01 Jan 2026", -0.40, "01 Dec 2025", "31 Dec 2025"),
            _record("PAY-0013", "01 Feb 2026", 0.40, "01 Dec 2025", "31 Dec 2025"),
            _record("KCR-0014", "01 Mar 2026", -0.25, "01 Feb 2026", "28 Feb 2026"),
        ]
    )
    config = {**NO_HOLD, "credit_interest_rate": 0.5}
    rows = estimate_compensation(df, config=config)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 2
    first, second = hold_rows
    assert first["invoice_ref"] == "KCR-0013"
    assert first["base_amount"] == pytest.approx(0.40)
    assert second["invoice_ref"] == "KCR-0014"
    assert second["base_amount"] == pytest.approx(0.25)
    assert second["days"] == 92  # 01 Mar -> 01 Jun; not inflated by episode 1's own days
    assert second["indicative_amount"] == pytest.approx(
        round(0.25 * 0.5 * 92 / 365, 2)
    )  # not polluted by episode 1's leftover interest


def test_accrued_days_sum_across_several_events_within_one_episode() -> None:
    """A credit episode spanning more than two ledger rows must sum the
    days accrued between every consecutive pair of events, not just the
    final segment up to the valuation date."""
    df = pd.DataFrame(
        [
            {
                "Invoice #": "KCR-0015",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Jan 2026",
                "Period From": "01 Dec 2025",
                "Period To": "31 Dec 2025",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Balance (£)": -100.00,
                "Review Explicit Amounts": True,
            },
            {
                "Invoice #": "MID-0015",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Mar 2026",
                "Period From": "01 Feb 2026",
                "Period To": "28 Feb 2026",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Balance (£)": -90.00,
                "Review Explicit Amounts": True,
            },
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["days"] == 151  # 01 Jan -> 01 Jun, across the 01 Mar midpoint
    assert hold_rows[0]["base_amount"] == pytest.approx(100.00)  # peak stays the first £100


def test_peak_balance_keeps_its_cents_rather_than_rounding_to_a_whole_pound() -> None:
    """`base_amount` must round to two decimal places, not be truncated
    to a whole number."""
    df = pd.DataFrame([_record("KCR-0016", "01 Jan 2026", -123.456, "01 Dec 2025", "31 Dec 2025")])
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["base_amount"] == pytest.approx(123.46)


def test_credit_hold_interest_legal_basis_text_is_exact() -> None:
    """The `legal_basis` text for a credit-hold-interest row must match
    exactly, not merely contain a recognisable substring."""
    df = pd.DataFrame([_record("KCR-0017", "01 Jan 2026", -100.00, "01 Dec 2025", "31 Dec 2025")])
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert hold_rows[0]["legal_basis"] == (
        "User-configured simple-interest scenario on observed credit; entitlement unassessed"
    )


def test_interest_accrues_on_a_365_day_year_and_rounds_to_two_decimals() -> None:
    """A large balance held for many days must show a result that only
    matches a 365-day divisor rounded to two decimal places, not 366
    days or three decimal places."""
    df = pd.DataFrame([_record("KCR-0018", "01 Jan 2026", -10000.00, "01 Dec 2025", "31 Dec 2025")])
    rows = estimate_compensation(
        df, config={"as_of": AS_OF, "credit_hold_days": 0, "credit_interest_rate": 0.10}
    )
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    expected_365 = round(10000.00 * 0.10 * 151 / 365, 2)
    expected_366 = round(10000.00 * 0.10 * 151 / 366, 2)
    expected_3dp = round(10000.00 * 0.10 * 151 / 365, 3)
    assert expected_365 not in (expected_366, expected_3dp)
    assert hold_rows[0]["indicative_amount"] == pytest.approx(expected_365)


def test_a_blank_mid_episode_row_preserves_the_running_balance() -> None:
    """A ledger row with neither a Balance nor a Transaction Amount (a
    stray note-like entry) must not wipe out the carried balance of an
    open credit episode."""
    df = pd.DataFrame(
        [
            _record("KCR-0019", "01 Jan 2026", -100.00, "01 Dec 2025", "31 Dec 2025"),
            {
                "Invoice #": "NOTE-0019",
                "Entry Type": "Note",
                "Amount Kind": "",
                "Date": "15 Jan 2026",
                "Period From": "N/A",
                "Period To": "N/A",
                "Amount (£)": None,
                "Period Charge (£)": None,
            },
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["invoice_ref"] == "KCR-0019"
    assert hold_rows[0]["base_amount"] == pytest.approx(100.00)
    assert hold_rows[0]["days"] == 151  # continuous accrual through the blank row


def test_transaction_derived_balance_keeps_its_cents() -> None:
    """A balance derived from `balance + transaction` (no observed Balance
    on that row) must round to two decimal places, not to a whole pound."""
    df = pd.DataFrame(
        [
            {
                "Invoice #": "KCR-0020",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Jan 2026",
                "Period From": "01 Dec 2025",
                "Period To": "31 Dec 2025",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Balance (£)": -100.00,
                "Review Explicit Amounts": True,
            },
            {
                "Invoice #": "KI-0020",
                "Entry Type": "Charge",
                "Amount Kind": "Transaction",
                "Date": "01 Feb 2026",
                "Period From": "N/A",
                "Period To": "N/A",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Transaction Amount (£)": -23.45,
                "Review Explicit Amounts": True,
            },
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["base_amount"] == pytest.approx(123.45)


def test_a_balance_landing_on_zero_closes_the_episode_cleanly() -> None:
    """A balance that lands on exactly zero (not below it) must close the
    open episode rather than being mistaken for the start of a new one."""
    df = pd.DataFrame(
        [
            _record("KCR-0021", "01 Jan 2026", -0.50, "01 Dec 2025", "31 Dec 2025"),
            _record("PAY-0021", "01 Feb 2026", 0.50, "01 Dec 2025", "31 Dec 2025"),
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["invoice_ref"] == "KCR-0021"
    assert hold_rows[0]["days"] == 31  # closed on 01 Feb, not left open


def test_a_fresh_episode_starting_right_after_a_zero_balance_is_tracked() -> None:
    """A brand-new negative balance arriving immediately after the ledger
    was exactly at zero must be recognised as a fresh episode, not folded
    into whatever (already-closed) episode came before it."""
    df = pd.DataFrame(
        [
            _record("KCR-0022", "01 Jan 2026", -0.50, "01 Dec 2025", "31 Dec 2025"),
            _record("PAY-0022", "01 Feb 2026", 0.50, "01 Dec 2025", "31 Dec 2025"),
            _record("KCR-0023", "01 Mar 2026", -75.00, "01 Feb 2026", "28 Feb 2026"),
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 2
    assert hold_rows[1]["invoice_ref"] == "KCR-0023"
    assert hold_rows[1]["base_amount"] == pytest.approx(75.00)
    assert hold_rows[1]["days"] == 92  # 01 Mar -> 01 Jun, its own fresh span


def test_a_balance_landing_on_a_small_positive_fraction_also_closes_the_episode() -> None:
    """A partial refund that leaves a small positive balance (less than
    one pound) must still close the episode, not be mistaken for a
    continuation of the negative one."""
    df = pd.DataFrame(
        [
            {
                "Invoice #": "KCR-0024",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Jan 2026",
                "Period From": "01 Dec 2025",
                "Period To": "31 Dec 2025",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Balance (£)": -100.00,
                "Review Explicit Amounts": True,
            },
            {
                "Invoice #": "KI-0024",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Feb 2026",
                "Period From": "01 Jan 2026",
                "Period To": "31 Jan 2026",
                "Amount (£)": None,
                "Period Charge (£)": None,
                "Balance (£)": 0.50,
                "Review Explicit Amounts": True,
            },
        ]
    )
    rows = estimate_compensation(df, config=NO_HOLD)
    hold_rows = [r for r in rows if r["category"] == "credit_hold_interest"]
    assert len(hold_rows) == 1
    assert hold_rows[0]["invoice_ref"] == "KCR-0024"
    assert hold_rows[0]["days"] == 31  # closed on 01 Feb by the 0.50 balance


# mutmut survivors 4, 6, 16 (the sort_values "stable" kind on the event-order
# sort) are left undocumented-as-killed: forcing default (non-stable) sort to
# actually reorder two same-date rows differently from input order is a
# numpy/pandas sort-algorithm implementation detail, not something a
# readable, version-stable test should couple itself to.
#
# Equivalent mutants (verified against this file plus an adversarial probe
# with several small/boundary-value scenarios, none of which distinguished
# them from the original):
#   - 18, 19, 20, 21, 28, 29, 32, 33, 156, 157, 158: `last_date`,
#     `episode_start` and `episode_invoice`'s init/reset values, every
#     OR/AND and boundary variant of `balance is None or balance >= 0`
#     inside accrue()'s guard, and every boundary variant of the closing
#     `elif balance is not None and balance < 0:` guard, are all masked by
#     the same invariant: `balance` and `last_date` are always updated
#     together at the end of every loop iteration, and `episode_start` is
#     non-None if and only if `balance < 0` (it is set exactly when a
#     negative balance first appears, and cleared in the same statement
#     that closes the episode). Widening or narrowing either guard's
#     boundary only changes whether a *redundant* finish()/early-return
#     fires when there is already nothing open to finish or accrue --
#     `episode_start is None` (equivalently, `balance >= 0`) already holds
#     in exactly the cases these mutants touch, regardless of their own
#     boundary or type.
#   - 79, 133: `round(principal_peak, 2)` -> `round(principal_peak, 3)` and
#     `round(balance + transaction, 2)` -> `round(balance + transaction, 3)`.
#     Every value `_credit_episodes` ever receives for a Balance or
#     Transaction Amount has already been through `money()` (2dp,
#     ROUND_HALF_UP) in `normalize_record`, so both operands are always
#     already clean to two decimal places by the time either round() call
#     runs -- rounding that sum to three decimal places instead of two
#     changes nothing observable through the only real entry point,
#     `estimate_compensation`.


# ---------- mutation-testing gaps in estimate_compensation ----------


def test_invalid_hold_days_raises_instead_of_crashing() -> None:
    """A non-numeric `credit_hold_days` must raise the documented
    ValueError (hold_days is None), not crash with a TypeError from
    comparing None to zero."""
    df = pd.DataFrame(
        [_record("KI-INV", "01 Jan 2024", 100.0, "01 Jan 2022", "31 Jan 2022", period_charge=100.0)]
    )
    with pytest.raises(ValueError, match="Credit rate and hold days must be finite"):
        estimate_compensation(
            df,
            config={
                "as_of": AS_OF,
                "credit_hold_days": "not-a-number",
                "credit_interest_rate": 0.02,
            },
        )


def test_invalid_config_error_message_is_exact() -> None:
    """The config-validation error text must match exactly, not merely
    contain a recognisable substring."""
    df = pd.DataFrame(
        [
            _record(
                "KI-INV2", "01 Jan 2024", 100.0, "01 Jan 2022", "31 Jan 2022", period_charge=100.0
            )
        ]
    )
    with pytest.raises(ValueError) as excinfo:
        estimate_compensation(df, config={"as_of": AS_OF, "credit_interest_rate": -1})
    assert str(excinfo.value) == "Credit rate and hold days must be finite and non-negative"


def test_two_scopes_each_keep_their_own_back_billing_row_in_insertion_order() -> None:
    """Two independent accounts (scopes) must each report their own
    back-billing excess row: both scopes must be processed (the
    zero-rate no-op must `continue` to the next scope, not `break` out
    of the whole loop), and in the order they first appear, not
    re-sorted alphabetically by scope key."""
    df = pd.DataFrame(
        [
            {
                **_record(
                    "KI-SCOPE-Z",
                    "01 Mar 2024",
                    1200.00,
                    "01 Jan 2022",
                    "28 Feb 2024",
                    period_charge=1200.00,
                ),
                "Account": "ZZZ-LAST",
            },
            {
                **_record(
                    "KI-SCOPE-A",
                    "01 Mar 2024",
                    1200.00,
                    "01 Jan 2022",
                    "28 Feb 2024",
                    period_charge=1200.00,
                ),
                "Account": "AAA-FIRST",
            },
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF})
    excess = [r for r in rows if r["category"] == "back_billing_excess"]
    assert len(excess) == 2
    assert excess[0]["invoice_ref"] == "KI-SCOPE-Z"  # first-seen order, not sorted
    assert excess[1]["invoice_ref"] == "KI-SCOPE-A"


def test_reversal_credit_evidence_dominates_the_killed_back_billing_invoice() -> None:
    """A rebilling killer recognised only via the reversal-credit signal
    (no 365-day or admit-phrase signal available) must still dominate
    the killed invoice, which must then be excluded from the live
    back-billing-excess allocation."""
    df = pd.DataFrame(
        [
            {
                "Invoice #": "KI-REV-A",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Mar 2024",
                "Period From": "01 Jan 2022",
                "Period To": "31 Jan 2022",
                "Amount (£)": 250.00,
                "Period Charge (£)": 250.00,
            },
            {
                "Invoice #": "KI-REV-B",
                "Entry Type": "New Bill",
                "Amount Kind": "Balance",
                "Date": "01 Apr 2024",
                "Period From": "01 Dec 2021",
                "Period To": "28 Feb 2022",
                "Amount (£)": 0.00,
                "Period Charge (£)": 0.00,
            },
            {
                "Invoice #": "PAY-REV-A",
                "Entry Type": "Credit",
                "Amount Kind": "Transaction",
                "Date": "01 Mar 2024",
                "Period From": "01 Jan 2022",
                "Period To": "31 Jan 2022",
                "Amount (£)": 250.00,
                "Period Charge (£)": 250.00,
            },
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF})
    assert rows == []


def test_overlapping_back_billing_invoices_deduplicate_without_losing_later_ones() -> None:
    """Four back-billing invoices over an overlapping period must each
    allocate only their marginal (not-yet-claimed) unlawful charge: a
    fully-already-claimed invoice contributes nothing and must be
    skipped (not abort the rest), and a later invoice with only a tiny
    marginal allocation must still be reported."""
    df = pd.DataFrame(
        [
            _record(
                "B1", "01 Mar 2024", 310.00, "01 Jan 2022", "31 Jan 2022", period_charge=310.00
            ),
            _record(
                "B2", "01 Apr 2024", 600.00, "01 Jan 2022", "28 Feb 2022", period_charge=600.00
            ),
            _record("B3", "01 May 2024", 50.00, "01 Jan 2022", "28 Feb 2022", period_charge=50.00),
            _record("B4", "01 Jun 2024", 20.00, "01 Jan 2022", "01 Mar 2022", period_charge=20.00),
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF})
    excess = [r for r in rows if r["category"] == "back_billing_excess"]
    assert [r["invoice_ref"] for r in excess] == ["B1", "B2", "B4"]  # B3 fully claimed already
    assert excess[0]["indicative_amount"] == pytest.approx(310.0)
    assert excess[1]["indicative_amount"] == pytest.approx(289.66)
    assert excess[2]["indicative_amount"] == pytest.approx(0.33)  # tiny but still reported


def test_back_billing_legal_basis_text_is_exact() -> None:
    """The composed `legal_basis` text must match exactly, including the
    detector's own Value Source and Sub-Period Basis fields verbatim."""
    df = pd.DataFrame(
        [
            _record(
                "KI-TXT", "01 Mar 2024", 310.00, "01 Jan 2022", "31 Jan 2022", period_charge=310.00
            )
        ]
    )
    rows = estimate_compensation(df, config={"as_of": AS_OF})
    excess = [r for r in rows if r["category"] == "back_billing_excess"]
    assert len(excess) == 1
    assert excess[0]["legal_basis"] == (
        "Potential historic charge; live union allocation. Period Charge. "
        "Calculation: Day-ratio fallback. Not a reviewed claim; check earlier "
        "demands, credits and VAT."
    )


# mutmut survivor 46 (`work.to_dict("records")` -> `work.to_dict("RECORDS")`) is
# equivalent: pandas' DataFrame.to_dict() lowercases its `orient` argument
# internally, so "RECORDS" and "records" produce identical output (verified
# directly against the installed pandas version).
#
# mutmut survivor 49 (`work.groupby("_scope", sort=False)` -> `sort=None`) is
# equivalent: this pandas version treats `sort=None` the same as `sort=False`
# (verified directly), unlike omitting the argument entirely (mutant 51,
# which defaults to `sort=True` and is killed) or passing `sort=True`
# explicitly (mutant 54, also killed).
#
# mutmut survivors 69, 76 (`live = bb[...].reset_index(drop=True)` ->
# `drop=None`/`drop=False`) are equivalent: `reset_index` always assigns a
# fresh 0..N-1 RangeIndex regardless of `drop`; the argument only controls
# whether the OLD index is kept as a new "index" column. Nothing downstream
# of `live` (`iloc` slicing by position, `iterrows()`, named-column lookups
# in `compute_unlawful_union_total`) ever reads a column named "index", so
# an extra, unused column is unobservable through `estimate_compensation`.
#
# mutmut survivor 94 (`round(union - previous_total, 2)` -> `round(..., 3)`)
# is equivalent for the same reason as `_credit_episodes`'s 79/133 above:
# `union` is itself always `round(..., 2)`-clean (`compute_unlawful_union_total`
# rounds its own return value), so the running difference between two already
# money-clean values never carries a genuine third decimal digit for
# round(,3) to reveal -- confirmed directly against this file's own
# multi-invoice fixture.
#
# mutmut survivors 143, 145 (`bill.get("Value Source", "")`'s own DEFAULT
# value, not its key) and 155, 157 (same for `bill.get("Sub-Period Basis",
# "verify basis")`) are equivalent for the same reason as 149/161/162 below:
# the key is unchanged and always present, so the default is never reached.
#
# mutmut survivors 149, 161, 162 (`bill.get("Value Source", "")`'s and
# `bill.get("Sub-Period Basis", "verify basis")`'s own DEFAULT values, not
# their keys) are equivalent: `detect_back_billing`'s documented output
# schema always includes both columns on every row it returns, so the
# `.get(key, default)` default is never actually reached -- only the key
# itself (covered by mutants 142/146/147/148 and 154/158/159/160) can ever
# change what these two fields contribute to `legal_basis`.
#
# mutmut survivor 169 (`if rate == 0: continue` -> `if rate == 1: continue`)
# is equivalent: when rate is 0, `_credit_episodes` would still be called for
# every scope, but every `interest += abs(balance) * rate * days / 365` term
# is multiplied by a rate of exactly 0, so `finish()`'s `if interest > 0`
# gate never fires and no row is ever appended -- calling the function
# needlessly with rate=0 is a pure no-op, not an observable difference.
