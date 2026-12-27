"""Branch coverage for edf_bill_fetcher.processors.analysis.

Targets the lines not exercised by tests/test_analysis.py: dispute-flag
warning branches, ESTIMATED RUN terminal append, BALANCE REDUCTION,
RECONCILIATION MISMATCH guard paths, payment-period-charge fallback,
tariff empty-after-dropna, and the disclosed/reversal/reading helpers.
"""

import warnings

import pandas as pd
import pytest

from edf_bill_fetcher.processors.analysis import (
    _analyze_tariff_impact,
    _detect_payment_patterns,
    _disclosed_label,
    _reading_type_to_aem,
    _reversal_match,
    compute_dispute_flags,
)
from edf_bill_fetcher.processors.preparation import analysis_frame


def _bill(**overrides):
    return {
        "Account": "000123",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Entry Type": "New Bill",
        "Date": "02/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Period Charge (£)": 100,
        **overrides,
    }


def _df(rows, extra_cols=None):
    """Build a sorted dispute-flag DataFrame from (date, amount, reading) rows."""
    df = pd.DataFrame(
        {
            "Date": [r[0] for r in rows],
            "Entry Type": "New Bill",
            "Amount Kind": "Balance",
            "_dt": pd.to_datetime([r[0] for r in rows]),
            "Amount (£)": [r[1] for r in rows],
            "Reading": [r[2] if len(r) > 2 else "Actual" for r in rows],
        }
    )
    if extra_cols:
        for col, values in extra_cols.items():
            df[col] = values
    return df


class TestInvalidDisputeEvidence:
    """Malformed observations cannot create invented findings."""

    @pytest.mark.parametrize("amount", ["bad", float("inf"), "1e400"])
    def test_invalid_balance_warns_and_does_not_create_a_delta(self, amount):
        df = _df([("2024-01-01", 100.0), ("2024-02-01", amount)])
        with pytest.warns(UserWarning, match="invalid amount"):
            flags, counts = compute_dispute_flags(df)
        assert flags == []
        assert counts == {"HIGH": 0, "MEDIUM": 0, "INFO": 0}

    def test_invalid_source_date_is_retained_but_unavailable_for_dated_findings(self):
        from edf_bill_fetcher.processors.preparation import analysis_frame

        df = _df([("2024-01-01", 100.0), ("2024-02-01", 200.0)])
        df.loc[1, "Date"] = "garbage"
        with pytest.warns(UserWarning, match="unparseable dates"):
            prepared = analysis_frame(df)
        assert len(prepared) == 2
        flags, counts = compute_dispute_flags(prepared)
        assert flags == []
        assert counts == {"HIGH": 0, "MEDIUM": 0, "INFO": 0}


class TestEstimatedRunBranches:
    """ESTIMATED RUN — mid-loop flush and ongoing terminal append."""

    def test_estimated_run_flush_on_interrupt(self):
        # 3 estimated, then Actual → mid-loop flush at line 108-109
        df = _df(
            [
                ("2024-01-01", 100.0, "Estimated"),
                ("2024-02-01", 200.0, "Estimated"),
                ("2024-03-01", 300.0, "Estimated"),
                ("2024-04-01", 400.0, "Actual"),
            ]
        )
        flags, counts = compute_dispute_flags(df)
        est = [f for f in flags if f[0] == "ESTIMATED RUN"]
        assert len(est) == 1
        assert "consecutive estimated readings from" in est[0][3]
        assert counts["HIGH"] >= 1

    def test_estimated_run_ongoing_terminal_append(self):
        # Run continues to the end → terminal append at line 120-121 "(ongoing)"
        df = _df(
            [
                ("2024-01-01", 100.0, "Estimated"),
                ("2024-02-01", 200.0, "Estimated"),
                ("2024-03-01", 300.0, "Estimated"),
                ("2024-04-01", 400.0, "Estimated"),
            ]
        )
        flags, _ = compute_dispute_flags(df)
        est = [f for f in flags if f[0] == "ESTIMATED RUN"]
        assert len(est) == 1
        assert "(ongoing)" in est[0][3]

    def test_estimated_run_too_short_no_flag(self):
        df = _df(
            [
                ("2024-01-01", 100.0, "Estimated"),
                ("2024-02-01", 200.0, "Estimated"),
                ("2024-03-01", 300.0, "Actual"),
            ]
        )
        flags, _ = compute_dispute_flags(df)
        assert all(f[0] != "ESTIMATED RUN" for f in flags)


class TestBalanceReductionAndReconciliation:
    """BALANCE REDUCTION flag and RECONCILIATION MISMATCH paths."""

    def test_balance_reduction_flag(self):
        df = _df([("2024-01-01", 1000.0), ("2024-02-01", 100.0)])
        flags, counts = compute_dispute_flags(df)
        br = [f for f in flags if f[0] == "BALANCE REDUCTION"]
        assert len(br) == 1
        assert br[0][4] == "INFO"
        assert counts["INFO"] == 1

    def test_large_jump_stores_delta_as_amount(self):
        """C-6: LARGE JUMP's amount field must be the jump delta, not the balance."""
        df = _df([("2024-01-01", 100.0), ("2024-02-01", 600.0)])
        flags, _ = compute_dispute_flags(df)
        lj = [f for f in flags if f[0] == "LARGE JUMP"]
        assert len(lj) == 1
        assert lj[0][2] == pytest.approx(500.0)  # 600 - 100, positive jump

    def test_balance_reduction_stores_delta_as_amount(self):
        """C-6: BALANCE REDUCTION's amount field must be the reduction size."""
        df = _df([("2024-01-01", 1000.0), ("2024-02-01", 300.0)])
        flags, _ = compute_dispute_flags(df)
        br = [f for f in flags if f[0] == "BALANCE REDUCTION"]
        assert len(br) == 1
        assert br[0][2] == pytest.approx(700.0)  # 1000 - 300, positive reduction

    def test_reconciliation_amount_is_unexplained_movement(self):
        """A £400 movement with £100 recorded charges leaves £300 unexplained."""
        df = _df(
            [("2024-01-01", 100.0), ("2024-02-01", 500.0)],
            extra_cols={
                "Entry Type": ["Ongoing Balance", "New Bill"],
                "Period Charge (£)": [None, 100.0],
            },
        )
        flags, _ = compute_dispute_flags(df)
        rm = [f for f in flags if f[0] == "RECONCILIATION MISMATCH"]
        assert len(rm) == 1
        assert rm[0][2] == pytest.approx(300.0)  # (500 - 100) - 100 recorded charges

    def test_reconciliation_mismatch_flagged(self):
        df = _df(
            [("2024-01-01", 100.0), ("2024-02-01", 500.0)],
            extra_cols={
                "Entry Type": ["Ongoing Balance", "New Bill"],
                "Period Charge (£)": [None, 100.0],  # balance delta 400 vs 100 → mismatch
            },
        )
        flags, counts = compute_dispute_flags(df)
        rm = [f for f in flags if f[0] == "RECONCILIATION MISMATCH"]
        assert len(rm) == 1
        assert rm[0][4] == "INFO"  # An incomplete ledger does not establish a billing error.
        assert counts["HIGH"] == 1  # LARGE JUMP (100→500)
        assert counts["INFO"] == 1  # Unexplained movement needs review.

    def test_reconciliation_within_threshold_no_flag(self):
        df = _df(
            [("2024-01-01", 100.0), ("2024-02-01", 160.0)],
            extra_cols={
                "Entry Type": ["Ongoing Balance", "New Bill"],
                "Period Charge (£)": [None, 60.0],  # delta 60 == pc 60 → no mismatch
            },
        )
        flags, _ = compute_dispute_flags(df)
        assert all(f[0] != "RECONCILIATION MISMATCH" for f in flags)

    def test_reconciliation_pc_parse_skip(self):
        # Period Charge non-numeric → inner try/except continue (lines 187-188)
        df = _df(
            [("2024-01-01", 100.0), ("2024-02-01", 200.0)],
            extra_cols={
                "Entry Type": ["Ongoing Balance", "New Bill"],
                "Period Charge (£)": [None, "N/A"],
            },
        )
        flags, _ = compute_dispute_flags(df)
        assert all(f[0] != "RECONCILIATION MISMATCH" for f in flags)


class TestPaymentPatternFallback:
    """_detect_payment_patterns — Period Charge fallback branch (line 246-248)."""

    def test_no_period_charge_column_fallback_to_amount(self):
        df = pd.DataFrame(
            {
                "Date": pd.to_datetime(["2024-01-01", "2024-02-01", "2024-03-01"]),
                "Amount (£)": [-200.0, -200.0, -210.0],
                "Entry Type": ["Payment", "Payment", "Payment"],
            }
        )
        result = _detect_payment_patterns(df)
        assert result["count"] == 3
        assert result["total_paid"] == pytest.approx(610.0)

    def test_period_charge_column_preferred(self):
        df = pd.DataFrame(
            {
                "Date": pd.to_datetime(["2024-01-01", "2024-02-01"]),
                "Amount (£)": [-500.0, -600.0],  # running balances — large
                "Period Charge (£)": [50.0, 60.0],  # actual payments
                "Entry Type": ["Payment", "Payment"],
            }
        )
        result = _detect_payment_patterns(df)
        assert result["total_paid"] == pytest.approx(110.0)


class TestTariffImpactEmptyPaths:
    """_analyze_tariff_impact — empty-after-dropna branch (line 280)."""

    def test_all_non_numeric_unit_rates_returns_empty(self):
        df = pd.DataFrame(
            {
                "Tariff": ["T1", "T2"],
                "Unit Rate (p/kWh)": ["N/A", "unknown"],
                "Period Charge (£)": [10.0, 20.0],
                "Date": pd.to_datetime(["2024-01-01", "2024-02-01"]),
            }
        )
        assert _analyze_tariff_impact(df) == {}

    def test_missing_tariff_column_returns_empty(self):
        df = pd.DataFrame({"Date": pd.to_datetime(["2024-01-01"])})
        assert _analyze_tariff_impact(df) == {}


class TestDisclosedLabel:
    """_disclosed_label — all four branch combinations (lines 394-400)."""

    def test_admitted_and_overlaps(self):
        assert _disclosed_label(True, True) == "Admitted + overlap"

    def test_admitted_only(self):
        assert _disclosed_label(True, False) == "Admitted phrase"

    def test_overlaps_only(self):
        assert _disclosed_label(False, True) == "Period overlap"

    def test_neither(self):
        assert _disclosed_label(False, False) == ""


class TestReversalMatch:
    """_reversal_match — guard, amount, and overlap branches (lines 417-440)."""

    def test_none_or_empty_evidence(self):
        assert (
            _reversal_match(
                None, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is False
        )
        empty = pd.DataFrame()
        assert (
            _reversal_match(
                empty, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is False
        )

    def test_missing_entry_type_column(self):
        df = pd.DataFrame({"Amount (£)": [100.0]})
        assert (
            _reversal_match(
                df, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is False
        )

    def test_unparseable_killed_amount(self):
        df = pd.DataFrame({"Entry Type": ["Credit"], "Amount (£)": [100.0]})
        assert (
            _reversal_match(
                df,
                "INV-1",
                "oops",  # type: ignore[arg-type]  # deliberate: exercise the ValueError path
                pd.Timestamp("2024-01-01"),
                pd.Timestamp("2024-02-01"),
            )
            is False
        )

    def test_row_amount_parse_error_skipped(self):
        df = pd.DataFrame({"Entry Type": ["Credit"], "Amount (£)": ["bad"]})
        assert (
            _reversal_match(
                df, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is False
        )

    def test_amount_within_50p_matches(self):
        df = pd.DataFrame({"Entry Type": ["Credit"], "Amount (£)": [100.20]})
        assert (
            _reversal_match(
                df, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is True
        )

    def test_amount_outside_50p_no_match(self):
        df = pd.DataFrame({"Entry Type": ["Credit"], "Amount (£)": [200.0]})
        assert (
            _reversal_match(
                df, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is False
        )

    def test_unparseable_period_accepts_on_amount(self):
        df = pd.DataFrame(
            {
                "Entry Type": ["Credit"],
                "Amount (£)": [100.0],
                "Period From": ["garbage"],
                "Period To": [None],
            }
        )
        assert (
            _reversal_match(
                df, "INV-1", 100.0, pd.Timestamp("2024-01-01"), pd.Timestamp("2024-02-01")
            )
            is True
        )

    def test_overlap_ge_30_days_matches(self):
        df = pd.DataFrame(
            {
                "Entry Type": ["Credit"],
                "Amount (£)": [100.0],
                "Period From": ["2024-01-01"],
                "Period To": ["2024-02-15"],
            }
        )
        killed_pf = pd.Timestamp("2024-01-01")
        killed_pt = pd.Timestamp("2024-02-01")
        assert _reversal_match(df, "INV-1", 100.0, killed_pf, killed_pt) is True

    def test_overlap_below_30_days_no_match(self):
        df = pd.DataFrame(
            {
                "Entry Type": ["Credit"],
                "Amount (£)": [100.0],
                "Period From": ["2024-01-20"],
                "Period To": ["2024-02-01"],
            }
        )
        killed_pf = pd.Timestamp("2024-01-01")
        killed_pt = pd.Timestamp("2024-02-01")
        assert _reversal_match(df, "INV-1", 100.0, killed_pf, killed_pt) is False


class TestReadingTypeToAem:
    """_reading_type_to_aem — all four mappings (lines 445-451)."""

    def test_mappings(self):
        assert _reading_type_to_aem("Actual") == "A"
        assert _reading_type_to_aem("Estimated") == "E"
        assert _reading_type_to_aem("Smart") == "A"
        assert _reading_type_to_aem("Unknown") == "U"


# mutmut survivors 18, 29 (dropping `errors="coerce"` from analysis_frame's
# own `pd.to_numeric` calls on "Period Charge (£)" and "Balance (£)") are
# equivalent: both columns are always the output of normalize_frame, which
# runs every value through money()/number() first, so by the time
# analysis_frame sees them they are already a clean float or None -- never
# a raw string that would need coercion. pd.to_numeric on an
# already-numeric/None column produces an identical result whether or not
# errors="coerce" is given (confirmed empirically).
#
# mutmut survivors 73, 76 (the warnings.warn category argument changed to
# `None`, or its line deleted outright) are equivalent: `warnings.warn`
# treats an explicit `None` category the same as an omitted one, defaulting
# to UserWarning either way (confirmed empirically), so the warning's
# category is unchanged.
#
# mutmut survivor 97 (`sort_values(kind="stable")` -> `kind="STABLE"`) is
# equivalent: numpy's argsort resolves the `kind` string case-insensitively
# by its first letter (confirmed empirically -- "STABLE", "Stable" and even
# bare "S" all select the same stable algorithm as "stable"), so the sort's
# actual behaviour, including tie-breaking, is unchanged.
class TestAnalysisFrameFiltering:
    """analysis_frame -- the analysis_min threshold, the unparseable-date
    warning guard, the 365-day late exemption, and the stable, index-dropping
    sort of the returned frame."""

    def test_default_minimum_is_zero_without_a_config(self):
        df = pd.DataFrame([_bill(**{"Period Charge (£)": 0})])
        prepared = analysis_frame(df)
        assert len(prepared) == 1

    def test_a_non_bill_row_with_an_unparseable_date_never_warns(self):
        df = pd.DataFrame([_bill(**{"Entry Type": "Payment", "Date": "garbage"})])
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            analysis_frame(df)

    def test_a_bill_with_a_merely_missing_date_does_not_warn(self):
        df = pd.DataFrame([_bill(**{"Date": "N/A"})])
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            analysis_frame(df)

    def test_a_bill_with_a_merely_missing_period_from_does_not_warn(self):
        df = pd.DataFrame([_bill(**{"Period From": "N/A"})])
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            analysis_frame(df)

    def test_exactly_365_days_after_the_period_start_is_not_yet_late(self):
        df = pd.DataFrame(
            [_bill(**{"Date": "31/12/2024", "Period Charge (£)": 0})]
        )
        prepared = analysis_frame(df, {"analysis_min": 500})
        assert len(prepared) == 0

    def test_366_days_after_the_period_start_is_late(self):
        df = pd.DataFrame(
            [_bill(**{"Date": "01/01/2025", "Period Charge (£)": 0})]
        )
        prepared = analysis_frame(df, {"analysis_min": 500})
        assert len(prepared) == 1

    def test_a_charge_exactly_at_the_minimum_is_kept(self):
        df = pd.DataFrame([_bill(**{"Period Charge (£)": 500})])
        prepared = analysis_frame(df, {"analysis_min": 500})
        assert len(prepared) == 1

    def test_ongoing_balance_entries_are_subject_to_the_analysis_minimum(self):
        df = pd.DataFrame([_bill(**{"Entry Type": "Ongoing Balance", "Period Charge (£)": 10})])
        prepared = analysis_frame(df, {"analysis_min": 500})
        assert len(prepared) == 0

    def test_unparseable_date_warning_is_attributed_to_the_immediate_caller(self):
        df = pd.DataFrame([_bill(**{"Date": "garbage"})])
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            analysis_frame(df)
        assert len(caught) == 1
        assert caught[0].filename == __file__

    def test_the_returned_frame_never_exposes_a_raw_index_column(self):
        df = pd.DataFrame([_bill(), _bill(**{"Invoice #": "INV-2"})])
        prepared = analysis_frame(df)
        assert "index" not in prepared.columns

    def test_rows_sharing_a_date_keep_their_original_relative_order(self):
        rows = [_bill(**{"Invoice #": f"INV-{i}"}) for i in range(20)]
        prepared = analysis_frame(pd.DataFrame(rows))
        assert prepared["Invoice #"].tolist() == [f"INV-{i}" for i in range(20)]
