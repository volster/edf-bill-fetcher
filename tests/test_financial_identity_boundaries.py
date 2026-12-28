"""Uncertain identities and contradictory originals must never erase financial evidence."""

import copy
from decimal import Decimal

import pandas as pd
import pytest

from edf_bill_fetcher.helpers.identity import account_key
from edf_bill_fetcher.processors.compensation import estimate_compensation
from edf_bill_fetcher.processors.ledger_context import fuel_key, resolve_ledger_context
from edf_bill_fetcher.processors.posting_identity import link_posting_sequences
from edf_bill_fetcher.processors.preparation import (
    _link_account_history_formats,
    _link_statement_observations,
    _same_event,
    balance_frame,
    identity,
    money,
    monthly_balance_frame,
    normalize_record,
    number,
    prepare_evidence,
    scope,
)
from edf_bill_fetcher.processors.rebilling_ledger import (
    build_ledger,
    component_facts,
    components,
    validate_schedule,
)
from edf_bill_fetcher.processors.rebilling_ledger import money as ledger_money
from edf_bill_fetcher.processors.revisions import build_revisions
from tests.test_claim_reconciliation import evidence
from tests.test_rebilling_ledger import position


def bill(**changes):
    return {
        "Account": "A-EXAMPLE",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Invoice #": "INV-1",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Entry Type": "New Bill",
        "Period Charge (£)": 100,
        "Transaction Amount (£)": 100,
        "Balance (£)": 150,
        "Source": "Local PDF Folder",
        "Source ID": "original",
        **changes,
    }


@pytest.mark.parametrize("convert", [money, ledger_money])
def test_unrepresentable_money_is_unavailable_instead_of_zero(convert):
    assert convert(Decimal("1e100")) is None


@pytest.mark.parametrize("label", ["na", "not applicable"])
def test_non_fuel_labels_do_not_create_a_ledger(label):
    assert fuel_key(label) == ""


def test_chained_account_aliases_remain_unmerged_and_originals_unchanged():
    records = [bill(Account=value) for value in ("111", "222", "333")]
    sources = [
        {"SAP Account Number": "111", "Kraken ID": "222", "Source ID": "header-1"},
        {"SAP Account Number": "222", "Kraken ID": "333", "Source ID": "header-2"},
    ]
    before = copy.deepcopy((records, sources))
    resolved, _ = resolve_ledger_context(records, sources)
    assert len({scope(row)[0] for row in resolved}) == 3
    assert (records, sources) == before


def test_a_single_sap_kraken_alias_pair_merges_accounts():
    records = [bill(Account="111"), bill(Account="222")]
    sources = [{"SAP Account Number": "111", "Kraken ID": "222", "Source ID": "header-1"}]
    resolved, _ = resolve_ledger_context(records, sources)
    assert len({scope(row)[0] for row in resolved}) == 1


def test_alias_without_any_origin_evidence_does_not_merge():
    records = [bill(Account="111"), bill(Account="222")]
    sources = [{"SAP Account Number": "111", "Kraken ID": "222"}]
    resolved, _ = resolve_ledger_context(records, sources)
    assert len({scope(row)[0] for row in resolved}) == 2


def test_alias_evidence_falls_back_to_source_file_when_source_id_is_absent():
    records = [bill(Account="111"), bill(Account="222")]
    sources = [{"SAP Account Number": "111", "Kraken ID": "222", "Source File": "import.csv"}]
    resolved, _ = resolve_ledger_context(records, sources)
    assert len({scope(row)[0] for row in resolved}) == 1
    basis_notes = [row.get("Ledger Identity Basis", "") for row in resolved]
    assert any("import.csv" in note for note in basis_notes)


def test_account_falls_back_to_sap_account_number_when_account_is_missing():
    records = [bill(Account="")]
    records[0]["SAP Account Number"] = "999"
    resolved, _ = resolve_ledger_context(records, [])
    assert resolved[0]["Ledger Account"] == account_key("999")


def test_resolve_ledger_context_clears_a_stale_identity_basis_note_when_no_longer_needed():
    record = bill(Account="111")
    record["Ledger Identity Basis"] = "stale note from a previous mismatch"
    resolved, _ = resolve_ledger_context([record], [])
    assert "Ledger Identity Basis" not in resolved[0]


def test_resolve_ledger_context_marks_inferred_fuel_as_analytical_only():
    records = [
        bill(Account="111", Fuel="Electricity"),
        bill(Account="111", Fuel=""),
    ]
    resolved, _ = resolve_ledger_context(records, [])
    basis = [row.get("Ledger Identity Basis") for row in resolved]
    assert basis[0] is None
    assert basis[1] is not None
    assert "Alias sources:" not in basis[1]
    assert resolved[1]["Ledger Fuel"] == resolved[0]["Ledger Fuel"]


def test_fuel_falls_back_to_fuel_type_when_fuel_is_blank():
    record = bill(Account="111", Fuel="")
    record["Fuel Type"] = "Gas"
    resolved, _ = resolve_ledger_context([record], [])
    assert resolved[0]["Ledger Fuel"] == fuel_key("Gas")


def test_two_legacy_accounts_aliasing_to_the_same_modern_account_do_not_merge():
    records = [bill(Account="111"), bill(Account="222"), bill(Account="999")]
    sources = [
        {"SAP Account Number": "111", "Kraken ID": "999", "Source ID": "header-1"},
        {"SAP Account Number": "222", "Kraken ID": "999", "Source ID": "header-2"},
    ]
    resolved, _ = resolve_ledger_context(records, sources)
    assert len({scope(row)[0] for row in resolved}) == 3


@pytest.mark.parametrize("ids", ['["first", "second"]', "unreadable JSON"])
def test_saved_source_id_strings_preserve_only_valid_lists(ids):
    original = bill(**{"Source IDs": ids})
    row = normalize_record(original)
    assert row["Source IDs"] == (["first", "second"] if ids.startswith("[") else [])
    assert original["Source IDs"] == ids


def test_invalid_posting_date_cannot_create_a_shared_payment_identity():
    rows = [bill(**{"Date": "unreadable", "Entry Type": "Payment", "Transaction Amount (£)": -100})]
    link_posting_sequences(rows)
    assert "Reconciled Event ID" not in rows[0]


class TestLinkPostingSequences:
    # Two real mutmut survivors for link_posting_sequences are not covered
    # here: the `continue` -> `break` mutations in the per-ledger-group and
    # per-key loops over `by_ledger.values()` / `keys` (mutants that skip a
    # *later* group/key once an earlier one is flagged "insufficient" or
    # "repeated"). Distinguishing them needs two groups/keys in the same
    # `common = left.keys() & right.keys()` set, and CPython's set iteration
    # order for those tuple keys is hash-seed-dependent (this project does
    # not pin PYTHONHASHSEED) -- so any test for them would pass or fail by
    # chance depending on which key happens to be visited first, rather than
    # on the code under test. Chasing them would add flakiness, not coverage.

    @staticmethod
    def payment(**overrides):
        return bill(**{"Entry Type": "Payment", "Transaction Amount (£)": -100, **overrides})

    @staticmethod
    def statement(**overrides):
        return TestLinkPostingSequences.payment(
            **{
                "Source": "Statement Reconciliation",
                "Source ID": "stmt-main",
                "Document Role": "Historical account statement",
                **overrides,
            }
        )

    @staticmethod
    def history(**overrides):
        return TestLinkPostingSequences.payment(
            **{"Source": "HTM Account History", "Source ID": "hist-main", **overrides}
        )

    def test_a_stale_review_note_is_cleared_from_an_unrelated_row(self):
        row = bill(**{"Entry Type": "New Bill", "Transaction Identity Review": "stale note"})
        link_posting_sequences([row])
        assert "Transaction Identity Review" not in row

    def test_a_non_payment_row_before_a_match_does_not_block_it(self):
        rows = [
            bill(**{"Entry Type": "New Bill"}),
            self.statement(**{"Date": "01/01/2024"}),
            self.history(**{"Date": "01/01/2024"}),
        ]
        link_posting_sequences(rows)
        assert rows[1]["Transaction Identity Review"]
        assert rows[2]["Transaction Identity Review"]

    def test_a_missing_amount_before_a_match_does_not_block_it(self):
        rows = [
            self.payment(**{"Transaction Amount (£)": None}),
            self.statement(**{"Date": "01/01/2024"}),
            self.history(**{"Date": "01/01/2024"}),
        ]
        link_posting_sequences(rows)
        assert rows[1]["Transaction Identity Review"]
        assert rows[2]["Transaction Identity Review"]

    def test_an_unparseable_date_before_a_match_does_not_block_it(self):
        rows = [
            self.payment(**{"Date": "unreadable"}),
            self.statement(**{"Date": "01/01/2024"}),
            self.history(**{"Date": "01/01/2024"}),
        ]
        link_posting_sequences(rows)
        assert rows[1]["Transaction Identity Review"]
        assert rows[2]["Transaction Identity Review"]

    def test_a_blank_source_id_before_a_match_does_not_block_it(self):
        rows = [
            self.payment(**{"Source ID": ""}),
            self.statement(**{"Date": "01/01/2024"}),
            self.history(**{"Date": "01/01/2024"}),
        ]
        link_posting_sequences(rows)
        assert rows[1]["Transaction Identity Review"]
        assert rows[2]["Transaction Identity Review"]

    def test_a_blank_account_posting_is_never_matched(self):
        rows = [
            self.statement(**{"Account": "", "Date": "01/01/2024"}),
            self.history(**{"Account": "", "Date": "01/01/2024"}),
        ]
        link_posting_sequences(rows)
        assert "Transaction Identity Review" not in rows[0]
        assert "Transaction Identity Review" not in rows[1]
        assert "Reconciled Event ID" not in rows[0]
        assert "Reconciled Event ID" not in rows[1]

    def test_unrelated_single_source_postings_are_never_cross_matched(self):
        rows = [
            self.statement(**{"Date": "01/01/2024", "Transaction Amount (£)": -50}),
            self.history(**{"Date": "01/02/2024", "Transaction Amount (£)": -75}),
        ]
        link_posting_sequences(rows)
        assert "Transaction Identity Review" not in rows[0]
        assert "Transaction Identity Review" not in rows[1]

    def test_a_prior_reconciled_event_id_is_reused_as_the_minimum_and_propagated(self):
        stmt1 = self.statement(**{"Date": "01/01/2024", "Reconciled Event ID": "old-b"})
        hist1 = self.history(**{"Date": "01/01/2024", "Reconciled Event ID": "old-a"})
        stmt2 = self.statement(**{"Date": "01/02/2024"})
        hist2 = self.history(**{"Date": "01/02/2024"})
        stale_row = bill(**{"Entry Type": "New Bill", "Reconciled Event ID": "old-b"})
        unrelated_row = bill(**{"Entry Type": "New Bill", "Reconciled Event ID": "zzz-unrelated"})
        rows = [stmt1, hist1, stmt2, hist2, stale_row, unrelated_row]
        link_posting_sequences(rows)
        assert stmt1["Reconciled Event ID"] == "old-a"
        assert hist1["Reconciled Event ID"] == "old-a"
        assert stale_row["Reconciled Event ID"] == "old-a"
        assert unrelated_row["Reconciled Event ID"] == "zzz-unrelated"
        assert stmt1["Transaction Identity Basis"]
        assert hist1["Transaction Identity Basis"]
        assert stmt2["Reconciled Event ID"] == hist2["Reconciled Event ID"]
        assert stmt2["Reconciled Event ID"] != "old-a"


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("Period From", "02/01/2024"),
        ("Period To", "30/01/2024"),
        ("Period Charge (£)", 101),
        ("Balance (£)", 151),
    ],
)
def test_contradictory_copies_with_same_invoice_number_remain_visible(field, value):
    prepared = prepare_evidence([bill(), bill(**{field: value, "Source ID": "other"})])
    assert len(prepared.records) == 2
    assert prepared.duplicates == []


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("Source", "HTM Account History"),
        ("Entry Type", "Payment"),
        ("Account", "OTHER"),
        ("Invoice #", ""),
        ("Date", "unreadable"),
        ("Date", "01/05/2024"),
        ("Meter", "OTHER-METER"),
        ("Fuel", "Gas"),
        ("Register", "OTHER-REGISTER"),
        ("Period To", "30/01/2024"),
        ("Transaction Amount (£)", 101),
    ],
)
def test_history_line_requires_a_compatible_dated_original(field, value):
    original = bill(**{field: value})
    historical = bill(
        **{
            "Entry Type": "Charge",
            "Source": "Statement Reconciliation",
            "Source ID": "statement",
            "Document Role": "Historical account statement",
            "Date": "N/A",
            "Document Date": "01/04/2024",
        }
    )
    prepared = prepare_evidence([original, historical], {"use_dedup": False})
    row = next(row for row in prepared.records if row["Source ID"] == "statement")
    assert "Original Invoice #" not in row
    assert "Reconciled Event ID" not in row


def test_history_charge_line_links_to_its_matching_original():
    """An HTM-sourced New Bill history line is treated as a 'Charge' and,
    when every matching field agrees with a qualifying original, is linked
    to it: both rows share the resulting Reconciled Event ID."""
    original = normalize_record(bill())
    historical = normalize_record(
        bill(
            **{
                "Source": "HTM Account History",
                "Source ID": "statement-1",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    rows = [original, historical]
    _link_statement_observations(rows)
    assert historical["Original Invoice #"] == original["Invoice #"]
    assert historical["First Billed Date"] == original["Date"]
    assert historical["Date"] == original["Date"]
    assert historical["Billing Date Status"] == "Corroborated by original invoice"
    assert historical["Reconciled Event ID"]
    assert historical["Reconciled Event ID"] == original["Reconciled Event ID"]
    assert "Reconciliation Review" not in historical


def test_history_credit_line_links_when_its_own_date_matches():
    """A history line for a Credit (not the HTM 'Charge' ternary) links to
    its original once every field, including the credit's own exact date,
    agrees -- the extra date check that only applies to Credit kind."""
    original = normalize_record(bill(**{"Entry Type": "Credit", "Transaction Amount (£)": -100}))
    historical = normalize_record(
        bill(
            **{
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Source": "Statement Reconciliation",
                "Source ID": "statement-3",
                "Document Role": "Historical account statement",
                "Date": "01/02/2024",
                "Document Date": "01/04/2024",
            }
        )
    )
    rows = [original, historical]
    _link_statement_observations(rows)
    assert historical["Original Invoice #"] == original["Invoice #"]
    assert historical["Billing Date Status"] == "Corroborated by original invoice"
    assert historical["Reconciled Event ID"] == original["Reconciled Event ID"]


def test_htm_sourced_credit_line_keeps_its_own_entry_type_not_charge():
    """The 'Charge' reclassification only applies to an HTM-sourced New
    Bill; an HTM-sourced Credit keeps its own Entry Type and must still be
    matched against a Credit original, not a New Bill one."""
    original = normalize_record(bill(**{"Entry Type": "Credit", "Transaction Amount (£)": -100}))
    historical = normalize_record(
        bill(
            **{
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Source": "HTM Account History",
                "Source ID": "statement-4",
                "Document Role": "Historical account statement",
                "Date": "01/02/2024",
                "Document Date": "01/04/2024",
            }
        )
    )
    rows = [original, historical]
    _link_statement_observations(rows)
    assert historical["Original Invoice #"] == original["Invoice #"]
    assert historical["Billing Date Status"] == "Corroborated by original invoice"


def test_stale_corroborated_status_is_cleared_before_relinking():
    """Every run revalidates from scratch: a previously corroborated link
    (from a stale review or reload) is cleared up front, not trusted,
    before any fresh matching is attempted."""
    row = normalize_record(
        bill(
            **{
                "Billing Date Status": "Corroborated by original invoice",
                "Original Invoice #": "OLD-INV",
                "Reconciled Event ID": "old-token",
            }
        )
    )
    rows = [row]
    _link_statement_observations(rows)
    assert "Reconciled Event ID" not in row
    assert "Original Invoice #" not in row
    assert row["First Billed Date"] == "N/A"
    assert row["Date"] == "N/A"
    assert row["Billing Date Status"] == "Unknown: original relationship requires revalidation"


def test_history_credit_requires_its_own_matching_date():
    original = bill(**{"Entry Type": "Credit", "Transaction Amount (£)": -100})
    historical = {
        **original,
        "Source ID": "statement",
        "Source": "Statement Reconciliation",
        "Document Role": "Historical account statement",
        "Date": "02/02/2024",
    }
    prepared = prepare_evidence([original, historical], {"use_dedup": False})
    assert all("Original Invoice #" not in row for row in prepared.records)
    assert len(prepared.records) == 2


def test_a_stale_original_invoice_number_absent_originally_is_popped_safely():
    """The revalidation reset must tolerate a row that never had an
    Original Invoice # in the first place (not just one that did)."""
    row = normalize_record(bill(**{"Billing Date Status": "Corroborated by original invoice"}))
    assert "Original Invoice #" not in row
    _link_statement_observations([row])
    assert row["Billing Date Status"] == "Unknown: original relationship requires revalidation"


def test_a_skipped_or_ambiguous_row_never_blocks_a_later_rows_own_linking():
    """Every early exit inside the per-row loop (an unsupported kind, a
    blank account/period, or a resolved ambiguity) must `continue` to the
    next row, never abandon the rest of the batch."""
    bad_kind_row = normalize_record(
        bill(**{"Entry Type": "Payment", "Document Role": "Historical account statement"})
    )
    blank_account_row = normalize_record(
        bill(
            **{
                "Account": "",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
            }
        )
    )
    dup1 = normalize_record(
        bill(
            **{
                "Account": "ACC-DUP",
                "Source": "HTM Account History",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Source ID": "SRC-DUP",
                "Date": "N/A",
                "Document Date": "01/08/2024",
            }
        )
    )
    dup2 = copy.deepcopy(dup1)
    final_row = normalize_record(
        bill(
            **{
                "Account": "ACC-FINAL",
                "Source": "HTM Account History",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Source ID": "SRC-FINAL",
                "Date": "N/A",
                "Document Date": "01/08/2024",
            }
        )
    )
    final_original = normalize_record(bill(**{"Account": "ACC-FINAL"}))
    rows = [bad_kind_row, blank_account_row, dup1, dup2, final_row, final_original]
    _link_statement_observations(rows)
    assert final_row["Original Invoice #"] == final_original["Invoice #"]


def test_a_blank_account_with_valid_periods_still_skips_linking():
    """`not account or not all(periods)` must skip when EITHER is missing;
    a mutant that requires BOTH would let a blank-account duplicate pair
    reach the ambiguity check instead of being skipped outright."""
    row1 = normalize_record(
        bill(
            **{
                "Account": "",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
            }
        )
    )
    row2 = copy.deepcopy(row1)
    _link_statement_observations([row1, row2])
    assert "Reconciliation Review" not in row1
    assert "Reconciliation Review" not in row2


def test_a_blank_period_with_a_valid_account_still_skips_linking():
    row1 = normalize_record(
        bill(
            **{
                "Period From": "",
                "Period To": "",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
            }
        )
    )
    row2 = copy.deepcopy(row1)
    _link_statement_observations([row1, row2])
    assert "Reconciliation Review" not in row1
    assert "Reconciliation Review" not in row2


def test_two_genuinely_identical_historical_lines_are_flagged_ambiguous_and_neither_links():
    """Every clause of the same-line comprehension matters: weakening or
    inverting any one of them lets a duplicate pair stop matching itself,
    which would wrongly bypass the ambiguity check and let one of them
    link normally instead of neither linking."""
    dup1 = normalize_record(
        bill(
            **{
                "Account": "ACC-DUP2",
                "Source": "HTM Account History",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Source ID": "SRC-DUP2",
                "Period From": "01/05/2024",
                "Period To": "31/05/2024",
                "Transaction Amount (£)": 500,
                "Date": "N/A",
                "Document Date": "01/08/2024",
            }
        )
    )
    dup2 = copy.deepcopy(dup1)
    valid_original = normalize_record(
        bill(
            **{
                "Account": "ACC-DUP2",
                "Entry Type": "New Bill",
                "Invoice #": "INV-DUP2",
                "Date": "01/05/2024",
                "Period From": "01/05/2024",
                "Period To": "31/05/2024",
                "Transaction Amount (£)": 500,
            }
        )
    )
    rows = [dup1, dup2, valid_original]
    _link_statement_observations(rows)
    for dup in (dup1, dup2):
        assert (
            dup["Reconciliation Review"]
            == "Repeated identical statement lines; event identity needs review"
        )
        assert "Original Invoice #" not in dup
        assert "Reconciled Event ID" not in dup


def test_near_miss_historical_lines_are_not_wrongly_treated_as_the_same_line():
    """A row differing from the base in exactly one same-line clause must
    never be counted as a duplicate of it -- each near miss below breaks a
    different clause (document role, kind, scope, source identity) while
    matching on every other one, so the base row keeps linking normally."""
    base = normalize_record(
        bill(
            **{
                "Account": "ACC-NM",
                "Fuel": "Electricity",
                "Meter": "M-NM",
                "Register": "R-NM",
                "Source": "HTM Account History",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Source ID": "SRC-NM",
                "Period From": "01/06/2024",
                "Period To": "30/06/2024",
                "Transaction Amount (£)": 600,
                "Date": "N/A",
                "Document Date": "01/09/2024",
            }
        )
    )
    near_miss_role = copy.deepcopy(base)
    near_miss_role["Document Role"] = "Something else"
    near_miss_kind = copy.deepcopy(base)
    near_miss_kind["Entry Type"] = "Credit"
    near_miss_scope = copy.deepcopy(base)
    near_miss_scope["Meter"] = "M-OTHER"
    near_miss_identity = copy.deepcopy(base)
    near_miss_identity["Source ID"] = "SRC-OTHER"
    near_miss_fields = copy.deepcopy(base)
    near_miss_fields["Transaction Amount (£)"] = 999
    valid_original = normalize_record(
        bill(
            **{
                "Account": "ACC-NM",
                "Fuel": "Electricity",
                "Meter": "M-NM",
                "Register": "R-NM",
                "Entry Type": "New Bill",
                "Invoice #": "INV-NM",
                "Date": "01/06/2024",
                "Period From": "01/06/2024",
                "Period To": "30/06/2024",
                "Transaction Amount (£)": 600,
            }
        )
    )
    rows = [
        base,
        near_miss_role,
        near_miss_kind,
        near_miss_scope,
        near_miss_identity,
        near_miss_fields,
        valid_original,
    ]
    _link_statement_observations(rows)
    assert base["Original Invoice #"] == "INV-NM"
    assert "Reconciliation Review" not in base


def test_two_duplicates_identified_only_by_attachment_name_are_still_flagged_ambiguous():
    """When Source ID is blank, the same-line identity clause must fall
    back to Attachment Name -- on both sides of the comparison -- rather
    than silently treating the row as unidentified."""
    dup1 = normalize_record(
        bill(
            **{
                "Account": "ACC-DUP3",
                "Source": "HTM Account History",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Source ID": "",
                "Attachment Name": "ATT-DUP3.pdf",
                "Period From": "01/07/2024",
                "Period To": "31/07/2024",
                "Transaction Amount (£)": 700,
                "Date": "N/A",
                "Document Date": "01/09/2024",
            }
        )
    )
    dup2 = copy.deepcopy(dup1)
    valid_original = normalize_record(
        bill(
            **{
                "Account": "ACC-DUP3",
                "Entry Type": "New Bill",
                "Invoice #": "INV-DUP3",
                "Date": "01/07/2024",
                "Period From": "01/07/2024",
                "Period To": "31/07/2024",
                "Transaction Amount (£)": 700,
            }
        )
    )
    rows = [dup1, dup2, valid_original]
    _link_statement_observations(rows)
    for dup in (dup1, dup2):
        assert (
            dup["Reconciliation Review"]
            == "Repeated identical statement lines; event identity needs review"
        )
        assert "Original Invoice #" not in dup


def test_each_candidate_rejection_reason_still_lets_a_later_candidate_match():
    """Every `continue` in the candidate search loop must move on to the
    next candidate, never abandon the search before a later, genuinely
    matching original is reached."""
    row = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Fuel": "Electricity",
                "Meter": "M-CHAIN",
                "Register": "R-CHAIN",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Period From": "01/01/2024",
                "Period To": "31/01/2024",
                "Transaction Amount (£)": 100,
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    htm_reject = normalize_record(bill(**{"Source": "HTM Account History"}))
    entry_type_reject = normalize_record(bill(**{"Account": "ACC-CHAIN", "Entry Type": "Credit"}))
    scope_reject = normalize_record(bill(**{"Account": "ACC-OTHER", "Entry Type": "New Bill"}))
    invoice_reject = normalize_record(
        bill(**{"Account": "ACC-CHAIN", "Entry Type": "New Bill", "Invoice #": ""})
    )
    date_reject = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Entry Type": "New Bill",
                "Invoice #": "INV-DATE-REJECT",
                "Date": "05/04/2024",
            }
        )
    )
    meter_reject = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Entry Type": "New Bill",
                "Invoice #": "INV-METER-REJECT",
                "Date": "01/01/2024",
                "Meter": "M-OTHER",
            }
        )
    )
    period_reject = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Fuel": "Electricity",
                "Meter": "M-CHAIN",
                "Register": "R-CHAIN",
                "Entry Type": "New Bill",
                "Invoice #": "INV-PERIOD-REJECT",
                "Date": "01/01/2024",
                "Period To": "28/02/2024",
            }
        )
    )
    amount_reject = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Fuel": "Electricity",
                "Meter": "M-CHAIN",
                "Register": "R-CHAIN",
                "Entry Type": "New Bill",
                "Invoice #": "INV-AMOUNT-REJECT",
                "Date": "01/01/2024",
                "Transaction Amount (£)": 999,
            }
        )
    )
    valid_original = normalize_record(
        bill(
            **{
                "Account": "ACC-CHAIN",
                "Fuel": "Electricity",
                "Meter": "M-CHAIN",
                "Register": "R-CHAIN",
                "Entry Type": "New Bill",
                "Invoice #": "INV-VALID",
                "Date": "01/01/2024",
                "Period From": "01/01/2024",
                "Period To": "31/01/2024",
                "Transaction Amount (£)": 100,
            }
        )
    )
    rows = [
        row,
        htm_reject,
        entry_type_reject,
        scope_reject,
        invoice_reject,
        date_reject,
        meter_reject,
        period_reject,
        amount_reject,
        valid_original,
    ]
    _link_statement_observations(rows)
    assert row["Original Invoice #"] == "INV-VALID"


def test_a_credit_dated_candidate_rejection_still_lets_a_later_candidate_match():
    """The Credit-only exact-date check has its own `continue`, separate
    from every other candidate guard; it must not abandon the search
    either."""
    row = normalize_record(
        bill(
            **{
                "Account": "ACC-CREDIT-CHAIN",
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Document Role": "Historical account statement",
                "Date": "02/02/2024",
            }
        )
    )
    date_mismatch_reject = normalize_record(
        bill(
            **{
                "Account": "ACC-CREDIT-CHAIN",
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Invoice #": "INV-CREDIT-REJECT",
                "Date": "01/02/2024",
            }
        )
    )
    valid_original = normalize_record(
        bill(
            **{
                "Account": "ACC-CREDIT-CHAIN",
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Invoice #": "INV-CREDIT-VALID",
                "Date": "02/02/2024",
            }
        )
    )
    rows = [row, date_mismatch_reject, valid_original]
    _link_statement_observations(rows)
    assert row["Original Invoice #"] == "INV-CREDIT-VALID"


def test_an_original_issued_on_the_same_day_as_the_document_date_is_not_rejected():
    """The issue-date guard rejects a candidate only when it was issued
    strictly *after* the document date; an equal date must still match."""
    row = normalize_record(
        bill(
            **{
                "Account": "ACC-SAMEDAY",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    original = normalize_record(
        bill(
            **{
                "Account": "ACC-SAMEDAY",
                "Entry Type": "New Bill",
                "Invoice #": "INV-SAMEDAY",
                "Date": "01/04/2024",
            }
        )
    )
    rows = [row, original]
    _link_statement_observations(rows)
    assert row["Original Invoice #"] == "INV-SAMEDAY"


def test_two_same_scope_candidates_with_different_invoice_numbers_are_ambiguous():
    """The invoice-uniqueness check must still flag an ambiguous match even
    when every candidate shares the same account/fuel/meter scope -- the
    distinguishing signal there is purely the differing Invoice #."""
    row = normalize_record(
        bill(
            **{
                "Account": "ACC-TWOINV",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    candidate_a = normalize_record(
        bill(**{"Account": "ACC-TWOINV", "Entry Type": "New Bill", "Invoice #": "INV-A"})
    )
    candidate_b = normalize_record(
        bill(**{"Account": "ACC-TWOINV", "Entry Type": "New Bill", "Invoice #": "INV-B"})
    )
    final_row = normalize_record(
        bill(
            **{
                "Account": "ACC-TWOINV-FINAL",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    final_original = normalize_record(
        bill(**{"Account": "ACC-TWOINV-FINAL", "Entry Type": "New Bill", "Invoice #": "INV-FINAL"})
    )
    rows = [row, candidate_a, candidate_b, final_row, final_original]
    _link_statement_observations(rows)
    assert row["Reconciliation Review"] == "Multiple original invoices match this historical line"
    assert "Original Invoice #" not in row
    assert final_row["Original Invoice #"] == "INV-FINAL"


def test_same_lines_ambiguity_check_distinguishes_differing_raw_account_text():
    """Two historical lines whose Account normalizes to the same scope but
    differ in raw text are not the same statement line -- the ambiguity
    check must still compare the raw Account field, not just scope."""
    row = normalize_record(
        bill(
            **{
                "Account": "A-EXAMPLE",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-same-account",
            }
        )
    )
    other = normalize_record(
        bill(
            **{
                "Account": "A EXAMPLE",
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-same-account",
            }
        )
    )
    _link_statement_observations([row, other])
    assert "Reconciliation Review" not in row
    assert "Reconciliation Review" not in other


def test_same_lines_ambiguity_check_distinguishes_differing_period_from():
    row = normalize_record(
        bill(
            **{
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-period-from",
                "Period From": "01/01/2024",
            }
        )
    )
    other = normalize_record(
        bill(
            **{
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-period-from",
                "Period From": "02/01/2024",
            }
        )
    )
    _link_statement_observations([row, other])
    assert "Reconciliation Review" not in row
    assert "Reconciliation Review" not in other


def test_same_lines_ambiguity_check_distinguishes_differing_period_to():
    row = normalize_record(
        bill(
            **{
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-period-to",
                "Period To": "30/01/2024",
            }
        )
    )
    other = normalize_record(
        bill(
            **{
                "Entry Type": "Charge",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
                "Source ID": "statement-period-to",
                "Period To": "31/01/2024",
            }
        )
    )
    _link_statement_observations([row, other])
    assert "Reconciliation Review" not in row
    assert "Reconciliation Review" not in other


def test_reconciled_event_id_is_distinct_per_matched_event():
    """Two unrelated successful matches must get different Reconciled Event
    IDs rather than a constant token that ignores which original matched."""
    original_a = normalize_record(bill(**{"Account": "ACC-A", "Invoice #": "INV-A"}))
    historical_a = normalize_record(
        bill(
            **{
                "Account": "ACC-A",
                "Invoice #": "INV-A",
                "Source": "HTM Account History",
                "Source ID": "statement-a",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    original_b = normalize_record(bill(**{"Account": "ACC-B", "Invoice #": "INV-B"}))
    historical_b = normalize_record(
        bill(
            **{
                "Account": "ACC-B",
                "Invoice #": "INV-B",
                "Source": "HTM Account History",
                "Source ID": "statement-b",
                "Entry Type": "New Bill",
                "Document Role": "Historical account statement",
                "Date": "N/A",
                "Document Date": "01/04/2024",
            }
        )
    )
    rows = [original_a, historical_a, original_b, historical_b]
    _link_statement_observations(rows)
    assert historical_a["Reconciled Event ID"]
    assert historical_b["Reconciled Event ID"]
    assert historical_a["Reconciled Event ID"] != historical_b["Reconciled Event ID"]


# Three real mutmut survivors for _link_statement_observations are not
# covered: replacing the HTM-skip's `original.get("Source", "")` default
# with `None`, dropping the default entirely, or replacing it with a
# non-empty placeholder string. All of these coerce to a string that never
# starts with "HTM" when the key is absent, so there is no input on which
# any of them behave differently from the real default -- this group is
# equivalent.


def test_normalize_record_deep_copies_nested_structures():
    """normalize_record must preserve evidence: mutating its output must
    never reach back into the caller's original record."""
    nested = {"inner": ["original"]}
    record = {"Custom Field": nested}
    normalized = normalize_record(record)
    normalized["Custom Field"]["inner"].append("mutated")
    assert nested["inner"] == ["original"]


def test_htm_source_alone_implies_balance_role_regardless_of_entry_type():
    normalized = normalize_record(
        {"Source": "HTM Account History", "Entry Type": "Something Unusual"}
    )
    assert normalized["Amount Kind"] == "Balance"


def test_review_explicit_amounts_blocks_balance_and_transaction_backfill():
    normalized = normalize_record(
        {
            "Entry Type": "New Bill",
            "Amount (£)": 100,
            "Period Charge (£)": 80,
            "Review Explicit Amounts": True,
        }
    )
    assert normalized["Balance (£)"] is None
    assert normalized["Transaction Amount (£)"] is None


def test_payment_transaction_amount_prefers_period_charge_over_balance_amount():
    normalized = normalize_record(
        {"Entry Type": "Payment", "Period Charge (£)": 50, "Amount (£)": 999}
    )
    assert normalized["Transaction Amount (£)"] == -50.0


def test_payment_transaction_amount_is_unset_without_a_transaction_role_or_charge():
    normalized = normalize_record(
        {"Entry Type": "Payment", "Amount Kind": "Balance", "Amount (£)": 777}
    )
    assert normalized["Transaction Amount (£)"] is None


def test_refund_transaction_amount_is_unset_without_a_transaction_role_or_charge():
    normalized = normalize_record(
        {"Entry Type": "Refund", "Amount Kind": "Balance", "Amount (£)": 777}
    )
    assert normalized["Transaction Amount (£)"] is None


def test_ongoing_balance_without_a_period_charge_leaves_transaction_amount_unset():
    normalized = normalize_record(
        {"Entry Type": "Ongoing Balance", "Amount Kind": "Transaction", "Amount (£)": 450}
    )
    assert normalized["Transaction Amount (£)"] is None


def test_ongoing_balance_with_a_period_charge_sets_transaction_amount():
    normalized = normalize_record({"Entry Type": "Ongoing Balance", "Period Charge (£)": 45})
    assert normalized["Transaction Amount (£)"] == 45.0


def test_energy_unit_rate_is_read_directly_when_present():
    normalized = normalize_record(
        {"Energy Unit Rate (p/kWh)": 20, "Unit Rate Basis": "Billed", "Unit Rate (p/kWh)": 99}
    )
    assert normalized["Energy Unit Rate (p/kWh)"] == 20.0
    assert normalized["Unit Rate (p/kWh)"] == 20.0


def test_unit_rate_fallback_is_skipped_when_basis_is_not_extracted():
    normalized = normalize_record({"Unit Rate Basis": "Billed", "Unit Rate (p/kWh)": 50})
    assert normalized["Energy Unit Rate (p/kWh)"] is None


def test_unit_rate_fallback_applies_when_basis_is_extracted():
    normalized = normalize_record({"Unit Rate Basis": "Extracted", "Unit Rate (p/kWh)": 50})
    assert normalized["Energy Unit Rate (p/kWh)"] == 50.0


def test_extracted_energy_unit_rate_takes_priority_over_basis_fallback():
    normalized = normalize_record(
        {
            "Energy Unit Rate (p/kWh)": 12.0,
            "Unit Rate Basis": "Extracted",
            "Unit Rate (p/kWh)": 99.0,
        }
    )
    assert normalized["Unit Rate (p/kWh)"] == 12.0


def test_percent_change_is_always_reset_to_none():
    normalized = normalize_record({"% Change": 42})
    assert normalized["% Change"] is None


def test_missing_identity_fields_default_to_empty_string_not_none():
    normalized = normalize_record({})
    assert normalized["Account"] == ""
    assert normalized["Meter"] == ""
    assert normalized["Register"] == ""
    assert normalized["Fuel"] == ""


# mutmut survivor 106 (`pd.isna(ad) or pd.isna(bd) or ad != bd` -> `pd.isna(
# ad) and pd.isna(bd) or ad != bd`, "or" changed to "and" between the two
# isna checks) is equivalent: pandas' NaT compares as not-equal to every
# value, including another NaT (`pd.NaT != pd.NaT` is True), so whenever
# at least one side is NaT, `ad != bd` is already True on its own and the
# whole expression is True regardless of this "or"/"and" change. The two
# versions therefore agree in every case: both valid and equal (neither
# clause fires), both valid and different, exactly one missing, and both
# missing (the trailing `ad != bd` alone forces True in the last three).
def test_different_dates_prevent_a_match_even_with_a_shared_transaction_id():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Date": "01/02/2024"}
    b = {**base, "Date": "02/02/2024"}
    assert _same_event(a, b) is False


def test_a_record_with_no_period_data_does_not_match_one_that_has_it():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Period From": "01/01/2024", "Period To": "31/01/2024"}
    b = dict(base)
    assert _same_event(a, b) is False


def test_a_record_with_no_period_data_does_not_match_one_that_has_it_reversed():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Transaction ID": "TXN-1",
    }
    a = dict(base)
    b = {**base, "Period From": "01/01/2024", "Period To": "31/01/2024"}
    assert _same_event(a, b) is False


def test_different_amounts_prevent_a_match_even_with_matching_periods_and_id():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Balance (£)": 100, "Transaction Amount (£)": -50}
    b = {**base, "Balance (£)": 999, "Transaction Amount (£)": -50}
    assert _same_event(a, b) is False


def test_differing_period_from_prevents_a_match_even_with_matching_periods_otherwise_and_id():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Period From": "01/01/2024"}
    b = {**base, "Period From": "02/01/2024"}
    assert _same_event(a, b) is False


def test_differing_period_to_prevents_a_match_even_with_matching_periods_otherwise_and_id():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Period To": "31/01/2024"}
    b = {**base, "Period To": "28/02/2024"}
    assert _same_event(a, b) is False


def test_differing_transaction_amount_prevents_a_match_even_with_matching_balance_and_id():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction ID": "TXN-1",
    }
    a = {**base, "Transaction Amount (£)": -50}
    b = {**base, "Transaction Amount (£)": -75}
    assert _same_event(a, b) is False


def test_shared_transaction_id_identifies_the_same_event():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
    }
    a = {**base, "Transaction ID": "TXN-1"}
    b = {**base, "Transaction ID": "TXN-1"}
    assert _same_event(a, b) is True


def test_different_transaction_ids_are_not_treated_as_the_same_event():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
    }
    a = {**base, "Transaction ID": "TXN-1"}
    b = {**base, "Transaction ID": "TXN-2"}
    assert _same_event(a, b) is False


def test_shared_source_row_and_page_identifies_the_same_event():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Source Row": "5",
        "Source ID": "doc-1",
        "Page From": "2",
    }
    a = dict(base)
    b = dict(base)
    assert _same_event(a, b) is True


def test_different_page_from_is_not_the_same_occurrence():
    base = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
        "Source Row": "5",
        "Source ID": "doc-1",
    }
    a = {**base, "Page From": "2"}
    b = {**base, "Page From": "3"}
    assert _same_event(a, b) is False


def test_cross_source_new_bill_match_requires_every_condition():
    a = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "New Bill",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Transaction Amount (£)": 100,
        "Balance (£)": 100,
        "Source": "Local PDF Folder",
    }
    b = {**a, "Source": "Email Body"}
    assert _same_event(a, b) is True


def test_cross_source_new_bill_match_requires_a_different_source():
    a = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "New Bill",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Transaction Amount (£)": 100,
        "Balance (£)": 100,
        "Source": "Local PDF Folder",
    }
    b = dict(a)
    assert _same_event(a, b) is False


def test_cross_source_new_bill_match_requires_a_complete_period():
    a = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "New Bill",
        "Date": "01/02/2024",
        "Period From": "N/A",
        "Period To": "31/01/2024",
        "Transaction Amount (£)": 100,
        "Balance (£)": 100,
        "Source": "Local PDF Folder",
    }
    b = {**a, "Source": "Email Body"}
    assert _same_event(a, b) is False


def test_different_invoice_numbers_are_not_merged_via_the_new_bill_shortcut():
    a = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "New Bill",
        "Invoice #": "INV-A",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
    }
    b = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "New Bill",
        "Invoice #": "INV-B",
        "Date": "02/03/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
    }
    assert _same_event(a, b) is False


def test_shared_invoice_number_alone_identifies_the_same_event():
    a = {
        "Account": "A1",
        "Fuel": "Electricity",
        "Meter": "M1",
        "Register": "R1",
        "Entry Type": "Credit",
        "Invoice #": "INV-1",
        "Date": "01/02/2024",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Balance (£)": 100,
        "Transaction Amount (£)": -50,
    }
    b = dict(a)
    assert _same_event(a, b) is True


def test_repeated_events_in_one_history_source_are_flagged_without_merging():
    row = bill(**{"Source": "HTM Account History", "Posting Date": "01/02/2024"})
    prepared = prepare_evidence([row, copy.deepcopy(row)], {"use_dedup": False})
    assert len(prepared.records) == 2
    assert all(
        "Repeated identical account-history events" in r["Reconciliation Review"]
        for r in prepared.records
    )
    assert all("Reconciled Event ID" not in r for r in prepared.records)


def test_conflicting_corroborated_event_ids_are_not_overwritten_by_history_matching():
    rows = [
        normalize_record(
            bill(
                **{
                    "Source": source,
                    "Source ID": source,
                    "Posting Date": "01/02/2024",
                    "Reconciled Event ID": event,
                }
            )
        )
        for source, event in (
            ("HTM Account History", "event-one"),
            ("PDF Account History", "event-two"),
        )
    ]
    _link_account_history_formats(rows)
    assert [row["Reconciled Event ID"] for row in rows] == ["event-one", "event-two"]


# ---------- mutation-testing gaps in _link_account_history_formats ----------


def _history_row(**changes):
    return normalize_record(
        bill(
            **{
                "Posting Date": "05/02/2024",
                "Transaction Amount (£)": 100,
                "Balance (£)": 150,
                "Period From": "01/01/2024",
                "Period To": "31/01/2024",
                **changes,
            }
        )
    )


def test_two_independent_history_merges_each_get_their_own_distinct_token():
    pair1_htm = _history_row(
        Account="ACC-ONE",
        **{"Entry Type": "Charge", "Source": "HTM Account History", "Source ID": "htm-one"},
    )
    pair1_pdf = _history_row(
        Account="ACC-ONE",
        **{"Entry Type": "Charge", "Source": "PDF Account History", "Source ID": "pdf-one"},
    )
    pair2_htm = _history_row(
        **{
            "Account": "ACC-TWO",
            "Entry Type": "Charge",
            "Source": "HTM Account History",
            "Source ID": "htm-two",
            "Transaction Amount (£)": 200,
            "Balance (£)": 250,
        }
    )
    pair2_pdf = _history_row(
        **{
            "Account": "ACC-TWO",
            "Entry Type": "Charge",
            "Source": "PDF Account History",
            "Source ID": "pdf-two",
            "Transaction Amount (£)": 200,
            "Balance (£)": 250,
        }
    )
    rows = [pair1_htm, pair1_pdf, pair2_htm, pair2_pdf]
    _link_account_history_formats(rows)
    for row in rows:
        assert "Reconciliation Review" not in row
    assert pair1_htm["Reconciled Event ID"]
    assert pair1_htm["Reconciled Event ID"] == pair1_pdf["Reconciled Event ID"]
    assert pair1_htm["Reconciled Event ID"].startswith("history:")
    assert pair2_htm["Reconciled Event ID"]
    assert pair2_htm["Reconciled Event ID"] == pair2_pdf["Reconciled Event ID"]
    assert pair1_htm["Reconciled Event ID"] != pair2_htm["Reconciled Event ID"]


def test_new_bill_history_event_reclassifies_as_charge_to_match_its_pdf_pair():
    htm_row = _history_row(
        **{
            "Account": "ACC-NB",
            "Entry Type": "New Bill",
            "Source": "HTM Account History",
            "Source ID": "htm-nb",
        }
    )
    pdf_row = _history_row(
        **{
            "Account": "ACC-NB",
            "Entry Type": "Charge",
            "Source": "PDF Account History",
            "Source ID": "pdf-nb",
        }
    )
    rows = [htm_row, pdf_row]
    _link_account_history_formats(rows)
    assert htm_row["Reconciled Event ID"]
    assert htm_row["Reconciled Event ID"] == pdf_row["Reconciled Event ID"]


def test_differing_non_new_bill_entry_types_are_never_merged():
    row_a = _history_row(
        **{
            "Account": "ACC-DIFF",
            "Entry Type": "Credit",
            "Source": "HTM Account History",
            "Source ID": "htm-diff",
        }
    )
    row_b = _history_row(
        **{
            "Account": "ACC-DIFF",
            "Entry Type": "Payment",
            "Source": "PDF Account History",
            "Source ID": "pdf-diff",
        }
    )
    _link_account_history_formats([row_a, row_b])
    assert "Reconciled Event ID" not in row_a
    assert "Reconciled Event ID" not in row_b


def test_a_skipped_history_row_never_blocks_a_later_merge_in_the_first_pass():
    bad_source = _history_row(**{"Source": "Local PDF Folder"})
    bad_identity = _history_row(**{"Account": "", "Source": "HTM Account History"})
    bad_date = _history_row(**{"Source": "HTM Account History", "Posting Date": "not-a-date"})
    row_a = _history_row(
        **{
            "Account": "ACC-LATE",
            "Entry Type": "Charge",
            "Source": "HTM Account History",
            "Source ID": "htm-late",
        }
    )
    row_b = _history_row(
        **{
            "Account": "ACC-LATE",
            "Entry Type": "Charge",
            "Source": "PDF Account History",
            "Source ID": "pdf-late",
        }
    )
    rows = [bad_source, bad_identity, bad_date, row_a, row_b]
    _link_account_history_formats(rows)
    assert row_a["Reconciled Event ID"]
    assert row_a["Reconciled Event ID"] == row_b["Reconciled Event ID"]


def test_a_skipped_history_group_never_blocks_a_later_groups_merge():
    g1 = _history_row(
        **{"Account": "ACC-G1", "Source": "HTM Account History", "Source ID": "htm-g1"}
    )
    g2_a = _history_row(
        **{
            "Account": "ACC-G2",
            "Source": "HTM Account History",
            "Source ID": "dup-g2",
            "Period From": "02/01/2024",
        }
    )
    g2_b = _history_row(
        **{
            "Account": "ACC-G2",
            "Source": "PDF Account History",
            "Source ID": "dup-g2",
            "Period From": "02/01/2024",
        }
    )
    g3_a = _history_row(
        **{
            "Account": "ACC-G3",
            "Source": "HTM Account History",
            "Source ID": "g3-a",
            "Period From": "03/01/2024",
            "Reconciled Event ID": "token-x",
        }
    )
    g3_b = _history_row(
        **{
            "Account": "ACC-G3",
            "Source": "PDF Account History",
            "Source ID": "g3-b",
            "Period From": "03/01/2024",
            "Reconciled Event ID": "token-y",
        }
    )
    g4_a = _history_row(
        **{
            "Account": "ACC-G4",
            "Source": "HTM Account History",
            "Source ID": "g4-a",
            "Period From": "04/01/2024",
        }
    )
    g4_b = _history_row(
        **{
            "Account": "ACC-G4",
            "Source": "PDF Account History",
            "Source ID": "g4-b",
            "Period From": "04/01/2024",
        }
    )
    rows = [g1, g2_a, g2_b, g3_a, g3_b, g4_a, g4_b]
    _link_account_history_formats(rows)
    assert g4_a["Reconciled Event ID"]
    assert g4_a["Reconciled Event ID"] == g4_b["Reconciled Event ID"]


def test_blank_source_id_is_filtered_even_with_a_valid_account():
    row_blank_id = _history_row(
        **{"Account": "ACC-BLANKID", "Source": "HTM Account History", "Source ID": ""}
    )
    row_valid = _history_row(
        **{"Account": "ACC-BLANKID", "Source": "PDF Account History", "Source ID": "pdf-blankid"}
    )
    _link_account_history_formats([row_blank_id, row_valid])
    assert "Reconciled Event ID" not in row_blank_id


def test_null_transaction_amount_is_filtered_even_with_a_valid_balance():
    row1 = _history_row(
        **{
            "Account": "ACC-NULLAMT",
            "Source": "HTM Account History",
            "Source ID": "htm-nullamt1",
            "Transaction Amount (£)": None,
            "Period Charge (£)": None,
        }
    )
    row2 = _history_row(
        **{
            "Account": "ACC-NULLAMT",
            "Source": "PDF Account History",
            "Source ID": "pdf-nullamt2",
            "Transaction Amount (£)": None,
            "Period Charge (£)": None,
        }
    )
    _link_account_history_formats([row1, row2])
    assert "Reconciled Event ID" not in row1
    assert "Reconciled Event ID" not in row2


def test_unparseable_posting_date_is_filtered_even_with_valid_amount_and_balance():
    row1 = _history_row(
        **{
            "Account": "ACC-BADDATE",
            "Source": "HTM Account History",
            "Source ID": "htm-baddate1",
            "Posting Date": "not-a-date",
        }
    )
    row2 = _history_row(
        **{
            "Account": "ACC-BADDATE",
            "Source": "PDF Account History",
            "Source ID": "pdf-baddate2",
            "Posting Date": "not-a-date",
        }
    )
    _link_account_history_formats([row1, row2])
    assert "Reconciled Event ID" not in row1
    assert "Reconciled Event ID" not in row2


def test_dissimilar_history_rows_are_never_merged():
    row1 = _history_row(
        **{"Account": "ACC-SOLO1", "Source": "HTM Account History", "Source ID": "htm-solo1"}
    )
    row2 = _history_row(
        **{
            "Account": "ACC-SOLO2",
            "Source": "PDF Account History",
            "Source ID": "pdf-solo2",
            "Posting Date": "09/09/2024",
            "Transaction Amount (£)": 999,
            "Balance (£)": 888,
            "Period From": "01/05/2024",
            "Period To": "31/05/2024",
        }
    )
    _link_account_history_formats([row1, row2])
    assert "Reconciled Event ID" not in row1
    assert "Reconciled Event ID" not in row2


def test_differing_period_from_is_never_merged():
    row1 = _history_row(
        **{"Account": "ACC-PFROM", "Source": "HTM Account History", "Source ID": "htm-pfrom1"}
    )
    row2 = _history_row(
        **{
            "Account": "ACC-PFROM",
            "Source": "PDF Account History",
            "Source ID": "pdf-pfrom2",
            "Period From": "02/01/2024",
        }
    )
    _link_account_history_formats([row1, row2])
    assert "Reconciled Event ID" not in row1
    assert "Reconciled Event ID" not in row2


def test_differing_period_to_is_never_merged():
    row1 = _history_row(
        **{"Account": "ACC-PTO", "Source": "HTM Account History", "Source ID": "htm-pto1"}
    )
    row2 = _history_row(
        **{
            "Account": "ACC-PTO",
            "Source": "PDF Account History",
            "Source ID": "pdf-pto2",
            "Period To": "30/01/2024",
        }
    )
    _link_account_history_formats([row1, row2])
    assert "Reconciled Event ID" not in row1
    assert "Reconciled Event ID" not in row2


def test_repeated_account_history_event_message_is_exact():
    row1 = _history_row(
        **{"Account": "ACC-DUPMSG", "Source": "HTM Account History", "Source ID": "dup-msg"}
    )
    row2 = _history_row(
        **{"Account": "ACC-DUPMSG", "Source": "PDF Account History", "Source ID": "dup-msg"}
    )
    _link_account_history_formats([row1, row2])
    assert row1["Reconciliation Review"] == (
        "Repeated identical account-history events; review identity before merging"
    )
    assert row2["Reconciliation Review"] == row1["Reconciliation Review"]
    assert "Reconciled Event ID" not in row1


def test_an_existing_event_id_in_the_group_is_adopted_not_replaced():
    row_with_id = _history_row(
        **{
            "Account": "ACC-ADOPT",
            "Source": "HTM Account History",
            "Source ID": "htm-adopt",
            "Reconciled Event ID": "existing-token",
        }
    )
    row_without_id = _history_row(
        **{"Account": "ACC-ADOPT", "Source": "PDF Account History", "Source ID": "pdf-adopt"}
    )
    _link_account_history_formats([row_with_id, row_without_id])
    assert row_without_id["Reconciled Event ID"] == "existing-token"


def test_prepared_dataframe_is_detached_from_accepted_records():
    prepared = prepare_evidence([bill()])
    frame = prepared.frame
    frame.loc[0, "Balance (£)"] = 999
    assert prepared.records[0]["Balance (£)"] == 150
    assert prepared.frame.loc[0, "Balance (£)"] == 150


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("as_of", "unreadable"),
        ("min_amount", -1),
        ("analysis_min", "NaN"),
        ("credit_interest_rate", "Infinity"),
    ],
)
def test_invalid_financial_configuration_fails_before_analysis(field, value):
    with pytest.raises(ValueError, match=field):
        prepare_evidence([bill()], {field: value})


def test_invalid_interest_configuration_cannot_publish_compensation():
    import pandas as pd

    with pytest.raises(ValueError, match="finite and non-negative"):
        estimate_compensation(pd.DataFrame([bill()]), {"credit_interest_rate": -1})


def test_component_facts_reads_energy_usage_with_its_lookback_period():
    text = (
        "Your usage (1 January 2024 - 31 January 2024) was as follows: "
        "100 kWh @ Electricity used 15.5p/kWh £15.50"
    )
    energy = [f for f in component_facts(text) if f["kind"] == "energy"]
    assert len(energy) == 1
    assert energy[0]["units"] == 100.0
    assert energy[0]["rate"] == 15.5
    assert energy[0]["amount"] == 15.50
    assert energy[0]["period_from"] == "2024-01-01"
    assert energy[0]["period_to"] == "2024-01-31"
    assert energy[0]["detail"] == "100 kWh @ Electricity used 15.5p/kWh £15.50 (excluding VAT)"


def test_component_facts_energy_without_a_lookback_period_leaves_dates_unset():
    facts = component_facts("100 kWh @ Electricity used 15.5p/kWh £15.50")
    energy = facts[0]
    assert energy["period_from"] is None
    assert energy["period_to"] is None


def test_component_facts_reads_a_standing_charge():
    text = "Standing charge (31 days @ 45.5p per day) £14.11"
    standing = [f for f in component_facts(text) if f["kind"] == "standing"]
    assert len(standing) == 1
    assert standing[0]["units"] == 31.0
    assert standing[0]["rate"] == 45.5
    assert standing[0]["amount"] == 14.11
    assert standing[0]["detail"] == text


def test_component_facts_reads_vat():
    text = "VAT @ 5% of £100.00 £5.00"
    vat = [f for f in component_facts(text) if f["kind"] == "vat"]
    assert len(vat) == 1
    assert vat[0]["rate"] == 5.0
    assert vat[0]["amount"] == 5.00
    assert vat[0]["detail"] == text


def test_component_facts_reads_an_energy_cancellation_credit():
    text = "We cancelled your electricity charges (excluding VAT) £50.00"
    cancellation = [f for f in component_facts(text) if f["kind"] == "cancellation"]
    assert len(cancellation) == 1
    assert cancellation[0]["amount"] == -50.00
    assert cancellation[0]["detail"] == text + " credit (excluding VAT)"


def test_component_facts_zero_amount_energy_cancellation_stays_zero_not_one():
    text = "We cancelled your electricity charges (excluding VAT) £0.00"
    assert component_facts(text)[0]["amount"] == 0.0


def test_component_facts_reads_a_vat_cancellation_credit():
    text = "Cancelled VAT (on your electricity charges) was £2.50"
    cancellation = [f for f in component_facts(text) if f["kind"] == "cancellation"]
    assert len(cancellation) == 1
    assert cancellation[0]["amount"] == -2.50
    assert cancellation[0]["detail"] == text + " credit"


def test_component_facts_zero_amount_vat_cancellation_stays_zero_not_one():
    text = "Cancelled VAT (on your electricity charges) was £0.00"
    assert component_facts(text)[0]["amount"] == 0.0


def test_component_facts_reads_a_direct_debit_discount():
    text = "Direct Debit Discount @ 3% of £100.00 £3.00"
    discount = [f for f in component_facts(text) if f["kind"] == "discount"]
    assert len(discount) == 1
    assert discount[0]["amount"] == -3.00
    assert discount[0]["detail"] == text


def test_component_facts_zero_amount_discount_stays_zero_not_one():
    text = "Direct Debit Discount @ 3% of £0.00 £0.00"
    assert component_facts(text)[0]["amount"] == 0.0


def test_component_facts_energy_regex_is_case_insensitive():
    facts = component_facts("200 kwh @ electricity used 12.5p/kwh £40.00")
    energy = [f for f in facts if f["kind"] == "energy"]
    assert len(energy) == 1
    assert energy[0]["units"] == 200.0


def test_component_facts_standing_charge_regex_is_case_insensitive():
    facts = component_facts("standing charge (10 days @ 20.0p per day) £5.00")
    standing = [f for f in facts if f["kind"] == "standing"]
    assert len(standing) == 1
    assert standing[0]["amount"] == 5.0


def test_component_facts_vat_regex_is_case_insensitive():
    facts = component_facts("vat @ 17.5% of £100.00 £20.00")
    vat = [f for f in facts if f["kind"] == "vat"]
    assert len(vat) == 1
    assert vat[0]["amount"] == 20.0


def test_component_facts_energy_cancellation_regex_is_case_insensitive():
    facts = component_facts("we cancelled your electricity charges (excluding vat) £50.00")
    cancellation = [f for f in facts if f["kind"] == "cancellation"]
    assert len(cancellation) == 1
    assert cancellation[0]["amount"] == -50.0


def test_component_facts_vat_cancellation_regex_is_case_insensitive():
    facts = component_facts("cancelled vat (on your gas charges) was £12.34")
    cancellation = [f for f in facts if f["kind"] == "cancellation"]
    assert len(cancellation) == 1
    assert cancellation[0]["amount"] == -12.34


def test_component_facts_discount_regex_is_case_insensitive():
    facts = component_facts("direct debit discount @ 3% of £100.00 £3.00")
    discount = [f for f in facts if f["kind"] == "discount"]
    assert len(discount) == 1
    assert discount[0]["amount"] == -3.0


def test_component_facts_energy_rate_is_not_confused_with_amount():
    text = "200 kWh @ Electricity used 12.5p/kWh £40.00"
    energy = [f for f in component_facts(text) if f["kind"] == "energy"]
    assert energy[0]["rate"] == 12.5
    assert energy[0]["amount"] == 40.00


def test_component_facts_vat_rate_is_not_confused_with_amount():
    text = "VAT @ 17.5% of £100.00 £20.00"
    vat = [f for f in component_facts(text) if f["kind"] == "vat"]
    assert vat[0]["rate"] == 17.5
    assert vat[0]["amount"] == 20.00


def test_component_facts_period_lookback_sees_a_period_starting_at_text_start():
    # The lookback slice's start clamps negative offsets to 0. If a period
    # parenthetical's opening "(" sits at text index 0 and the energy match
    # is well within the first 2500 characters, clamping to 1 instead would
    # cut off that "(" and silently lose the period.
    text = "(1 January 2024 - 31 January 2024) 100 kWh @ Electricity used 15.5p/kWh £15.50"
    energy = component_facts(text)[0]
    assert energy["period_from"] == "2024-01-01"
    assert energy["period_to"] == "2024-01-31"


def test_component_facts_period_lookback_window_is_exactly_2500_chars():
    # A period parenthetical starting exactly 2501 characters before the
    # energy match falls just outside the 2500-character lookback window
    # and must not be picked up.
    period_block = "(1 February 2021 - 28 February 2021)"
    filler = "x" * (2501 - len(period_block))
    text = period_block + filler + "100 kWh @ Electricity used 15.5p/kWh £15.50"
    energy = component_facts(text)[0]
    assert energy["period_from"] is None
    assert energy["period_to"] is None


# mutmut survivors 9, 10 (energy regex relettered to all-lowercase/all-uppercase),
# 74, 75 (standing-charge regex), 103, 104 (VAT regex, including its "Cancelled "
# negative lookbehind), 128, 129 (energy-cancellation regex), 157, 158
# (cancelled-VAT regex) and 185, 186 (discount regex) are equivalent: every one
# of these `re.finditer` calls already passes `re.I`, which makes matching
# case-insensitive regardless of the literal case written in the pattern
# string itself. Relettering the pattern to another case changes nothing a
# test could observe -- confirmed empirically above, where the same
# case-insensitivity tests pass identically whether the input text or the
# pattern's own casing is varied.


def test_extracted_energy_is_not_duplicated_by_component_facts():
    row = bill(
        **{
            "Sub Periods": "01/01/2024|31/01/2024|100|100|100",
            "Rebilling Components": [
                {"kind": "energy", "amount": 999},
                {"kind": "vat", "amount": 5},
            ],
        }
    )
    original = copy.deepcopy(row)
    parts = components(row)
    assert [part["amount"] for part in parts if part["kind"] == "energy"] == ["100.00"]
    assert [part["amount"] for part in parts if part["kind"] == "vat"] == ["5.00"]
    assert row == original


@pytest.mark.parametrize("facts", [{"kind": "energy"}, [None, {"kind": "unknown"}]])
def test_unusable_component_facts_do_not_invent_an_allocation(facts):
    assert components(bill(**{"Rebilling Components": facts})) == []


@pytest.mark.parametrize(
    ("decisions", "message"),
    [
        ({}, "Invalid dispute schedule"),
        ([{}], "Invalid dispute schedule fields"),
        ([position("a", first_demand_date="0001-01-01")], "preceding 12-month"),
    ],
)
def test_invalid_dispute_schedule_is_rejected(decisions, message):
    items, _ = evidence()
    with pytest.raises(ValueError, match=message):
        validate_schedule(items, decisions)


def test_unreviewed_position_can_remain_explicitly_unquantified():
    items, _ = evidence()
    value = position(
        "a",
        status="unreviewed",
        challenged_amount="",
        proposed_reduction=None,
        first_demand_date="",
        basis="",
    )
    validated = validate_schedule(items, [value])[0]
    assert validated["challenged_amount"] is None
    assert validated["proposed_reduction"] is None
    assert validated["first_demand_date"] is None
    assert value["challenged_amount"] == ""


@pytest.mark.parametrize("missing", [2, 3, 4])
def test_component_comparison_requires_all_original_quantities(missing):
    items, _ = evidence()
    fields = ["01/01/2024", "31/01/2024", "100", "100", "100"]
    fields[missing] = "unreadable"
    items[0]["record"]["Sub Periods"] = "|".join(fields)
    items[1]["record"]["Sub Periods"] = "01/01/2024|31/01/2024|120|100|120"
    model = build_ledger(items, build_revisions(items))
    part = model["comparisons"][0]["components"][0]
    assert part["status"] == "unallocated"
    assert all(
        part[field] is None
        for field in ("charge_difference", "units_effect", "rate_effect", "residual")
    )
    assert [item["record"]["Period Charge (£)"] for item in items[:2]] == [100, 120]


# ---------- mutation-testing gaps in normalize_record ----------


def test_normalize_record_deep_copies_nested_input_values() -> None:
    """A nested mutable value in the input record must not be shared with
    the returned row: mutating the caller's copy afterwards must not
    retroactively change what was already normalized."""
    nested = [1, 2, 3]
    record = {"Entry Type": "New Bill", "Nested Evidence": nested}
    row = normalize_record(record)
    nested.append(4)
    assert row["Nested Evidence"] == [1, 2, 3]


def test_htm_sourced_role_requires_the_htm_prefix_not_the_statement_kind() -> None:
    """A row is inferred as a Balance observation when its Source starts
    with HTM, even for an Entry Type that qualifies through no other
    branch -- this must not require the Source AND the Entry Type to
    both be the historical-statement variant."""
    row = normalize_record({"Entry Type": "Charge", "Source": "HTM Account History"})
    assert row["Amount Kind"] == "Balance"


def test_statement_reconciliation_kind_infers_balance_without_htm_source() -> None:
    """The Statement Reconciliation Entry Type alone (without an HTM
    Source) must also infer a Balance observation."""
    row = normalize_record({"Entry Type": "Statement Reconciliation", "Source": "Local PDF Folder"})
    assert row["Amount Kind"] == "Balance"


def test_late_payment_role_and_transaction_value_are_both_inferred() -> None:
    """A Late Payment entry must be classified as a Transaction (not left
    Unknown) and must take its transaction value from the Amount when no
    Period Charge is present."""
    row = normalize_record({"Entry Type": "Late Payment", "Amount (£)": 250.00})
    assert row["Amount Kind"] == "Transaction"
    assert row["Transaction Amount (£)"] == pytest.approx(250.00)


def test_unmapped_entry_type_leaves_the_role_unknown() -> None:
    """An Entry Type that matches none of the inference branches must
    fall back to the literal "Unknown" role, not some other default."""
    row = normalize_record({"Entry Type": "Note", "Source": "Local PDF Folder"})
    assert row["Amount Kind"] == "Unknown"


def test_review_explicit_amounts_suppresses_the_balance_inference() -> None:
    """When a human has marked the record's amounts as explicit, a
    missing Balance must stay missing rather than being backfilled from
    Amount -- the opt-out, not just the opt-in, must work."""
    row = normalize_record(
        {
            "Entry Type": "New Bill",
            "Amount (£)": 500.00,
            "Review Explicit Amounts": True,
        }
    )
    assert row["Balance (£)"] is None


def test_payment_transaction_value_prefers_period_charge_over_amount() -> None:
    """A Payment's transaction value must come from Period Charge (£)
    when present, not silently fall back to Amount (£)."""
    row = normalize_record(
        {"Entry Type": "Payment", "Period Charge (£)": 75.00, "Amount (£)": 10.00}
    )
    assert row["Transaction Amount (£)"] == pytest.approx(-75.00)


def test_refund_transaction_value_prefers_period_charge_over_amount() -> None:
    """A Refund's transaction value must come from Period Charge (£)
    when present, not silently fall back to Amount (£)."""
    row = normalize_record(
        {"Entry Type": "Refund", "Period Charge (£)": 75.00, "Amount (£)": 10.00}
    )
    assert row["Transaction Amount (£)"] == pytest.approx(75.00)


def test_payment_transaction_value_stays_unset_without_a_transaction_role() -> None:
    """A Payment with neither Period Charge nor a Transaction role must
    not have its transaction value backfilled from Amount (£)."""
    row = normalize_record(
        {
            "Entry Type": "Payment",
            "Amount Kind": "Balance",
            "Amount (£)": 20.00,
        }
    )
    assert row["Transaction Amount (£)"] is None


def test_refund_transaction_value_stays_unset_without_a_transaction_role() -> None:
    """A Refund with neither Period Charge nor a Transaction role must
    resolve to no transaction value rather than crashing on it."""
    row = normalize_record(
        {
            "Entry Type": "Refund",
            "Amount Kind": "Balance",
            "Amount (£)": 20.00,
        }
    )
    assert row["Transaction Amount (£)"] is None


def test_ongoing_balance_takes_its_transaction_value_only_with_a_charge() -> None:
    """An Ongoing Balance entry must only pick up a transaction value
    when a Period Charge is actually present -- an explicit Transaction
    role with no charge must not manufacture one from Amount."""
    row = normalize_record(
        {
            "Entry Type": "Ongoing Balance",
            "Amount Kind": "Transaction",
            "Amount (£)": 99.00,
        }
    )
    assert row["Transaction Amount (£)"] is None


def test_ongoing_balance_with_a_period_charge_takes_it_as_the_transaction() -> None:
    """An Ongoing Balance entry with a Period Charge present must use it
    as the transaction value."""
    row = normalize_record({"Entry Type": "Ongoing Balance", "Period Charge (£)": 50.00})
    assert row["Transaction Amount (£)"] == pytest.approx(50.00)


def test_amount_kind_and_admitted_flag_are_normalized_not_left_raw() -> None:
    """The canonical Amount Kind and Cancel/Rebill Admitted fields must
    hold the function's own normalized values, not whatever raw input
    happened to already occupy those keys."""
    row = normalize_record(
        {
            "Entry Type": "New Bill",
            "Amount (£)": "123.456",
            "Amount Kind": "UNKNOWN",
            "Cancel/Rebill Admitted": "true",
        }
    )
    assert row["Amount (£)"] == pytest.approx(123.46)
    assert row["Amount Kind"] == "Unknown"
    assert row["Cancel/Rebill Admitted"] is True


def test_account_meter_register_fuel_default_to_empty_string_not_none() -> None:
    """Account, Meter, Register and Fuel must default to an empty
    string when absent, not None, and must be set under their own
    exact keys."""
    row = normalize_record({"Entry Type": "New Bill"})
    assert row["Account"] == ""
    assert row["Meter"] == ""
    assert row["Register"] == ""
    assert row["Fuel"] == ""


def test_energy_unit_rate_is_not_overridden_by_the_extracted_fallback() -> None:
    """An already-present Energy Unit Rate must win even when Unit Rate
    Basis also claims "Extracted" -- the fallback must only fill a gap,
    never override a real reading."""
    row = normalize_record(
        {
            "Entry Type": "New Bill",
            "Energy Unit Rate (p/kWh)": 15.5,
            "Unit Rate Basis": "Extracted",
            "Unit Rate (p/kWh)": 99.9,
        }
    )
    assert row["Unit Rate (p/kWh)"] == pytest.approx(15.5)
    assert row["Energy Unit Rate (p/kWh)"] == pytest.approx(15.5)


def test_extracted_unit_rate_fallback_fills_a_missing_energy_rate() -> None:
    """With no Energy Unit Rate reading, an "Extracted" Unit Rate Basis
    must pull the rate from Unit Rate (p/kWh), under both output keys."""
    row = normalize_record(
        {
            "Entry Type": "New Bill",
            "Unit Rate Basis": "Extracted",
            "Unit Rate (p/kWh)": 42.0,
        }
    )
    assert row["Unit Rate (p/kWh)"] == pytest.approx(42.0)
    assert row["Energy Unit Rate (p/kWh)"] == pytest.approx(42.0)


def test_percent_change_is_reset_to_none_even_with_entry_type_set() -> None:
    """% Change must always be reset to None under its own exact key,
    never left as an empty string or some other stale value."""
    row = normalize_record({"Entry Type": "New Bill", "% Change": 50})
    assert row["% Change"] is None


# mutmut survivors 24, 26 (`row.get("Amount Kind", "")`'s own default value,
# not its key) are equivalent: when "Amount Kind" is absent, the mutated
# default of `None` becomes the string "None" after `str(...)`, but
# `identity()` treats "none" (case-insensitively) as empty just like "" --
# so `declared_role` ends up "" either way and the same inference below
# runs regardless.


# ---------- mutation-testing gaps in prepare_evidence ----------


def test_as_of_error_message_is_exact():
    with pytest.raises(ValueError, match=r"^as_of must be a valid valuation date$"):
        prepare_evidence([bill()], {"as_of": "not-a-date"})


def test_non_historical_duplicate_wins_over_a_historical_one():
    original = bill()
    historical = bill(
        **{
            "Source": "HTM Account History",
            "Source ID": "statement-1",
            "Document Role": "Historical account statement",
            "Date": "N/A",
            "Document Date": "01/04/2024",
        }
    )
    prepared = prepare_evidence([historical, original])
    assert len(prepared.records) == 1
    assert prepared.records[0].get("Document Role") != "Historical account statement"


def test_more_complete_duplicate_wins_over_a_less_complete_one():
    sparse = bill()
    rich = bill(**{"Tariff": "Fixed"})
    prepared = prepare_evidence([sparse, rich])
    assert len(prepared.records) == 1
    assert prepared.records[0].get("Tariff") == "Fixed"


# mutmut survivor 57 (`SOURCE_PRECEDENCE.get(str(r["Source"]), 99)`'s own
# fallback default changed from 99 to 100) is equivalent: the fallback is
# applied uniformly to every source absent from SOURCE_PRECEDENCE, whose
# real values are all 0-3, so any two unlisted sources still tie under
# either fallback, and an unlisted source still always loses a comparison
# against any listed source either way. The exact magnitude never changes
# a sort outcome as long as it stays above every real precedence value.
def test_source_precedence_breaks_ties_before_alphabetical_order():
    other = bill(**{"Source": "AAA Custom Source"})
    htm = bill(**{"Source": "HTM Account History"})
    prepared = prepare_evidence([other, htm])
    assert len(prepared.records) == 1
    assert prepared.records[0]["Source"] == "HTM Account History"


def test_dedup_sort_breaks_source_ties_alphabetically():
    record_z = bill(**{"Source": "ZZZ Source"})
    record_a = bill(**{"Source": "AAA Source"})
    prepared = prepare_evidence([record_z, record_a])
    assert len(prepared.records) == 1
    assert prepared.records[0]["Source"] == "AAA Source"


def test_dedup_sort_breaks_date_ties_chronologically():
    later = bill(**{"Date": "02/01/2024"})
    earlier = bill(**{"Date": "01/01/2024"})
    prepared = prepare_evidence([later, earlier])
    assert len(prepared.records) == 1
    assert prepared.records[0]["Date"] == "01/01/2024"


# The initial dedup sort's `str(r["Invoice #"])` tie-break component is
# equivalent in practice: every path in `_same_event` that recognizes two
# records as the same event (other than a shared Reconciled Event ID,
# which `_link_statement_observations` always clears for non-historical
# rows before this sort runs) requires their Invoice # to already be equal
# or both blank. Two genuine duplicates can therefore never differ on this
# field, so mutating it never changes which of two true duplicates is
# chosen as the kept record.


def test_kept_records_are_never_merged_across_unrelated_events():
    event_a = bill(**{"Account": "ACC-A", "Invoice #": "INV-A"})
    event_b = bill(**{"Account": "ACC-B", "Invoice #": "INV-B"})
    prepared = prepare_evidence([event_a, event_b])
    assert len(prepared.records) == 2


def test_final_order_sorts_undated_records_after_dated_ones():
    dated = bill(**{"Account": "ACC-DATED", "Invoice #": "INV-DATED", "Date": "01/01/2024"})
    undated = bill(**{"Account": "ACC-UNDATED", "Invoice #": "INV-UNDATED", "Date": "N/A"})
    prepared = prepare_evidence([undated, dated])
    assert [r["Account"] for r in prepared.records] == ["ACC-DATED", "ACC-UNDATED"]


def test_final_order_sorts_by_date_before_invoice_or_source():
    later = bill(**{"Account": "ACC-LATER", "Invoice #": "AAA-LATER", "Date": "02/01/2024"})
    earlier = bill(**{"Account": "ACC-EARLIER", "Invoice #": "ZZZ-EARLIER", "Date": "01/01/2024"})
    prepared = prepare_evidence([later, earlier])
    assert [r["Account"] for r in prepared.records] == ["ACC-EARLIER", "ACC-LATER"]


# mutmut survivors 211, 212 (order()'s `date = parse_to_sort_date(r["Date"])`
# replaced wholesale by None / parse_to_sort_date(None)) are covered by the
# chronological-order tests above, and survivor 216 (`pd.isna(date)` -> `pd.
# isna(None)` for only the first tuple element) is equivalent: the second
# element's own, unmutated `pd.isna(date)` check already substitutes
# `Timestamp.max` for every missing date, so the first element's boolean is
# fully redundant for ordering purposes in every case (both dates present,
# one missing, or both missing).
#
# mutmut survivor 217 (`pd.Timestamp.max if (pd.isna(date)) and False else
# date`, always taking the `else date` branch) is also equivalent: Python's
# tuple sort only inspects this second element when the first, unmutated
# `pd.isna(date)` element already ties -- i.e. when comparing two records
# that are *both* missing a date. `parse_to_sort_date` returns the single
# `pd.NaT` sentinel (a singleton) for every unparseable value, so under the
# mutant both such records carry the identical raw `pd.NaT` instead of the
# identical `pd.Timestamp.max`; either way they compare as tied and fall
# through to the next tie-break field, so the substitution's exact value
# never changes which record sorts first.


def test_final_order_breaks_same_date_ties_by_invoice_number():
    record_z = bill(
        **{"Account": "ACC-Z", "Invoice #": "ZZZ-INV", "Date": "01/01/2024", "Tariff": "Fixed"}
    )
    record_a = bill(**{"Account": "ACC-A2", "Invoice #": "AAA-INV", "Date": "01/01/2024"})
    prepared = prepare_evidence([record_z, record_a])
    assert [r["Account"] for r in prepared.records] == ["ACC-A2", "ACC-Z"]


def test_final_order_breaks_same_date_invoice_ties_by_source():
    record_z = bill(
        **{
            "Account": "ACC-SRC-Z",
            "Invoice #": "INV-TIE",
            "Date": "01/01/2024",
            "Source": "ZZZ Source",
            "Tariff": "Fixed",
        }
    )
    record_a = bill(
        **{
            "Account": "ACC-SRC-A",
            "Invoice #": "INV-TIE",
            "Date": "01/01/2024",
            "Source": "AAA Source",
        }
    )
    prepared = prepare_evidence([record_z, record_a])
    assert [r["Account"] for r in prepared.records] == ["ACC-SRC-A", "ACC-SRC-Z"]


def test_duplicate_record_is_deep_copied_from_its_source_row():
    nested = {"inner": ["original"]}
    original = bill()
    duplicate = bill(**{"Document Date": nested})
    prepared = prepare_evidence([original, duplicate])
    assert len(prepared.duplicates) == 1
    occurrence = prepared.records[0]["Source Occurrences"][0]
    prepared.duplicates[0]["Document Date"]["inner"].append("mutated")
    assert occurrence["Document Date"] == {"inner": ["original"]}


def test_duplicate_of_label_is_exact_and_names_the_kept_record():
    original = bill()
    duplicate = bill()
    prepared = prepare_evidence([original, duplicate])
    assert len(prepared.duplicates) == 1
    kept = prepared.records[0]
    assert (
        prepared.duplicates[0]["Duplicate Of"]
        == f"{kept['Source']} · {kept['Date']} · {kept['Invoice #']}"
    )


def test_cancel_rebill_admitted_accumulates_rather_than_being_overwritten():
    original = bill(**{"Cancel/Rebill Admitted": "true"})
    duplicate = bill(**{"Cancel/Rebill Admitted": "false"})
    prepared = prepare_evidence([original, duplicate])
    assert prepared.records[0]["Cancel/Rebill Admitted"] is True


def test_source_occurrences_capture_every_tracked_field_under_its_own_name():
    original = bill(**{"Attachment Name": "attach.pdf"})
    duplicate = bill(
        **{
            "Attachment Name": "attach.pdf",
            "Original Filename": "orig.pdf",
            "Content Hash": "hash123",
            "Source PDF Text": "pdf text",
            "_regex_trace": "trace-info",
            "Source Row": "row-5",
            "Document Date": "03/01/2024",
            "Posting Date": "04/01/2024",
            "First Billed Date": "05/01/2024",
            "Original Invoice #": "ORIG-99",
            "Document Role": "Something Else",
            "Text Extraction": "ocr",
            "OCR Pages": 3,
            "OCR Minimum Confidence (%)": 88,
            "OCR Review Required": True,
        }
    )
    prepared = prepare_evidence([original, duplicate])
    occurrence = prepared.records[0]["Source Occurrences"][0]
    assert occurrence["Attachment Name"] == "attach.pdf"
    assert occurrence["Original Filename"] == "orig.pdf"
    assert occurrence["Content Hash"] == "hash123"
    assert occurrence["Source PDF Text"] == "pdf text"
    assert occurrence["_regex_trace"] == "trace-info"
    assert occurrence["Source Row"] == "row-5"
    assert occurrence["Document Date"] == "03/01/2024"
    assert occurrence["Posting Date"] == "04/01/2024"
    assert occurrence["First Billed Date"] == "05/01/2024"
    assert occurrence["Original Invoice #"] == "ORIG-99"
    assert occurrence["Document Role"] == "Something Else"
    assert occurrence["Text Extraction"] == "ocr"
    assert occurrence["OCR Pages"] == 3
    assert occurrence["OCR Minimum Confidence (%)"] == 88
    assert occurrence["OCR Review Required"] is True


# mutmut survivors 197, 199 (`cfg.get("amalgamate_duplicates", None)` and
# `cfg.get("amalgamate_duplicates", )`, i.e. the key's own default value
# changed from False to None, or omitted entirely) are equivalent: the
# default only matters when the key is absent, and the only use of this
# value is a truthiness check (`if cfg.get(...):`). `None` and `False` are
# both falsy, so amalgamation is skipped either way.
def test_amalgamate_duplicates_defaults_to_off():
    original = bill()
    duplicate = bill()
    duplicate["Custom Note"] = "extra-info"
    prepared = prepare_evidence([original, duplicate])
    assert "Custom Note" not in prepared.records[0]


def test_amalgamate_duplicates_backfills_blank_fields_without_overwriting_real_ones():
    original = bill(**{"Custom Note B": "original-b"})
    original["Custom Note A"] = ""
    duplicate = bill(**{"Custom Note B": "dup-b"})
    duplicate["Custom Note A"] = "new-a"
    duplicate["Custom Note C"] = ""
    prepared = prepare_evidence([original, duplicate], {"amalgamate_duplicates": True})
    kept = prepared.records[0]
    assert kept["Custom Note A"] == "new-a"
    assert kept["Custom Note B"] == "original-b"
    assert "Custom Note C" not in kept


def test_amalgamate_duplicates_deep_copies_a_mutable_backfilled_value():
    nested = {"inner": ["original"]}
    original = bill()
    duplicate = bill(**{"Document Date": nested})
    prepared = prepare_evidence([original, duplicate], {"amalgamate_duplicates": True})
    kept = prepared.records[0]
    occurrence = kept["Source Occurrences"][0]
    kept["Document Date"]["inner"].append("mutated")
    assert occurrence["Document Date"] == {"inner": ["original"]}


# mutmut survivor 245 (`cast(ConfigDict, cfg)` -> `cast(None, cfg)`, the
# type passed to prepare_evidence's final `typing.cast` call) is
# equivalent: `cast()` is purely a static-type-checker hint and returns
# its second argument unchanged at runtime regardless of the first, with
# no side effects, so no test can observe a difference.


# ---------- mutation-testing gaps in balance_frame ----------


def test_a_bare_balance_series_with_only_amount_column_is_recognized():
    df = pd.DataFrame({"Date": ["01/01/2024"], "Amount (£)": [100.0]})
    result = balance_frame(df)
    assert len(result) == 1
    assert result.iloc[0]["Balance (£)"] == 100.0


def test_presence_of_entry_type_column_prevents_the_bare_series_rewrite():
    df = pd.DataFrame({"Date": ["01/01/2024"], "Entry Type": ["Payment"], "Amount (£)": [100.0]})
    result = balance_frame(df)
    assert len(result) == 0


def test_presence_of_amount_kind_column_prevents_the_bare_series_rewrite():
    df = pd.DataFrame(
        {"Date": ["01/01/2024"], "Amount Kind": ["Transaction"], "Amount (£)": [100.0]}
    )
    result = balance_frame(df)
    assert len(result) == 0


def test_presence_of_balance_column_prevents_the_bare_series_rewrite():
    df = pd.DataFrame({"Date": ["01/01/2024"], "Balance (£)": [None], "Amount (£)": [100.0]})
    result = balance_frame(df)
    assert len(result) == 0


def test_balance_frame_never_exposes_a_raw_index_column():
    df = pd.DataFrame({"Date": ["01/01/2024"], "Amount (£)": [100.0]})
    result = balance_frame(df)
    assert "index" not in result.columns


# mutmut survivor 46 (`sort_values(kind="stable")` -> `kind="STABLE"`) is
# equivalent for the same reason documented for analysis_frame's own
# identical mutation: numpy resolves the `kind` string case-insensitively
# by its first letter.
def test_balance_frame_sort_is_stable_for_rows_sharing_the_same_date():
    df = pd.DataFrame(
        {
            "Date": ["01/01/2024"] * 50,
            "Account": [f"ACC-{i}" for i in range(50)],
            "Amount (£)": [100.0] * 50,
        }
    )
    result = balance_frame(df)
    assert result["Account"].tolist() == [f"ACC-{i}" for i in range(50)]


# ---------- mutation-testing gaps in monthly_balance_frame ----------


def test_monthly_balance_frame_returns_nothing_when_rows_span_multiple_accounts():
    df = pd.DataFrame(
        [
            {"Account": "ACC-1", "Date": "01/01/2024", "Amount (£)": 100.0},
            {"Account": "ACC-2", "Date": "01/02/2024", "Amount (£)": 200.0},
        ]
    )
    result = monthly_balance_frame(df)
    assert len(result) == 0


def test_monthly_balance_frame_resamples_to_month_end_with_the_expected_columns():
    df = pd.DataFrame([{"Account": "ACC-1", "Date": "15/06/2024", "Amount (£)": 100.0}])
    result = monthly_balance_frame(df)
    assert result.iloc[0]["Date"] == "30/06/2024"
    assert result.iloc[0]["Balance (£)"] == 100.0
    assert result.iloc[0]["Amount Kind"] == "Balance"


# ---------- mutation-testing gaps in identity, number, money, normalize_frame ----------


# mutmut survivor 8 for identity (the blank-string entry in its sentinel
# set deleted) is equivalent: `s.lower() in {...}` can only be checked
# against the blank sentinel when `s` itself is already `""`, and the
# function's "not recognized" branch returns `s` unchanged — which is
# already `""` in that case, so removing `""` from the set has no
# observable effect.
@pytest.mark.parametrize("value", ["unknown", "UNKNOWN", "<na>", "<NA>"])
def test_identity_recognizes_every_case_of_its_sentinel_values_as_blank(value):
    assert identity(value) == ""


def test_number_strips_the_pound_sign():
    assert number("£100") == 100.0


def test_number_strips_commas():
    assert number("1,000") == 1000.0


def test_money_rounds_an_exact_half_pence_up_rather_than_to_even():
    assert money("2.005") == 2.01


# mutmut survivor 5 for normalize_frame (`df.to_dict("records")` ->
# `df.to_dict("RECORDS")`) is equivalent: pandas lowercases the `orient`
# argument itself (`orient = orient.lower()`) before using it, so any
# case variation of "records" behaves identically.
