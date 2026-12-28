"""Independent economic examples for consolidated claims and already applied credits."""

import copy

import pytest

from edf_bill_fetcher.processors.claim_reconciliation import (
    build_reconciliation,
    empty_state,
    group_digest,
    separation_digest,
    validate_state,
)
from edf_bill_fetcher.processors.rebilling_ledger import build_ledger, schedule_digest
from edf_bill_fetcher.processors.revisions import build_revisions


def evidence(active=("a", "b")):
    base = {
        "Account": "A-EXAMPLE",
        "Fuel": "Electricity",
        "Meter": "EXAMPLE-METER",
        "Entry Type": "New Bill",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
    }
    items = [
        {
            "id": "a",
            "included": True,
            "record": {
                **base,
                "Invoice #": "OLD",
                "Date": "01/02/2024",
                "Period Charge (£)": 100,
                "Transaction Amount (£)": 100,
                "Balance (£)": 250,
            },
        },
        {
            "id": "b",
            "included": True,
            "record": {
                **base,
                "Invoice #": "REPLACEMENT",
                "Date": "02/02/2024",
                "Period Charge (£)": 120,
                "Transaction Amount (£)": 120,
                "Balance (£)": 270,
            },
        },
        {
            "id": "c",
            "included": True,
            "record": {
                **base,
                "Invoice #": "CREDIT",
                "Date": "02/02/2024",
                "Entry Type": "Credit",
                "Transaction Amount (£)": -100,
                "Details": "Cancels OLD",
            },
        },
        {
            "id": "d",
            "included": True,
            "record": {
                **base,
                "Invoice #": "NEXT",
                "Date": "01/03/2024",
                "Period From": "01/02/2024",
                "Period To": "29/02/2024",
                "Period Charge (£)": 200,
                "Transaction Amount (£)": 200,
            },
        },
    ]
    return items, make_ledger(items, active)


def make_ledger(items, active=("a", "b")):
    positions = [
        {
            "row_id": key,
            "source_digest": schedule_digest(items, [], key),
            "status": "challenged",
            "challenged_amount": "200.00",
            "proposed_reduction": "200.00",
            "first_demand_date": None,
            "basis": "Full challenge pending the earlier billing history",
            "edf_request": "Earliest demand and allocation of extra charges",
        }
        for key in active
    ]
    return build_ledger(items, build_revisions(items), positions)


def group(items, ledger, key="C1", members=("a", "b"), **changes):
    g = {
        "id": key,
        "title": "Historic replacement charges",
        "status": "reviewed",
        "members": list(members),
        "challenged": "120.00",
        "reduction": "120.00",
        "credits": [],
        "reason": "These invoices demand the same charges; this is the consolidated challenge, not their sum.",
        "account_link_reason": "",
        "source_digest": "0" * 64,
        **changes,
    }
    state = empty_state()
    state["groups"] = [g]
    normalized = validate_state(items, state)["groups"][0]
    normalized["source_digest"] = group_digest(items, ledger, normalized)
    return normalized


def credit(amount, treatment="cancellation_offset", row_id="c"):
    return {
        "row_id": row_id,
        "amount": amount,
        "treatment": treatment,
        "reason": "Verified the original credit and its allocation against the source history",
    }


def reconcile(items, ledger, groups, separations=()):
    state = empty_state()
    state.update(groups=groups, separations=list(separations))
    return build_reconciliation(items, ledger, state)


def test_group_digest_ignores_a_merely_suggested_revision_link():
    items, ledger_with_link = evidence()
    ledger_without_link = copy.deepcopy(ledger_with_link)
    next(d for d in ledger_without_link["documents"] if d["row_id"] == "b")["incoming"] = []
    g = group(items, ledger_with_link)
    assert group_digest(items, ledger_with_link, g) == group_digest(items, ledger_without_link, g)


def test_group_digest_is_sensitive_to_a_members_position_content():
    items, _ = evidence()
    ledger_a = make_ledger(items)
    positions_b = [
        {
            "row_id": key,
            "source_digest": schedule_digest(items, [], key),
            "status": "challenged",
            "challenged_amount": "300.00",
            "proposed_reduction": "300.00",
            "first_demand_date": None,
            "basis": "Full challenge pending the earlier billing history",
            "edf_request": "Earliest demand and allocation of extra charges",
        }
        for key in ("a", "b")
    ]
    ledger_b = build_ledger(items, build_revisions(items), positions_b)
    g = group(items, ledger_a)
    assert group_digest(items, ledger_a, g) != group_digest(items, ledger_b, g)


def test_group_digest_tolerates_a_credit_row_id_absent_from_the_ledger_documents():
    items, _ = evidence()
    ledger = make_ledger(items[:2])
    g = group(items, ledger, credits=[credit("50.00")])
    group_digest(items, ledger, g)


def test_group_digest_is_sensitive_to_a_members_needs_review_flag():
    items, ledger_false = evidence()
    ledger_true = copy.deepcopy(ledger_false)
    next(d for d in ledger_true["documents"] if d["row_id"] == "a")["needs_review"] = True
    g = group(items, ledger_false)
    assert group_digest(items, ledger_false, g) != group_digest(items, ledger_true, g)


def test_group_digest_defaults_a_missing_needs_review_key_to_false():
    items, ledger_explicit = evidence()
    next(d for d in ledger_explicit["documents"] if d["row_id"] == "a")["needs_review"] = False
    ledger_missing = copy.deepcopy(ledger_explicit)
    del next(d for d in ledger_missing["documents"] if d["row_id"] == "a")["needs_review"]
    g = group(items, ledger_explicit)
    assert group_digest(items, ledger_explicit, g) == group_digest(items, ledger_missing, g)


# mutmut survivors 43, 44, 48, 49, 50, 51, 52, 53, 60, 61, 69, 70 in
# group_digest (renaming one of the payload dict's own key literals, e.g.
# "group" -> "GROUP" or "position" -> "XXpositionXX") are equivalent:
# group_digest's result is only ever compared for equality against another
# group_digest call, never inspected for its own structure or content, and
# a uniform rename of one of these keys changes both sides of any such
# comparison identically. It can never turn an otherwise-equal pair of
# digests unequal, or vice versa, so no black-box test can observe it.


def test_replacement_history_is_consolidated_once_without_deducting_cancellation_twice():
    items, ledger = evidence()
    original = copy.deepcopy(items)
    claim = group(items, ledger, credits=[credit("100")])
    model = reconcile(items, ledger, [claim])
    assert model["ready"]
    assert model["proposed_reduction"] == "120.00"
    assert model["groups"][0]["cancellation_offsets"] == "100.00"
    assert model["groups"][0]["relief_received"] == "0.00"
    assert model["ledgers"][0]["observed_balance"] == "270.00"
    assert model["ledgers"][0]["illustrative_balance"] == "150.00"
    assert items == original


def test_actual_relief_is_subtracted_but_cancellation_offsets_are_not():
    items, ledger = evidence()
    claim = group(items, ledger, credits=[credit("70"), credit("30", "already_applied_relief")])
    model = reconcile(items, ledger, [claim])
    assert model["ready"]
    assert model["proposed_reduction"] == "90.00"
    assert model["groups"][0]["relief_received"] == "30.00"
    assert model["groups"][0]["cancellation_offsets"] == "70.00"


def test_overlaps_block_a_total_until_separate_charges_are_explicitly_substantiated():
    items, ledger = evidence()
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("b",))
    blocked = reconcile(items, ledger, [a, b])
    assert not blocked["ready"]
    assert blocked["proposed_reduction"] is None
    assert blocked["overlaps"][0]["kind"] == "overlapping_periods"
    decision = {
        "groups": ["C1", "C2"],
        "reason": "Distinct specifically identified charge lines; their source allocations are separate",
        "source_digest": separation_digest(items, ledger, a, b),
    }
    resolved = reconcile(items, ledger, [a, b], [decision])
    assert resolved["ready"]
    assert resolved["proposed_reduction"] == "240.00"
    b["reduction"] = "100.00"
    b["source_digest"] = group_digest(items, ledger, b)
    stale = reconcile(items, ledger, [a, b], [decision])
    assert not stale["ready"]
    assert stale["overlaps"][0]["needs_review"]


def test_same_document_in_two_groups_cannot_be_waived():
    items, ledger = evidence(("a",))
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("a",))
    decision = {
        "groups": ["C1", "C2"],
        "reason": "Attempt to treat duplicates separately",
        "source_digest": separation_digest(items, ledger, a, b),
    }
    model = reconcile(items, ledger, [a, b], [decision])
    assert not model["ready"]
    assert model["overlaps"][0]["kind"] == "shared_documents"
    assert not model["overlaps"][0]["resolved"]


def test_distinct_periods_can_total_but_an_ungrouped_position_still_blocks_completion():
    items, ledger = evidence(("a", "d"))
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("d",))
    model = reconcile(items, ledger, [a, b])
    assert model["ready"]
    assert not model["overlaps"]
    assert model["proposed_reduction"] == "240.00"
    partial = reconcile(items, ledger, [a])
    assert partial["reviewed_subtotal"] == "120.00"
    assert partial["proposed_reduction"] is None
    assert partial["unresolved_positions"] == ["d"]


def test_a_credit_cannot_be_spent_twice_across_reviewed_groups():
    items, ledger = evidence(("a", "d"))
    a = group(items, ledger, members=("a",), credits=[credit("70", "already_applied_relief")])
    b = group(items, ledger, "C2", ("d",), credits=[credit("50", "already_applied_relief")])
    model = reconcile(items, ledger, [a, b])
    assert not model["ready"]
    assert model["proposed_reduction"] is None
    assert all(any("more than once" in issue for issue in g["issues"]) for g in model["groups"])


@pytest.mark.parametrize(
    "change",
    [
        "excluded",
        "amount",
        "draft",
        "conflicting_meter",
        "missing_account",
        "no_members",
        "unknown_credit",
        "excess_credit",
        "excess_relief",
    ],
)
def test_invalid_or_changed_evidence_never_becomes_a_publishable_total(change):
    items, ledger = evidence()
    claim = group(items, ledger)
    if change == "excluded":
        items[1]["included"] = False
    elif change == "amount":
        items[0]["record"]["Period Charge (£)"] = 500
    elif change == "draft":
        claim["status"] = "draft"
    elif change == "conflicting_meter":
        items[1]["record"]["Meter"] = "OTHER"
    elif change == "missing_account":
        items[1]["record"]["Account"] = ""
    elif change == "no_members":
        claim["status"] = "draft"
        claim["members"] = []
    elif change == "unknown_credit":
        items[2]["record"]["Transaction Amount (£)"] = None
        claim["credits"] = [credit("10")]
    elif change == "excess_credit":
        claim["credits"] = [credit("101")]
    else:
        claim.update(reduction="20.00", credits=[credit("30", "already_applied_relief")])
    updated = make_ledger(items)
    if change != "amount":
        claim["source_digest"] = group_digest(items, updated, claim)
    model = reconcile(items, updated, [claim])
    assert not model["ready"]
    assert model["proposed_reduction"] is None
    expected_issue = {
        "conflicting_meter": "Conflicting fuel, meter or register identities cannot be consolidated.",
        "missing_account": "An assigned record has no known account; verify its identity.",
        "no_members": "No challenged bills have been assigned to this group.",
    }.get(change)
    if expected_issue is not None:
        assert expected_issue in model["groups"][0]["issues"]


def test_linking_accounts_needs_a_shared_supply_and_explicit_evidence_reason():
    items, _ = evidence()
    items[1]["record"]["Account"] = "A-MIGRATED"
    ledger = make_ledger(items)
    claim = group(items, ledger)
    assert not reconcile(items, ledger, [claim])["ready"]
    claim = group(
        items,
        ledger,
        account_link_reason="Original account transfer document links the same physical meter and electricity supply",
    )
    model = reconcile(items, ledger, [claim])
    assert model["ready"]
    assert len(model["groups"][0]["scope"]["accounts"]) == 2


@pytest.mark.parametrize(
    ("field", "value", "message"),
    [
        ("reduction", -1, "non-negative money"),
        ("challenged", True, "non-negative money"),
        ("reduction", "nan", "non-negative money"),
        ("reduction", "1.001", "non-negative money"),
        ("reduction", "121", "cannot exceed it"),
        ("status", "legal entitlement", "draft, reviewed or withdrawn"),
        ("members", ["missing"], "unique, known bill records"),
        ("members", ["a", "a"], "unique, known bill records"),
        ("reason", "", "text of at most"),
        ("title", "", "text of at most"),
        ("title", "x" * 201, "text of at most"),
        ("source_digest", "not-a-digest", "Invalid reconciliation evidence digest"),
    ],
)
def test_bad_claim_inputs_are_rejected(field, value, message):
    items, ledger = evidence()
    with pytest.raises(ValueError, match=message):
        group(items, ledger, **{field: value})


def test_credit_allocation_of_exactly_one_pound_is_allowed():
    items, ledger = evidence()
    claim = group(items, ledger, credits=[credit("1.00")])
    assert claim["credits"][0]["amount"] == "1.00"


@pytest.mark.parametrize(
    ("field", "value"),
    [("reason", ""), ("reason", " ")],
)
def test_credit_allocation_reason_is_required(field, value):
    items, ledger = evidence()
    with pytest.raises(ValueError, match="text of at most"):
        group(items, ledger, credits=[{**credit("10"), field: value}])


def test_separation_reason_is_required():
    items, ledger = evidence()
    left = group(items, ledger, "C1", ("a",))
    right = group(items, ledger, "C2", ("b",))
    state = empty_state()
    state["groups"] = [left, right]
    state["separations"] = [
        {
            "groups": ["C1", "C2"],
            "reason": "",
            "source_digest": separation_digest(items, ledger, left, right),
        }
    ]
    with pytest.raises(ValueError, match="text of at most"):
        validate_state(items, state)


def test_validate_state_does_not_alias_separation_group_lists():
    items, ledger = evidence()
    left = group(items, ledger, "C1", ("a",))
    right = group(items, ledger, "C2", ("b",))
    state = empty_state()
    state["groups"] = [left, right]
    pair = ["C1", "C2"]
    state["separations"] = [
        {
            "groups": pair,
            "reason": "Verified distinct charge allocations on the original bills",
            "source_digest": separation_digest(items, ledger, left, right),
        }
    ]
    result = validate_state(items, state)
    pair.append("mutated")
    assert result["separations"][0]["groups"] == ["C1", "C2"]


def test_missing_or_conflicting_balance_observations_do_not_turn_into_zero():
    items, ledger = evidence()
    items[0]["record"]["Balance (£)"] = None
    items[1]["record"]["Balance (£)"] = None
    ledger = make_ledger(items)
    claim = group(items, ledger)
    entry = reconcile(items, ledger, [claim])["ledgers"][0]
    assert entry["observed_balance"] is None
    assert entry["illustrative_balance"] is None


# ---------- mutation-testing gaps in build_reconciliation ----------


def _multi_account_items(meter_a, meter_b, fuel_a, fuel_b):
    base = {
        "Entry Type": "New Bill",
        "Period From": "01/01/2024",
        "Period To": "31/01/2024",
        "Date": "01/02/2024",
        "Period Charge (£)": 100,
        "Transaction Amount (£)": 100,
        "Balance (£)": 150,
    }
    return [
        {
            "id": "a",
            "included": True,
            "record": {
                **base,
                "Account": "A-EXAMPLE",
                "Meter": meter_a,
                "Fuel": fuel_a,
                "Invoice #": "A1",
            },
        },
        {
            "id": "b",
            "included": True,
            "record": {
                **base,
                "Account": "B-OTHER",
                "Meter": meter_b,
                "Fuel": fuel_b,
                "Invoice #": "B1",
            },
        },
    ]


def _link_reason_issue(meter_a="M1", meter_b="M1", fuel_a="Electricity", fuel_b="Electricity"):
    items = _multi_account_items(meter_a, meter_b, fuel_a, fuel_b)
    ledger = make_ledger(items)
    claim = group(
        items,
        ledger,
        members=("a", "b"),
        account_link_reason="Shared supply confirmed by engineer visit",
    )
    model = reconcile(items, ledger, [claim])
    return model["groups"][0]["issues"]


def test_differing_fuel_alone_still_requires_the_account_link_reason_check():
    issues = _link_reason_issue(fuel_b="Gas")
    assert (
        "Linking accounts needs a shared known meter/fuel and an explicit source-backed account-link reason."
        in issues
    )


def test_differing_meter_alone_still_requires_the_account_link_reason_check():
    issues = _link_reason_issue(meter_b="M2")
    assert (
        "Linking accounts needs a shared known meter/fuel and an explicit source-backed account-link reason."
        in issues
    )


def test_one_row_missing_its_fuel_alone_still_requires_the_account_link_reason_check():
    issues = _link_reason_issue(fuel_b="")
    assert (
        "Linking accounts needs a shared known meter/fuel and an explicit source-backed account-link reason."
        in issues
    )


def test_a_changed_group_evidence_is_flagged_stale():
    items, ledger = evidence()
    claim = group(items, ledger)
    claim["source_digest"] = "0" * 64
    model = reconcile(items, ledger, [claim])
    assert model["groups"][0]["needs_review"]
    assert (
        "The group or its evidence changed; verify and save the group again."
        in model["groups"][0]["issues"]
    )


def test_excluded_member_bill_names_its_invoice_number():
    items, ledger = evidence()
    claim = group(items, ledger)
    items[1]["included"] = False
    ledger = make_ledger(items)
    model = reconcile(items, ledger, [claim])
    assert "Excluded bill: REPLACEMENT." in model["groups"][0]["issues"]


def test_member_bill_without_a_challenged_position_names_its_invoice_number():
    items, ledger = evidence(active=("a",))
    claim = group(items, ledger)
    model = reconcile(items, ledger, [claim])
    assert "Bill REPLACEMENT needs a current challenged position." in model["groups"][0]["issues"]


def test_credit_allocations_for_the_same_row_accumulate_before_checking_the_limit():
    items, ledger = evidence()
    items[2]["record"]["Transaction Amount (£)"] = -70
    ledger = make_ledger(items)
    claim = group(
        items,
        ledger,
        credits=[
            credit("50", "cancellation_offset"),
            credit("30", "already_applied_relief"),
        ],
    )
    model = reconcile(items, ledger, [claim])
    assert any(
        "exceeds an included, known negative transaction" in issue
        for issue in model["groups"][0]["issues"]
    )


def test_excess_credit_allocation_names_its_invoice_number():
    items, ledger = evidence()
    claim = group(items, ledger, credits=[credit("101")])
    model = reconcile(items, ledger, [claim])
    assert (
        "Credit allocation for CREDIT exceeds an included, known negative transaction."
        in model["groups"][0]["issues"]
    )


def test_a_non_negative_actual_transaction_blocks_credit_allocation_even_when_small():
    items, ledger = evidence()
    items[2]["record"]["Transaction Amount (£)"] = 0.5
    ledger = make_ledger(items)
    claim = group(items, ledger, credits=[credit("0.10")])
    model = reconcile(items, ledger, [claim])
    assert (
        "Credit allocation for CREDIT exceeds an included, known negative transaction."
        in model["groups"][0]["issues"]
    )
    assert (
        "This credit has been allocated more than once across reviewed groups; reconcile its total use."
        in model["groups"][0]["issues"]
    )


def test_relief_and_cancellation_offsets_each_accumulate_across_several_credits():
    items, ledger = evidence()
    items.append(
        {
            "id": "e",
            "included": True,
            "record": {
                **items[2]["record"],
                "Invoice #": "CREDIT2",
                "Transaction Amount (£)": -100,
            },
        }
    )
    ledger = make_ledger(items)
    claim = group(
        items,
        ledger,
        credits=[
            credit("20", "already_applied_relief", row_id="c"),
            credit("30", "already_applied_relief", row_id="e"),
            credit("15", "cancellation_offset", row_id="c"),
            credit("25", "cancellation_offset", row_id="e"),
        ],
    )
    model = reconcile(items, ledger, [claim])
    assert model["groups"][0]["relief_received"] == "50.00"
    assert model["groups"][0]["cancellation_offsets"] == "40.00"


def test_relief_exactly_equal_to_the_reduction_is_fully_spent_not_excess():
    items, ledger = evidence()
    claim = group(
        items, ledger, reduction="50.00", credits=[credit("50", "already_applied_relief")]
    )
    model = reconcile(items, ledger, [claim])
    assert (
        "Relief already received exceeds this group's proposed reduction."
        not in model["groups"][0]["issues"]
    )
    assert model["groups"][0]["further_reduction"] == "0.00"


def test_relief_exceeding_the_reduction_is_flagged_exactly():
    items, ledger = evidence()
    claim = group(
        items, ledger, reduction="50.00", credits=[credit("60", "already_applied_relief")]
    )
    model = reconcile(items, ledger, [claim])
    assert (
        "Relief already received exceeds this group's proposed reduction."
        in model["groups"][0]["issues"]
    )


def test_a_draft_group_is_flagged_and_named_exactly():
    items, ledger = evidence()
    claim = group(items, ledger, status="draft")
    model = reconcile(items, ledger, [claim])
    assert "Group is still a draft." in model["groups"][0]["issues"]


def test_a_withdrawn_group_is_excluded_from_overlap_and_readiness_checks():
    items, ledger = evidence()
    group1 = group(items, ledger, "C1", ("a", "b"))
    group2 = group(items, ledger, "C2", ("a", "b"), status="withdrawn")
    model = reconcile(items, ledger, [group1, group2])
    assert model["ready"]
    assert not model["overlaps"]


def test_a_doubly_allocated_credit_marks_the_group_not_ready_exactly():
    items, ledger = evidence(("a", "d"))
    a = group(items, ledger, members=("a",), credits=[credit("70", "already_applied_relief")])
    b = group(items, ledger, "C2", ("d",), credits=[credit("50", "already_applied_relief")])
    model = reconcile(items, ledger, [a, b])
    assert all(g["ready"] is False for g in model["groups"])
    assert all(
        "This credit has been allocated more than once across reviewed groups; reconcile its total use."
        in g["issues"]
        for g in model["groups"]
    )


def test_a_non_overlapping_pair_does_not_abort_checking_a_later_overlapping_one():
    items, ledger = evidence(("a", "b", "d"))
    group_a = group(items, ledger, "A", ("a",))
    group_b = group(items, ledger, "B", ("d",))
    group_c = group(items, ledger, "C", ("b",))
    model = reconcile(items, ledger, [group_a, group_b, group_c])
    pairs = {tuple(o["groups"]) for o in model["overlaps"]}
    assert ("A", "C") in pairs


def test_overlap_decision_reason_defaults_to_empty_and_is_carried_through_when_set():
    items, ledger = evidence()
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("b",))
    blocked = reconcile(items, ledger, [a, b])
    assert blocked["overlaps"][0]["reason"] == ""
    decision = {
        "groups": ["C1", "C2"],
        "reason": "Distinct specifically identified charge lines; their source allocations are separate",
        "source_digest": separation_digest(items, ledger, a, b),
    }
    resolved = reconcile(items, ledger, [a, b], [decision])
    assert resolved["overlaps"][0]["reason"] == (
        "Distinct specifically identified charge lines; their source allocations are separate"
    )


def test_shared_document_overlap_message_names_both_groups_in_order():
    items, ledger = evidence(("a",))
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("a",))
    model = reconcile(items, ledger, [a, b])
    assert (
        "Groups C1 and C2 share a document; merge or reassign it." in model["groups"][0]["issues"]
    )


def test_overlapping_period_message_names_both_groups_in_order():
    items, ledger = evidence()
    a, b = group(items, ledger, members=("a",)), group(items, ledger, "C2", ("b",))
    model = reconcile(items, ledger, [a, b])
    assert (
        "Potential overlap between C1 and C2; merge them or substantiate separate charges."
        in model["groups"][0]["issues"]
    )


def test_an_excluded_candidate_does_not_abort_checking_later_ones():
    items, ledger = evidence()
    items.insert(
        0,
        {
            "id": "zzz",
            "included": False,
            "record": {**items[0]["record"], "Invoice #": "EXCLUDED", "Balance (£)": 999},
        },
    )
    ledger = make_ledger(items)
    claim = group(items, ledger)
    model = reconcile(items, ledger, [claim])
    assert model["ledgers"][0]["observed_balance"] == "270.00"


def test_an_unparseable_date_does_not_abort_checking_later_candidates():
    items, ledger = evidence()
    items.insert(
        0,
        {
            "id": "zzz",
            "included": True,
            "record": {
                **items[0]["record"],
                "Invoice #": "BADDATE",
                "Date": "not-a-date",
                "Balance (£)": 999,
            },
        },
    )
    ledger = make_ledger(items)
    claim = group(items, ledger)
    model = reconcile(items, ledger, [claim])
    assert model["ledgers"][0]["observed_balance"] == "270.00"


def test_an_iso_formatted_date_can_still_establish_the_observed_balance():
    items, ledger = evidence()
    items[1]["record"]["Date"] = "2024-02-02"
    ledger = make_ledger(items)
    claim = group(items, ledger)
    model = reconcile(items, ledger, [claim])
    assert model["ledgers"][0]["observed_balance"] == "270.00"


# mutmut survivor 187 (`Entry Type not in BILLS | {"Credit"} or not
# indexed[key]["included"]` -> the `or` joining these two clauses became
# `and`) is equivalent: `build_reconciliation` calls `validate_state` on
# the very same `items` as its first statement, and that call already
# rejects any credit whose row_id's Entry Type is outside
# `BILLS | {"Credit"}` -- by the time this redundant re-check runs, every
# credit's Entry Type is already known-good, so the first clause is
# always false and the `or`/`and` distinction never fires.
#
# mutmut survivors 203, 322 (the per-group and cross-group `actual >= 0` ->
# `actual > 0` boundary) are equivalent: the only value where `>= 0` and
# `> 0` disagree is `actual == 0` exactly, and at that value `abs(actual)`
# is `0`, so the sibling `allocated/sum(...) > abs(actual)` disjunct in the
# same condition is already true for any credit amount -- credits must be
# strictly positive (`validate_state` rejects a zero or negative amount),
# so that disjunct always fires regardless of this boundary's own value.
#
# mutmut survivors 327, 461 (`sum(generator, Decimal("0"))` /
# `sum(generator, Decimal("0.00"))` -> the explicit start value dropped,
# falling back to Python's own default of the int `0`) are equivalent:
# for 327 the generator is never empty (a key only appears in `allocations`
# once something has been appended to it), so the start value is never
# the final result; for 461, `money_text()` round-trips an int `0` through
# `parse_money()` identically to a `Decimal("0.00")`, so even an empty
# `ready_groups` produces the same formatted "0.00" either way.


# ---------- mutation-testing gaps in _text, _digest, _money, _period, _scope, _potential_overlap ----------


def test_account_link_reason_cannot_exceed_four_thousand_characters():
    items, ledger = evidence()
    with pytest.raises(ValueError, match="text of at most"):
        group(items, ledger, account_link_reason="x" * 4001)


def test_account_link_reason_of_exactly_four_thousand_characters_is_allowed():
    items, ledger = evidence()
    claim = group(items, ledger, account_link_reason="x" * 4000)
    assert claim["account_link_reason"] == "x" * 4000


def test_a_too_long_non_required_text_names_no_nonempty_requirement():
    items, ledger = evidence()
    with pytest.raises(ValueError, match=r"^Enter text of at most 4000 characters$"):
        group(items, ledger, account_link_reason="x" * 4001)


def test_a_required_empty_text_names_the_nonempty_requirement_exactly():
    items, ledger = evidence()
    with pytest.raises(ValueError, match=r"^Enter nonempty text of at most 4000 characters$"):
        group(items, ledger, credits=[{**credit("10"), "reason": ""}])


def test_invalid_digest_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(ValueError, match=r"^Invalid reconciliation evidence digest$"):
        group(items, ledger, source_digest="not-a-digest")


def test_a_money_value_of_exactly_one_trillion_is_allowed():
    items, ledger = evidence()
    claim = group(items, ledger, reduction="1000000000000.00", challenged="1000000000000.00")
    assert claim["reduction"] == "1000000000000.00"


def test_invalid_money_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError,
        match=r"^Enter non-negative money with at most two decimal places, without currency symbols$",
    ):
        group(items, ledger, reduction=-1)


def test_scope_excludes_a_row_with_no_account_rather_than_a_blank_entry():
    items, ledger = evidence()
    items[1]["record"]["Account"] = ""
    ledger = make_ledger(items)
    claim = group(items, ledger)
    model = reconcile(items, ledger, [claim])
    assert model["groups"][0]["scope"]["accounts"] == ["EXAMPLE"]


def test_a_single_day_period_is_still_a_valid_period_not_unknown():
    items, ledger = evidence(("a", "d"))
    items[0]["record"]["Period From"] = items[0]["record"]["Period To"] = "15/01/2024"
    ledger = make_ledger(items)
    group_a = group(items, ledger, members=("a",))
    group_b = group(items, ledger, "C2", ("d",))
    model = reconcile(items, ledger, [group_a, group_b])
    assert model["overlaps"] == []


def test_overlap_check_treats_a_shared_meter_as_confirming_the_account_link():
    items = _multi_account_items("M1", "M1", "Electricity", "Electricity")
    items[1]["record"]["Period From"] = "01/02/2024"
    items[1]["record"]["Period To"] = "29/02/2024"
    ledger = make_ledger(items)
    group_a = group(items, ledger, members=("a",))
    group_b = group(items, ledger, "C2", ("b",))
    model = reconcile(items, ledger, [group_a, group_b])
    assert model["overlaps"] == []


def test_a_period_entirely_inside_another_still_counts_as_overlapping():
    items, ledger = evidence(("a", "d"))
    items[0]["record"]["Period From"], items[0]["record"]["Period To"] = "01/01/2024", "31/01/2024"
    items[3]["record"]["Period From"], items[3]["record"]["Period To"] = "15/01/2024", "20/01/2024"
    ledger = make_ledger(items)
    group_a = group(items, ledger, members=("a",))
    group_b = group(items, ledger, "C2", ("d",))
    model = reconcile(items, ledger, [group_a, group_b])
    pairs = {tuple(o["groups"]) for o in model["overlaps"]}
    assert ("C1", "C2") in pairs


def test_a_period_that_fully_contains_another_still_counts_as_overlapping():
    items, ledger = evidence(("a", "d"))
    items[0]["record"]["Period From"], items[0]["record"]["Period To"] = "15/01/2024", "20/01/2024"
    items[3]["record"]["Period From"], items[3]["record"]["Period To"] = "01/01/2024", "31/01/2024"
    ledger = make_ledger(items)
    group_a = group(items, ledger, members=("a",))
    group_b = group(items, ledger, "C2", ("d",))
    model = reconcile(items, ledger, [group_a, group_b])
    pairs = {tuple(o["groups"]) for o in model["overlaps"]}
    assert ("C1", "C2") in pairs


def test_periods_touching_at_a_single_shared_day_still_count_as_overlapping():
    items, ledger = evidence(("a", "d"))
    items[0]["record"]["Period From"], items[0]["record"]["Period To"] = "01/01/2024", "31/01/2024"
    items[3]["record"]["Period From"], items[3]["record"]["Period To"] = "31/01/2024", "29/02/2024"
    ledger = make_ledger(items)
    group_a = group(items, ledger, members=("a",))
    group_b = group(items, ledger, "C2", ("d",))
    model = reconcile(items, ledger, [group_a, group_b])
    pairs = {tuple(o["groups"]) for o in model["overlaps"]}
    assert ("C1", "C2") in pairs


# mutmut survivor _money-5 (`isinstance(value, bool) or not isinstance(value,
# (int, float, str, Decimal))` -> the `or` became `and`) is equivalent: bool
# is a subclass of int, so for any bool input the mutated condition is always
# false regardless of the right-hand clause, and for any non-bool input it is
# always false too (`False and anything`) -- in every case the function falls
# through to `Decimal(str(value))`, which itself raises `InvalidOperation` for
# every value this guard was meant to catch (booleans, lists, dicts, objects
# all fail to parse as a Decimal via their str()), so the final raised
# ValueError is identical either way.
#
# mutmut survivor _potential_overlap-93 (`if before and after` -> `or`) is
# equivalent: this filter only runs after the preceding
# `any(period is None for period in periods_a + periods_b)` check has already
# returned "unknown_periods" for any None period, so by this point every
# `before`/`after` is a non-empty two-date tuple and therefore always truthy
# -- `and` and `or` agree on every reachable input.


# ---------- mutation-testing gaps in validate_state ----------


def _synthetic_bills(n):
    return [{"id": f"m{i}", "record": {"Entry Type": "New Bill"}} for i in range(n)]


def _minimal_reviewed_group(members):
    return {
        "id": "G1",
        "title": "x",
        "status": "reviewed",
        "members": members,
        "challenged": "1.00",
        "reduction": "1.00",
        "credits": [],
        "reason": "x",
        "account_link_reason": "",
        "source_digest": "0" * 64,
    }


def test_unsupported_raw_type_is_rejected_without_crashing():
    with pytest.raises(ValueError, match=r"^Unsupported claim reconciliation state$"):
        validate_state([], 42)


def test_groups_length_boundary_is_strictly_over_one_thousand():
    raw = empty_state()
    raw["groups"] = [{}] * 1000
    with pytest.raises(ValueError, match=r"^Invalid claim group fields$"):
        validate_state([], raw)
    raw["groups"] = [{}] * 1001
    with pytest.raises(ValueError, match=r"^Too many claim groups or overlap decisions$"):
        validate_state([], raw)


def test_separations_length_boundary_is_strictly_over_ten_thousand():
    raw = empty_state()
    raw["separations"] = [{}] * 10000
    with pytest.raises(ValueError, match=r"^Invalid overlap review fields$"):
        validate_state([], raw)
    raw["separations"] = [{}] * 10001
    with pytest.raises(ValueError, match=r"^Too many claim groups or overlap decisions$"):
        validate_state([], raw)


def test_invalid_complaint_context_message_is_exact():
    raw = empty_state()
    raw["context"]["include_pack"] = "yes"
    with pytest.raises(ValueError, match=r"^Invalid complaint context$"):
        validate_state([], raw)


def test_claim_id_allows_lowercase_letters():
    items, ledger = evidence()
    claim = group(items, ledger, key="lowercaseid")
    assert claim["id"] == "lowercaseid"


def test_invalid_claim_id_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError,
        match=(
            r"^Claim IDs must be unique short identifiers containing letters, "
            r"numbers, hyphens or underscores$"
        ),
    ):
        group(items, ledger, key="")


def test_invalid_status_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError, match=r"^Claim review status must be draft, reviewed or withdrawn$"
    ):
        group(items, ledger, status="archived")


def test_non_list_members_is_rejected_without_crashing():
    items, _ = evidence()
    raw = empty_state()
    raw["groups"] = [_minimal_reviewed_group(5)]
    with pytest.raises(ValueError, match="unique, known bill records"):
        validate_state(items, raw)


def test_members_length_boundary_is_strictly_over_ten_thousand():
    items = _synthetic_bills(10001)
    raw = empty_state()
    raw["groups"] = [_minimal_reviewed_group([f"m{i}" for i in range(10000)])]
    validate_state(items, raw)
    raw["groups"] = [_minimal_reviewed_group([f"m{i}" for i in range(10001)])]
    with pytest.raises(ValueError, match=r"^A claim must reference unique, known bill records$"):
        validate_state(items, raw)


def test_credits_length_boundary_is_strictly_over_ten_thousand():
    items, ledger = evidence()
    with pytest.raises(ValueError, match=r"^Invalid credit allocation fields$"):
        group(items, ledger, credits=[{}] * 10000)
    with pytest.raises(ValueError, match=r"^Invalid claim credit allocations$"):
        group(items, ledger, credits=[{}] * 10001)


def test_invalid_credit_source_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError,
        match=r"^Credit allocations need a known source and a unique treatment per group$",
    ):
        group(items, ledger, credits=[{**credit("10"), "row_id": "nonexistent"}])


def test_credit_amount_must_be_positive_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(ValueError, match=r"^Credit allocations must be positive amounts$"):
        group(items, ledger, credits=[credit("0.00")])


def test_reduction_exceeds_challenged_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError,
        match=r"^A proposed reduction needs a challenged amount and cannot exceed it$",
    ):
        group(items, ledger, reduction="121")


def test_reviewed_group_requires_amounts_message_is_exact():
    items, ledger = evidence()
    with pytest.raises(
        ValueError,
        match=r"^Reviewing a group requires bills and its consolidated challenged/reduction amounts$",
    ):
        group(items, ledger, status="reviewed", challenged=None, reduction=None)


def test_invalid_separation_pair_message_is_exact():
    items, ledger = evidence()
    left = group(items, ledger, "C1", ("a",))
    right = group(items, ledger, "C2", ("b",))
    state = empty_state()
    state["groups"] = [left, right]
    state["separations"] = [{"groups": ["C2", "C1"], "reason": "x", "source_digest": "0" * 64}]
    with pytest.raises(
        ValueError,
        match=r"^Overlap review must reference two distinct existing groups in identifier order$",
    ):
        validate_state(items, state)


# mutmut survivor 251 (`copy.deepcopy(group)` -> `copy.copy(group)` when
# building the normalized group) is equivalent: validate_state's own field
# validation guarantees every one of this dict's non-overwritten fields
# (id, title, status, reason, account_link_reason, source_digest) is a
# plain, immutable string by this point, and "credits"/"members" -- the
# only fields holding nested mutable structure -- are unconditionally
# overwritten with freshly computed values in the same dict literal. A
# shallow copy and a deep copy of such a dict are indistinguishable by any
# black-box test.
#
# mutmut survivor 386 (`copy.deepcopy(context)` -> `copy.copy(context)` for
# the returned state's context) is equivalent for the same reason: the
# context dict's validated fields (complaint_summary, requested_outcome,
# include_pack) are a string, a string and a bool -- all immutable.
