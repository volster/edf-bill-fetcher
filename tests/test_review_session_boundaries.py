"""Invalid draft commands are atomic; clearing claims and relationships is reversible."""

import copy
from dataclasses import replace

import pytest

from edf_bill_fetcher.application.record_review import apply_review, review_inputs, review_rows
from edf_bill_fetcher.application.review_session import ReviewSession
from edf_bill_fetcher.domain.json_values import freeze_json, object_value
from tests.synthetic_analysis import snapshot
from tests.test_claim_reconciliation import evidence
from tests.test_rebilling_ledger import set_position
from tests.test_record_review_validation import context


@pytest.fixture
def session():
    records = [item["record"] for item in evidence()[0]]
    return ReviewSession(snapshot(records))


def key(session, invoice):
    return next(item["id"] for item in session.rows if item["record"]["Invoice #"] == invoice)


def row_id(snap, invoice):
    """Resolve a stable review row id directly from a snapshot, without a ReviewSession."""
    return next(row["id"] for row in review_rows(snap) if row["record"]["Invoice #"] == invoice)


def default_decisions(snap):
    """A no-op decision set: every row kept exactly as it was, nothing reasoned about."""
    return [
        {"row_id": row["id"], "include": row["included"], "changes": {}, "reason": ""}
        for row in review_rows(snap)
    ]


def schedule_position(row_id_value, basis):
    return {
        "row_id": row_id_value,
        "source_digest": "0" * 64,
        "status": "challenged",
        "challenged_amount": None,
        "proposed_reduction": None,
        "first_demand_date": None,
        "basis": basis,
        "edf_request": "",
    }


def claim_group(claim_id, members):
    return {
        "id": claim_id,
        "title": "Consolidated challenge",
        "status": "draft",
        "members": list(members),
        "challenged": "120.00",
        "reduction": "120.00",
        "credits": [],
        "reason": "Verified original evidence",
        "account_link_reason": "",
        "source_digest": "0" * 64,
    }


def canon(value):
    """Match the key order review_inputs itself sees: freeze_json sorts keys,
    so a literal dict's own str() does not line up with the stored dict's str()
    even when their contents are identical."""
    return object_value(freeze_json(value))


def stable_records(records):
    """Stamp every row with an explicit Review Row ID.

    A non-default bill_revision_decisions/dispute_schedule/claim_reconciliation
    shifts the analytical fingerprint (analytical_fingerprint hashes them in when
    they are non-empty), which would otherwise shift every fingerprint-derived
    review row id along with it. review_row_data prefers an explicit "Review Row
    ID" over that derived hash, so routing records through one real apply_review
    pass first -- exactly what a saved, previously-reviewed record already carries
    -- keeps row identities stable across that shift.
    """
    base = snapshot(records)
    context = {
        "version": 1,
        "base_fingerprint": base.input_fingerprint,
        "rows": review_rows(base),
        "decisions": default_decisions(base),
    }
    resolved, excluded = apply_review(context)
    return resolved + excluded


def with_state(snap, **state_updates):
    """Splice extra legacy_state into an already-built snapshot.

    capture_legacy/prepare_snapshot cross-validate review metadata (statuses,
    revisions, schedule, claims) against the records at capture time, which a
    freshly hand-built dict for one of those keys will not generally satisfy.
    Setting it after analysis, as regenerate_workbook's own callers do, bypasses
    that cross-validation the same way a previously-persisted draft would have.
    """
    state = object_value(snap.prepared.extraction.legacy_state)
    state.update(state_updates)
    return replace(
        snap,
        prepared=replace(
            snap.prepared,
            extraction=replace(snap.prepared.extraction, legacy_state=freeze_json(state)),
        ),
    )


def empty_claim_state(**context_overrides):
    return {
        "version": 1,
        "groups": [],
        "separations": [],
        "context": {
            "complaint_summary": "",
            "requested_outcome": "",
            "include_pack": True,
            **context_overrides,
        },
    }


def fields(members, **changes):
    return {
        "title": "Consolidated challenge",
        "status": "draft",
        "members": list(members),
        "challenged": "120.00",
        "reduction": "120.00",
        "credits": [],
        "reason": "Verified original evidence",
        "account_link_reason": "",
        **changes,
    }


@pytest.mark.parametrize(
    "command",
    ["decision", "position", "clear_position", "clear_claim", "claim_fields", "edit_fields"],
)
def test_invalid_command_preserves_draft_and_undo_history(session, command):
    before = session.payload()
    with pytest.raises(ValueError):
        if command == "decision":
            session.decision("missing")
        elif command == "position":
            session.set_position("missing")
        elif command == "clear_position":
            session.clear_position("missing")
        elif command == "clear_claim":
            session.clear_claim("missing")
        elif command == "claim_fields":
            session.set_claim("C1", title="Incomplete")
        else:
            session.update(
                key(session, "OLD"), {"Source ID": "forged"}, True, "Checked", "verified"
            )
    assert session.payload() == before
    assert session.undo_stack == []


def test_existing_malformed_date_can_be_repaired_and_reverted_without_mutating_source():
    records = [item["record"] for item in evidence()[0]]
    records[0]["Date"] = "Unreadable date"
    with pytest.warns(UserWarning, match="unparseable dates"):
        original = snapshot(records)
    session = ReviewSession(original)
    row_id = key(session, "OLD")
    session.update(row_id, {"Date": "01/02/2024"}, True, "Read the original invoice", "verified")
    assert session.record(row_id)["Date"] == "01/02/2024"
    assert session.index[row_id]["record"]["Date"] == "Unreadable date"
    session.undo()
    assert session.record(row_id)["Date"] == "Unreadable date"
    session.redo()
    assert session.record(row_id)["Date"] == "01/02/2024"
    assert (
        original.prepared.extraction.observations[0].raw
        == session.snapshot.prepared.extraction.observations[0].raw
    )


def test_reverting_a_field_removes_its_correction_and_noop_history_is_not_added(session):
    row_id = key(session, "OLD")
    original = session.record(row_id)["Period Charge (£)"]
    session.update(row_id, {"Period Charge (£)": 125}, True, "Read source", "unreviewed")
    session.update(row_id, {"Period Charge (£)": original}, True, "Restored original", "unreviewed")
    assert session.decision(row_id)["changes"] == {}
    count = len(session.undo_stack)
    session.update(row_id, {"Period Charge (£)": original}, True, "Restored original", "unreviewed")
    assert len(session.undo_stack) == count
    assert session.record(row_id)["Transaction Amount (£)"] == original


def test_clearing_revision_and_dispute_position_remains_undoable(session):
    older, newer = key(session, "OLD"), key(session, "REPLACEMENT")
    session.set_revision(older, newer, "replacement", "confirmed", "Compared originals")
    session.set_revision(older, newer, "replacement", "suggested", "")
    assert session.revisions == {}
    session.undo()
    assert session.revisions[older, newer]["status"] == "confirmed"
    session.redo()
    assert session.revisions == {}
    set_position(session, older)
    session.clear_position(older)
    assert not session.schedule
    session.undo()
    assert older in session.schedule


def test_unreviewable_group_rejection_keeps_previous_draft(session):
    row_id = key(session, "OLD")
    before = session.payload()
    with pytest.raises(ValueError, match="Cannot review this group"):
        session.set_claim("C1", **fields([row_id], status="reviewed"))
    assert session.payload() == before
    assert not session.undo_stack


@pytest.mark.parametrize("pair", [("C1", "C1"), ("C1", "missing")])
def test_invalid_claim_pair_cannot_create_a_separation(session, pair):
    session.set_claim("C1", **fields([key(session, "OLD")]))
    before = session.payload()
    with pytest.raises(ValueError, match="two different"):
        session.separate_claims(*pair, "Checked originals")
    assert session.payload() == before


def test_shared_document_cannot_be_declared_two_independent_charges(session):
    for name in ("C1", "C2"):
        session.set_claim(name, **fields([key(session, "OLD")]))
    before = session.payload()
    with pytest.raises(ValueError, match="share a bill"):
        session.separate_claims("C1", "C2", "Attempt to waive the duplicate")
    assert session.payload() == before


def test_separation_clear_and_group_removal_restore_all_dependent_decisions(session):
    session.set_claim("C1", **fields([key(session, "OLD")]))
    session.set_claim("C2", **fields([key(session, "REPLACEMENT")]))
    session.set_claim("C3", **fields([key(session, "NEXT")]))
    session.separate_claims("C2", "C1", "Verified distinct charge lines")
    session.separate_claims("C2", "C3", "Independent periods")
    before = session.payload()
    session.clear_separation("C2", "C1")
    assert ("C1", "C2") not in session.claim_separations
    session.undo()
    assert session.payload() == before
    session.clear_claim("C1")
    assert set(session.claims) == {"C2", "C3"}
    assert set(session.claim_separations) == {("C2", "C3")}
    session.undo()
    assert session.payload() == before
    session.redo()
    assert set(session.claims) == {"C2", "C3"}


@pytest.mark.parametrize("decisions", [{}, [1], [None]])
def test_invalid_draft_decision_collection_is_rejected(session, decisions):
    payload = session.payload()
    payload["decisions"] = decisions
    with pytest.raises(ValueError, match="Invalid draft decisions"):
        ReviewSession.restore(session.snapshot, payload)
    assert not session.decisions


def test_optional_relationship_and_schedule_inputs_preserve_raw_evidence(session, tmp_path):
    path = tmp_path / "review.json"
    originals, state, _ = review_inputs(
        session.snapshot,
        [session.decision(item["id"]) for item in session.rows],
        input_path=str(path),
    )
    assert len(originals) == len(session.snapshot.prepared.extraction.observations)
    assert "bill_revision_decisions" not in state
    assert "dispute_schedule" not in state
    assert state["review_history"] == []
    assert state["imported_workbook"] == str(path.resolve())


def test_a_cached_records_blob_from_an_older_import_is_dropped_before_persisting(tmp_path):
    records = [item["record"] for item in evidence()[0]]
    snap = with_state(snapshot(records), records=[{"stale": "cache"}])
    _, state, _ = review_inputs(
        snap, default_decisions(snap), input_path=str(tmp_path / "review.json")
    )
    assert "records" not in state


def test_review_history_entries_capture_full_change_context(session, tmp_path):
    """Each history entry must record which row and invoice it is about,
    the actual before/after values and the reason given -- not just which
    field changed."""
    row_id = key(session, "OLD")
    original_charge = session.record(row_id)["Period Charge (£)"]
    invoice = session.record(row_id)["Invoice #"]
    decisions = [session.decision(item["id"]) for item in session.rows]
    changed = next(decision for decision in decisions if decision["row_id"] == row_id)
    changed.update(
        include=False,
        changes={"Period Charge (£)": 125},
        reason="Verified against the original invoice",
    )
    _, state, _ = review_inputs(
        session.snapshot, decisions, input_path=str(tmp_path / "review.json")
    )
    history = state["review_history"]
    charge_entry = next(entry for entry in history if entry["field"] == "Period Charge (£)")
    assert isinstance(charge_entry["at"], str)
    assert charge_entry["at"]
    assert charge_entry["at"].endswith("+00:00")  # must be an aware UTC timestamp, not local time
    assert charge_entry["row_id"] == row_id
    assert charge_entry["invoice"] == invoice
    assert charge_entry["before"] == original_charge
    assert charge_entry["after"] == 125
    assert charge_entry["reason"] == "Verified against the original invoice"
    assert charge_entry["base_fingerprint"] == session.snapshot.input_fingerprint
    include_entry = next(entry for entry in history if entry["field"] == "Include")
    assert include_entry["row_id"] == row_id
    assert include_entry["invoice"] == invoice
    assert include_entry["before"] is True
    assert include_entry["after"] is False


def test_excel_reimport_resets_only_changed_reviewed_rows_and_logs_every_status_change(tmp_path):
    """A re-import with no explicit statuses must auto-reset only the rows whose
    record or inclusion actually changed, leaving an untouched reviewed row alone."""
    records = [item["record"] for item in evidence()[0]]
    base = snapshot(records)
    old_id, replacement_id, credit_id = (
        row_id(base, "OLD"),
        row_id(base, "REPLACEMENT"),
        row_id(base, "CREDIT"),
    )
    prior_statuses = {
        old_id: {"status": "verified", "reason": "Checked source A"},
        replacement_id: {"status": "verified", "reason": "Checked source B"},
        credit_id: {"status": "verified", "reason": "Checked source C"},
    }
    snap = with_state(base, human_review_statuses=prior_statuses)
    decisions = default_decisions(snap)
    next(d for d in decisions if d["row_id"] == old_id).update(
        changes={"Period Charge (£)": 125}, reason="Corrected original invoice"
    )
    next(d for d in decisions if d["row_id"] == replacement_id).update(
        include=False, reason="Excluded pending review"
    )
    _, state, _ = review_inputs(snap, decisions, input_path=str(tmp_path / "review.json"))
    statuses = state["human_review_statuses"]
    reset = {
        "status": "unreviewed",
        "reason": "Excel correction changed a reviewed record; verify it again against the source.",
    }
    assert statuses[old_id] == reset
    assert statuses[replacement_id] == reset
    assert statuses[credit_id] == {"status": "verified", "reason": "Checked source C"}
    status_history = {
        entry["row_id"]: entry
        for entry in state["review_history"]
        if entry["field"] == "Review status"
    }
    assert set(status_history) == {old_id, replacement_id}
    assert status_history[old_id]["before"] == "verified"
    assert status_history[old_id]["after"] == "unreviewed"
    assert status_history[old_id]["invoice"] == "OLD"


def test_status_change_history_tracks_rows_added_to_or_dropped_from_verification(tmp_path):
    """Explicit statuses can drop a previously tracked row and add a new one in the
    same update; the audit trail must record both sides of that symmetric difference,
    each with the reason that actually belongs to it."""
    records = [item["record"] for item in evidence()[0]]
    base = snapshot(records)
    old_id, replacement_id = row_id(base, "OLD"), row_id(base, "REPLACEMENT")
    prior_statuses = {old_id: {"status": "verified", "reason": "Checked original invoice"}}
    snap = with_state(base, human_review_statuses=prior_statuses)
    decisions = default_decisions(snap)
    new_statuses = {
        replacement_id: {"status": "needs_information", "reason": "Awaiting the supplier's reply"}
    }
    _, state, _ = review_inputs(
        snap, decisions, input_path=str(tmp_path / "review.json"), statuses=new_statuses
    )
    assert state["human_review_statuses"] == new_statuses
    history = {
        entry["row_id"]: entry
        for entry in state["review_history"]
        if entry["field"] == "Review status"
    }
    assert set(history) == {old_id, replacement_id}
    assert history[old_id]["before"] == "verified"
    assert history[old_id]["after"] is None
    assert history[old_id]["reason"] == "Checked original invoice"
    assert history[old_id]["invoice"] == "OLD"
    assert history[replacement_id]["before"] is None
    assert history[replacement_id]["after"] == "needs_information"
    assert history[replacement_id]["reason"] == "Awaiting the supplier's reply"
    assert history[replacement_id]["invoice"] == "REPLACEMENT"
    # The dict.get(key, {}).get("reason", "") fallback chains above always resolve a
    # real status dict for every row_id in the union of previous/current, so their
    # "reason" default ("") and inner-default (None-vs-{}) arguments are unreachable
    # dead code -- genuinely equivalent mutants, not gaps: mutmut survivors
    # 245, 247, 253, 255.


def test_revision_relationship_history_tracks_links_added_or_withdrawn(tmp_path):
    records = stable_records([item["record"] for item in evidence()[0]])
    base = snapshot(records)
    old_id, replacement_id, next_id = (
        row_id(base, "OLD"),
        row_id(base, "REPLACEMENT"),
        row_id(base, "NEXT"),
    )
    prior_link = {
        "older": replacement_id,
        "newer": next_id,
        "kind": "replacement",
        "status": "confirmed",
        "reason": "Compared the two originals",
    }
    snap = snapshot(records, {"bill_revision_decisions": [prior_link]})
    decisions = default_decisions(snap)
    new_link = {
        "older": old_id,
        "newer": next_id,
        "kind": "replacement",
        "status": "confirmed",
        "reason": "Found the real replacement",
    }
    _, state, _ = review_inputs(
        snap, decisions, input_path=str(tmp_path / "review.json"), revisions=[new_link]
    )
    assert state["bill_revision_decisions"] == [new_link]
    history = [
        entry for entry in state["review_history"] if entry["field"] == "Revision relationship"
    ]
    removed = next(entry for entry in history if entry["after"] is None)
    added = next(entry for entry in history if entry["before"] is None)
    assert removed["row_id"] == replacement_id
    assert removed["invoice"] == "REPLACEMENT"
    assert removed["before"] == str(canon(prior_link))
    assert removed["after"] is None
    assert removed["reason"] == "Compared the two originals"
    assert added["row_id"] == old_id
    assert added["invoice"] == "OLD"
    assert added["before"] is None
    assert added["after"] == str(new_link)
    assert added["reason"] == "Found the real replacement"
    # The current.get(pair, previous.get(pair, {}))["reason"] fallback can only fall
    # back to its inner {} default when pair is in neither previous nor current --
    # impossible, since pair always comes from their union. Equivalent: 341, 343.


def test_dispute_position_history_tracks_positions_added_or_withdrawn(tmp_path):
    records = stable_records([item["record"] for item in evidence()[0]])
    base = snapshot(records)
    old_id, replacement_id = row_id(base, "OLD"), row_id(base, "REPLACEMENT")
    prior_position = schedule_position(old_id, "Prior basis text")
    snap = snapshot(records, {"dispute_schedule": [prior_position]})
    decisions = default_decisions(snap)
    new_position = schedule_position(replacement_id, "New basis text")
    _, state, _ = review_inputs(
        snap, decisions, input_path=str(tmp_path / "review.json"), schedule=[new_position]
    )
    assert state["dispute_schedule"] == [new_position]
    history = {
        entry["row_id"]: entry
        for entry in state["review_history"]
        if entry["field"] == "Dispute position"
    }
    assert set(history) == {old_id, replacement_id}
    assert history[old_id]["invoice"] == "OLD"
    assert history[old_id]["before"] == str(canon(prior_position))
    assert history[old_id]["after"] is None
    assert history[old_id]["reason"] == "Prior basis text"
    assert history[replacement_id]["invoice"] == "REPLACEMENT"
    assert history[replacement_id]["before"] is None
    assert history[replacement_id]["after"] == str(new_position)
    assert history[replacement_id]["reason"] == "New basis text"
    # (after_position or before_position or {}).get("basis", default) -- as above, a
    # real position dict is always picked when either side is set, so the "" default
    # argument on that final .get is unreachable. Equivalent: 418, 420.


@pytest.mark.parametrize(
    "mutate_claim_state",
    [
        lambda claim_state: {
            **claim_state,
            "context": {**claim_state["context"], "include_pack": False},
        },
        lambda claim_state: {
            **claim_state,
            "context": {
                **claim_state["context"],
                "complaint_summary": "Billed twice for the same period",
            },
        },
    ],
)
def test_claim_history_logs_the_first_nondefault_touch(tmp_path, mutate_claim_state):
    records = [item["record"] for item in evidence()[0]]
    snap = snapshot(records)
    decisions = default_decisions(snap)
    claim_state = mutate_claim_state(empty_claim_state())
    _, state, _ = review_inputs(
        snap, decisions, input_path=str(tmp_path / "review.json"), claim_state=claim_state
    )
    entry = next(
        entry for entry in state["review_history"] if entry["field"] == "Claim reconciliation"
    )
    assert entry["before"] is None
    assert entry["after"] == str(state["claim_reconciliation"])
    assert entry["row_id"] == ""
    assert entry["invoice"] is None


def test_claim_history_logs_a_first_group_with_no_other_content(tmp_path):
    records = [item["record"] for item in evidence()[0]]
    snap = snapshot(records)
    old_id = row_id(snap, "OLD")
    decisions = default_decisions(snap)
    claim_state = {**empty_claim_state(), "groups": [claim_group("C1", [old_id])]}
    _, state, _ = review_inputs(
        snap, decisions, input_path=str(tmp_path / "review.json"), claim_state=claim_state
    )
    entry = next(
        entry for entry in state["review_history"] if entry["field"] == "Claim reconciliation"
    )
    assert entry["before"] is None
    # claim_state["separations"] can only be non-empty when claim_state["groups"] is
    # already non-empty too (a separation must reference two existing groups), so
    # that clause of the guard can never fire on its own. Equivalent: 455.


def test_claim_history_records_the_specific_transition_and_skips_unchanged_resubmission(tmp_path):
    records = stable_records([item["record"] for item in evidence()[0]])
    base = snapshot(records)
    old_id, replacement_id = row_id(base, "OLD"), row_id(base, "REPLACEMENT")
    decisions = default_decisions(base)
    claim_v1 = {**empty_claim_state(), "groups": [claim_group("C1", [old_id])]}
    _, state1, _ = review_inputs(
        base, decisions, input_path=str(tmp_path / "review1.json"), claim_state=claim_v1
    )
    stored_v1 = state1["claim_reconciliation"]
    snap2 = snapshot(records, {"claim_reconciliation": stored_v1})
    decisions2 = default_decisions(snap2)

    _, state_same, _ = review_inputs(
        snap2, decisions2, input_path=str(tmp_path / "review2.json"), claim_state=claim_v1
    )
    assert not [
        entry for entry in state_same["review_history"] if entry["field"] == "Claim reconciliation"
    ]

    claim_v2 = {
        **empty_claim_state(),
        "groups": [claim_group("C1", [old_id]), claim_group("C2", [replacement_id])],
    }
    _, state_changed, _ = review_inputs(
        snap2, decisions2, input_path=str(tmp_path / "review3.json"), claim_state=claim_v2
    )
    entry = next(
        entry
        for entry in state_changed["review_history"]
        if entry["field"] == "Claim reconciliation"
    )
    assert entry["before"] == str(canon(stored_v1))
    assert entry["after"] == str(state_changed["claim_reconciliation"])


# The "effective" list built for validate_decisions/validate_schedule/validate_state
# ((True, resolved), (False, excluded)) tags each row as included or excluded, but
# none of those three validators reads an item's "included" field -- only "id" and
# "record" -- so mislabelling every row as included or as excluded is unobservable
# through review_inputs. Equivalent mutants: 273, 274 (revisions), 360, 361
# (schedule), 440, 441 (claim reconciliation).


def test_undo_and_redo_on_a_fresh_draft_are_noops(session):
    before = session.payload()
    session.undo()
    session.redo()
    assert session.payload() == before
    assert not session.undo_stack
    assert not session.redo_stack


@pytest.mark.parametrize(
    "decision",
    [None, {}, {"row_id": "b" * 64, "include": True, "changes": {}, "reason": "", "extra": True}],
)
def test_malformed_complete_review_decision_is_rejected_without_changing_rows(decision):
    value = context()
    value["decisions"] = [decision]
    before = copy.deepcopy(value)
    with pytest.raises(ValueError, match="Invalid review decision"):
        apply_review(value)
    assert value == before
