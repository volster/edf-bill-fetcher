"""Corrupt saved histories and claims must fail without recalculating accepted figures."""

import copy

import pytest
from openpyxl import Workbook

from edf_bill_fetcher.domain.json_values import object_value
from edf_bill_fetcher.io.persistence.result_codec import (
    decode_result,
    encode_result,
    migrate_legacy,
)
from edf_bill_fetcher.io.writers.rebilling_ledger import reference_sheet, write_ledger_sheets
from edf_bill_fetcher.models.events import SapBackBillingEvent
from edf_bill_fetcher.models.report_view import RenderSelection, build_report_view
from edf_bill_fetcher.models.snapshot_adapter import to_snapshot_json
from edf_bill_fetcher.processors.claim_reconciliation import (
    build_reconciliation,
    empty_state,
    separation_digest,
)
from edf_bill_fetcher.processors.revisions import build_revisions
from tests.synthetic_analysis import snapshot
from tests.test_claim_reconciliation import evidence, group, make_ledger
from tests.test_financial_identity_boundaries import bill
from tests.test_saved_result_validation import request


@pytest.fixture(scope="module")
def accepted_models():
    items, _ = evidence()
    for item in items[:2]:
        amount = item["record"]["Period Charge (£)"]
        item["record"]["Sub Periods"] = f"01/01/2024|31/01/2024|{amount}|100|{amount}"
        item["record"]["Rebilling Components"] = [
            {"kind": "vat", "amount": 5, "detail": "Observed VAT"}
        ]
    revisions = build_revisions(items)
    ledger = make_ledger(items)
    state = empty_state()
    state["groups"] = [group(items, ledger, "C1", ("a",)), group(items, ledger, "C2", ("b",))]
    state["separations"] = [
        {
            "groups": ["C1", "C2"],
            "reason": "Verified distinct charge allocations on the original bills",
            "source_digest": separation_digest(items, ledger, *state["groups"]),
        }
    ]
    claims = build_reconciliation(items, ledger, state)
    assert claims["ready"]
    assert claims["proposed_reduction"] == "240.00"
    original = snapshot([item["record"] for item in items])
    payload = encode_result(original, "accepted-integrity")
    sap = payload["analysis"]["models"]["sap"]["payload"]
    sap.update(
        rebilling_ledger=to_snapshot_json(ledger),
        bill_revisions=to_snapshot_json(revisions),
        claim_reconciliation=to_snapshot_json(claims),
    )
    # Verify the complete fixture through the public decoder before corrupting it.
    assert encode_result(decode_result(payload), "accepted-integrity") == payload
    return payload


def corrupt(payload, path, value):
    for key in path[:-1]:
        payload = payload[key]
    payload[path[-1]] = value


@pytest.mark.parametrize(
    ("path", "value", "message"),
    [
        (("documents",), {}, "ledger entries"),
        (("comparisons",), {}, "ledger entries"),
        (("documents", 0, "invoice_date"), 20240201, "rebilling date"),
        (("documents", 0, "invoice_date"), "20240201", "rebilling date"),
        (("documents", 0, "first_demand_date"), "2024-01-01", "Noncanonical stored dispute"),
        (("documents", 0, "position", "challenged_amount"), "200", "Noncanonical stored dispute"),
        (("documents", 2, "cutoff_date"), "2024-01-01", "lack a dispute position"),
        (("documents", 2, "needs_review"), True, "lack a dispute position"),
        (("documents", 0, "components"), {}, "rebilling components"),
        (("documents", 0, "components", 0, "units"), True, "component quantity"),
        (("documents", 0, "components", 0, "rate"), "100", "component quantity"),
        (("documents", 0, "components", 0, "period_from"), "not-a-date", "rebilling date"),
        (("documents", 0, "components", 0, "period_to"), "not-a-date", "rebilling date"),
        (("documents", 0, "components", 0, "amount"), "abc", "canonical two-decimal"),
        (("comparisons", 0, "components", 0, "period_from"), "not-a-date", "rebilling date"),
        (("comparisons", 0, "components", 0, "period_to"), "not-a-date", "rebilling date"),
        (("comparisons", 0, "components", 0, "charge_difference"), None, "canonical two-decimal"),
        (("documents", 0, "components", 0, "kind"), "invented", "component kind"),
        (("documents", 0, "components", 0, "kind"), [], "component kind"),
        (("documents", 0, "incoming"), {}, "rebilling relationships"),
        (("documents", 0, "outgoing"), {}, "rebilling relationships"),
        (("documents", 0, "outgoing", 0, "newer"), [], "unknown document"),
        (("documents", 0, "outgoing", 0, "status"), [], "unknown document"),
        (("comparisons", 0, "status"), [], "rebilling comparison"),
        (("comparisons", 0, "other_components"), {}, "other component comparisons"),
        (("comparisons", 0, "other_components", 0, "kind"), "invented", "comparison kind"),
        (("comparisons", 0, "other_components", 0, "kind"), [], "comparison kind"),
        (("comparisons", 0, "components", 0, "status"), "invented", "comparison status"),
        (("comparisons", 0, "components", 0, "status"), [], "comparison status"),
        (("comparisons", 0, "components", 0, "residual"), "-0.00", "Signed zero"),
    ],
)
def test_corrupt_accepted_ledger_is_rejected_without_mutation(
    accepted_models, path, value, message
):
    payload = copy.deepcopy(accepted_models)
    corrupt(payload["analysis"]["models"]["sap"]["payload"]["rebilling_ledger"], path, value)
    before = copy.deepcopy(payload)
    with pytest.raises(ValueError, match=message):
        decode_result(payload)
    assert payload == before


def test_unallocated_comparison_components_may_leave_amounts_unavailable(accepted_models):
    payload = copy.deepcopy(accepted_models)
    model = payload["analysis"]["models"]["sap"]["payload"]["rebilling_ledger"]
    component = model["comparisons"][0]["components"][0]
    component["status"] = "unallocated"
    component["charge_difference"] = None
    decode_result(payload)


def test_duplicate_comparison_pairs_are_rejected(accepted_models):
    payload = copy.deepcopy(accepted_models)
    model = payload["analysis"]["models"]["sap"]["payload"]["rebilling_ledger"]
    model["comparisons"].append(copy.deepcopy(model["comparisons"][0]))
    with pytest.raises(ValueError, match="Invalid rebilling comparison"):
        decode_result(payload)


@pytest.mark.parametrize(
    ("path", "value", "message"),
    [
        (("version",), True, "Unsupported claim reconciliation"),
        (("ready",), 1, "Unsupported claim reconciliation"),
        (("unresolved_positions",), "a", "Unknown unresolved claim"),
        (("unresolved_positions",), ["unknown"], "Unknown unresolved claim"),
        (("unresolved_positions",), ["a", "a"], "Duplicate unresolved claim"),
        (("groups",), [], "group membership disagrees"),
        (("groups", 0, "input", "title"), "Forged title", "disagrees with preserved inputs"),
        (("groups", 0, "needs_review"), 0, "group review status"),
        (("groups", 0, "needs_review"), True, "cannot be ready for totaling"),
        (("groups", 0, "ready"), False, "cannot publish a full proposed total"),
        (("groups", 0, "issues"), [1], "group review status"),
        (("groups", 0, "scope", "accounts"), ["one", "one"], "ledger scope"),
        (("overlaps",), {}, "overlap or ledger results"),
        (("ledgers",), {}, "overlap or ledger results"),
        (("overlaps", 0, "groups"), ["C1", "unknown"], "overlap review"),
        (("overlaps", 0, "groups"), ["C2", "C1"], "overlap review"),
        (("overlaps", 0, "kind"), "invented", "overlap review"),
        (("overlaps", 0, "kind"), [], "overlap review"),
        (("overlaps", 0, "kind"), "shared_documents", "shared or stale"),
        (("overlaps", 0, "needs_review"), True, "shared or stale"),
        (("overlaps", 0, "resolved"), False, "cannot publish a full proposed total"),
        (("unresolved_positions",), ["a"], "cannot publish a full proposed total"),
        (("ledgers", 0, "groups"), ["unknown"], "Unknown ledger claim"),
        (("ledgers", 0, "groups"), {}, "Unknown ledger claim"),
    ],
)
def test_corrupt_accepted_claims_never_publish_a_total(accepted_models, path, value, message):
    payload = copy.deepcopy(accepted_models)
    corrupt(payload["analysis"]["models"]["sap"]["payload"]["claim_reconciliation"], path, value)
    before = copy.deepcopy(payload)
    with pytest.raises(ValueError, match=message):
        decode_result(payload)
    assert payload == before


def test_noncanonical_claim_inputs_and_partial_totals_are_rejected(accepted_models):
    payload = copy.deepcopy(accepted_models)
    model = payload["analysis"]["models"]["sap"]["payload"]["claim_reconciliation"]
    model["input"]["groups"][0]["challenged"] = "120"
    with pytest.raises(ValueError, match="inputs are not canonical"):
        decode_result(payload)
    payload = copy.deepcopy(accepted_models)
    model = payload["analysis"]["models"]["sap"]["payload"]["claim_reconciliation"]
    model.update(ready=False, proposed_reduction="240.00")
    with pytest.raises(ValueError, match="cannot publish a full proposed total"):
        decode_result(payload)


@pytest.mark.parametrize("key", ["ledger_overview", "bill_revisions"])
def test_bounded_accepted_assessments_reject_non_arrays(accepted_models, key):
    payload = copy.deepcopy(accepted_models)
    sap = payload["analysis"]["models"]["sap"]["payload"]
    if key == "bill_revisions":
        sap[key]["relationships"] = {}
    else:
        sap[key] = {}
    with pytest.raises(ValueError, match="Invalid"):
        decode_result(payload)


@pytest.mark.parametrize(
    ("field", "value"),
    [("scope", ["one"]), ("references", [""]), ("records", True), ("closing_date", "20240301")],
)
def test_corrupt_ledger_observation_identity_or_date_is_rejected(accepted_models, field, value):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["models"]["sap"]["payload"]["ledger_overview"][0][field] = value
    with pytest.raises(ValueError, match="ledger|Ledger"):
        decode_result(payload)


def test_claims_cannot_survive_removal_of_their_preserved_ledger(accepted_models):
    payload = copy.deepcopy(accepted_models)
    del payload["analysis"]["models"]["sap"]["payload"]["rebilling_ledger"]
    with pytest.raises(ValueError, match="needs a preserved rebilling ledger"):
        decode_result(payload)


def test_malformed_reconciliation_detail_is_rejected(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["models"]["reconciliation"]["payload"]["details"] = [
        {"entity": "Financial"}
    ]
    with pytest.raises(ValueError, match="Malformed reconciliation detail"):
        decode_result(payload)


def test_unavailable_balances_and_legacy_revision_absence_are_preserved(accepted_models):
    payload = copy.deepcopy(accepted_models)
    sap = payload["analysis"]["models"]["sap"]["payload"]
    del sap["bill_revisions"]
    sap["union_total"] = None
    for row in sap["ledger_overview"]:
        for field in ("opening_date", "opening_balance", "closing_date", "closing_balance"):
            row[field] = None
    for row in sap["claim_reconciliation"]["ledgers"]:
        for field in ("observed_balance", "balance_date", "illustrative_balance"):
            row[field] = None
    restored = encode_result(decode_result(payload), "accepted-integrity")
    assert restored == payload


def test_multirow_sap_event_keeps_exact_source_rows_in_order():
    rows = [{"Amount": 100, "Document": "FIRST"}, {"Amount": -20, "Document": "SECOND"}]
    accepted = snapshot([bill()], {"sap_financial_rows": rows})
    payload = encode_result(accepted, "multirow")
    sap = payload["analysis"]["models"]["sap"]["payload"]
    sap["events"] = [
        to_snapshot_json(SapBackBillingEvent("CLEAR-1", None, "Known event", rows=rows))
    ]
    sap["event_source_indexes"] = [[0, 1]]
    assert encode_result(decode_result(payload), "multirow") == payload


def test_a_nonfinite_payload_value_is_rejected_before_any_field_decoding(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["input_fingerprint"] = float("nan")
    with pytest.raises(ValueError, match="Nonfinite number"):
        decode_result(payload)


def test_an_unsupported_schema_version_names_the_problem(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["schema_version"] = 4
    with pytest.raises(ValueError, match="Unsupported result schema version"):
        decode_result(payload)


def test_non_array_sources_name_the_problem(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["request"]["sources"] = {}
    with pytest.raises(ValueError, match="Sources must be an array"):
        decode_result(payload)


def test_non_array_observations_name_the_problem(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["evidence"]["observations"] = {}
    with pytest.raises(ValueError, match="Observations must be an array"):
        decode_result(payload)


def test_a_tampered_observation_identity_names_the_problem(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["evidence"]["observations"][0]["raw"]["Account"] = "TAMPERED"
    with pytest.raises(ValueError, match="Observation identity does not match original evidence"):
        decode_result(payload)


def test_a_non_numeric_daily_charge_names_the_problem(accepted_models):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["summary"]["mean_daily_charge"] = "1.00"
    with pytest.raises(ValueError, match="Daily charge must be numeric"):
        decode_result(payload)


# decode_result's two `zip(..., strict=True)` calls over the restored SAP
# events/source-indexes (top-level pairing, and each event's rows against
# its own indexes) are mutmut survivors for `strict=False`/`None`/omitted,
# but both length relationships are already enforced by _validate_models
# (called just beforehand, on the same payload) before either zip is ever
# reached, so strict=True can never actually diverge from strict=False here
# -- equivalent mutants, not missing coverage.


def test_a_sap_event_without_any_tracked_financial_rows_is_rejected():
    accepted = snapshot([bill()])
    payload = encode_result(accepted, "no-financial-rows")
    sap = payload["analysis"]["models"]["sap"]["payload"]
    sap["events"] = [
        to_snapshot_json(
            SapBackBillingEvent("CLEAR-1", None, "Known event", rows=[{"Amount": 100}])
        )
    ]
    sap["event_source_indexes"] = [[0]]
    with pytest.raises(ValueError, match="missing source row"):
        decode_result(payload)


def test_a_contract_side_reconciliation_detail_is_bounded_by_the_contracts_table(accepted_models):
    payload = copy.deepcopy(accepted_models)
    details = payload["analysis"]["models"]["reconciliation"]["payload"]["details"]
    details.append({"entity": "Contract", "side": "edf", "index": 0, "values": []})
    with pytest.raises(ValueError, match="missing source row"):
        decode_result(payload)


def test_legacy_originals_and_manifest_are_retained_without_missing_source_notes():
    manifest = {"source": {"Attachment Name": "fixture.pdf"}}
    result = migrate_legacy(
        {"records": [], "original_records": [], "source_manifest": manifest}, request()
    )
    state = object_value(result.prepared.extraction.legacy_state)
    assert state["source_manifest"] == manifest
    assert len(state["migration_notes"]) == 1
    assert "Analysis recomputed" in state["migration_notes"][0]


@pytest.mark.parametrize("value", [[], {"OLD": []}, {"OLD": ["", True]}, {"OLD": ["NEW", 1]}])
def test_corrupt_superseded_invoice_mapping_is_rejected(accepted_models, value):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["models"]["sap"]["payload"]["domination"] = value
    with pytest.raises(ValueError, match="superseded invoice mapping"):
        decode_result(payload)


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("reason", None),
        ("earlier_included", 0),
        ("changed_fields", [1]),
        ("charge_difference", True),
    ],
)
def test_revision_metadata_cannot_change_type_in_a_saved_result(accepted_models, field, value):
    payload = copy.deepcopy(accepted_models)
    payload["analysis"]["models"]["sap"]["payload"]["bill_revisions"]["relationships"][0][field] = (
        value
    )
    with pytest.raises(ValueError, match="stored bill revision"):
        decode_result(payload)


def test_old_results_without_ledger_extensions_do_not_gain_recomputed_sheets(accepted_models):
    payload = copy.deepcopy(accepted_models)
    sap = payload["analysis"]["models"]["sap"]["payload"]
    for field in ("bill_revisions", "rebilling_ledger", "claim_reconciliation", "ledger_overview"):
        del sap[field]
    restored = decode_result(payload)
    view = build_report_view(restored, RenderSelection(("xlsx",)))
    wb = Workbook()
    write_ledger_sheets(wb, view, {})
    assert wb.sheetnames == ["Sheet"]
    assert encode_result(restored, "accepted-integrity") == payload


@pytest.mark.parametrize(
    ("path", "value", "message"),
    [
        (("frames",), {}, "precomputed frames"),
        (("analyses",), {}, "precomputed analyses"),
        (("events",), [None], "event source membership"),
        (("matches",), [None], "event match membership"),
        (("position",), {}, "position payload"),
        (("timeline",), [[1]], "timeline payload"),
        (("union_total",), "100.00", "union total"),
        (("bill_revisions", "version"), True, "Unsupported bill revision"),
    ],
)
def test_corrupt_accepted_sap_components_fail_explicitly(accepted_models, path, value, message):
    payload = copy.deepcopy(accepted_models)
    corrupt(payload["analysis"]["models"]["sap"]["payload"], path, value)
    with pytest.raises(ValueError, match=message):
        decode_result(payload)


def test_duplicate_saved_revision_pair_is_rejected(accepted_models):
    payload = copy.deepcopy(accepted_models)
    links = payload["analysis"]["models"]["sap"]["payload"]["bill_revisions"]["relationships"]
    links.append(copy.deepcopy(links[0]))
    with pytest.raises(ValueError, match="Duplicate or identical revision"):
        decode_result(payload)


def test_accepted_component_workbook_preserves_amounts_and_source_pages(accepted_models):
    view = build_report_view(decode_result(accepted_models), RenderSelection(("xlsx",)))
    wb = Workbook()
    write_ledger_sheets(wb, view, {})
    rows = list(wb["Rebilling components"].iter_rows(min_row=5, values_only=True))
    assert any(row[0] == "OLD" and row[4] == "energy" and row[9] == 100 for row in rows)
    assert any(row[0] == "REPLACEMENT" and row[4] == "vat" and row[9] == 5 for row in rows)


def test_rebilling_ledger_marks_excluded_documents_as_not_included(accepted_models):
    payload = copy.deepcopy(accepted_models)
    corrupt(
        payload["analysis"]["models"]["sap"]["payload"]["rebilling_ledger"],
        ("documents", 1, "included"),
        False,
    )
    view = build_report_view(decode_result(payload), RenderSelection(("xlsx",)))
    wb = Workbook()
    write_ledger_sheets(wb, view, {})
    ledger_rows = list(wb["Rebilling ledger"].iter_rows(min_row=5, values_only=True))
    component_rows = list(wb["Rebilling components"].iter_rows(min_row=5, values_only=True))
    assert any(row[0] == "OLD" and row[3] == "Yes" for row in ledger_rows)
    assert any(row[0] == "REPLACEMENT" and row[3] == "No" for row in ledger_rows)
    assert any(row[0] == "OLD" and row[3] == "Yes" for row in component_rows)
    assert any(row[0] == "REPLACEMENT" and row[3] == "No" for row in component_rows)


def test_unreadable_component_amount_stays_blank_in_the_workbook():
    accepted = snapshot([bill(**{"Sub Periods": "01/01/2024|31/01/2024|100|100|unreadable"})])
    wb = Workbook()
    write_ledger_sheets(wb, build_report_view(accepted, RenderSelection(("xlsx",))), {})
    assert wb["Rebilling components"]["J5"].value is None
    assert str(accepted.summary.charges) == "100.00"


def test_every_reference_sheet_keeps_its_own_notice_text():
    accepted = snapshot([bill(), bill(**{"Invoice #": "REPLACEMENT", "Date": "02/02/2024"})])
    wb = Workbook()
    write_ledger_sheets(wb, build_report_view(accepted, RenderSelection(("xlsx",))), {})
    for title in ("Rebilling ledger", "Rebilling components", "Rebilling comparisons"):
        assert wb[title]["A2"].value


def test_ledger_row_reads_every_display_field_from_its_own_key():
    accepted = snapshot(
        [
            bill(
                **{
                    "Invoice #": "INV-FIELDS",
                    "Entry Type": "New Bill",
                    "Closing Reading Type": "Actual",
                    "Register Reading (kWh)": 4321,
                    "Units (kWh)": 555,
                    "Period Charge (£)": 111,
                    "Transaction Amount (£)": 111,
                    "Gross Electricity Charges (£)": 222,
                    "Balance (£)": 333,
                    "Attachment Name": "doc-fields.pdf",
                    "Page From": 3,
                    "Page To": 5,
                    "Sub Periods": "01/01/2024|31/01/2024|100|20|20;01/02/2024|28/02/2024|50|10|5",
                    "Source ID": "fields-source",
                }
            )
        ]
    )
    links = {"fields-source": "https://example.com/doc"}
    wb = Workbook()
    write_ledger_sheets(wb, build_report_view(accepted, RenderSelection(("xlsx",))), links)

    ws = wb["Rebilling ledger"]
    row = next(iter(ws.iter_rows(min_row=5, values_only=True)))
    assert row[0] == "INV-FIELDS"
    assert row[4] == "New Bill"
    assert row[8] == "Actual"
    assert row[9] == 4321
    assert row[10] == 555
    assert row[11] == 111
    assert row[12] == 111
    assert row[13] == 222
    assert row[14] == 333
    assert row[17] == "doc-fields.pdf"
    assert row[18] == "3–5"
    assert ws.cell(row=5, column=1).alignment.wrap_text is True
    assert ws.cell(row=5, column=1).alignment.vertical == "top"
    assert ws.cell(row=5, column=12).number_format == "£#,##0.00;[Red]-£#,##0.00"
    assert ws.cell(row=5, column=15).number_format == "£#,##0.00;[Red]-£#,##0.00"
    assert ws.cell(row=5, column=16).number_format != "£#,##0.00;[Red]-£#,##0.00"
    assert ws.row_dimensions[5].height == 65
    assert ws.auto_filter.ref == "A4:T5"
    assert ws.column_dimensions["T"].hidden is True

    parts = wb["Rebilling components"]
    rows = list(parts.iter_rows(min_row=5, max_row=6, values_only=True))
    assert rows[0][11] == "doc-fields.pdf"
    assert rows[0][12] == "3–5"
    assert rows[1][5] == "2024-02-01"
    assert isinstance(parts.cell(row=5, column=8).value, float)
    assert isinstance(parts.cell(row=5, column=9).value, float)
    assert parts.cell(row=5, column=10).number_format == "£#,##0.00;[Red]-£#,##0.00"
    assert parts.cell(row=5, column=11).number_format != "£#,##0.00;[Red]-£#,##0.00"
    assert parts.cell(row=5, column=1).alignment.wrap_text is True
    assert parts.cell(row=5, column=12).hyperlink is not None
    assert parts.auto_filter.ref == "A4:N6"
    assert parts.column_dimensions["N"].hidden is True


def test_a_reading_falls_back_to_the_raw_reading_when_closing_type_is_absent():
    accepted = snapshot([bill(**{"Reading": "Estimated"})])
    wb = Workbook()
    write_ledger_sheets(wb, build_report_view(accepted, RenderSelection(("xlsx",))), {})
    row = next(iter(wb["Rebilling ledger"].iter_rows(min_row=5, values_only=True)))
    assert row[8] == "Estimated"


def test_comparison_rows_start_at_row_five_with_columns_aligned():
    accepted = snapshot(
        [
            bill(
                **{
                    "Invoice #": "OLD",
                    "Date": "01/02/2024",
                    "Source ID": "src-a",
                    "Attachment Name": "a.pdf",
                }
            ),
            bill(
                **{
                    "Invoice #": "REPLACEMENT",
                    "Date": "02/02/2024",
                    "Period Charge (£)": 120,
                    "Transaction Amount (£)": 120,
                    "Balance (£)": 270,
                    "Source ID": "src-b",
                    "Attachment Name": "b.pdf",
                }
            ),
        ]
    )
    links = {"src-a": "https://a.example/doc", "src-b": "https://b.example/doc"}
    view = build_report_view(accepted, RenderSelection(("xlsx",)))
    model = view.rebilling_ledger
    assert model is not None
    link = model["comparisons"][0]
    wb = Workbook()
    write_ledger_sheets(wb, view, links)
    comparisons = wb["Rebilling comparisons"]
    assert comparisons.cell(row=5, column=1).value
    assert comparisons.cell(row=5, column=5).value == "a.pdf"
    assert comparisons.cell(row=5, column=6).value == "b.pdf"
    assert comparisons.cell(row=5, column=7).value == link["older"]
    assert comparisons.cell(row=5, column=8).value == link["newer"]
    assert comparisons.cell(row=5, column=5).hyperlink is not None
    assert comparisons.cell(row=5, column=6).hyperlink is not None
    assert comparisons.cell(row=5, column=1).alignment.wrap_text is True
    assert comparisons.row_dimensions[5].height == 100
    assert comparisons.column_dimensions["A"].width == 65
    assert comparisons.column_dimensions["G"].hidden is True
    assert comparisons.column_dimensions["G"].max == 8
    assert comparisons.auto_filter.ref == "A4:H5"


# mutmut survivors swap `zip(model["comparisons"], comparison_table(model)[1:],
# strict=True)`'s strict argument for False/None/omitted. write_ledger_sheets
# always calls comparison_table(model) without a suggestion_limit, and in that
# case comparison_table returns exactly one row per entry in model["comparisons"]
# plus its own header row, so the two zipped sequences are always equal length
# here; strict=True can never actually diverge from strict=False. Equivalent
# mutants, not real gaps.


def test_reference_sheet_sets_canonical_layout_properties():
    wb = Workbook()
    headers = ("Plain Column", "Source file", "Relations / decisions")
    ws = reference_sheet(wb, "My Sheet", "A helpful note", headers)
    assert ws["A1"].value == "MY SHEET"
    assert ws["A2"].value == "A helpful note"
    assert ws.row_dimensions[2].height == 65
    assert [ws.cell(4, i + 1).value for i in range(len(headers))] == list(headers)
    assert ws.row_dimensions[4].height == 36
    assert ws.freeze_panes == "D5"
    assert ws.print_title_rows == "$1:$4"
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
    assert ws.page_setup.orientation == "landscape"
    assert str(ws.page_setup.paperSize) == ws.PAPERSIZE_A3
    assert (ws.page_setup.fitToWidth, ws.page_setup.fitToHeight) == (1, 0)
    assert ws.column_dimensions["A"].width == 23
    assert ws.column_dimensions["B"].width == 42
    assert ws.column_dimensions["C"].width == 42


@pytest.mark.parametrize("day", ["20250301", "2025-W09-6", "2025-3-01"])
def test_valuation_date_requires_the_same_calendar_format_on_every_python(accepted_models, day):
    payload = copy.deepcopy(accepted_models)
    payload["request"]["as_of"] = day
    before = copy.deepcopy(payload)
    with pytest.raises(ValueError, match="Valuation date must use ISO calendar format"):
        decode_result(payload)
    assert payload == before
