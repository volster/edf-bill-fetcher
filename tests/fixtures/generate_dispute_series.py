"""Generate a multi-year synthetic EDF dispute scenario as fixture PDFs.

This script exists so integration tests can walk the pipeline across a
realistic, multi-year billing history for one fictional account instead
of a single isolated bill. The series (tests/fixtures/dispute_series/)
tells one coherent, deliberately-constructed dispute story for a FAFO
(For Any Fictional Output) customer:

  * a run of three consecutive estimated-reading bills (2024-03 to
    2024-05) -- an ESTIMATED RUN dispute flag;
  * a 165-day gap with no bill at all (2024-06 to 2024-11) -- a BILLING
    GAP dispute flag;
  * a tariff change partway through (2025-04) -- unit rate and standing
    charge both step up from "Spark Fixed 24" to "Spark Fixed 25";
  * a late catch-up invoice (dated 2026-01, billed in 2026 for
    consumption from mid-2024) that charges for consumption supplied
    more than 12 months earlier -- an SLC 7A back-billing invoice, and
    the sudden balance jump it produces is a LARGE JUMP dispute flag.

Like generate_bill_fixture.py, every value here is synthetic FAFO
placeholder data -- no real EDF customer, account or address -- and the
generator is deterministic (no random elements), so the series' hashes
and expected parsed-record set stay stable across runs.

Usage
-----
    python tests/fixtures/generate_dispute_series.py [output_dir]

Default output_dir: ``tests/fixtures/dispute_series`` (checked in so
tests don't need reportlab at collection time; regenerated on demand if
missing, same convention as generate_bill_fixture.py).
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

ACCOUNT_NUMBER_COMPACT = "A-7654321"
ACCOUNT_NUMBER_SPACED = "765 432 100 001"
SUPPLY_NAME = "FAFO Test Holdings"
SUPPLY_ADDR_1 = "9 Dispute Court"
SUPPLY_ADDR_2 = "Sample Village"
SUPPLY_POSTCODE = "TST 9ST"


@dataclass(frozen=True)
class BillSpec:
    """One synthetic bill in the multi-year dispute series."""

    filename: str
    invoice_num: str
    bill_date: str  # "DD Month YYYY", matches _DATE_ISSUED_RE
    period_from: str  # "DD Month YYYY", matches _BILLING_PERIOD_RE
    period_to: str
    period_days: int
    tariff_name: str
    unit_rate_pkwh: float
    standing_charge_pday: float
    kwh_used: float
    reading_label: str  # "Actual" or "Estimated" -- see READING_PATTERNS
    total_charges: str  # headline "Total charges for this period £X debit"
    current_balance: str  # running "Current balance £Y debit"
    pay_by: str
    note: str  # not rendered; documents what this bill is for in SERIES


# The series tells one continuous dispute story for a single fictional
# account -- see the module docstring for the four dispute signals it is
# built to trigger. Balances accumulate (nothing is ever paid off),
# which is itself realistic for a disputed account and deliberately
# surfaces extra LARGE JUMP / BILLING GAP flags beyond the four listed
# above; the test only asserts the four are present, not an exhaustive
# flag count.
SERIES: tuple[BillSpec, ...] = (
    BillSpec(
        "bill_01.pdf",
        "KI-7654321-0001",
        "5 February 2024",
        "1 January 2024",
        "31 January 2024",
        31,
        "Spark Fixed 24",
        19.80,
        48.00,
        320.0,
        "Actual",
        "137.44",
        "137.44",
        "19 February 2024",
        "normal bill, opens the account",
    ),
    BillSpec(
        "bill_02.pdf",
        "KI-7654321-0002",
        "5 March 2024",
        "1 February 2024",
        "29 February 2024",
        29,
        "Spark Fixed 24",
        19.80,
        48.00,
        295.0,
        "Actual",
        "126.61",
        "264.05",
        "19 March 2024",
        "normal bill",
    ),
    BillSpec(
        "bill_03.pdf",
        "KI-7654321-0003",
        "8 April 2024",
        "1 March 2024",
        "31 March 2024",
        31,
        "Spark Fixed 24",
        19.80,
        48.00,
        300.0,
        "Estimated",
        "135.09",
        "399.14",
        "22 April 2024",
        "estimated run 1/3",
    ),
    BillSpec(
        "bill_04.pdf",
        "KI-7654321-0004",
        "7 May 2024",
        "1 April 2024",
        "30 April 2024",
        30,
        "Spark Fixed 24",
        19.80,
        48.00,
        305.0,
        "Estimated",
        "133.83",
        "532.97",
        "21 May 2024",
        "estimated run 2/3",
    ),
    BillSpec(
        "bill_05.pdf",
        "KI-7654321-0005",
        "6 June 2024",
        "1 May 2024",
        "31 May 2024",
        31,
        "Spark Fixed 24",
        19.80,
        48.00,
        310.0,
        "Estimated",
        "137.57",
        "670.54",
        "20 June 2024",
        "estimated run 3/3 -- triggers ESTIMATED RUN",
    ),
    # No bill covers June-September 2024 consumption -- a 165-day gap
    # between this bill's date and the next (triggers BILLING GAP),
    # and leaves June/July/August/September unbilled (July-September is
    # later caught up by bill_10).
    BillSpec(
        "bill_06.pdf",
        "KI-7654321-0006",
        "18 November 2024",
        "1 October 2024",
        "31 October 2024",
        31,
        "Spark Fixed 24",
        19.80,
        48.00,
        290.0,
        "Actual",
        "131.76",
        "802.30",
        "2 December 2024",
        "billing resumes after the gap -- triggers BILLING GAP",
    ),
    BillSpec(
        "bill_07.pdf",
        "KI-7654321-0007",
        "10 December 2024",
        "1 November 2024",
        "30 November 2024",
        30,
        "Spark Fixed 24",
        19.80,
        48.00,
        330.0,
        "Actual",
        "142.80",
        "945.10",
        "24 December 2024",
        "normal bill",
    ),
    BillSpec(
        "bill_08.pdf",
        "KI-7654321-0008",
        "15 April 2025",
        "1 March 2025",
        "31 March 2025",
        31,
        "Spark Fixed 25",
        28.90,
        61.50,
        340.0,
        "Actual",
        "218.74",
        "1163.84",
        "29 April 2025",
        "tariff change takes effect -- Spark Fixed 24 to Spark Fixed 25",
    ),
    BillSpec(
        "bill_09.pdf",
        "KI-7654321-0009",
        "15 December 2025",
        "1 November 2025",
        "30 November 2025",
        30,
        "Spark Fixed 25",
        28.90,
        61.50,
        345.0,
        "Actual",
        "221.80",
        "1385.64",
        "29 December 2025",
        "normal bill on the new tariff",
    ),
    # Catch-up bill: issued 2026-01-12 for consumption supplied
    # 2024-07-01 to 2024-09-30 -- more than 365 days before the bill
    # Date, so detect_back_billing finds the whole period unlawful
    # (excess days exceeds the period length). Billed at the OLD
    # (Spark Fixed 24) tariff rate, since the consumption predates the
    # tariff change. The resulting balance jump is a LARGE JUMP flag.
    BillSpec(
        "bill_10.pdf",
        "KI-7654321-0010",
        "12 January 2026",
        "1 July 2024",
        "30 September 2024",
        92,
        "Spark Fixed 24",
        19.80,
        48.00,
        900.0,
        "Estimated",
        "950.00",
        "2335.64",
        "26 January 2026",
        "late catch-up invoice -- SLC 7A back-billing, triggers LARGE JUMP",
    ),
)


def build_bill(spec: BillSpec, output_path: Path) -> None:
    """Build one synthetic bill PDF in-place at output_path.

    Mirrors generate_bill_fixture.py's layout (same proven regex
    anchors), parameterized per BillSpec instead of module constants.
    """
    styles = getSampleStyleSheet()
    body = styles["BodyText"]
    body.fontSize = 9
    body.leading = 12
    h1 = ParagraphStyle("H1", parent=styles["Heading1"], fontSize=14, spaceAfter=6, alignment=1)

    doc = SimpleDocTemplate(
        str(output_path),
        pagesize=A4,
        leftMargin=1.5 * cm,
        rightMargin=1.5 * cm,
        topMargin=1.5 * cm,
        bottomMargin=1.5 * cm,
        title=f"Synthetic EDF Dispute Series Fixture ({spec.invoice_num})",
    )
    gp = "£"
    reading_phrase = "Estimated reading" if spec.reading_label == "Estimated" else "Actual reading"

    story = []
    story.append(Paragraph("Smell Gas - Immediately call 0800 111 999 (24hrs)", body))
    story.append(
        Paragraph("Power cut? Call 105 to get through to your electricity distributor", body)
    )
    story.append(Paragraph("National Grid 0800 096 3080", body))
    story.append(Spacer(1, 0.5 * cm))

    story.append(Paragraph(f"{SUPPLY_NAME} Supply address: {SUPPLY_NAME},", body))
    story.append(Paragraph(SUPPLY_ADDR_1, body))
    story.append(Paragraph(SUPPLY_ADDR_2, body))
    story.append(Paragraph(SUPPLY_POSTCODE, body))
    story.append(Spacer(1, 0.5 * cm))

    story.append(Spacer(1, 0.5 * cm))
    story.append(Paragraph("Your VAT invoice", h1))
    story.append(Paragraph(f"Invoice number: {spec.invoice_num}", body))
    story.append(Paragraph(f"Account number: {ACCOUNT_NUMBER_SPACED}", body))
    story.append(Paragraph(f"Account number (compact): {ACCOUNT_NUMBER_COMPACT}", body))
    story.append(Paragraph(f"Date issued: {spec.bill_date}", body))
    story.append(Spacer(1, 0.3 * cm))

    story.append(Paragraph(f"Your charges: {spec.period_from} - {spec.period_to}", body))

    net = round(float(spec.total_charges) * 0.9, 2)
    ccl = round(float(spec.total_charges) * 0.01, 2)
    vat = round(float(spec.total_charges) - net - ccl, 2)
    charges_table = Table(
        [
            ["", "Net charges", "CCL", "VAT", "(Inclusive) Total"],
            [
                "Electricity",
                f"{gp}{net:.2f}",
                f"{gp}{ccl:.2f}",
                f"{gp}{vat:.2f}",
                f"{gp}{spec.total_charges}",
            ],
        ],
    )
    charges_table.setStyle(
        TableStyle(
            [
                ("FONT", (0, 0), (-1, -1), "Helvetica", 9),
                ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 9),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
            ]
        )
    )
    story.append(charges_table)
    story.append(Spacer(1, 0.3 * cm))

    story.append(Paragraph(f"Total charges for this period {gp}{spec.total_charges} debit", body))
    story.append(Paragraph(f"Current balance {gp}{spec.current_balance} debit", body))
    story.append(Paragraph(f"Please pay this invoice by {spec.pay_by}.", body))

    story.append(Spacer(1, 1.5 * cm))
    story.append(Paragraph("Your charges in detail", h1))
    story.append(Paragraph("About your tariff", body))
    story.append(Paragraph("Electricity Supply Code: 00 000 K 00", body))
    story.append(Spacer(1, 0.3 * cm))

    story.append(Paragraph("Electricity", body))
    story.append(
        Paragraph(
            f"Supply address: {SUPPLY_NAME}, {SUPPLY_ADDR_1}, {SUPPLY_ADDR_2}, {SUPPLY_POSTCODE}",
            body,
        )
    )
    story.append(Paragraph(f"Tariff name {spec.tariff_name}", body))
    story.append(Paragraph("Payment type Non-Direct Debit", body))
    story.append(Paragraph("Rota Disconnections Alpha Identifier: AA", body))
    story.append(Paragraph(f"Contract end date {spec.bill_date}", body))
    story.append(
        Paragraph(
            f"{spec.tariff_name} ({spec.period_from} - {spec.period_to}) Early exit fee No", body
        )
    )
    story.append(Paragraph(f"Estimated yearly usage {int(spec.kwh_used * 12)}.000 kWh", body))
    story.append(Paragraph("Electricity charges for meter M7654321", body))
    story.append(Spacer(1, 0.3 * cm))

    story.append(
        Paragraph(
            f"{spec.period_from} 99999.999 {reading_phrase} Any PP0 Supplier "
            f"Certificate logged with TR-0000 calculations.",
            body,
        )
    )
    story.append(
        Paragraph(
            f"{spec.period_to} 99999.999 {reading_phrase} VAT charge at reduced rate",
            body,
        )
    )
    story.append(Paragraph("Any VAT declaration logged with us has been considered.", body))
    story.append(Paragraph(f"{spec.kwh_used:.3f} kWh", body))
    story.append(
        Paragraph(
            f"Electricity used {spec.unit_rate_pkwh:.3f}p/kWh {gp}{net:.2f}",
            body,
        )
    )
    story.append(
        Paragraph(
            f"Standing charge {spec.period_days} days @ {spec.standing_charge_pday:.3f}p/day {gp}{ccl:.2f}",
            body,
        )
    )

    doc.build(story)


def build_all(output_dir: Path) -> list[Path]:
    output_dir.mkdir(parents=True, exist_ok=True)
    paths = []
    for spec in SERIES:
        path = output_dir / spec.filename
        build_bill(spec, path)
        paths.append(path)
    return paths


def main() -> int:
    out_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("tests/fixtures/dispute_series")
    paths = build_all(out_dir)
    for path in paths:
        print(f"Wrote {path} ({path.stat().st_size} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
