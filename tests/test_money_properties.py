"""Property-based checks for the money boundary that example tables can't reach.

tests/test_domain_boundaries.py pins specific known-tricky values (half-up
rounding, £/comma stripping, NaN/inf/overflow). These properties instead
hold across the whole input space, which matters because parse_money's
real input is OCR'd and hand-typed text pulled from PDFs/emails -- exactly
the kind of source Hypothesis's string generation and shrinking are suited
to probing for a crash or an inconsistency a handwritten example wouldn't.
"""

from decimal import Decimal

from hypothesis import given, settings
from hypothesis import strategies as st

from edf_bill_fetcher.domain.money import money_text, parse_money

# Keep this close to a bill's actual range; is_finite() already rules out
# the astronomical-magnitude/overflow cases test_domain_boundaries.py covers.
_money_decimals = st.decimals(
    min_value=Decimal("-1000000000"),
    max_value=Decimal("1000000000"),
    places=2,
    allow_nan=False,
    allow_infinity=False,
)


@given(st.text())
@settings(max_examples=500)
def test_parse_money_never_raises_on_arbitrary_text(text: str) -> None:
    parse_money(text)


@given(_money_decimals)
def test_parsed_money_is_always_quantized_to_pence(value: Decimal) -> None:
    parsed = parse_money(value)
    assert parsed is not None
    # Decimal equality ignores trailing zeros (1234.6 == 1234.60), so the
    # exponent itself -- not a quantize()-and-compare -- is what actually
    # proves the result carries exactly two decimal places.
    assert parsed.as_tuple().exponent == -2


@given(_money_decimals)
def test_money_text_round_trips_through_parse_money(value: Decimal) -> None:
    parsed = parse_money(value)
    text = money_text(parsed)
    assert text is not None
    assert parse_money(text) == parsed


@given(_money_decimals)
def test_currency_symbol_and_thousands_commas_do_not_change_the_value(value: Decimal) -> None:
    plain = parse_money(value)
    decorated = parse_money(f"£{value:,}")
    assert plain == decorated
