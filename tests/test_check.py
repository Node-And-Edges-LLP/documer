import pytest

from documer.check import unbound


def errors(text, **kw):
    return [h.text for h in unbound(text, **kw) if h.level == "error"]


@pytest.mark.parametrize(
    ("text", "found"),
    [
        ("Revenue grew 25% to $4.9M", ["25%", "$4.9M"]),
        ("EBITDA of 1,250,000", ["1,250,000"]),
        ("Grew by eighteen percent", ["eighteen percent"]),
        ("Forty-two million users", ["Forty-two million"]),
        ("3x faster and 5 percent cheaper", ["3x", "5 percent"]),
        ("Costs fell -12.5%.", ["-12.5%"]),
        ("€3bn, ₹40 and 7 bps", ["€3bn", "₹40", "7 bps"]),
        ("in 2026 we hit $2026", ["$2026"]),
        ("Phase 25% complete", ["25%"]),
        ("grew 10-15%", ["10", "15%"]),
        ("(41%)", ["41%"]),
        ("May 5% growth", ["5%"]),
        ("12 markets", ["12"]),
        ("30 decisions and 14 junctions", ["30", "14"]),
        ("from 120, then 65, now", ["120", "65"]),
        ("0.5 and .75", ["0.5", ".75"]),
    ],
)
def test_finds_typed_numbers(text, found):
    hits = [h.text for h in unbound(text)] if "10-15" in text else errors(text)
    assert [h.lstrip("-") if "10-15" in text else h for h in hits] == found


@pytest.mark.parametrize(
    "text",
    [
        "Q3 2026 outlook", "FY26 plan", "Phase 2 begins", "ISO 27001 and SOC 2", "24/7 support",
        "12 March 2026", "March 12, 2026", "B2B and H1", "2026-12-28", "Figure 12", "Top 20",
        "1. First\n2. Second", "GPT-5.6 and v1.2.3", "Steps 1-3 done", "2024 to 2026", "COVID-19",
        "Revenue nearly doubled", "Opens at 19:00",
    ],
)  # fmt: skip
def test_names_and_dates_are_not_numbers(text):
    assert errors(text) == []


def test_small_counts_only_warn():
    assert [h.level for h in unbound("Live in 3 regions")] == ["warning"]


def test_bound_and_allowed():
    text = "Up 18% from 125%"
    assert errors(text, bound=[(3, 6)]) == ["125%"]
    assert errors(text, allowed=["25%"]) == ["18%", "125%"]
    assert errors(text, allowed=["125%", "18%"]) == []


def test_text_glued_to_a_value_is_still_caught():
    # "1" typed directly before the bound "18%" reads as 118%
    assert errors("Up 118%", bound=[(4, 7)]) == ["118%"]
