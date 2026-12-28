from documer.measure import fit, lines, width


def test_width_matches_arial():
    assert round(width("Hello", 100), 1) == 227.8  # 722 + 556 + 222 + 222 + 556 per 1000


def test_wrapping():
    assert lines("one two", 10, 1000) == 1
    assert lines("one two", 10, width("one", 10) + 0.1) == 2  # the space may hang
    assert lines("a\nb", 10, 1000) == 2
    assert lines("", 10, 100) == 1
    assert lines("well-known", 10, width("known", 10) + 0.1) == 2
    assert lines("x" * 100, 10, width("x" * 30, 10) + 0.1) == 4


def test_wide_characters_do_not_crash_and_count_as_wide():
    assert width("数字", 10) == 20


def test_fit():
    assert fit("short", 500, 100, 30, 20) == (30, 0)
    size, over = fit("word " * 200, 300, 100, 30, 20)
    assert size == 20 and over > 0
