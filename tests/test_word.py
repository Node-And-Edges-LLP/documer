"""Word documents: what is written, and which later edits are found."""

import copy
import io
import re
import zipfile

import docx
import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches

from documer import DocumerError, Word, load, verify
from documer.word.scan import File

CHART = "word/charts/chart1.xml"


@pytest.fixture
def path(pnl, csv_file):
    report = Word()
    report.title("Review of {r}", r=pnl["2026Q3", "revenue"].usd_m())
    report.text("Revenue is {r} and cost is {c}.", r=pnl["2026Q3", "revenue"].usd_m(),
                c=pnl["2026Q3", "cost"].usd_m())  # fmt: skip
    report.kpi("Cards", {"Cost": (pnl["2026Q3", "cost"].usd_k(), "a comment")})
    report.table("Table", pnl, caption="From finance")
    report.chart("Chart", pnl, x="quarter", y="revenue", fmt="usd_m")
    return report.save(csv_file.parent / "r.docx").path


def changes(path):
    return [(p.code, p.level) for p in verify(path).problems]


def edit(path, change):
    document = docx.Document(path)
    change(document)
    document.save(path)


def rewrite(path, name, change):
    """Change one file inside the .docx."""
    with zipfile.ZipFile(path) as archive:
        parts = {each: archive.read(each) for each in archive.namelist()}
    parts[name] = change(parts[name].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for each, content in parts.items():
            archive.writestr(each, content)


def say(document, old, new):
    found = next(p for p in document.paragraphs if old in p.text)
    found.runs[0].text = found.text.replace(old, new)


def add(document, xml):
    body = document.element.body
    body.sectPr.addprevious(parse_xml(xml.replace(">", f" {nsdecls('w')}>", 1)))


def image():
    # The smallest valid PNG
    return io.BytesIO(
        bytes.fromhex(
            "89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de"
            "0000000c49444154789c63f8ffff3f0005fe02fe0def46b80000000049454e44ae426082"
        )
    )


def test_uses_real_word_features(path):
    document = docx.Document(path)
    styles = [p.style.name for p in document.paragraphs]
    assert styles[0] == "Title" and styles.count("Heading 2") == 3 and "Caption" in styles
    cards, table = document.tables
    assert cards.cell(0, 0).text == "Cost\n$2,700.0K\na comment"
    assert [c.text for c in table.rows[2].cells] == ["2026Q3", "4820000", "2700000", "US"]
    assert table.rows[0]._tr.trPr.find(qn("w:tblHeader")) is not None
    assert document.core_properties.title == "Review of $4.8M"
    names = zipfile.ZipFile(path).namelist()
    assert CHART in names and "word/embeddings/chart1.xlsx" in names


def test_gaps_between_cards_have_no_margins(pnl, tmp_path):
    report = Word()
    report.kpi("T", {"A": pnl["2026Q3", "revenue"].usd_m(), "B": "January"})
    saved = report.save(tmp_path / "r.docx").path
    gap = docx.Document(saved).tables[0].rows[0].cells[1]._tc
    margins = gap.tcPr.find(qn("w:tcMar"))
    assert [side.get(qn("w:w")) for side in margins] == ["0", "0"]


def test_saving_again_changes_nothing(path):
    assert changes(path) == []
    edit(path, lambda d: d.add_paragraph(""))
    assert changes(path) == []


@pytest.mark.parametrize(
    ("change", "expected"),
    [
        (lambda d: say(d, "is $4.8M", "is $5.8M"), [("NUMBER_CHANGED", "error")]),
        (lambda d: say(d, "is $4.8M and cost is $2.7M", "is $2.7M and cost is $4.8M"),
         [("NUMBER_CHANGED", "error")]),
        (lambda d: say(d, "Revenue is", "Sales were"), [("TEXT_CHANGED", "warning")]),
        (lambda d: d.add_paragraph("Profit is $9M"), [("NUMBER_CHANGED", "error")]),
        (lambda d: setattr(d.tables[1].cell(1, 1), "text", "9085000"),
         [("NUMBER_CHANGED", "error")]),
        (lambda d: setattr(d.tables[1].cell(1, 1), "text", ""), [("NUMBER_CHANGED", "error")]),
        (lambda d: setattr(d.tables[0].cell(0, 0), "text", "Cost $1K"),
         [("NUMBER_CHANGED", "error")]),
        (lambda d: setattr(d.sections[0].header.paragraphs[0], "text", "Up 25%"),
         [("NUMBER_CHANGED", "error")]),
        (lambda d: d.add_picture(image(), Inches(1)), [("UNVERIFIED_IMAGE", "warning")]),
        # Repeated, as in a table of contents
        (lambda d: d.add_paragraph("Review of $4.8M"), [("TEXT_CHANGED", "warning")]),
    ],
)  # fmt: skip
def test_each_edit_is_found(path, change, expected):
    edit(path, change)
    assert changes(path) == expected


def test_swapped_table_cells_are_found(path):
    def swap(document):
        one, two = document.tables[1].cell(1, 1), document.tables[1].cell(2, 1)
        one.text, two.text = two.text, one.text

    edit(path, swap)
    assert not verify(path).ok


def test_tracked_changes_and_text_boxes(path):
    edit(path, lambda d: add(d, "<w:p><w:del><w:r><w:delText>7%</w:delText></w:r></w:del></w:p>"))
    edit(path, lambda d: add(d, "<w:p><w:moveFrom><w:r><w:t>7%</w:t></w:r></w:moveFrom></w:p>"))
    assert changes(path) == []
    box = "<w:p><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>{}</w:t></w:r></w:p>"
    box += "</w:txbxContent></w:pict></w:r></w:p>"
    edit(path, lambda d: add(d, box.format("only words")))
    assert changes(path) == [("TEXT_CHANGED", "warning")]
    edit(path, lambda d: add(d, box.format("Up 7%")))
    assert not verify(path).ok
    edit(path, lambda d: add(d, "<w:p><w:ins><w:r><w:t>8%</w:t></w:r></w:ins></w:p>"))
    assert sum(code == "NUMBER_CHANGED" for code, _ in changes(path)) == 2


@pytest.mark.parametrize(("field", "ok"), [("PAGE", True), ("= 2 * 2", False)])
def test_only_page_numbers_may_differ(path, field, ok):
    step = '<w:r><w:fldChar w:fldCharType="{}"/></w:r>'
    xml = f"<w:p>{step.format('begin')}<w:r><w:instrText> {field} </w:instrText></w:r>"
    xml += f"{step.format('separate')}<w:r><w:t>44</w:t></w:r>{step.format('end')}</w:p>"
    edit(path, lambda d: add(d, xml))
    assert verify(path).ok is ok


def test_text_next_to_page_numbers_is_always_read(path):
    field = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>44</w:t></w:r></w:fldSimple>'
    words = "<w:r><w:t>{}</w:t></w:r>"
    xml = "".join(f"<w:p>{words.format('a')}{field}{words.format('b')}</w:p>" for _ in range(50))
    edit(path, lambda d: [add(d, f"<w:p>{part}") for part in xml.split("<w:p>")[1:]])
    content = path.read_bytes()
    first = list(File(content).texts())
    assert [text for _, text in first].count("ab") == 50
    assert all(list(File(content).texts()) == first for _ in range(30))


def test_chart_edits(path):
    original = path.read_bytes()
    rewrite(path, CHART, lambda xml: xml.replace("4820000", "5820000"))
    assert changes(path) == [("CHART_CHANGED", "error")]
    path.write_bytes(original)
    title = "<a:p><a:r><a:t>Up 25%</a:t></a:r></a:p></c:rich></c:tx></c:title><c:autoTitle"
    rewrite(path, CHART, lambda xml: re.sub(
        "<c:autoTitle", f"<c:title><c:tx><c:rich><a:bodyPr/>{title}", xml, count=1))  # fmt: skip
    assert changes(path) == [("NUMBER_CHANGED", "error")]
    path.write_bytes(original)

    def twice(document):
        chart = next(p for p in document.paragraphs if p._p.xpath(".//w:drawing"))
        chart._p.addnext(copy.deepcopy(chart._p))

    edit(path, twice)
    assert changes(path) == [("CHART_ADDED", "warning")]
    path.write_bytes(original)
    edit(path, lambda d: [p._p.getparent().remove(p._p) for p in d.paragraphs
                          if p._p.xpath(".//w:drawing")])  # fmt: skip
    assert changes(path) == [("REMOVED", "warning")]


def test_strict_format_is_refused(path):
    rewrite(path, "word/document.xml", lambda xml: xml.replace(
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main"))  # fmt: skip
    with pytest.raises(ValueError, match="Strict"):
        verify(path)


def test_any_text_can_be_written(tmp_path):
    report = Word()
    text = 'தமிழ் हिन्दी العربية ₹ → <b> & "x"'
    report.text(text + "\nnext\x07 line")
    saved = report.save(tmp_path / "r.docx").path
    assert docx.Document(saved).paragraphs[0].text == text + "\nnext line"
    assert verify(saved).problems == []


def test_too_wide(tmp_path):
    report = Word()
    report.table("Wide", [{f"Column{chr(65 + i)}": "word" for i in range(20)}])
    report.kpi("T", {"A": "word" * 40})
    assert [p.code for p in report.check()] == ["TABLE_OVERFLOW", "TEXT_OVERFLOW"]
    with pytest.raises(DocumerError):
        report.save(tmp_path / "r.docx")
    with pytest.raises(ValueError, match="page"):
        Word(page="a5")


@pytest.mark.parametrize("kind", ["column", "bar", "line"])
@pytest.mark.parametrize("values", ["1,,-3", "0,0,0", ",,"])
def test_chart_shapes(kind, values, tmp_path):
    rows = zip("abc", values.split(","), strict=True)
    (tmp_path / "p.csv").write_text("k,v,w\n" + "".join(f"{k},{v},{v}\n" for k, v in rows))
    table, report = load(tmp_path / "p.csv", key="k"), Word()
    report.chart(None, table, x="k", y="v", kind=kind)
    report.chart("Two", table, x="k", y=["v", "w"], kind=kind, fmt="pct")
    saved = report.save(tmp_path / "r.docx")
    edit(saved.path, lambda document: None)
    assert saved.warnings == [] and verify(saved.path).problems == []
