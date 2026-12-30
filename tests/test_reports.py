"""Pdf, Word and Workbook: what they share with decks, and what is their own."""

import importlib.util
import io
import json
import time
from pathlib import Path

import openpyxl
import pypdf
import pytest
from reportlab.pdfgen.canvas import Canvas

from documer import Deck, DocumerError, Pdf, Word, Workbook, load, verify

HERE = Path(__file__).parent
spec = importlib.util.spec_from_file_location("reports", HERE.parent / "examples/reports.py")
reports = importlib.util.module_from_spec(spec)
spec.loader.exec_module(reports)

EACH = pytest.mark.parametrize(
    ("make", "name"), [(Pdf, "r.pdf"), (Word, "r.docx"), (Workbook, "r.xlsx")]
)


def codes(document, level="error"):
    return [(p.code, p.found) for p in document.check() if p.level == level]


def changes(path):
    return [(p.code, p.level) for p in verify(path).problems]


def pdf_text(path):
    return " ".join(page.extract_text() for page in pypdf.PdfReader(path).pages)


@EACH
def test_example_is_traced_and_repeatable(make, name, tmp_path):
    results = []
    for folder in ("a", "b"):
        (tmp_path / folder).mkdir()
        report = make()
        reports.fill(report)
        saved = report.save(tmp_path / folder / name)
        assert saved.warnings == [] and saved.figures > 40
        results.append(saved.path.read_bytes())
        time.sleep(1.1)
    assert results[0] == results[1]
    proof = json.loads(saved.proof.read_text(encoding="utf-8"))
    assert {"sales.csv", "regions.csv"} == {source["file"] for source in proof["sources"]}
    assert verify(saved.path, data=HERE.parent / "examples").problems == []


@EACH
def test_typed_numbers_are_caught_everywhere(make, name, pnl, tmp_path):
    report = make()
    report.title("Up 11%", "Up 12%")
    report.section("Up 13%", "Up 14%")
    report.text("Up 15%", title="Up 16%")
    report.bullets("Up 17%", ["Up 18%", ("ok", ["Up 19%"])], caption="Up 20%")
    report.kpi("T", {"Up 21%": ("22%", "Up 23%")})
    report.table("T", [{"Up 24%": "Up 25%", "B": "26%"}])
    report.chart("T", {"a": 27, "Up 28%": pnl["2026Q3", "revenue"]})
    found = " ".join(text for _, text in codes(report))
    assert [n for n in range(11, 29) if str(n) not in found] == []
    with pytest.raises(DocumerError):
        report.save(tmp_path / name)
    assert not list(tmp_path.glob("r.*"))


@EACH
def test_same_rules_as_decks(make, name, pnl, csv_file, tmp_path):
    report = make()
    with pytest.raises(ValueError, match="no content"):
        report.save(tmp_path / name)
    with pytest.raises(ValueError, match="Save to a"):
        report.save(tmp_path / "r.pptx")
    with pytest.raises(TypeError, match="cards as a dict"):
        report.kpi("T", [1])
    with pytest.raises(ValueError, match="kind"):
        report.chart("T", pnl, x="quarter", y="revenue", kind="pie")
    report.text("{a}", b=1)
    assert [code for code, _ in codes(report)] == ["MISSING_VALUE", "UNUSED_VALUE"]


def test_proofs_of_one_name_do_not_collide(pnl, tmp_path):
    documents = (Deck(), Pdf(), Word(), Workbook())
    for document in documents:
        document.title("Same")
    names = [d.save(tmp_path / f"r{d._SUFFIX}").proof.name for d in documents]
    others = [f"r.{kind}.proof.json" for kind in ("pdf", "docx", "xlsx")]
    assert names == ["r.proof.json", *others]


# PDF


@pytest.fixture
def pdf(pnl, csv_file):
    report = Pdf()
    report.text("Revenue is {r} and cost is {c}.", r=pnl["2026Q3", "revenue"].usd_m(),
                c=pnl["2026Q3", "cost"].usd_m())  # fmt: skip
    return report.save(csv_file.parent / "r.pdf").path


def replace(path, *words):
    canvas = Canvas(str(path))
    canvas.drawString(50, 700, *words)
    canvas.save()


def test_pdf_edits(pdf):
    assert changes(pdf) == []
    original = pdf.read_bytes()
    writer = pypdf.PdfWriter(io.BytesIO(original))
    writer.add_metadata({"/Author": "x"})
    writer.write(pdf)
    assert changes(pdf) == [("FILE_CHANGED", "warning")]
    replace(pdf, "1 Revenue is $5.8M and cost is $2.7M.")
    assert "$4.8M became $5.8M" in str(verify(pdf)) and not verify(pdf).ok
    replace(pdf, "1 Revenue is $2.7M and cost is $4.8M.")
    assert not verify(pdf).ok
    replace(pdf, "1 Revenue was $4.8M and cost is $2.7M.")
    assert changes(pdf) == [("TEXT_CHANGED", "warning")]


def test_pdf_added_page(pdf):
    extra = pdf.with_name("extra.pdf")
    replace(extra, "Profit $9M")
    writer = pypdf.PdfWriter(pdf)
    writer.append(extra)
    writer.write(pdf)
    assert changes(pdf) == [("NUMBER_CHANGED", "error")]


def test_pdf_long_table_repeats_its_header(tmp_path):
    (tmp_path / "t.csv").write_text("name,amount\n" + "".join(f"n{i},{i}\n" for i in range(200)))
    report = Pdf()
    report.table("Long", load(tmp_path / "t.csv"))
    pages = pypdf.PdfReader(report.save(tmp_path / "r.pdf").path).pages
    assert len(pages) > 3 and all("amount" in page.extract_text() for page in pages)


def test_pdf_too_wide_and_too_tall(tmp_path):
    report = Pdf()
    report.table("Wide", [{f"Column{chr(65 + i)}": "word" for i in range(20)}])
    assert codes(report) == [("TABLE_OVERFLOW", "20 columns")]
    report = Pdf()
    report.kpi("T", {"A": ("x", "word " * 5000)})
    with pytest.raises(DocumerError, match="TEXT_OVERFLOW"):
        report.save(tmp_path / "r.pdf")


def test_pdf_characters(pnl):
    report = Pdf()
    report.text("Café <b> & €")
    assert codes(report) == []
    report.text("→ வணக்கம்")
    report.chart("T", pnl, x="quarter", y="revenue", fmt=("₹", "M"))
    assert [code for code, _ in codes(report)] == ["UNSUPPORTED_CHARACTER"] * 2


def test_pdf_with_a_font_file(pnl, tmp_path):
    import reportlab

    vera = Path(reportlab.__file__).parent / "fonts/Vera.ttf"
    report = Pdf(font=vera)
    report.text("Revenue {r}", r=pnl["2026Q3", "revenue"].usd_m())
    assert "Revenue $4.8M" in pdf_text(report.save(tmp_path / "r.pdf").path)


@pytest.mark.parametrize("kind", ["column", "bar", "line"])
@pytest.mark.parametrize("values", ["1,,-3", "0,0,0", "-1,-2,-3", ",,", "0.001,0.002,0.003"])
def test_pdf_chart_shapes(kind, values, tmp_path):
    rows = zip("abc", values.split(","), strict=True)
    (tmp_path / "p.csv").write_text("k,v,w\n" + "".join(f"{k},{v},{v}\n" for k, v in rows))
    table, report = load(tmp_path / "p.csv", key="k"), Pdf()
    report.chart("One", table, x="k", y="v", kind=kind)
    report.chart("Two", table, x="k", y=["v", "w"], kind=kind, fmt="pct")
    assert report.save(tmp_path / "r.pdf").warnings == []


# Excel


@pytest.fixture
def book(pnl, csv_file):
    report = Workbook()
    report.kpi("Up", {"Revenue": pnl["2026Q3", "revenue"].usd_m()})
    report.table("T", pnl, fmt={"cost": "usd_k"})
    report.chart("C", pnl, x="quarter", y="revenue", fmt="usd_m")
    return report.save(csv_file.parent / "r.xlsx").path


def cell(sheet, text):
    return next(c for row in sheet.iter_rows() for c in row if c.value == text)


def edit(path, change):
    workbook = openpyxl.load_workbook(path)
    change(workbook)
    workbook.save(path)


def test_cells_hold_real_numbers(book):
    workbook = openpyxl.load_workbook(book)
    sheet = workbook["Report"]
    figure = cell(sheet, "Revenue").offset(0, 1)
    assert (figure.value, figure.number_format) == (4820000, '"$"#,##0.0,,"M"')
    cost = cell(sheet, "cost").offset(1, 0)
    assert (cost.value, cost.number_format) == (2450000, '"$"#,##0.0,"K"')
    assert cell(sheet, "quarter").offset(1, 0).value == "2026Q2"
    assert workbook.sheetnames == ["Report", "Chart data"] and len(sheet._charts) == 1


def test_numbers_look_as_written(tmp_path):
    rows = [
        "x,12.50%",
        'x,"1,234.5"',
        "x,$7",
        "x,(500)",
        "x,2026",
        "x,007",
        "x,1234567890123456789",
    ]
    (tmp_path / "w.csv").write_text("k,v\n" + "\n".join(rows))
    report = Workbook()
    report.table(None, load(tmp_path / "w.csv"))
    sheet = openpyxl.load_workbook(report.save(tmp_path / "r.xlsx").path).active
    top = cell(sheet, "v")
    got = [(c.value, c.number_format) for c in (top.offset(i, 0) for i in range(1, 8))]
    assert got == [
        (0.125, "0.00%"), (1234.5, "#,##0.0"), (7, '"$"0'), (-500, "0;(0)"), (2026, "0"),
        ("007", "General"), ("1234567890123456789", "General"),
    ]  # fmt: skip


def test_text_from_data_never_becomes_a_formula(tmp_path):
    (tmp_path / "w.csv").write_text("k,v\n=1+1,x\n")
    report = Workbook()
    report.table(None, load(tmp_path / "w.csv"))
    saved = report.save(tmp_path / "r.xlsx").path
    assert cell(openpyxl.load_workbook(saved).active, "=1+1").data_type == "s"
    assert verify(saved).problems == []


def test_workbook_edits(book):
    assert changes(book) == []
    edit(book, lambda b: None)
    assert changes(book) == []
    edit(book, lambda b: setattr(cell(b["Report"], "Revenue").offset(0, 1), "value", 5820000))
    assert "4820000 became 5820000" in str(verify(book)) and not verify(book).ok


@pytest.mark.parametrize(
    ("change", "expected"),
    [
        (lambda b: setattr(b["Report"]["K9"], "value", 7), ("NUMBER_CHANGED", "error")),
        (lambda b: setattr(b["Report"]["K9"], "value", "=1+1"), ("NUMBER_CHANGED", "error")),
        (lambda b: setattr(b["Chart data"]["B2"], "value", 9), ("NUMBER_CHANGED", "error")),
        (lambda b: setattr(cell(b["Report"], "Revenue"), "value", "Sales"),
         ("TEXT_CHANGED", "warning")),
        (lambda b: setattr(cell(b["Report"], 4820000), "number_format", "0"),
         ("TEXT_CHANGED", "warning")),
        (lambda b: b.remove(b["Report"]), ("REMOVED", "warning")),
        (lambda b: setattr(b["Report"], "title", "Other"), ("NUMBER_CHANGED", "error")),
        (lambda b: setattr(b["Report"]._charts[0].ser[0].val.numRef, "f", "Report!$C$5:$C$6"),
         ("CHART_CHANGED", "error")),
    ],
)  # fmt: skip
def test_each_workbook_edit_is_found(book, change, expected):
    edit(book, change)
    assert expected in changes(book)


def test_cells_written_with_openpyxl_are_checked(pnl):
    report = Workbook()
    report.write("B2", pnl["2026Q3", "revenue"].usd_m())
    sheet = report.openpyxl["Report"]
    sheet["B4"], sheet["B5"], sheet["B6"] = 4820, "Up 25%", "=B2*2"
    assert codes(report) == [("UNBOUND_NUMBER", "4820"), ("UNBOUND_NUMBER", "25%")]
    assert codes(report, "warning") == [("UNVERIFIED_FORMULA", "=B2*2")]
    sheet["B2"] = 5820000
    assert ("UNBOUND_NUMBER", "5820000") in codes(report)


def test_sheet_names():
    report = Workbook()
    report.sheet("One")
    for wrong in ("one", "a/b", "x" * 32, "", "Chart data"):
        with pytest.raises(ValueError):
            report.sheet(wrong)


def test_the_data_file_is_never_overwritten(tmp_path):
    source = tmp_path / "in.xlsx"
    workbook = openpyxl.Workbook()
    workbook.active.append(["k", "v"])
    workbook.active.append(["a", 1])
    workbook.save(source)
    report = Workbook()
    report.table(None, load(source))
    with pytest.raises(ValueError, match="loaded data file"):
        report.save(source)
