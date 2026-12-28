import pytest

from documer import data, load

CSV = """quarter,revenue,cost,region
2026Q2,4085000,2450000,EU
2026Q3,4820000,2700000,US
"""


@pytest.fixture(autouse=True)
def forget_loaded_files():
    data.LOADED.clear()
    yield
    data.LOADED.clear()


@pytest.fixture
def csv_file(tmp_path):
    path = tmp_path / "pnl.csv"
    path.write_text(CSV, encoding="utf-8")
    return path


@pytest.fixture
def pnl(csv_file):
    return load(csv_file, key="quarter")
