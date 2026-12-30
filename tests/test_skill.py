"""The skill's own examples must run, because agents copy them."""

import re
from pathlib import Path

SKILL = Path(__file__).parent.parent / "skills/documer/SKILL.md"


def test_examples_run(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "sales.csv").write_text(
        "quarter,region,revenue,leads\n2026Q2,EU,4085000,900\n2026Q3,US,4820000,1100\n"
    )
    first, *others = re.findall(r"```python\n(.*?)```", SKILL.read_text(encoding="utf-8"), re.S)
    assert len(others) == 4
    setup, save = first.split("print(")
    scope: dict = {}
    exec(setup + "t = sales\n" + "\n".join(others), scope)
    exec("print(" + save, scope)
    for kind in ("pptx", "pdf", "docx", "xlsx"):
        assert (tmp_path / f"review.{kind}").exists()


def test_follows_the_agent_skills_spec():
    text = SKILL.read_text(encoding="utf-8")
    description = re.search(r"^description: (.*)$", text, re.M)
    assert re.search(r"^name: documer$", text, re.M) and SKILL.parent.name == "documer"
    assert description and len(description[1]) <= 1024
