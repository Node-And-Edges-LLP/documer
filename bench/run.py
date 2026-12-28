"""Run the 6-deck mini benchmark: 2 briefs x (agent alone, Anthropic's pptx skill, Documer).

This spends real money or plan usage. Each run is capped by --budget.

uv run python bench/run.py --anthropic-skill path/to/skills/pptx --model sonnet
"""

import argparse
import json
import shutil
import subprocess
import tempfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

from score import score

ROOT = Path(__file__).parent.parent
RUNS = ROOT / "bench/runs"
ARMS = ("alone", "anthropic", "documer")


def run(brief: str, arm: str, options: argparse.Namespace) -> dict:
    # A temporary folder outside the repository, so no arm can read this code
    with tempfile.TemporaryDirectory(prefix="deck-", ignore_cleanup_errors=True) as name:
        work = Path(name)
        for file in (ROOT / "bench/briefs" / brief).glob("*.csv"):
            shutil.copy(file, work)
        packages = [str(options.wheel)] if arm == "documer" else ["python-pptx"]
        subprocess.run(["uv", "venv", "-q", str(work / ".venv")], check=True)
        install = ["uv", "pip", "install", "-q", "-p", str(work / ".venv"), *packages]
        subprocess.run(install, check=True)
        skill = {"anthropic": options.anthropic_skill, "documer": ROOT / "skills/documer"}.get(arm)
        if skill:
            shutil.copytree(skill, work / ".claude/skills" / Path(skill).name)
        prompt = (ROOT / "bench/briefs" / brief / "brief.md").read_text(encoding="utf-8")
        prompt += "\nA Python environment with what you need is in .venv."
        if skill:
            prompt += f" Use the {Path(skill).name} skill."
        command = [
            "claude", "-p", prompt, "--model", options.model, "--output-format", "json",
            "--setting-sources", "project", "--strict-mcp-config", "--no-session-persistence",
            "--permission-mode", "acceptEdits", "--max-budget-usd", str(options.budget),
            "--allowedTools", "Bash", "Read", "Write", "Edit", "Glob", "Grep", "Skill",
        ]  # fmt: skip
        done = subprocess.run(
            command, cwd=work, capture_output=True, text=True, encoding="utf-8", timeout=1200
        )
        out = RUNS / f"{brief}-{arm}"
        out.mkdir(parents=True, exist_ok=True)
        (out / "log.json").write_text(done.stdout + done.stderr, encoding="utf-8")
        for file in [*work.glob("*.pptx"), *work.glob("*.json"), *work.glob("*.py")]:
            shutil.copy(file, out)
    log = json.loads(done.stdout)
    usage = log.get("usage", {})
    result = {
        "brief": brief, "arm": arm, "turns": log.get("num_turns"),
        "cost_usd": log.get("total_cost_usd"), "output_tokens": usage.get("output_tokens"),
        "all_tokens": sum(v for k, v in usage.items() if k.endswith("_tokens")),
    }  # fmt: skip
    deck = out / "deck.pptx"
    return result | (score(brief, deck) if deck.exists() else {"error": "no deck.pptx"})


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--anthropic-skill", type=Path, required=True)
    parser.add_argument("--model", required=True)
    parser.add_argument("--budget", type=float, default=3.0, help="US dollars per deck")
    options = parser.parse_args()
    if not (options.anthropic_skill / "SKILL.md").exists():
        parser.error(f"no SKILL.md in {options.anthropic_skill}")
    subprocess.run(["uv", "build", "-q", "--wheel", str(ROOT)], check=True)
    options.wheel = max((ROOT / "dist").glob("*.whl"), key=lambda path: path.stat().st_mtime)
    jobs = [(brief, arm) for brief in ("basic", "custom") for arm in ARMS]
    with ThreadPoolExecutor(3) as pool:
        futures = {job: pool.submit(run, *job, options) for job in jobs}
    results = []
    for (brief, arm), future in futures.items():
        problem = future.exception()  # one failed run must not lose the others
        failed = {"brief": brief, "arm": arm, "error": repr(problem)}
        results.append(failed if problem else future.result())
    RUNS.mkdir(parents=True, exist_ok=True)
    text = json.dumps(results, indent=2, ensure_ascii=False)
    (RUNS / "results.json").write_text(text, encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
