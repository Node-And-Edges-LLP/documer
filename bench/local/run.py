"""Test a small local model with and without Documer, on any OpenAI-compatible server.

The model answers with one Python script per turn. The script runs in a container with no
network, and its output goes back to the model, up to MAX_RUNS times. Both arms get the same
prompt and data. The only differences are the installed library and the text that explains it.

uv run python bench/local/run.py OUTPUT --libs LIBS --image IMAGE [--seeds 2] [--briefs a,b]

LIBS holds libs-alone and libs-documer, folders of Linux packages made with
uv pip install --target.
"""

import argparse
import json
import re
import shutil
import subprocess
import time
import urllib.request
from pathlib import Path

HERE = Path(__file__).parent
MAX_RUNS = 5
MAX_TOKENS = 2000  # per answer
SKILL = (HERE.parent.parent / "skills/documer/SKILL.md").read_text(encoding="utf-8")

RULES = """You make PowerPoint decks by writing Python. Answer with exactly one ```python code \
block holding a complete script. It is run in a folder that contains the data file, and you are \
shown its output. If it fails, answer with a complete corrected script. No internet, no other \
packages, no images. The job is done when a script runs without error and saves deck.pptx."""
ARMS = {
    "alone": "The python-pptx library is installed.",
    "documer": "The documer library is installed. Its instructions:\n\n" + SKILL.split("---", 2)[2],
}


def ask(options: argparse.Namespace, messages: list[dict], seed: int) -> dict:
    body = {
        "model": options.model,
        "messages": messages,
        "max_tokens": MAX_TOKENS + options.think,
        "seed": seed,
        "temperature": 0.3,
    }
    if not options.think:
        body["reasoning_effort"] = "none"
    request = urllib.request.Request(
        options.server + "/v1/chat/completions",
        json.dumps(body).encode(),
        {"Content-Type": "application/json"},
    )
    with urllib.request.urlopen(request, timeout=600) as reply:
        return json.load(reply)


def execute(options: argparse.Namespace, arm: str, work: Path, script: str) -> tuple[int, str]:
    (work / "script.py").write_text(script, encoding="utf-8")
    name = f"lfm-trial-{time.time_ns()}"
    command = [
        "docker", "run", "--rm", "--name", name, "--network", "none", "--memory", "1g",
        "--cpus", "2", "--pids-limit", "64", "--read-only", "--tmpfs", "/tmp", "--cap-drop", "ALL",
        "-v", f"{work.resolve()}:/work",
        "-v", f"{(options.libs / f'libs-{arm}').resolve()}:/libs:ro",
        "-e", "PYTHONPATH=/libs", "-e", "PYTHONDONTWRITEBYTECODE=1", "-w", "/work",
        "--entrypoint", "python3", options.image, "script.py",
    ]  # fmt: skip
    try:
        done = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=60)
    except subprocess.TimeoutExpired:
        subprocess.run(["docker", "kill", name], capture_output=True)
        return 1, "The script was stopped after 60 seconds."
    return done.returncode, (done.stdout + done.stderr).strip()


def trial(options: argparse.Namespace, brief: str, arm: str, seed: int) -> dict:
    work = options.output / f"{brief}-{arm}-{seed}"
    work.mkdir(parents=True)
    data = next(path for path in (HERE / "briefs" / brief).iterdir() if path.suffix == ".csv")
    shutil.copy(data, work)
    task = (HERE / "briefs" / brief / "brief.md").read_text(encoding="utf-8").strip()
    task += f"\n\n{data.name} contains:\n{data.read_text(encoding='utf-8')}"
    messages = [
        {"role": "system", "content": f"{RULES}\n\n{ARMS[arm]}"},
        {"role": "user", "content": task},
    ]
    result = {"brief": brief, "arm": arm, "seed": seed, "saved": False, "runs": 0}
    totals = {"prompt_tokens": 0, "completion_tokens": 0}
    began, log = time.time(), []
    for turn in range(MAX_RUNS):
        reply = ask(options, messages, seed + turn)
        message, usage = reply["choices"][0]["message"], reply["usage"]
        answer = message.get("content") or ""
        for key in totals:
            totals[key] += usage[key]
        blocks = re.findall(r"```(?:python|py)?\s*\n(.*?)(?:```|\Z)", answer, re.S)
        if blocks:
            code, output = execute(options, arm, work, max(blocks, key=len))
            shutil.copy(work / "script.py", work / f"script{turn + 1}.py")
        else:
            code, output = 1, "No ```python code block found in the answer."
        result["runs"] = turn + 1
        log.append({"answer": answer, "finish": reply["choices"][0]["finish_reason"],
                    "exit": code, "output": output})  # fmt: skip
        (work / "log.json").write_text(json.dumps(log, indent=1), encoding="utf-8")
        if code == 0 and (work / "deck.pptx").exists():
            result["saved"] = True
            break
        if code == 0:
            output += "\nThe script ran, but there is no deck.pptx."
        # The end of a traceback holds the reason. Only the latest attempt stays in the prompt.
        feedback = f"Exit code {code}. Output:\n{output[-1800:]}\n\nSend the corrected script."
        messages = [*messages[:2], {"role": "assistant", "content": answer},
                    {"role": "user", "content": feedback}]  # fmt: skip
    result |= totals | {"seconds": round(time.time() - began)}
    (work / "result.json").write_text(json.dumps(result), encoding="utf-8")
    print(json.dumps(result), flush=True)
    return result


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("output", type=Path)
    parser.add_argument("--libs", type=Path, required=True)
    parser.add_argument("--image", required=True, help="any image with Python 3.11+")
    parser.add_argument("--server", default="http://127.0.0.1:11436")
    parser.add_argument("--model", default="lfm3:1.7b-q4_k_m")
    parser.add_argument("--seeds", type=int, default=2)
    parser.add_argument("--briefs", default="")
    parser.add_argument("--think", type=int, default=0, help="extra tokens per answer to think")
    parser.add_argument("--arms", default=",".join(ARMS))
    options = parser.parse_args()
    briefs = options.briefs.split(",") if options.briefs else []
    briefs = briefs or sorted(path.name for path in (HERE / "briefs").iterdir())
    for seed in range(options.seeds):
        for brief in briefs:
            for arm in options.arms.split(","):
                if not (options.output / f"{brief}-{arm}-{seed * 100}").exists():
                    trial(options, brief, arm, seed * 100)


if __name__ == "__main__":
    main()
