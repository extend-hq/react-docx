import json
import os
import subprocess
import time
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

root = Path("output/docx-bench").resolve()
campaign = (
    root / "campaigns" / os.environ["BENCH_RUN"]
    if os.environ.get("BENCH_RUN")
    else root
)
ids = (
    (
        campaign / "tasks.txt"
        if campaign != root
        else Path("scripts/docx-bench/tasks.txt")
    )
    .read_text()
    .splitlines()
)
env = dict(os.environ, PATH=str(root / "venv/bin") + ":" + os.environ["PATH"])
if not env.get("GEMINI_API_KEY"):
    env["GEMINI_API_KEY"] = subprocess.check_output(
        [
            "node",
            "-e",
            "process.stdout.write(require('node:util').parseEnv(require('fs').readFileSync(process.env.BENCH_ENV,'utf8')).GEMINI_API_KEY)",
        ],
        text=True,
    )


def grade(task):
    run = campaign / "runs" / task
    t = root / "upstream/tasks" / task
    if (run / "exit").exists() and int((run / "exit").read_text()) < 0:
        return
    report = run / "eval.json"
    if report.exists():
        summary = json.loads(report.read_text())["summary"]
        if not summary["rubric_errors"] or not summary["r_det"]:
            return
    with (run / "grade.log").open("w") as log:
        subprocess.run(
            [
                root / "venv/bin/python",
                t / "tests/harness/evaluate_task.py",
                "--task-dir",
                t / "tests",
                "--env-dir",
                t / "environment/files",
                "--outputs-dir",
                run / "output",
                "--rubrics-path",
                t / "tests/rubrics.json",
                "--out-report",
                report,
                "--out-reward",
                run / "reward.json",
                "--judges",
                "gemini:gemini-4-hydrogen:low",
            ],
            check=True,
            env=env,
            stdout=log,
            stderr=log,
            timeout=900,
        )
    print(task, (run / "grade.log").read_text()[-250:], flush=True)


with ThreadPoolExecutor(4) as pool:
    jobs = {}
    while len(jobs) < len(ids):
        for task in ids:
            run = campaign / "runs" / task
            if task not in jobs and (
                (run / "exit").exists() or (run / "done").exists()
            ):
                jobs[task] = pool.submit(grade, task)
        time.sleep(5)
    for job in jobs.values():
        job.result()
