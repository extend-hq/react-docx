import os
import subprocess
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

root = Path("output/docx-bench")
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


def worker(task):
    run = campaign / "runs" / task
    if run.exists():
        return
    if not (root / "upstream/tasks" / task / "tests/task_meta.json").exists():
        raise FileNotFoundError(task)
    try:
        run.mkdir(parents=True)
    except FileExistsError:
        return
    with (run / "agent.log").open("w") as log:
        try:
            code = subprocess.call(
                ["node", "scripts/docx-bench/run.mjs", task],
                stdout=log,
                stderr=log,
                timeout=1800,
            )
        except subprocess.TimeoutExpired:
            code = 124
    (run / "exit").write_text(str(code))
    print(task, code, flush=True)


with ThreadPoolExecutor(int(os.environ.get("WORKERS", "10"))) as pool:
    list(pool.map(worker, ids))
