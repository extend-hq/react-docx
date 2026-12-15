import csv
import json
import subprocess
import sys
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

root = Path("output/docx-bench").resolve()


def gate(task):
    out = root / "replay" / task
    out.mkdir(parents=True, exist_ok=True)
    with (out / "replay.log").open("w") as log:
        subprocess.run(
            ["node", "scripts/docx-bench/replay.mjs", task], stdout=log, check=True
        )
    subprocess.run([sys.executable, __file__, task], check=True)
    data = json.loads((out / "gate.json").read_text())
    print(task, data["r_det"], data["failure_excerpt"][:125], flush=True)


if len(sys.argv) == 1:
    with (root / "comparison.csv").open() as f:
        tasks = [r["task_id"] for r in csv.DictReader(f) if r["passed"] == "0"]
    with ThreadPoolExecutor(3) as pool:
        list(pool.map(gate, tasks))
else:
    t = root / "upstream/tasks" / sys.argv[1]
    out = root / "replay" / sys.argv[1]
    tests = t / "tests"
    sys.path.insert(0, str(tests / "harness"))
    from evaluate_task import (
        build_input_map,
        collect_expected_deliverables,
        evaluate_integrity_gate,
    )

    mode = json.loads((tests / "task_meta.json").read_text())["mode"]
    rubrics = json.loads((tests / "rubrics.json").read_text())
    if isinstance(rubrics, dict):
        rubrics = rubrics["rubrics"]
    outputs = out / "output"
    data = evaluate_integrity_gate(
        task_dir=tests,
        outputs_dir=outputs,
        expected_deliverables=collect_expected_deliverables(rubrics, mode),
        task_mode=mode,
        input_map=build_input_map(tests, t / "environment/files", outputs)
        if mode != "create"
        else {},
        check_libreoffice=True,
    )
    (out / "gate.json").write_text(json.dumps(data, indent=2))
