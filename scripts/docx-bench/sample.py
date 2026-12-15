import collections
import csv
import hashlib
import pathlib
import subprocess

root = pathlib.Path("output/docx-bench/upstream").resolve()
assert (
    subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=root).decode().strip()
    == "31a2612fe7d41a8736fc3af9e9cf530b240cacbc"
)
groups = collections.defaultdict(set)
for row in csv.DictReader((root / "results/per_task_results.csv").open()):
    groups[row["track"], row["mode"]].add(row["task_id"])
counts = [3, 3, 3, 5, 3, 4, 6, 2, 3, 3, 4, 7, 4]
selected = []
for key, n in zip(sorted(groups), counts, strict=True):
    selected.extend(
        sorted(
            groups[key],
            key=lambda x: hashlib.sha256(("docxbench-v1:" + x).encode()).digest(),
        )[:n]
    )
assert len(set(selected)) == 50
pathlib.Path("scripts/docx-bench/tasks.txt").write_text("\n".join(selected) + "\n")
subprocess.run(
    ["git", "checkout", "HEAD", "--", *["tasks/" + x for x in selected]],
    cwd=root,
    check=True,
)
