import csv
import os
from collections import Counter
from pathlib import Path
from statistics import mean

root = Path("output/docx-bench")
campaign = root / "campaigns" / os.environ["BENCH_RUN"]


def read_rows(path):
    with (path / "comparison.csv").open() as f:
        return {r["task_id"]: r for r in csv.DictReader(f)}


original = read_rows(root)
rerun = read_rows(campaign)
assert set(rerun) <= set(original)
assert set(rerun) == set((campaign / "tasks.txt").read_text().splitlines())
ids = [k for k, v in rerun.items() if v.get("passed")]
if not ids:
    raise SystemExit("No graded reruns")
lines = [
    "# Paired DocxBench results",
    "",
    f"{len(ids)} of {len(rerun)} selected tasks graded. Only matched tasks are included. Both attempts used Neon with high thinking and the same upstream gate and Hydrogen judge.",
    "",
]
if set(rerun) == {k for k, r in original.items() if r["passed"] == "0"}:
    lines += [
        "Selection was conditional on a failed first attempt. The recovery rate includes model variability. It cannot estimate a fresh 50-task pass rate.",
        "",
    ]
lines += [
    "| Run | Strict passes | Integrity | Mean rubric | Mean input |",
    "|---|---:|---:|---:|---:|",
]
for label, group in [("Original", original), ("Updated", rerun)]:
    a = [group[k] for k in ids]
    lines.append(
        f"| {label} | {sum(int(x['passed']) for x in a)}/{len(a)} | {sum(int(x['gate']) for x in a)}/{len(a)} | {mean(float(x['score']) for x in a):.1%} | {mean(int(x['tokens']) for x in a):,.0f} |"
    )
lines += [
    "",
    "| Mode | Tasks | Recovered | Regressed | Still failing |",
    "|---|---:|---:|---:|---:|",
]
for mode in sorted({rerun[k]["mode"] for k in ids}):
    outcomes = Counter(
        (original[k]["passed"], rerun[k]["passed"])
        for k in ids
        if rerun[k]["mode"] == mode
    )
    lines.append(
        f"| {mode} | {outcomes.total()} | {outcomes['0', '1']} | {outcomes['1', '0']} | {outcomes['0', '0']} |"
    )
lines += [
    "",
    "## Per-task results",
    "",
    "| Task | Original | Updated | Change in rubric |",
    "|---|---:|---:|---:|",
]
for k in ids:
    before, after = original[k], rerun[k]
    lines.append(
        f"| [{k}](runs/{k}/eval.json) | {before['passed']} | {after['passed']} | {100 * (float(after['score']) - float(before['score'])):+.1f} pp |"
    )
(campaign / "paired.md").write_text("\n".join(lines) + "\n")
print("\n".join(lines[:18]))
