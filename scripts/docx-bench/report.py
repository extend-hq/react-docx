import collections
import csv
import gzip
import json
import os
from pathlib import Path
from statistics import mean, median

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
judge = "gemini:gemini-4-hydrogen:low"
models = collections.defaultdict(dict)
for line in gzip.decompress(
    (root / "upstream/results/per_task_verdicts.jsonl.gz").read_bytes()
).splitlines():
    v = json.loads(line)
    if v["task_id"] not in ids:
        continue
    votes = [r["per_judge"][judge] == "PASS" for r in v["rubrics"]]
    assert len(votes) == v["rubrics_total"] > 0
    models[v["model"]][v["task_id"]] = {
        "gate": int(v["r_det_pass"]),
        "passed": int(v["r_det_pass"] and all(votes)),
        "score": mean(votes),
        "panel": int(v["r_det_pass"] and v["rubrics_passed"] == len(votes)),
        "tokens": v["input_tokens"],
        "seconds": v["latency_sec"],
        "cost": v["cost_usd"],
    }
for model in models:
    assert set(models[model]) == set(ids)
ours = models["React DOCX"]
rows = []
for id in ids:
    run = campaign / "runs" / id
    meta = json.loads(
        (root / "upstream/tasks" / id / "tests/task_meta.json").read_text()
    )
    row = dict(**meta)
    for name, data in list(models.items())[:-1]:
        row[name] = data[id]["passed"]
        row[name + " rubric"] = round(data[id]["score"], 5)
    rows.append(row)
    if not (run / "eval.json").exists():
        continue
    result = json.loads((run / "eval.json").read_text())
    assert result["judges"] == [judge]
    s = result["summary"]
    if s["rubric_errors"] and s["r_det"]:
        print("judge errors", id, s["rubric_errors"])
        continue
    events = [json.loads(l) for l in (run / "events.jsonl").read_text().splitlines()]
    usages = [e["usage"] for e in events if e.get("usage")]
    tokens = sum(u["promptTokenCount"] for u in usages)
    cached = sum(u.get("cachedContentTokenCount", 0) for u in usages)
    output = sum(u["totalTokenCount"] - u["promptTokenCount"] for u in usages)
    cost = (3 * (tokens - cached) + 0.15 * cached + 15 * output) / 1e6
    timed_out = (run / "exit").exists() and (run / "exit").read_text().strip() == "124"
    ours[id] = {
        "gate": int(s["r_det"]),
        "passed": int(s["all_green"]),
        "score": s["rubrics_passed"] / s["rubrics_total"],
        "tokens": tokens,
        "seconds": 1800 if timed_out else events[-1]["sec"],
        "timed_out": timed_out,
        "request_timeouts": sum("TimeoutError" in e.get("error", "") for e in events),
        "cost": cost,
    }
    row.update(
        ours[id],
        cached=cached,
        output_tokens=output,
        turns=len(usages),
        ungradable=s["rubric_errors"],
        judge_cost=result["judge_cost_usd"],
        gate_failure=result["integrity_gate"].get("failure_excerpt", ""),
        failed=" ".join(
            str(r["id"]) for r in result["rubrics"] if r["verdict"] != "PASS"
        ),
    )
with (campaign / "comparison.csv").open("w") as f:
    w = csv.DictWriter(f, fieldnames=list(dict.fromkeys(k for r in rows for k in r)))
    w.writeheader()
    w.writerows(rows)
lines = [
    "# DocxBench · React DOCX and AnyParse",
    "",
    f"{len(ours)} of {len(ids)} graded. Hydrogen at low effort judged each criterion. Baselines use the same judge’s published votes. Pass requires the integrity gate and every criterion. Rubric is the mean fraction of criteria satisfied per task before gating.",
    "",
    "| Harness | Tasks | Passed | Panel passes | Integrity | Rubric | Mean input | Median min | Mean USD |",
    "|---|---:|---:|---:|---:|---:|---:|---:|---:|",
]
for model, group in models.items():
    if not group:
        continue
    a = list(group.values())
    panel = sum(r["panel"] for r in a) if group is not ours else "—"
    lines.append(
        f"| {model} | {len(a)} | {sum(r['passed'] for r in a)} | {panel} | {sum(r['gate'] for r in a)} | {mean(r['score'] for r in a):.1%} | {mean(r['tokens'] for r in a):,.0f} | {median(r['seconds'] for r in a) / 60:.2f} | {mean(r['cost'] for r in a):.2f} |"
    )
lines += [
    "",
    "| Mode | Graded | React DOCX | Published Neon (Hydrogen) |",
    "|---|---:|---:|---:|",
]
for mode in sorted({r["mode"] for r in rows}):
    group = [r for r in rows if r["mode"] == mode and r["task_id"] in ours]
    lines.append(
        f"| {mode} | {len(group)} | {sum(r['passed'] for r in group)} | {sum(r['google/gemini-4-neon'] for r in group)} |"
    )
lines += [
    "",
    "Our runner uses Gemini 4 Neon with high thinking, React DOCX SDK tools, AnyParse, raw text reads, isolated JS calculations and explicit output saves. The published runs used pi in Harbor. Local macOS verification uses the upstream gate with LibreOffice and Pandoc. Costs use flat benchmark rates for reported agent usage, excluding grading, long-context premiums and unreported retries. Timing uses the last logged event or 30 minutes for tasks that hit the time limit.",
    "",
    "[Published results](https://github.com/vespperhq/docx-bench/tree/31a2612fe7d41a8736fc3af9e9cf530b240cacbc/results)",
]
graded = [r for r in rows if r["task_id"] in ours]
if graded:
    wins = sum(r["passed"] and not r["google/gemini-4-neon"] for r in graded)
    losses = sum(not r["passed"] and r["google/gemini-4-neon"] for r in graded)
    lines += [
        "",
        "## Paired outcomes",
        "",
        f"React DOCX alone passed {wins} tasks and the Neon baseline alone passed {losses}. Both passed {sum(r['passed'] for r in graded) - wins}. Both failed {len(graded) - sum(r['passed'] for r in graded) - losses}.",
        "",
        f"Estimated agent cost was ${sum(r['cost'] for r in graded):.2f} plus ${sum(r['judge_cost'] for r in graded):.2f} for grading. Unreadable outputs count as zero for affected criteria.",
        "",
        "## Failure review",
        "",
        "The separate no-edit roundtrip check covers all input DOCX files, including reference material.",
        "",
        "| Task | First failed check or criterion | Missed criteria |",
        "|---|---|---:|",
    ]
    for r in graded:
        if r["passed"]:
            continue
        task = r["task_id"]
        details = json.loads((campaign / "runs" / task / "eval.json").read_text())
        reason = (
            r["gate_failure"].splitlines()[0]
            if r["gate_failure"]
            else next(
                c["reasoning"] for c in details["rubrics"] if c["verdict"] != "PASS"
            )
        )
        reason = reason.replace("|", "/").replace("\n", " ")
        lines.append(
            f"| [{task}](runs/{task}/eval.json) | {reason} | {len(r['failed'].split())} |"
        )
(campaign / "report.md").write_text("\n".join(lines) + "\n")
print("\n".join(lines[4:19]))
