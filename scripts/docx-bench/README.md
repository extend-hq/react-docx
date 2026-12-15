# DocxBench

Run from the repository root after building the React DOCX SDK. The runner uses Node 24, Python 3.12, uv, Git, AnyParse, LibreOffice and Poppler. Provide GEMINI_API_KEY through the environment or set BENCH_ENV to a dotenv path. Model calls and judge calls incur charges.

```sh
bash scripts/docx-bench/setup.sh
python3 scripts/docx-bench/batch.py
python3 scripts/docx-bench/grade.py
python3 scripts/docx-bench/roundtrip.py
python3 scripts/docx-bench/report.py
```

The sample uses approximately proportional quotas by track and mode, then orders IDs by seeded SHA-256. Selection ignores results. The pinned [upstream distribution](https://github.com/vespperhq/docx-bench/tree/31a2612fe7d41a8736fc3af9e9cf530b240cacbc) provides tasks, the verifier and published verdicts. See its [attribution notice](https://github.com/vespperhq/docx-bench/blob/31a2612fe7d41a8736fc3af9e9cf530b240cacbc/NOTICE).

The agent receives only the instruction, filenames and tools. AnyParse supplies original document and spreadsheet text. Plain text sources are read directly. The model can search, run isolated QuickJS expressions over parsed material, switch documents, call the SDK, save Word outputs and write Markdown answers. For creation, the model can start with a blank python-docx document or open a supplied template. The SDK handles edits and serialization. This is a dedicated model loop with direct edits, not the playground proposal UI. No unrestricted shell or fallback OOXML editor is available.

WORKERS controls concurrent tasks. The batch caps each at 30 minutes and 100 model turns. Existing run directories are skipped. Preserve previous runs separately before repeating. Logs under output/docx-bench/runs include tool arguments and excerpts. Keep them local. Grading can run alongside the batch and waits for every task to finish. Re-running grading retries missing reports and judge errors. Inspect agent.log, exit and events.jsonl before interpreting scores. A missing output counts as a failure.

The local verifier uses the upstream integrity gate and Hydrogen at low effort. The report reconstructs comparable single-judge outcomes from published per-criterion votes and includes full-panel pass counts separately. An integrity failure always blocks a strict pass. Mean rubric scores average per-task fractions before gating. Published timings and token counts reflect a different environment and tool set.

## Offline checks

After a run, use `output/docx-bench/venv/bin/python scripts/docx-bench/replay.py` to reapply the original direct SDK operations from the failed traces and run the local integrity gate. This replays explicit saves and Markdown answers. It does not call a model, infer new timestamps, generate missing saves, or judge the quality of answers. The separate roundtrip check validates XML before and after a no-edit export of each source DOCX.

For an independent campaign, set BENCH_RUN and place the selected IDs in `output/docx-bench/campaigns/$BENCH_RUN/tasks.txt`. The batch, grading and reporting commands use the campaign directory. After reporting, compare matched results with `python3 scripts/docx-bench/compare.py`. Grading skips interrupted processes. The adapter can checkpoint further edits after the first explicit save, inspect package XML and set Word's future change tracking preference on explicit tool request. Content edits use SDK operations, including batches generated in QuickJS.

## Source and export checks

Use `view_source` to list embedded media and chart parts, inspect a raster image, read cached chart points by index or render a single page. Compare cached data with the visible labels. LibreOffice pagination can differ from Word. The runner sends selected pixels to the model when called during a live run.

Use `verify_document` to search the active export across runs, deleted text, attributes and other package text. Each sample includes its part. Counts include alternative representations and are diagnostic. Review the scope before editing. Use `docx_find` to locate matching table and image properties separately from visible text. Only edit properties within the requested scope.

Run `output/docx-bench/venv/bin/python scripts/docx-bench/test_evidence.py` locally to test these readers without provider calls.
