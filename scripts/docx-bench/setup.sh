#!/usr/bin/env bash
set -euo pipefail
root=output/docx-bench
rev=31a2612fe7d41a8736fc3af9e9cf530b240cacbc
for program in node uv soffice anyparse pdfinfo pdftoppm git; do command -v "$program"; done
test -f packages/react-viewer/dist/agent.js
mkdir -p "$root"
if [[ ! -d "$root/upstream/.git" ]]; then
  git clone --filter=blob:none --no-checkout https://github.com/vespperhq/docx-bench "$root/upstream"
  git -C "$root/upstream" update-ref HEAD "$rev"
fi
git -C "$root/upstream" checkout "$rev" -- results/per_task_results.csv results/per_task_verdicts.jsonl.gz
python3 scripts/docx-bench/sample.py
if [[ ! -x "$root/venv/bin/python" ]]; then uv venv --python 3.12 "$root/venv"; fi
uv pip install --python "$root/venv/bin/python" pillow==13.0.0 python-docx==1.2.0 lxml==5.3.2 httpx==0.28.1 quickjs==1.19.4 defusedxml==0.7.1 pypandoc_binary==1.17
ln -sf ../lib/python3.12/site-packages/pypandoc/files/pandoc "$root/venv/bin/pandoc"
"$root/venv/bin/python" -c "import docx; d=docx.Document(); d.add_paragraph(); d.save('output/docx-bench/blank.docx')"
