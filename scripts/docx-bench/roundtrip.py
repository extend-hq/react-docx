import csv
import io
import subprocess
import zipfile
from pathlib import Path
from xml.etree import ElementTree

root = Path("output/docx-bench")
script = """
import {openDocxAgentDocument} from './packages/react-viewer/dist/agent.js'
import fs from 'node:fs'
const store=await openDocxAgentDocument(fs.readFileSync(process.argv[1]))
process.stdout.write(new Uint8Array(await store.getDocxBytes()))
"""


def check(data):
    errors = []
    with zipfile.ZipFile(data) as archive:
        for name in archive.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            try:
                ElementTree.fromstring(archive.read(name))
            except ElementTree.ParseError as e:
                errors.append(f"{name} {e}")
    return "; ".join(errors)


with (root / "roundtrip.csv").open("w") as out:
    writer = csv.writer(out)
    writer.writerow(["task", "source", "input_errors", "roundtrip_errors"])
    for task in Path("scripts/docx-bench/tasks.txt").read_text().splitlines():
        for src in sorted(
            (root / "upstream/tasks" / task / "environment/files").glob(
                "*.[dD][oO][cC][xX]"
            )
        ):
            before = check(src)
            try:
                after = check(
                    io.BytesIO(
                        subprocess.check_output(
                            ["node", "--input-type=module", "-e", script, src],
                            timeout=90,
                        )
                    )
                )
            except (subprocess.SubprocessError, zipfile.BadZipFile) as e:
                after = str(e)
            writer.writerow([task, src.name, before, after])
            out.flush()
