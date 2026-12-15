import base64
import io
import json
import subprocess
import sys
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory

from lxml import etree as xml
from PIL import Image, ImageOps

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
parser = xml.XMLParser(resolve_entities=False, no_network=True)


def inspect_doc(data, terms):
    if (
        not isinstance(terms, list)
        or len(terms) > 30
        or not all(isinstance(t, str) and t.strip() for t in terms)
    ):
        raise ValueError("Supply up to 30 nonempty search strings")
    result = {
        "terms": {t: {} for t in terms},
        "revisions": {},
        "notes": [],
        "images": [],
        "tables": [],
        "comments": [],
    }

    def record(scope, value, location):
        text = " ".join(value.split())
        lower = text.lower()
        for term, scopes in result["terms"].items():
            needle = " ".join(term.split()).lower()
            i = lower.find(needle)
            if i < 0:
                continue
            item = scopes.setdefault(scope, {"count": 0, "samples": []})
            item["count"] += lower.count(needle)
            if len(item["samples"]) < 3:
                item["samples"].append(
                    [location, text[max(0, i - 60) : i + len(needle) + 60]]
                )

    with zipfile.ZipFile(io.BytesIO(data)) as doc:
        for name in doc.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            root = xml.fromstring(doc.read(name), parser)
            for el in root.iter():
                if not isinstance(el.tag, str):
                    continue
                tag = xml.QName(el).localname
                if el.tag in (W + "ins", W + "del", W + "moveFrom", W + "moveTo"):
                    key = " ".join(
                        [tag, el.get(W + "author", ""), el.get(W + "date", "")]
                    )
                    result["revisions"][key] = result["revisions"].get(key, 0) + 1
                if el.tag == W + "comment":
                    result["comments"].append(
                        [el.get(W + k) for k in ("id", "author", "date")]
                    )
                if el.tag in (W + "footnoteReference", W + "endnoteReference"):
                    result["notes"].append([tag, el.get(W + "id")])
                if el.tag in (W + "tblCaption", W + "tblDescription"):
                    result["tables"].append([name, tag, el.get(W + "val", "")[:200]])
                if tag == "docPr":
                    result["images"].append(
                        [name, el.get("id"), el.get("descr", "")[:180]]
                    )
                if el.tag == W + "trackRevisions":
                    result["tracking"] = el.get(W + "val", "true")
                if not terms:
                    continue
                for key, value in el.attrib.items():
                    record(
                        "attributes",
                        value,
                        name + " " + tag + "@" + xml.QName(key).localname,
                    )
                if (
                    el.tag not in (W + "t", W + "delText")
                    and el.text
                    and el.text.strip()
                ):
                    record("other", el.text, name + " " + tag)
            for index, p in enumerate(root.iter(W + "p"), 1):
                groups = {"current": [], "deleted": []}
                for t in p.iter(W + "t", W + "delText", W + "tab", W + "br"):
                    if next(t.iterancestors(W + "p")) is not p:
                        continue
                    deleted = t.tag == W + "delText" or any(
                        a.tag in (W + "del", W + "moveFrom") for a in t.iterancestors()
                    )
                    groups["deleted" if deleted else "current"].append(
                        " " if t.tag in (W + "tab", W + "br") else t.text or ""
                    )
                for scope, values in groups.items():
                    if values:
                        record(scope, "".join(values), name + " p" + str(index))
    return result


def chart_data(data, offset):
    c = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    root = xml.fromstring(data, parser)
    series = []
    for item in root.iter(c + "ser"):
        values = {}
        for key in ("tx", "cat", "val", "xVal", "yVal", "bubbleSize"):
            node = item.find(c + key)
            if node is None:
                continue
            points = [
                [pt.get("idx"), pt.findtext(c + "v")] for pt in node.iter(c + "pt")
            ]
            values[key] = points or node.findtext(c + "v")
        series.append(values)
    raw = json.dumps(series, ensure_ascii=False)
    return {"cachedSeriesLength": len(raw), "text": raw[offset : offset + 12000]}


def graphic(data, options):
    page = options.get("page")
    part = options.get("part")
    if page is not None:
        if not isinstance(page, int) or page < 1:
            raise ValueError("Use a positive page number")
        with TemporaryDirectory() as tmp:
            directory = Path(tmp)
            pdf = directory / "source.pdf"
            if data.startswith(b"%PDF"):
                pdf.write_bytes(data)
            else:
                document = directory / "source.docx"
                document.write_bytes(data)
                subprocess.run(
                    [
                        "soffice",
                        "-env:UserInstallation=" + (directory / "profile").as_uri(),
                        "--headless",
                        "--convert-to",
                        "pdf",
                        "--outdir",
                        tmp,
                        str(document),
                    ],
                    stdout=subprocess.DEVNULL,
                    timeout=75,
                    check=True,
                )
            subprocess.run(
                [
                    "pdftoppm",
                    "-singlefile",
                    "-png",
                    "-scale-to",
                    "2000",
                    "-f",
                    str(page),
                    "-l",
                    str(page),
                    str(pdf),
                    str(directory / "page"),
                ],
                check=True,
                timeout=30,
            )
            data = (directory / "page.png").read_bytes()
    elif zipfile.is_zipfile(io.BytesIO(data)):
        with zipfile.ZipFile(io.BytesIO(data)) as doc:
            media = [
                m for m in doc.namelist() if "/media/" in m and not m.endswith("/")
            ]
            charts = [
                n for n in doc.namelist() if "/charts/chart" in n and n.endswith(".xml")
            ]
            if not part:
                return {"media": media, "charts": charts}
            if part not in media + charts or doc.getinfo(part).file_size > 40000000:
                raise ValueError("Select a listed media or chart part")
            if part in charts:
                return chart_data(doc.read(part), options.get("offset", 0))
            if part.lower().endswith((".emf", ".wmf", ".svg")):
                raise ValueError("Render the containing page for vector graphics")
            data = doc.read(part)
    with Image.open(
        io.BytesIO(data), formats=["PNG", "JPEG", "TIFF", "BMP", "GIF", "WEBP"]
    ) as original:
        if original.width * original.height > 50000000:
            raise ValueError("Image too large")
        image = ImageOps.exif_transpose(original)
        image.thumbnail((2000, 2000))
        if image.mode not in ("RGB", "RGBA", "L"):
            image = image.convert("RGBA")
        buf = io.BytesIO()
        image.save(buf, format="PNG")
        return {
            "width": image.width,
            "height": image.height,
            "inlineData": {
                "mimeType": "image/png",
                "data": base64.b64encode(buf.getvalue()).decode(),
            },
        }


if __name__ == "__main__":
    args = json.loads(sys.argv[2])
    data = sys.stdin.buffer.read()
    result = (
        graphic(data, args)
        if sys.argv[1] == "view"
        else inspect_doc(data, args.get("terms", []))
    )
    print(json.dumps(result, ensure_ascii=False))
