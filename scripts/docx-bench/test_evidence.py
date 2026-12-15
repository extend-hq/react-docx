import base64
import io
import json
import unittest
import zipfile

from evidence import W, graphic, inspect_doc
from PIL import Image


class EvidenceTest(unittest.TestCase):
    def setUp(self):
        raw = io.BytesIO()
        png = io.BytesIO()
        Image.new("RGB", (80, 30), "teal").save(png, "PNG")
        with zipfile.ZipFile(raw, "w") as doc:
            doc.writestr("word/media/figure.png", png.getvalue())
            doc.writestr(
                "word/document.xml",
                f"""
            <w:document xmlns:w="{W[1:-1]}"><w:body>
              <w:p><w:r><w:t>New </w:t></w:r><w:r><w:t>value</w:t></w:r>
              <w:del w:author="Editor" w:date="2025-01-02T03:00:00Z"><w:r><w:delText>old value</w:delText></w:r></w:del>
              <w:r><w:footnoteReference w:id="12"/></w:r></w:p>
              <w:tbl><w:tblPr><w:tblDescription w:val="Old value"/></w:tblPr></w:tbl>
            </w:body></w:document>""",
            )
            doc.writestr(
                "word/settings.xml",
                f'<w:settings xmlns:w="{W[1:-1]}"><w:trackRevisions/></w:settings>',
            )
        self.data = raw.getvalue()

    def test_scope(self):
        result = inspect_doc(self.data, ["new value", "old value"])
        self.assertEqual(set(result["terms"]["old value"]), {"deleted", "attributes"})
        self.assertEqual(result["terms"]["new value"]["current"]["count"], 1)
        self.assertEqual(result["tracking"], "true")
        self.assertEqual(result["notes"], [["footnoteReference", "12"]])
        self.assertEqual(result["revisions"], {"del Editor 2025-01-02T03:00:00Z": 1})

    def test_chart_keeps_sparse_indices(self):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w") as doc:
            doc.writestr(
                "word/charts/chart1.xml",
                """
            <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:ser><c:val><c:numLit><c:pt idx="2"><c:v>0</c:v></c:pt>
              <c:pt idx="5"><c:v>11</c:v></c:pt></c:numLit></c:val></c:ser>
            </c:chartSpace>""",
            )
        raw = buf.getvalue()
        part = graphic(raw, {})["charts"][0]
        result = graphic(raw, {"part": part})
        self.assertEqual(
            json.loads(result["text"])[0]["val"], [["2", "0"], ["5", "11"]]
        )

    def test_graphic(self):
        parts = graphic(self.data, {})["media"]
        self.assertEqual(len(parts), 1)
        view = graphic(self.data, {"part": parts[0]})
        image = Image.open(io.BytesIO(base64.b64decode(view["inlineData"]["data"])))
        self.assertEqual(image.size, (80, 30))
        self.assertEqual(image.getpixel((0, 0)), (0, 128, 128))
        with self.assertRaises(ValueError):
            graphic(self.data, {"part": "word/settings.xml"})


if __name__ == "__main__":
    unittest.main()
