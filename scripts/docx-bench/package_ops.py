import io
import sys
import zipfile

from lxml import etree as xml

word = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
parser = xml.XMLParser(resolve_entities=False, no_network=True)
data = io.BytesIO(sys.stdin.buffer.read())
with zipfile.ZipFile(data) as source:
    if sys.argv[1] == "inspect":
        name = sys.argv[2]
        if not name:
            print("\n".join(source.namelist()))
        elif name.endswith((".xml", ".rels")):
            print(source.read(name).decode("utf-8"))
        else:
            raise ValueError("Choose an XML part")
    else:
        tracking = sys.argv[1]
        settings = "word/settings.xml"
        if tracking != "keep" and settings not in source.namelist():
            raise ValueError("No standard Word settings part")
        for name in source.namelist():
            if name.endswith((".xml", ".rels")):
                xml.fromstring(source.read(name), parser)
        if tracking == "keep":
            sys.stdout.buffer.write(data.getvalue())
        else:
            root = xml.fromstring(source.read(settings), parser)
            if root.tag != word + "settings":
                raise ValueError("Invalid settings")
            node = root.find(word + "trackRevisions")
            if node is None:
                node = xml.Element(word + "trackRevisions")
                before = {
                    "doNotTrackMoves",
                    "doNotTrackFormatting",
                    "documentProtection",
                    "defaultTabStop",
                    "compat",
                    "rsids",
                    "themeFontLang",
                    "clrSchemeMapping",
                    "shapeDefaults",
                    "decimalSymbol",
                    "listSeparator",
                }
                index = next(
                    (
                        i
                        for i, child in enumerate(root)
                        if isinstance(child.tag, str)
                        and xml.QName(child).localname in before
                    ),
                    len(root),
                )
                root.insert(index, node)
            node.set(word + "val", tracking)
            result = io.BytesIO()
            with zipfile.ZipFile(result, "w") as dest:
                for item in source.infolist():
                    value = (
                        xml.tostring(root, encoding="UTF-8", xml_declaration=True)
                        if item.filename == settings
                        else source.read(item)
                    )
                    dest.writestr(item, value)
            sys.stdout.buffer.write(result.getvalue())
