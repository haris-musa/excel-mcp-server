"""Decode Excel's typed modern errors from its OOXML value metadata."""

import posixpath
from xml.etree.ElementTree import fromstring, iterparse
from zipfile import ZipFile

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CODES = {
    8: "#SPILL!",
    9: "#CONNECT!",
    10: "#BLOCKED!",
    11: "#UNKNOWN!",
    12: "#FIELD!",
    13: "#CALC!",
    14: "#BUSY!",
}


def read(archive: ZipFile, worksheet: str) -> dict[str, str]:
    values_part = "xl/richData/rdrichvalue.xml"
    if values_part not in archive.namelist():
        return {}
    rels = fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    metadata_part = next(
        (
            posixpath.normpath(
                rel.attrib["Target"].lstrip("/")
                if rel.attrib["Target"].startswith("/")
                else "xl/" + rel.attrib["Target"]
            )
            for rel in rels
            if rel.get("Type", "").endswith("/sheetMetadata")
        ),
        None,
    )
    if metadata_part is None:
        return {}
    metadata = fromstring(archive.read(metadata_part))
    types = metadata.find("{*}metadataTypes")
    rich = metadata.find("{*}futureMetadata[@name='XLRICHVALUE']")
    bindings = metadata.find("{*}valueMetadata")
    if types is None or rich is None or bindings is None:
        return {}

    structures = fromstring(archive.read("xl/richData/rdrichvaluestructure.xml"))
    values = fromstring(archive.read(values_part))
    codes = {}
    for i, binding in enumerate(bindings, 1):
        for record in binding.findall("{*}rc"):
            try:
                if types[int(record.attrib["t"]) - 1].get("name") != "XLRICHVALUE":
                    continue
                location = rich[int(record.attrib["v"])].find(".//{*}rvb")
                if location is None:
                    continue
                value = values[int(location.attrib["i"])]
                structure = structures[int(value.attrib["s"])]
                if structure.get("t") != "_error":
                    continue
                key = next(j for j, k in enumerate(structure) if k.get("n") == "errorType")
                error = _CODES.get(int(value[key].text or "0"))
                if error:
                    codes[str(i)] = error
            except (IndexError, KeyError, StopIteration, ValueError):
                continue

    errors = {}
    with archive.open(worksheet) as member:
        for _, cell in iterparse(member, events=("end",)):
            if cell.tag == f"{{{_MAIN}}}c":
                error = codes.get(cell.get("vm", ""))
                if error and (address := cell.get("r")):
                    errors[address] = error
            cell.clear()
    return errors
