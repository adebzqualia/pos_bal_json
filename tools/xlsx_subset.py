"""Development utility: keep a single sheet without recalculating or rewriting cells.

Uses only ZIP/XML operations. The selected worksheet, shared strings, styles and
its dependent assets retain their original bytes. Defined names and calculation
chains are removed so no supporting worksheet remains accessible.
"""
from __future__ import annotations

import argparse
from pathlib import Path, PurePosixPath
import posixpath
import xml.etree.ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOCREL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKGREL = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"


def _target(part: str, target: str) -> str:
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target)).lstrip("/")


def _rels_path(part: str) -> str:
    p = PurePosixPath(part)
    return str(p.parent / "_rels" / (p.name + ".rels"))


def _xml(element: ET.Element) -> bytes:
    return ET.tostring(element, encoding="utf-8", xml_declaration=True)


def extract_single_sheet(source: str | Path, destination: str | Path,
                         sheet_name: str = "Base") -> dict:
    source, destination = Path(source), Path(destination)
    if source.resolve() == destination.resolve():
        raise ValueError("The subset destination must differ from the reference workbook.")
    with ZipFile(source) as zin:
        workbook = ET.fromstring(zin.read("xl/workbook.xml"))
        sheets = workbook.find(f"{{{MAIN}}}sheets")
        if sheets is None:
            raise ValueError("Workbook has no sheets.")
        selected = [s for s in sheets if s.get("name") == sheet_name]
        if len(selected) != 1:
            raise ValueError(f"Expected exactly one sheet named {sheet_name!r}.")
        selected_id = selected[0].get(f"{{{DOCREL}}}id")
        original_names = [s.get("name") for s in sheets]
        rels = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        retained_rels = ET.Element(f"{{{PKGREL}}}Relationships")
        allowed_types = {"styles", "sharedStrings", "theme"}
        for rel in rels:
            kind = rel.get("Type", "").rsplit("/", 1)[-1]
            if kind in allowed_types or (kind == "worksheet" and rel.get("Id") == selected_id):
                retained_rels.append(rel)
        clean_workbook = ET.Element(f"{{{MAIN}}}workbook")
        properties = workbook.find(f"{{{MAIN}}}workbookPr")
        if properties is not None:
            clean_workbook.append(properties)
        clean_sheets = ET.SubElement(clean_workbook, f"{{{MAIN}}}sheets")
        clean_sheets.append(selected[0])
        root_rels = ET.Element(f"{{{PKGREL}}}Relationships")
        ET.SubElement(root_rels, f"{{{PKGREL}}}Relationship", {
            "Id": "rId1", "Type": DOCREL + "/officeDocument", "Target": "xl/workbook.xml"})
        replacements = {
            "xl/workbook.xml": _xml(clean_workbook),
            "xl/_rels/workbook.xml.rels": _xml(retained_rels),
            "_rels/.rels": _xml(root_rels),
        }
        keep = set(replacements)
        queue = [_target("xl/workbook.xml", rel.attrib["Target"]) for rel in retained_rels]
        names = set(zin.namelist())
        while queue:
            part = queue.pop()
            if part in keep:
                continue
            if part not in names:
                raise ValueError(f"Missing worksheet dependency: {part}")
            keep.add(part)
            relpath = _rels_path(part)
            if relpath in names:
                keep.add(relpath)
                for rel in ET.fromstring(zin.read(relpath)):
                    if rel.get("TargetMode") != "External":
                        queue.append(_target(part, rel.attrib["Target"]))
        content_types = ET.fromstring(zin.read("[Content_Types].xml"))
        for item in list(content_types):
            if item.tag == f"{{{CT}}}Override" and item.get("PartName", "").lstrip("/") not in keep:
                content_types.remove(item)
        replacements["[Content_Types].xml"] = _xml(content_types)
        keep.add("[Content_Types].xml")
        destination.parent.mkdir(parents=True, exist_ok=True)
        with ZipFile(destination, "w", ZIP_DEFLATED) as zout:
            for part in sorted(keep):
                zout.writestr(part, replacements.get(part) if part in replacements else zin.read(part))
    return {"source": source.name, "destination": str(destination),
            "sheet_names": [sheet_name], "removed_sheets": [n for n in original_names if n != sheet_name],
            "worksheet_bytes_preserved": True, "defined_names_removed": True,
            "bytes": destination.stat().st_size}


if __name__ == "__main__":
    import json
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("destination", type=Path)
    parser.add_argument("--sheet", default="Base")
    args = parser.parse_args()
    print(json.dumps(extract_single_sheet(args.source, args.destination, args.sheet), indent=2))
