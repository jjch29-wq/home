"""Preserve Excel's legacy print header/footer pictures when saving with openpyxl."""
from pathlib import Path
import os
import posixpath
import re
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile


_SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_OFFICE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
_DRAWING_REF = f"{{{_SHEET_NS}}}legacyDrawingHF"
_REL_ID = f"{{{_OFFICE_REL}}}id"
_RELATIONSHIP = f"{{{_PACKAGE_REL}}}Relationship"


def _rels_path(part):
    parent, name = posixpath.split(part)
    return posixpath.join(parent, "_rels", f"{name}.rels")


def _target_part(part, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _xml(root):
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def restore_footer_graphics(template_path, output_path, *, sheet_sources=None):
    """Copy native print graphics and their relationships from the template."""
    output_path = Path(output_path)
    changed = {}
    with ZipFile(template_path) as source, ZipFile(output_path) as output:
        source_parts = set(source.namelist())
        output_parts = set(output.namelist())
        for sheet_part in sorted(output_parts):
            match = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", sheet_part)
            if not match:
                continue
            index = match.group(1)
            source_index = sheet_sources.get(int(index)) if sheet_sources is not None else int(index)
            if source_index is None:
                continue
            source_part = f"xl/worksheets/sheet{source_index}.xml"
            if source_part not in source_parts:
                continue
            source_sheet = ET.fromstring(source.read(source_part))
            source_ref = source_sheet.find(_DRAWING_REF)
            if source_ref is None:
                continue
            out_sheet = ET.fromstring(output.read(sheet_part))
            if out_sheet.find(_DRAWING_REF) is not None:
                continue
            sheet_rels = _rels_path(sheet_part)
            source_rels = ET.fromstring(source.read(_rels_path(source_part)))
            vml_relation = next(r for r in source_rels if r.get("Id") == source_ref.get(_REL_ID))
            original_vml = _target_part(source_part, vml_relation.attrib["Target"])
            original_vml_rels = ET.fromstring(source.read(_rels_path(original_vml)))

            vml = f"xl/drawings/ndtFooter{index}.vml"
            changed[vml] = source.read(original_vml)
            for number, rel in enumerate(original_vml_rels, 1):
                if rel.get("TargetMode") == "External" or not rel.get("Type", "").endswith("/image"):
                    raise ValueError("지원되지 않는 Excel 바닥글 그림 연결입니다.")
                original_image = _target_part(original_vml, rel.attrib["Target"])
                suffix = Path(original_image).suffix
                image = f"xl/media/ndtFooter{index}_{number}{suffix}"
                changed[image] = source.read(original_image)
                rel.set("Target", posixpath.relpath(image, posixpath.dirname(vml)))
            changed[_rels_path(vml)] = _xml(original_vml_rels)

            relations = (
                ET.fromstring(output.read(sheet_rels)) if sheet_rels in output_parts
                else ET.Element(f"{{{_PACKAGE_REL}}}Relationships")
            )
            existing_ids = {r.get("Id") for r in relations}
            number = 1
            while f"rId{number}" in existing_ids:
                number += 1
            rel_id = f"rId{number}"
            ET.SubElement(relations, _RELATIONSHIP, {
                "Id": rel_id, "Type": vml_relation.attrib["Type"],
                "Target": posixpath.relpath(vml, posixpath.dirname(sheet_part)),
            })
            footer = ET.Element(_DRAWING_REF, {_REL_ID: rel_id})
            # The worksheet schema places legacyDrawingHF before later auxiliary parts.
            later_tags = {"picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"}
            position = next((i for i, child in enumerate(out_sheet) if child.tag.split("}")[-1] in later_tags), len(out_sheet))
            out_sheet.insert(position, footer)
            changed[sheet_part] = _xml(out_sheet)
            changed[sheet_rels] = _xml(relations)

        if not changed:
            return
        types_path = "[Content_Types].xml"
        types = ET.fromstring(output.read(types_path))
        defaults = {child.get("Extension") for child in types if child.tag.endswith("}Default")}
        extensions = {posixpath.splitext(path)[1][1:] for path in changed if path.startswith(("xl/drawings/", "xl/media/"))}
        for child in ET.fromstring(source.read(types_path)):
            extension = child.get("Extension")
            if child.tag == f"{{{_CONTENT_TYPES}}}Default" and extension in extensions and extension not in defaults:
                types.append(child)
        changed[types_path] = _xml(types)

    with TemporaryDirectory(dir=output_path.parent) as directory:
        staged = Path(directory) / output_path.name
        with ZipFile(output_path) as previous, ZipFile(staged, "w") as updated:
            for info in previous.infolist():
                value = changed.pop(info.filename) if info.filename in changed else previous.read(info)
                updated.writestr(info, value)
            for name, value in changed.items():
                updated.writestr(name, value)
        os.replace(staged, output_path)
