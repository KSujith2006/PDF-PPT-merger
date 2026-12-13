"""Merge PowerPoint and PDF documents."""

import argparse
from contextlib import ExitStack
import hashlib
import json
import os
from pathlib import Path
import posixpath
import shutil
import subprocess
import sys
import tempfile
import uuid
import zipfile
import xml.etree.ElementTree as ET
from urllib.parse import quote, unquote

from pptx import Presentation
from pypdf import PdfWriter

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
ET.register_namespace("", REL_NS)
ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)


def slide_fingerprint(slide):
    """Build a conservative fingerprint for the optional duplicate-slide filter."""
    content = []
    for shape in slide.shapes:
        item = {
            "type": int(shape.shape_type),
            "position": [int(shape.left), int(shape.top), int(shape.width), int(shape.height)],
            "text": getattr(shape, "text", "").strip(),
        }
        if getattr(shape, "has_table", False):
            item["table"] = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
        if getattr(shape, "shape_type", None) == 13:
            item["image"] = hashlib.sha256(shape.image.blob).hexdigest()
        if getattr(shape, "has_chart", False):
            chart = shape.chart
            item["chart"] = [
                {"name": series.name, "values": list(series.values)}
                for series in chart.series
            ]
        content.append(item)

    media_hashes = []
    for relationship in slide.part.rels.values():
        if relationship.is_external or not relationship.reltype.endswith(("/image", "/audio", "/video")):
            continue
        try:
            media_hashes.append(hashlib.sha256(relationship.target_part.blob).hexdigest())
        except (AttributeError, KeyError, ValueError):
            media_hashes.append("unreadable-media")

    fingerprint_data = {"shapes": content, "media": sorted(media_hashes)}
    return hashlib.sha256(json.dumps(fingerprint_data, sort_keys=True, default=str).encode("utf-8")).hexdigest()


def ordered_slide_parts(presentation_path):
    """Return slide part paths in the order referenced by presentation.xml."""
    with zipfile.ZipFile(presentation_path, "r") as archive:
        presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
        relationships = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
    targets = {
        relationship.get("Id"): relationship.get("Target")
        for relationship in relationships.findall(f"{{{REL_NS}}}Relationship")
    }
    slide_ids = presentation.find(f"{{{P_NS}}}sldIdLst")
    if slide_ids is None:
        return []
    ordered_parts = []
    for slide_id in slide_ids.findall(f"{{{P_NS}}}sldId"):
        relationship_id = slide_id.get(f"{{{R_NS}}}id")
        target = targets.get(relationship_id)
        if target:
            ordered_parts.append(
                posixpath.normpath(posixpath.join("ppt", unquote(target)))
            )
    return ordered_parts


def convert_ppt_to_pptx(input_path, output_directory, timeout=120):
    """Convert a legacy .ppt file using PowerPoint or an isolated LibreOffice profile."""
    input_path = Path(input_path)
    converted_path = Path(output_directory) / f"{input_path.stem}_{uuid.uuid4().hex[:8]}.pptx"
    conversion_error = None
    powerpoint = None
    presentation = None
    pythoncom = None
    com_initialized = False

    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        com_initialized = True
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        presentation = powerpoint.Presentations.Open(
            os.path.abspath(input_path), ReadOnly=True, WithWindow=False
        )
        presentation.SaveAs(os.path.abspath(converted_path), 24)
        if converted_path.is_file():
            return converted_path
        raise RuntimeError("PowerPoint did not create the converted file.")
    except Exception as error:
        conversion_error = error
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if powerpoint is not None:
            try:
                powerpoint.Quit()
            except Exception:
                pass
        if com_initialized:
            pythoncom.CoUninitialize()

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        profile_path = Path(output_directory) / f"lo-profile-{uuid.uuid4().hex}"
        profile_path.mkdir()
        libreoffice_output = Path(output_directory) / f"{input_path.stem}.pptx"
        try:
            completed = subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={profile_path.as_uri()}",
                    "--headless",
                    "--convert-to",
                    "pptx",
                    "--outdir",
                    str(output_directory),
                    str(input_path),
                ],
                capture_output=True,
                text=True,
                timeout=timeout,
                check=False,
            )
            if completed.returncode == 0 and libreoffice_output.is_file():
                if libreoffice_output != converted_path:
                    libreoffice_output.replace(converted_path)
                return converted_path
            conversion_error = RuntimeError("LibreOffice conversion failed.")
        except subprocess.TimeoutExpired as error:
            conversion_error = error

    raise RuntimeError("Legacy PowerPoint conversion failed.") from conversion_error


class PptxPackageMerger:
    """Copy source slide package parts and their relationship graph into a PPTX."""

    def __init__(self, output_path):
        self.output_path = Path(output_path)
        self.rewritten_path = self.output_path.with_name(self.output_path.stem + "_rewritten.pptx")
        with zipfile.ZipFile(self.output_path, "r") as output_zip:
            self.output_names = set(output_zip.namelist())
            self.content_types = ET.fromstring(output_zip.read("[Content_Types].xml"))
            self.presentation = ET.fromstring(output_zip.read("ppt/presentation.xml"))
            self.presentation_rels = ET.fromstring(output_zip.read("ppt/_rels/presentation.xml.rels"))
        self.overrides = {}
        self.copied_parts = {}
        self.source_part_maps = {}
        self.source_names = {}
        self.source_types = {}
        self.master_parts = set()

    def _source_metadata(self, source_path, archive):
        key = str(Path(source_path).resolve())
        if key not in self.source_names:
            self.source_names[key] = set(archive.namelist())
            self.source_types[key] = ET.fromstring(archive.read("[Content_Types].xml"))
            self.source_part_maps[key] = {}
        return key

    @staticmethod
    def _rels_name(part_name):
        return posixpath.join(posixpath.dirname(part_name), "_rels", posixpath.basename(part_name) + ".rels")

    @staticmethod
    def _resolve_target(part_name, target):
        target = unquote(target)
        if target.startswith("/"):
            resolved = posixpath.normpath(target.lstrip("/"))
        else:
            resolved = posixpath.normpath(posixpath.join(posixpath.dirname(part_name), target))
        if resolved == ".." or resolved.startswith("../"):
            raise ValueError("A presentation contains a package relationship outside its root.")
        return resolved

    def _copy_content_type(self, source_key, source_part, destination_part):
        types = self.source_types[source_key]
        override = next(
            (node for node in types.findall(f"{{{CT_NS}}}Override") if node.get("PartName") == "/" + source_part),
            None,
        )
        if override is not None:
            content_type = override.get("ContentType")
        else:
            extension = posixpath.splitext(source_part)[1].lstrip(".").lower()
            default = next(
                (node for node in types.findall(f"{{{CT_NS}}}Default") if node.get("Extension", "").lower() == extension),
                None,
            )
            content_type = default.get("ContentType") if default is not None else None
        if content_type and not any(
            node.get("PartName") == "/" + destination_part
            for node in self.content_types.findall(f"{{{CT_NS}}}Override")
        ):
            ET.SubElement(self.content_types, f"{{{CT_NS}}}Override", {
                "PartName": "/" + destination_part,
                "ContentType": content_type,
            })

    def _unique_part_name(self, source_key, source_part):
        part_directory = posixpath.dirname(source_part)
        basename = posixpath.basename(source_part)
        deck_number = list(self.source_part_maps).index(source_key) + 1
        candidate = posixpath.join(part_directory, f"deck{deck_number}_{basename}")
        suffix = 1
        while candidate in self.output_names or candidate in self.copied_parts:
            candidate = posixpath.join(part_directory, f"deck{deck_number}_{suffix}_{basename}")
            suffix += 1
        return candidate

    def _clone_part(self, source_path, source_part, archive):
        source_key = self._source_metadata(source_path, archive)
        mapping = self.source_part_maps[source_key]
        if source_part in mapping:
            return mapping[source_part]
        if source_part not in self.source_names[source_key]:
            raise ValueError(f"Missing related PowerPoint package part: {source_part}")

        destination_part = self._unique_part_name(source_key, source_part)
        mapping[source_part] = destination_part
        self.copied_parts[destination_part] = (source_key, source_part)
        self._copy_content_type(source_key, source_part, destination_part)
        if source_part.startswith("ppt/slideMasters/") and source_part.endswith(".xml"):
            self.master_parts.add(destination_part)

        source_rels = self._rels_name(source_part)
        if source_rels in self.source_names[source_key]:
            rels_root = ET.fromstring(archive.read(source_rels))
            for relation in rels_root.findall(f"{{{REL_NS}}}Relationship"):
                if relation.get("TargetMode") == "External":
                    continue
                related_part = self._resolve_target(source_part, relation.get("Target", ""))
                copied_related_part = self._clone_part(source_path, related_part, archive)
                relation.set(
                    "Target",
                    quote(posixpath.relpath(copied_related_part, posixpath.dirname(destination_part)), safe="/._-"),
                )
            self.overrides[self._rels_name(destination_part)] = ET.tostring(
                rels_root, encoding="utf-8", xml_declaration=True
            )
        return destination_part

    def add_slide(self, source_path, source_part, destination_part, archive):
        source_key = self._source_metadata(source_path, archive)
        if source_part not in self.source_names[source_key]:
            raise ValueError(f"Missing source slide part: {source_part}")
        relationships_name = self._rels_name(source_part)
        relationships_root = ET.fromstring(archive.read(relationships_name))
        for relation in relationships_root.findall(f"{{{REL_NS}}}Relationship"):
            if relation.get("Type", "").endswith("/notesSlide"):
                continue
            if relation.get("TargetMode") == "External":
                continue
            related_part = self._resolve_target(source_part, relation.get("Target", ""))
            copied_part = self._clone_part(source_path, related_part, archive)
            relation.set(
                "Target",
                quote(posixpath.relpath(copied_part, posixpath.dirname(destination_part)), safe="/._-"),
            )
        self.overrides[destination_part] = archive.read(source_part)
        self.overrides[self._rels_name(destination_part)] = ET.tostring(
            relationships_root, encoding="utf-8", xml_declaration=True
        )

    def _register_masters(self):
        master_list = self.presentation.find(f"{{{P_NS}}}sldMasterIdLst")
        if master_list is None:
            master_list = ET.SubElement(self.presentation, f"{{{P_NS}}}sldMasterIdLst")
        used_rel_ids = {node.get("Id") for node in self.presentation_rels.findall(f"{{{REL_NS}}}Relationship")}
        used_master_ids = {int(node.get("id", "0")) for node in master_list}
        next_rel_id = 1
        for master_part in sorted(self.master_parts):
            while f"rId{next_rel_id}" in used_rel_ids:
                next_rel_id += 1
            rel_id = f"rId{next_rel_id}"
            next_rel_id += 1
            used_rel_ids.add(rel_id)
            ET.SubElement(self.presentation_rels, f"{{{REL_NS}}}Relationship", {
                "Id": rel_id,
                "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
                "Target": quote(posixpath.relpath(master_part, "ppt"), safe="/._-"),
            })
            master_id = max(used_master_ids | {2147483647}) + 1
            used_master_ids.add(master_id)
            ET.SubElement(master_list, f"{{{P_NS}}}sldMasterId", {
                "id": str(master_id), f"{{{R_NS}}}id": rel_id,
            })

    def write(self):
        self._register_masters()
        self.overrides["[Content_Types].xml"] = ET.tostring(self.content_types, encoding="utf-8", xml_declaration=True)
        self.overrides["ppt/presentation.xml"] = ET.tostring(self.presentation, encoding="utf-8", xml_declaration=True)
        self.overrides["ppt/_rels/presentation.xml.rels"] = ET.tostring(self.presentation_rels, encoding="utf-8", xml_declaration=True)

        with ExitStack() as stack:
            source_archives = {}
            for source_key, _ in self.copied_parts.values():
                if source_key not in source_archives:
                    source_archives[source_key] = stack.enter_context(zipfile.ZipFile(source_key, "r"))
            with zipfile.ZipFile(self.output_path, "r") as original_zip:
                with zipfile.ZipFile(self.rewritten_path, "w", zipfile.ZIP_DEFLATED) as final_zip:
                    for entry in original_zip.infolist():
                        if entry.filename in self.overrides:
                            continue
                        with original_zip.open(entry) as source, final_zip.open(entry.filename, "w") as target:
                            shutil.copyfileobj(source, target)
                    for name, data in self.overrides.items():
                        final_zip.writestr(name, data)
                    for destination_part, (source_key, source_part) in self.copied_parts.items():
                        with source_archives[source_key].open(source_part) as source:
                            with final_zip.open(destination_part, "w") as target:
                                shutil.copyfileobj(source, target)
        self.output_path.unlink()
        self.rewritten_path.replace(self.output_path)


def convert_ppt_to_pptx(input_path, output_directory, timeout=120):
    """Convert a legacy .ppt file using PowerPoint or an isolated LibreOffice profile."""
    input_path = Path(input_path)
    converted_path = Path(output_directory) / f"{input_path.stem}_{uuid.uuid4().hex[:8]}.pptx"
    conversion_error = None
    com_script = """
import os
import sys
import pythoncom
import win32com.client

pythoncom.CoInitialize()
app = None
deck = None
try:
    app = win32com.client.DispatchEx("PowerPoint.Application")
    deck = app.Presentations.Open(os.path.abspath(sys.argv[1]), ReadOnly=True, WithWindow=False)
    deck.SaveAs(os.path.abspath(sys.argv[2]), 24)
finally:
    if deck is not None:
        deck.Close()
    if app is not None:
        app.Quit()
    pythoncom.CoUninitialize()
"""
    try:
        completed = subprocess.run(
            [sys.executable, "-c", com_script, str(input_path), str(converted_path)],
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )
        if completed.returncode == 0 and converted_path.is_file():
            return converted_path
        conversion_error = RuntimeError("PowerPoint conversion failed.")
    except (OSError, subprocess.TimeoutExpired) as error:
        conversion_error = error

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        profile_path = Path(output_directory) / f"lo-profile-{uuid.uuid4().hex}"
        profile_path.mkdir()
        try:
            completed = subprocess.run(
                [soffice, f"-env:UserInstallation={profile_path.as_uri()}", "--headless", "--convert-to", "pptx", "--outdir", str(output_directory), str(input_path)],
                capture_output=True, text=True, timeout=timeout, check=False,
            )
            if completed.returncode == 0 and converted_path.is_file():
                return converted_path
            conversion_error = RuntimeError("LibreOffice conversion failed.")
        except subprocess.TimeoutExpired as error:
            conversion_error = error
    raise RuntimeError("Legacy PowerPoint conversion failed.") from conversion_error


def merge_presentations(input_paths, output_path, deduplicate=False):
    """Merge .ppt and .pptx files in input order into a .pptx output."""
    if not input_paths:
        raise ValueError("At least one input presentation is required.")

    with tempfile.TemporaryDirectory() as temporary_directory:
        conversion_directory = Path(temporary_directory)
        pptx_paths = []
        for input_path in input_paths:
            input_path = Path(input_path)
            if input_path.suffix.lower() == ".ppt":
                pptx_paths.append(convert_ppt_to_pptx(input_path, conversion_directory))
            else:
                pptx_paths.append(input_path)

        first_presentation = Presentation(str(pptx_paths[0]))
        merged_presentation = Presentation()
        merged_presentation.slide_width = first_presentation.slide_width
        merged_presentation.slide_height = first_presentation.slide_height

        seen_slides = set()
        source_slides = []
        for presentation_path in pptx_paths:
            presentation = Presentation(str(presentation_path))
            part_names = ordered_slide_parts(presentation_path)
            if len(part_names) != len(presentation.slides):
                raise ValueError("Presentation slide order metadata is inconsistent.")
            for slide, source_part in zip(presentation.slides, part_names):
                if deduplicate:
                    fingerprint = slide_fingerprint(slide)
                    if fingerprint in seen_slides:
                        continue
                    seen_slides.add(fingerprint)
                source_slides.append((presentation_path, source_part))
                merged_presentation.slides.add_slide(merged_presentation.slide_layouts[6])

        if not source_slides:
            raise ValueError("The input presentations do not contain any slides.")
        merged_presentation.save(str(output_path))

        merger = PptxPackageMerger(output_path)
        with ExitStack() as stack:
            archives = {}
            for path, _ in source_slides:
                if str(path) not in archives:
                    archives[str(path)] = stack.enter_context(zipfile.ZipFile(path, "r"))
            for destination_number, (source_path, source_part) in enumerate(source_slides, start=1):
                merger.add_slide(source_path, source_part, f"ppt/slides/slide{destination_number}.xml", archives[str(source_path)])
        merger.write()


def merge_pdfs(input_paths, output_path):
    """Merge PDF files in order into one PDF file."""
    if not input_paths:
        raise ValueError("At least one PDF file is required.")
    writer = PdfWriter()
    for input_path in input_paths:
        writer.append(str(input_path))
    with Path(output_path).open("wb") as output_file:
        writer.write(output_file)


def main():
    parser = argparse.ArgumentParser(description="Merge .ppt and .pptx files into one .pptx presentation.")
    parser.add_argument("inputs", nargs="+", type=Path, help="Input files in merge order.")
    parser.add_argument("-o", "--output", type=Path, default=Path("merged.pptx"))
    parser.add_argument("--deduplicate", action="store_true", help="Skip slides with matching content fingerprints.")
    args = parser.parse_args()
    invalid_files = [path for path in args.inputs if path.suffix.lower() not in {".ppt", ".pptx"} or not path.is_file()]
    if invalid_files:
        parser.error("Inputs must be existing .ppt or .pptx files.")
    merge_presentations(args.inputs, args.output, deduplicate=args.deduplicate)
    print(f"Merged {len(args.inputs)} presentations into {args.output}")


if __name__ == "__main__":
    main()
