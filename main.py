"""Merge PowerPoint and PDF documents."""

import argparse
from contextlib import ExitStack
import hashlib
import json
import os
from pathlib import Path
import posixpath
import signal
import shutil
import subprocess
import sys
import tempfile
import time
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
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PPT_CONVERSION_TIMEOUT = 120
TOTAL_CONVERSION_TIMEOUT = 180
ET.register_namespace("", REL_NS)
ET.register_namespace("p", P_NS)
ET.register_namespace("r", R_NS)
ET.register_namespace("a", A_NS)


def _run_conversion_process(command, timeout):
    """Run a converter in its own process group so timeouts also stop its children."""
    if os.name != "posix":
        return subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )

    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        start_new_session=True,
    )
    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired as error:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass
        process.communicate()
        raise subprocess.TimeoutExpired(command, timeout) from error
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def _scale_slide_xml(slide_xml, scale, offset_x, offset_y):
    """Fit top-level slide shapes to the output canvas, preserving proportions."""
    root = ET.fromstring(slide_xml)
    shape_tree = root.find(f".//{{{P_NS}}}spTree")
    if shape_tree is None:
        raise ValueError("A slide is missing its shape tree.")

    for shape in shape_tree:
        if shape.tag == f"{{{P_NS}}}grpSp":
            transform = shape.find(f"./{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        elif shape.tag == f"{{{P_NS}}}graphicFrame":
            transform = shape.find(f"./{{{P_NS}}}xfrm")
        elif shape.tag in {
            f"{{{P_NS}}}sp",
            f"{{{P_NS}}}pic",
            f"{{{P_NS}}}cxnSp",
        }:
            transform = shape.find(f"./{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        else:
            continue

        if transform is None:
            continue
        offset = transform.find(f"{{{A_NS}}}off")
        extent = transform.find(f"{{{A_NS}}}ext")
        if offset is None or extent is None:
            continue

        offset.set("x", str(round(int(offset.get("x", "0")) * scale + offset_x)))
        offset.set("y", str(round(int(offset.get("y", "0")) * scale + offset_y)))
        extent.set("cx", str(max(1, round(int(extent.get("cx", "0")) * scale))))
        extent.set("cy", str(max(1, round(int(extent.get("cy", "0")) * scale))))

        if shape.tag != f"{{{P_NS}}}grpSp":
            for element in shape.iter():
                if element.tag in {
                    f"{{{A_NS}}}rPr",
                    f"{{{A_NS}}}defRPr",
                    f"{{{A_NS}}}endParaRPr",
                } and element.get("sz") is not None:
                    element.set("sz", str(max(1, round(int(element.get("sz")) * scale))))
                elif element.tag == f"{{{A_NS}}}ln" and element.get("w") is not None:
                    element.set("w", str(max(1, round(int(element.get("w")) * scale))))

    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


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
        self.source_slide_targets = {}
        self.slide_transforms = {}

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

    def add_slide(self, source_path, source_part, destination_part, source_index, archive):
        source_key = self._source_metadata(source_path, archive)
        if source_part not in self.source_names[source_key]:
            raise ValueError(f"Missing source slide part: {source_part}")
        relationships_name = self._rels_name(source_part)
        relationships_root = ET.fromstring(archive.read(relationships_name))
        for relation in list(relationships_root.findall(f"{{{REL_NS}}}Relationship")):
            if relation.get("Type", "").endswith("/notesSlide"):
                relationships_root.remove(relation)
                continue
            if relation.get("TargetMode") == "External":
                continue
            related_part = self._resolve_target(source_part, relation.get("Target", ""))
            if relation.get("Type", "").endswith("/slide"):
                destination_target = self.source_slide_targets.get((source_index, related_part))
                if destination_target is None:
                    raise ValueError("A slide links to a slide that is not part of its presentation.")
                relation.set(
                    "Target",
                    quote(posixpath.relpath(destination_target, posixpath.dirname(destination_part)), safe="/._-"),
                )
                continue
            copied_part = self._clone_part(source_path, related_part, archive)
            relation.set(
                "Target",
                quote(posixpath.relpath(copied_part, posixpath.dirname(destination_part)), safe="/._-"),
            )
        scale, offset_x, offset_y = self.slide_transforms[(source_index, source_part)]
        self.overrides[destination_part] = _scale_slide_xml(
            archive.read(source_part),
            scale,
            offset_x,
            offset_y,
        )
        self.overrides[self._rels_name(destination_part)] = ET.tostring(
            relationships_root, encoding="utf-8", xml_declaration=True
        )

    def _register_masters(self):
        master_list = self.presentation.find(f"{{{P_NS}}}sldMasterIdLst")
        if master_list is None:
            master_list = ET.SubElement(self.presentation, f"{{{P_NS}}}sldMasterIdLst")

        for relationship in list(self.presentation_rels.findall(f"{{{REL_NS}}}Relationship")):
            if not relationship.get("Type", "").endswith("/slideMaster"):
                continue
            master_part = self._resolve_target(
                "ppt/presentation.xml", relationship.get("Target", "")
            )
            if master_part not in self.output_names:
                continue
            relationship_id = relationship.get("Id")
            self.presentation_rels.remove(relationship)
            for master_id in list(master_list.findall(f"{{{P_NS}}}sldMasterId")):
                if master_id.get(f"{{{R_NS}}}id") == relationship_id:
                    master_list.remove(master_id)

        used_rel_ids = {node.get("Id") for node in self.presentation_rels.findall(f"{{{REL_NS}}}Relationship")}
        used_numeric_ids = {
            int(node.get("id", "0"))
            for node in master_list.findall(f"{{{P_NS}}}sldMasterId")
        }
        with zipfile.ZipFile(self.output_path, "r") as output_zip:
            for relationship in self.presentation_rels.findall(f"{{{REL_NS}}}Relationship"):
                if not relationship.get("Type", "").endswith("/slideMaster"):
                    continue
                master_part = self._resolve_target(
                    "ppt/presentation.xml", relationship.get("Target", "")
                )
                if master_part not in self.output_names:
                    continue
                master_xml = ET.fromstring(output_zip.read(master_part))
                layout_list = master_xml.find(f"{{{P_NS}}}sldLayoutIdLst")
                if layout_list is not None:
                    used_numeric_ids.update(
                        int(node.get("id", "0"))
                        for node in layout_list.findall(f"{{{P_NS}}}sldLayoutId")
                    )

        next_numeric_id = max(used_numeric_ids | {2147483647}) + 1
        next_rel_id = 1
        for master_part in sorted(self.master_parts):
            source_key, source_part = self.copied_parts[master_part]
            with zipfile.ZipFile(source_key, "r") as source_archive:
                master_xml = ET.fromstring(source_archive.read(source_part))
            layout_list = master_xml.find(f"{{{P_NS}}}sldLayoutIdLst")
            if layout_list is not None:
                for layout_id in layout_list.findall(f"{{{P_NS}}}sldLayoutId"):
                    while next_numeric_id in used_numeric_ids:
                        next_numeric_id += 1
                    layout_id.set("id", str(next_numeric_id))
                    used_numeric_ids.add(next_numeric_id)
                    next_numeric_id += 1
            self.overrides[master_part] = ET.tostring(
                master_xml, encoding="utf-8", xml_declaration=True
            )

            while next_numeric_id in used_numeric_ids:
                next_numeric_id += 1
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
            master_id = next_numeric_id
            used_numeric_ids.add(master_id)
            next_numeric_id += 1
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
                        if destination_part in self.overrides:
                            continue
                        with source_archives[source_key].open(source_part) as source:
                            with final_zip.open(destination_part, "w") as target:
                                shutil.copyfileobj(source, target)
        self.output_path.unlink()
        self.rewritten_path.replace(self.output_path)
        self._remove_unreferenced_parts()

    def _remove_unreferenced_parts(self):
        root_relationships = "_rels/.rels"
        with zipfile.ZipFile(self.output_path, "r") as source_zip:
            names = set(source_zip.namelist())
            reachable = set()
            pending = []

            if root_relationships in names:
                root = ET.fromstring(source_zip.read(root_relationships))
                for relationship in root.findall(f"{{{REL_NS}}}Relationship"):
                    if relationship.get("TargetMode") == "External":
                        continue
                    target = unquote(relationship.get("Target", "")).lstrip("/")
                    target = posixpath.normpath(target)
                    if target in names:
                        pending.append(target)

            while pending:
                part_name = pending.pop()
                if part_name in reachable:
                    continue
                reachable.add(part_name)
                relationships_name = self._rels_name(part_name)
                if relationships_name not in names:
                    continue
                relationships = ET.fromstring(source_zip.read(relationships_name))
                for relationship in relationships.findall(f"{{{REL_NS}}}Relationship"):
                    if relationship.get("TargetMode") == "External":
                        continue
                    related_part = self._resolve_target(
                        part_name, relationship.get("Target", "")
                    )
                    if related_part in names and related_part not in reachable:
                        pending.append(related_part)

            keep_names = reachable | {"[Content_Types].xml", root_relationships}
            for name in names:
                if not name.endswith(".rels") or name == root_relationships:
                    continue
                owner_directory, relationship_name = name.rsplit("/_rels/", 1)
                owner_part = posixpath.join(owner_directory, relationship_name[:-5])
                if owner_part in reachable:
                    keep_names.add(name)

            content_types = ET.fromstring(source_zip.read("[Content_Types].xml"))
            for override in list(content_types.findall(f"{{{CT_NS}}}Override")):
                if override.get("PartName", "").lstrip("/") not in reachable:
                    content_types.remove(override)
            rewritten_content_types = ET.tostring(
                content_types, encoding="utf-8", xml_declaration=True
            )
            with zipfile.ZipFile(self.rewritten_path, "w", zipfile.ZIP_DEFLATED) as target_zip:
                for entry in source_zip.infolist():
                    if entry.filename not in keep_names:
                        continue
                    if entry.filename == "[Content_Types].xml":
                        target_zip.writestr(entry.filename, rewritten_content_types)
                    else:
                        with source_zip.open(entry) as source, target_zip.open(entry.filename, "w") as target:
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
        completed = _run_conversion_process(
            [sys.executable, "-c", com_script, str(input_path), str(converted_path)],
            timeout,
        )
        if completed.returncode == 0 and converted_path.is_file():
            return converted_path
        conversion_error = RuntimeError("PowerPoint conversion failed.")
    except (OSError, subprocess.TimeoutExpired) as error:
        conversion_error = error

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            with tempfile.TemporaryDirectory(
                prefix="lo-profile-", dir=output_directory
            ) as profile_directory, tempfile.TemporaryDirectory(
                prefix="lo-output-", dir=output_directory
            ) as libreoffice_output_directory:
                libreoffice_output = Path(libreoffice_output_directory) / f"{input_path.stem}.pptx"
                completed = _run_conversion_process(
                    [
                        soffice,
                        f"-env:UserInstallation={Path(profile_directory).as_uri()}",
                        "--headless",
                        "--convert-to",
                        "pptx",
                        "--outdir",
                        libreoffice_output_directory,
                        str(input_path),
                    ],
                    timeout,
                )
                if completed.returncode == 0 and libreoffice_output.is_file():
                    libreoffice_output.replace(converted_path)
                    return converted_path
                conversion_error = RuntimeError("LibreOffice conversion failed.")
        except (OSError, subprocess.TimeoutExpired) as error:
            conversion_error = error
    raise RuntimeError("Legacy PowerPoint conversion failed.") from conversion_error


def merge_presentations(input_paths, output_path, deduplicate=False):
    """Merge .ppt and .pptx files in input order into a .pptx output."""
    if not input_paths:
        raise ValueError("At least one input presentation is required.")

    with tempfile.TemporaryDirectory() as temporary_directory:
        conversion_directory = Path(temporary_directory)
        pptx_paths = []
        conversion_deadline = time.monotonic() + TOTAL_CONVERSION_TIMEOUT
        for input_path in input_paths:
            input_path = Path(input_path)
            if input_path.suffix.lower() == ".ppt":
                remaining = conversion_deadline - time.monotonic()
                if remaining <= 0:
                    raise RuntimeError("The total legacy PowerPoint conversion time limit was reached.")
                pptx_paths.append(
                    convert_ppt_to_pptx(
                        input_path,
                        conversion_directory,
                        timeout=min(PPT_CONVERSION_TIMEOUT, remaining),
                    )
                )
            else:
                pptx_paths.append(input_path)

        first_presentation = Presentation(str(pptx_paths[0]))
        merged_presentation = Presentation()
        merged_presentation.slide_width = first_presentation.slide_width
        merged_presentation.slide_height = first_presentation.slide_height

        seen_slides = {}
        source_slides = []
        slide_targets = {}
        slide_transforms = {}
        skipped_slides = []
        for source_index, presentation_path in enumerate(pptx_paths):
            presentation = Presentation(str(presentation_path))
            part_names = ordered_slide_parts(presentation_path)
            if len(part_names) != len(presentation.slides):
                raise ValueError("Presentation slide order metadata is inconsistent.")
            scale = min(
                merged_presentation.slide_width / presentation.slide_width,
                merged_presentation.slide_height / presentation.slide_height,
            )
            offset_x = (merged_presentation.slide_width - presentation.slide_width * scale) / 2
            offset_y = (merged_presentation.slide_height - presentation.slide_height * scale) / 2
            for slide_index, (slide, source_part) in enumerate(
                zip(presentation.slides, part_names),
                start=1,
            ):
                if deduplicate:
                    fingerprint = slide_fingerprint(slide)
                    if fingerprint in seen_slides:
                        slide_targets[(source_index, source_part)] = seen_slides[fingerprint]
                        skipped_slides.append((source_index + 1, slide_index))
                        continue
                destination_part = f"ppt/slides/slide{len(source_slides) + 1}.xml"
                slide_targets[(source_index, source_part)] = destination_part
                slide_transforms[(source_index, source_part)] = (scale, offset_x, offset_y)
                source_slides.append((presentation_path, source_part, source_index))
                merged_presentation.slides.add_slide(merged_presentation.slide_layouts[6])
                if deduplicate:
                    seen_slides[fingerprint] = destination_part

        if not source_slides:
            raise ValueError("The input presentations do not contain any slides.")
        merged_presentation.save(str(output_path))

        merger = PptxPackageMerger(output_path)
        merger.source_slide_targets = slide_targets
        merger.slide_transforms = slide_transforms
        with ExitStack() as stack:
            archives = {}
            for path, _, _ in source_slides:
                if str(path) not in archives:
                    archives[str(path)] = stack.enter_context(zipfile.ZipFile(path, "r"))
            for destination_number, (source_path, source_part, source_index) in enumerate(source_slides, start=1):
                merger.add_slide(
                    source_path,
                    source_part,
                    f"ppt/slides/slide{destination_number}.xml",
                    source_index,
                    archives[str(source_path)],
                )
        merger.write()
        return skipped_slides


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
