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

from lxml import etree as LET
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
    process = subprocess.Popen(
        command,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        start_new_session=os.name == "posix",
    )
    job = None
    win32job = None
    if os.name == "nt":
        try:
            import win32job

            job = win32job.CreateJobObject(None, "")
            job_info = win32job.QueryInformationJobObject(
                job, win32job.JobObjectExtendedLimitInformation
            )
            job_info["BasicLimitInformation"]["LimitFlags"] |= (
                win32job.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
            )
            win32job.SetInformationJobObject(
                job, win32job.JobObjectExtendedLimitInformation, job_info
            )
            win32job.AssignProcessToJobObject(job, process._handle)
        except Exception:
            process.kill()
            process.communicate()
            if job is not None:
                import win32api

                win32api.CloseHandle(job)
            raise

    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired as error:
        if os.name == "posix":
            try:
                os.killpg(process.pid, signal.SIGKILL)
            except ProcessLookupError:
                pass
        elif job is not None:
            win32job.TerminateJobObject(job, 1)
        else:
            process.kill()
        process.communicate()
        raise subprocess.TimeoutExpired(command, timeout) from error
    finally:
        if job is not None:
            import win32api

            win32api.CloseHandle(job)
    return subprocess.CompletedProcess(command, process.returncode, stdout, stderr)


def _parse_xml_preserving_prefixes(xml_data):
    parser = LET.XMLParser(resolve_entities=False, no_network=True)
    return LET.fromstring(xml_data, parser=parser)


def _scale_xml_part(xml_data, scale, offset_x=0, offset_y=0):
    """Scale presentation geometry and typographic dimensions without renaming prefixes."""
    if scale == 1 and offset_x == 0 and offset_y == 0:
        return xml_data

    root = _parse_xml_preserving_prefixes(xml_data)
    shape_tree = root.find(f".//{{{P_NS}}}spTree")
    if shape_tree is not None:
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
            if offset is not None:
                offset.set("x", str(round(int(offset.get("x", "0")) * scale + offset_x)))
                offset.set("y", str(round(int(offset.get("y", "0")) * scale + offset_y)))
            if extent is not None:
                extent.set("cx", str(max(1, round(int(extent.get("cx", "0")) * scale))))
                extent.set("cy", str(max(1, round(int(extent.get("cy", "0")) * scale))))

    scaled_attributes = {
        f"{{{A_NS}}}bodyPr": ("lIns", "rIns", "tIns", "bIns"),
        f"{{{A_NS}}}tcPr": ("marL", "marR", "marT", "marB"),
        f"{{{A_NS}}}tab": ("pos",),
        f"{{{A_NS}}}spcPts": ("val",),
        f"{{{A_NS}}}buSzPts": ("val",),
        f"{{{A_NS}}}ln": ("w",),
        f"{{{A_NS}}}effectExtent": ("l", "t", "r", "b"),
        f"{{{A_NS}}}gridCol": ("w",),
        f"{{{A_NS}}}tr": ("h",),
    }
    scaled_font_elements = {
        f"{{{A_NS}}}rPr",
        f"{{{A_NS}}}defRPr",
        f"{{{A_NS}}}endParaRPr",
    }
    for element in root.iter():
        if element.tag in scaled_font_elements and element.get("sz") is not None:
            element.set("sz", str(max(1, round(int(element.get("sz")) * scale))))
        for attribute in scaled_attributes.get(element.tag, ()):
            value = element.get(attribute)
            if value is not None:
                element.set(attribute, str(round(int(value) * scale)))

    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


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
            table_styles_relationship = next(
                (
                    relationship
                    for relationship in self.presentation_rels.findall(
                        f"{{{REL_NS}}}Relationship"
                    )
                    if relationship.get("Type", "").endswith("/tableStyles")
                ),
                None,
            )
            self.table_styles_part = (
                self._resolve_target(
                    "ppt/presentation.xml",
                    table_styles_relationship.get("Target", ""),
                )
                if table_styles_relationship is not None
                else None
            )
            self.output_table_styles = (
                _parse_xml_preserving_prefixes(output_zip.read(self.table_styles_part))
                if self.table_styles_part in self.output_names
                else None
            )
        self.overrides = {}
        self.copied_parts = {}
        self.source_part_maps = {}
        self.source_names = {}
        self.source_types = {}
        self.source_table_style_remaps = {}
        self.master_parts = set()
        self.shared_part_destinations = {}
        self.part_graph_fingerprints = {}
        self.source_slide_targets = {}
        self.slide_transforms = {}
        self.source_transforms = {}

    def _source_metadata(self, source_path, archive):
        key = str(Path(source_path).resolve())
        if key not in self.source_names:
            self.source_names[key] = set(archive.namelist())
            self.source_types[key] = ET.fromstring(archive.read("[Content_Types].xml"))
            self.source_part_maps[key] = {}
        return key

    def _merge_table_styles(self, source_key, archive):
        if source_key in self.source_table_style_remaps:
            return

        remaps = {}
        self.source_table_style_remaps[source_key] = remaps
        if self.output_table_styles is None:
            raise ValueError("The output presentation has no table styles part.")

        source_relationships = ET.fromstring(
            archive.read("ppt/_rels/presentation.xml.rels")
        )
        source_relationship = next(
            (
                relationship
                for relationship in source_relationships.findall(
                    f"{{{REL_NS}}}Relationship"
                )
                if relationship.get("Type", "").endswith("/tableStyles")
            ),
            None,
        )
        if source_relationship is None:
            return

        source_part = self._resolve_target(
            "ppt/presentation.xml", source_relationship.get("Target", "")
        )
        if source_part not in self.source_names[source_key]:
            raise ValueError("A presentation is missing its table styles part.")
        source_table_styles = _parse_xml_preserving_prefixes(
            archive.read(source_part)
        )

        style_tag = f"{{{A_NS}}}tblStyle"
        existing_styles = {
            style.get("styleId"): style
            for style in self.output_table_styles.findall(style_tag)
        }
        default_style_id = self.output_table_styles.get("def")
        for source_style in source_table_styles.findall(style_tag):
            source_style_id = source_style.get("styleId")
            if not source_style_id:
                raise ValueError("A table style is missing its identifier.")

            existing_style = existing_styles.get(source_style_id)
            if existing_style is None and source_style_id != default_style_id:
                style_id = source_style_id
            elif (
                existing_style is not None
                and LET.tostring(existing_style, method="c14n")
                == LET.tostring(source_style, method="c14n")
            ):
                continue
            else:
                style_id = "{" + str(uuid.uuid4()).upper() + "}"
                remaps[source_style_id] = style_id

            copied_style = LET.fromstring(LET.tostring(source_style))
            copied_style.set("styleId", style_id)
            self.output_table_styles.append(copied_style)
            existing_styles[style_id] = copied_style

        self.overrides[self.table_styles_part] = LET.tostring(
            self.output_table_styles,
            encoding="utf-8",
            xml_declaration=True,
        )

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

    def _part_graph_fingerprint(self, source_key, source_part, archive):
        cache_key = (source_key, source_part)
        if cache_key in self.part_graph_fingerprints:
            return self.part_graph_fingerprints[cache_key]

        source_names = self.source_names[source_key]
        source_types = self.source_types[source_key]
        nodes = {}

        def content_type(part_name):
            override = next(
                (
                    node.get("ContentType")
                    for node in source_types.findall(f"{{{CT_NS}}}Override")
                    if node.get("PartName") == "/" + part_name
                ),
                None,
            )
            if override is not None:
                return override
            extension = posixpath.splitext(part_name)[1].lstrip(".").lower()
            default = next(
                (
                    node.get("ContentType")
                    for node in source_types.findall(f"{{{CT_NS}}}Default")
                    if node.get("Extension", "").lower() == extension
                ),
                None,
            )
            return default

        def collect(part_name):
            if part_name in nodes:
                return
            if part_name not in source_names:
                raise ValueError(f"Missing related PowerPoint package part: {part_name}")
            part_data = archive.read(part_name)
            nodes[part_name] = {
                "content": hashlib.sha256(part_data).hexdigest(),
                "content_type": content_type(part_name),
                "relationships": [],
            }
            rels_name = self._rels_name(part_name)
            if rels_name not in source_names:
                return
            relationships = ET.fromstring(archive.read(rels_name))
            for relationship in relationships.findall(f"{{{REL_NS}}}Relationship"):
                relationship_mode = relationship.get("TargetMode", "Internal")
                if relationship_mode == "External":
                    target = relationship.get("Target", "")
                else:
                    target = self._resolve_target(
                        part_name, relationship.get("Target", "")
                    )
                    collect(target)
                nodes[part_name]["relationships"].append(
                    (
                        relationship.get("Id", ""),
                        relationship.get("Type", ""),
                        relationship_mode,
                        target,
                    )
                )

        collect(source_part)
        labels = {
            part_name: hashlib.sha256(
                json.dumps(
                    [node["content_type"], node["content"]],
                    separators=(",", ":"),
                ).encode("utf-8")
            ).hexdigest()
            for part_name, node in nodes.items()
        }
        for _ in range(len(nodes) + 1):
            labels = {
                part_name: hashlib.sha256(
                    json.dumps(
                        [
                            node["content_type"],
                            node["content"],
                            sorted(
                                (
                                    relationship_id,
                                    relationship_type,
                                    relationship_mode,
                                    target
                                    if relationship_mode == "External"
                                    else labels[target],
                                )
                                for (
                                    relationship_id,
                                    relationship_type,
                                    relationship_mode,
                                    target,
                                ) in node["relationships"]
                            ),
                        ],
                        separators=(",", ":"),
                    ).encode("utf-8")
                ).hexdigest()
                for part_name, node in nodes.items()
            }

        fingerprint = labels[source_part]
        self.part_graph_fingerprints[cache_key] = fingerprint
        return fingerprint

    def _clone_part(self, source_path, source_part, archive):
        source_key = self._source_metadata(source_path, archive)
        mapping = self.source_part_maps[source_key]
        if source_part in mapping:
            return mapping[source_part]
        if source_part not in self.source_names[source_key]:
            raise ValueError(f"Missing related PowerPoint package part: {source_part}")

        transform = self.source_transforms.get(source_key)
        shareable = source_part.startswith(
            ("ppt/slideMasters/", "ppt/slideLayouts/")
        ) and source_part.endswith(".xml")
        shared_key = None
        if shareable:
            shared_key = (
                self._part_graph_fingerprint(source_key, source_part, archive),
                transform,
            )
            existing_part = self.shared_part_destinations.get(shared_key)
            if existing_part is not None:
                mapping[source_part] = existing_part
                return existing_part

        destination_part = self._unique_part_name(source_key, source_part)
        mapping[source_part] = destination_part
        self.copied_parts[destination_part] = (source_key, source_part)
        if shared_key is not None:
            self.shared_part_destinations[shared_key] = destination_part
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
        if transform and source_part.endswith(".xml") and source_part.startswith(
            (
                "ppt/slideLayouts/",
                "ppt/slideMasters/",
                "ppt/charts/",
                "ppt/diagrams/drawing",
            )
        ):
            scale, offset_x, offset_y = transform
            self.overrides[destination_part] = _scale_xml_part(
                archive.read(source_part),
                scale,
                offset_x,
                offset_y,
            )
        return destination_part

    def add_slide(self, source_path, source_part, destination_part, source_index, archive):
        source_key = self._source_metadata(source_path, archive)
        self._merge_table_styles(source_key, archive)
        if source_part not in self.source_names[source_key]:
            raise ValueError(f"Missing source slide part: {source_part}")
        self.source_part_maps[source_key][source_part] = destination_part
        relationships_name = self._rels_name(source_part)
        relationships_root = ET.fromstring(archive.read(relationships_name))
        for relation in list(relationships_root.findall(f"{{{REL_NS}}}Relationship")):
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
            if relation.get("Type", "").endswith("/notesSlide"):
                self.source_part_maps[source_key].pop(related_part, None)
            relation.set(
                "Target",
                quote(posixpath.relpath(copied_part, posixpath.dirname(destination_part)), safe="/._-"),
            )
        scale, offset_x, offset_y = self.slide_transforms[(source_index, source_part)]
        slide_xml = archive.read(source_part)
        style_remaps = self.source_table_style_remaps[source_key]
        if style_remaps:
            slide_root = _parse_xml_preserving_prefixes(slide_xml)
            for style_id in slide_root.iter(f"{{{A_NS}}}tableStyleId"):
                if style_id.text in style_remaps:
                    style_id.text = style_remaps[style_id.text]
            slide_xml = LET.tostring(
                slide_root,
                encoding="utf-8",
                xml_declaration=True,
            )
        self.overrides[destination_part] = _scale_xml_part(
            slide_xml,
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
            master_data = self.overrides.get(master_part)
            if master_data is None:
                with zipfile.ZipFile(source_key, "r") as source_archive:
                    master_data = source_archive.read(source_part)
            master_xml = _parse_xml_preserving_prefixes(master_data)
            layout_list = master_xml.find(f"{{{P_NS}}}sldLayoutIdLst")
            if layout_list is not None:
                for layout_id in layout_list.findall(f"{{{P_NS}}}sldLayoutId"):
                    while next_numeric_id in used_numeric_ids:
                        next_numeric_id += 1
                    layout_id.set("id", str(next_numeric_id))
                    used_numeric_ids.add(next_numeric_id)
                    next_numeric_id += 1
            self.overrides[master_part] = LET.tostring(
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
        source_transforms = {}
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
            source_transforms[source_index] = (scale, offset_x, offset_y)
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
        merger.source_transforms = {
            str(Path(path).resolve()): source_transforms[index]
            for index, path in enumerate(pptx_paths)
        }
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
