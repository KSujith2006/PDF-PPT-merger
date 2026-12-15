import base64
import os
import posixpath
import subprocess
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx import Presentation
from pptx.util import Inches, Pt

import main
from main import convert_ppt_to_pptx, merge_presentations, ordered_slide_parts


ONE_PIXEL_PNG = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


class PresentationMergeTests(unittest.TestCase):
    def setUp(self):
        self.temporary_directory = tempfile.TemporaryDirectory()
        self.directory = Path(self.temporary_directory.name)

    def tearDown(self):
        self.temporary_directory.cleanup()

    def make_deck(self, path, titles):
        presentation = Presentation()
        for title in titles:
            slide = presentation.slides.add_slide(presentation.slide_layouts[1])
            slide.shapes.title.text = title
        presentation.save(path)
        return path

    def test_keeps_presentation_slide_order_and_layouts(self):
        path = self.make_deck(self.directory / "ordered.pptx", ["First", "Second", "Third"])
        presentation = Presentation(path)
        slide_ids = presentation.slides._sldIdLst
        slide_ids.insert(0, slide_ids[2])
        presentation.save(path)

        output = self.directory / "merged.pptx"
        merge_presentations([path], output)
        merged = Presentation(output)

        self.assertEqual([slide.shapes.title.text for slide in merged.slides], ["Third", "First", "Second"])
        self.assertTrue(all(slide.slide_layout.name == "Title and Content" for slide in merged.slides))
        self.assertEqual(len(merged.slide_masters), 1)
        with zipfile.ZipFile(output) as archive:
            self.assertNotIn("ppt/slideMasters/slideMaster1.xml", archive.namelist())

    def test_libreoffice_conversion_uses_its_default_output_name(self):
        source = self.directory / "legacy.ppt"
        source.write_bytes(b"legacy")
        output_directory = self.directory / "converted"
        output_directory.mkdir()

        def fake_run(command, _timeout):
            if "--outdir" not in command:
                return SimpleNamespace(returncode=1)
            output_path = Path(command[command.index("--outdir") + 1]) / "legacy.pptx"
            output_path.write_bytes(b"converted")
            return SimpleNamespace(returncode=0)

        with mock.patch("main.shutil.which", side_effect=lambda name: "libreoffice" if name == "libreoffice" else None):
            with mock.patch("main._run_conversion_process", side_effect=fake_run):
                converted = convert_ppt_to_pptx(source, output_directory)

        self.assertTrue(converted.is_file())
        self.assertEqual(converted.read_bytes(), b"converted")

    def test_legacy_conversions_share_a_request_deadline(self):
        source = self.make_deck(self.directory / "converted.pptx", ["Slide"])
        first = self.directory / "first.ppt"
        second = self.directory / "second.ppt"
        first.write_bytes(b"legacy")
        second.write_bytes(b"legacy")
        output = self.directory / "deadline-merged.pptx"

        with mock.patch.object(main, "TOTAL_CONVERSION_TIMEOUT", 1):
            with mock.patch("main.time.monotonic", side_effect=[100, 100, 100.75]):
                with mock.patch("main.convert_ppt_to_pptx", return_value=source) as convert:
                    merge_presentations([first, second], output)

        self.assertEqual(
            [call.kwargs["timeout"] for call in convert.call_args_list],
            [1, 0.25],
        )

    @unittest.skipUnless(os.name == "nt", "Windows Job Objects are Windows-only.")
    def test_windows_conversion_timeout_terminates_child_processes(self):
        child_pid_path = self.directory / "converter-child.pid"
        script = (
            "import subprocess,sys,time; "
            "time.sleep(0.5); "
            "child=subprocess.Popen([sys.executable,'-c','import time; time.sleep(60)']); "
            "open(sys.argv[1],'w').write(str(child.pid)); "
            "time.sleep(60)"
        )

        with self.assertRaises(subprocess.TimeoutExpired):
            main._run_conversion_process(
                [sys.executable, "-c", script, str(child_pid_path)],
                timeout=5,
            )

        import pywintypes
        import win32api
        import win32con
        import win32event
        import winerror

        child_pid = int(child_pid_path.read_text())
        try:
            child_handle = win32api.OpenProcess(
                win32con.SYNCHRONIZE, False, child_pid
            )
        except pywintypes.error as error:
            if error.args[0] == winerror.ERROR_INVALID_PARAMETER:
                return
            raise
        try:
            self.assertEqual(
                win32event.WaitForSingleObject(child_handle, 2000),
                win32event.WAIT_OBJECT_0,
            )
        finally:
            win32api.CloseHandle(child_handle)

    def test_custom_table_styles_are_merged_and_conflicts_are_remapped(self):
        style_id = "{098F7AC2-2E76-4C6A-9B72-3EAE7A3F72C1}"
        colors = ("D00000", "008000")
        sources = []
        for index, color in enumerate(colors, start=1):
            source = self.directory / f"custom-table-{index}.pptx"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[6])
            slide.shapes.add_table(1, 1, Inches(1), Inches(1), Inches(3), Inches(1))
            presentation.save(source)

            styles_root = ET.Element(
                f"{{{main.A_NS}}}tblStyleLst", {"def": style_id}
            )
            table_style = ET.SubElement(
                styles_root,
                f"{{{main.A_NS}}}tblStyle",
                {"styleId": style_id, "styleName": f"Custom {index}"},
            )
            whole_table = ET.SubElement(table_style, f"{{{main.A_NS}}}wholeTbl")
            cell_style = ET.SubElement(whole_table, f"{{{main.A_NS}}}tcStyle")
            fill = ET.SubElement(cell_style, f"{{{main.A_NS}}}fill")
            solid_fill = ET.SubElement(fill, f"{{{main.A_NS}}}solidFill")
            ET.SubElement(solid_fill, f"{{{main.A_NS}}}srgbClr", {"val": color})

            rewritten = self.directory / f"custom-table-{index}-rewritten.pptx"
            with zipfile.ZipFile(source) as source_archive, zipfile.ZipFile(
                rewritten, "w"
            ) as target_archive:
                for entry in source_archive.infolist():
                    data = source_archive.read(entry.filename)
                    if entry.filename == "ppt/tableStyles.xml":
                        data = ET.tostring(
                            styles_root,
                            encoding="utf-8",
                            xml_declaration=True,
                        )
                    elif entry.filename == "ppt/slides/slide1.xml":
                        slide_xml = ET.fromstring(data)
                        style_id_element = slide_xml.find(
                            f".//{{{main.A_NS}}}tableStyleId"
                        )
                        style_id_element.text = style_id
                        data = ET.tostring(
                            slide_xml,
                            encoding="utf-8",
                            xml_declaration=True,
                        )
                    target_archive.writestr(entry, data)
            rewritten.replace(source)
            sources.append(source)

        output = self.directory / "custom-table-styles-merged.pptx"
        merge_presentations(sources, output)
        Presentation(output)

        with zipfile.ZipFile(output) as archive:
            output_styles = ET.fromstring(archive.read("ppt/tableStyles.xml"))
            styles_by_id = {
                style.get("styleId"): style
                for style in output_styles.findall(
                    f"{{{main.A_NS}}}tblStyle"
                )
            }
            slide_style_ids = [
                ET.fromstring(archive.read(f"ppt/slides/slide{slide_number}.xml"))
                .find(f".//{{{main.A_NS}}}tableStyleId")
                .text
                for slide_number in (1, 2)
            ]

        self.assertEqual(len(set(slide_style_ids)), 2)
        self.assertEqual(
            [
                styles_by_id[style_id].find(
                    f".//{{{main.A_NS}}}srgbClr"
                ).get("val")
                for style_id in slide_style_ids
            ],
            list(colors),
        )

    def test_speaker_notes_are_preserved_for_repeated_source_decks(self):
        source = self.make_deck(self.directory / "with-notes.pptx", ["Slide"])
        presentation = Presentation(source)
        presentation.slides[0].notes_slide.notes_text_frame.text = "Speaker note"
        presentation.save(source)

        output = self.directory / "with-notes-merged.pptx"
        merge_presentations([source, source], output)
        merged = Presentation(output)

        self.assertEqual(len(merged.slides), 2)
        self.assertEqual(
            [slide.notes_slide.notes_text_frame.text for slide in merged.slides],
            ["Speaker note", "Speaker note"],
        )
        with zipfile.ZipFile(output) as archive:
            self.assertTrue(any(name.startswith("ppt/notesSlides/") for name in archive.namelist()))
            for slide_number in (1, 2):
                relationships = ET.fromstring(
                    archive.read(f"ppt/slides/_rels/slide{slide_number}.xml.rels")
                )
                notes_relationship = next(
                    relation
                    for relation in relationships.findall(
                        f"{{{main.REL_NS}}}Relationship"
                    )
                    if relation.get("Type", "").endswith("/notesSlide")
                )
                notes_part = main.PptxPackageMerger._resolve_target(
                    f"ppt/slides/slide{slide_number}.xml",
                    notes_relationship.get("Target"),
                )
                notes_rels = ET.fromstring(
                    archive.read(main.PptxPackageMerger._rels_name(notes_part))
                )
                back_reference = next(
                    relation
                    for relation in notes_rels.findall(
                        f"{{{main.REL_NS}}}Relationship"
                    )
                    if relation.get("Type", "").endswith("/slide")
                )
                self.assertEqual(
                    main.PptxPackageMerger._resolve_target(
                        notes_part, back_reference.get("Target")
                    ),
                    f"ppt/slides/slide{slide_number}.xml",
                )

    def test_master_and_layout_ids_are_unique_across_merged_decks(self):
        first = self.make_deck(self.directory / "first.pptx", ["First"])
        second = self.make_deck(self.directory / "second.pptx", ["Second"])
        output = self.directory / "two-decks.pptx"
        merge_presentations([first, second], output)
        merged = Presentation(output)

        self.assertEqual(len(merged.slide_masters), 1)
        with zipfile.ZipFile(output) as archive:
            presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
            master_parts = [
                name
                for name in archive.namelist()
                if name.startswith("ppt/slideMasters/")
                and name.endswith(".xml")
            ]
            package_ids = [
                int(node.get("id"))
                for node in presentation.findall(
                    f"{{{main.P_NS}}}sldMasterIdLst/{{{main.P_NS}}}sldMasterId"
                )
            ]
            for name in archive.namelist():
                if not name.startswith("ppt/slideMasters/") or not name.endswith(".xml"):
                    continue
                master = ET.fromstring(archive.read(name))
                package_ids.extend(
                    int(node.get("id"))
                    for node in master.findall(
                        f"{{{main.P_NS}}}sldLayoutIdLst/{{{main.P_NS}}}sldLayoutId"
                    )
                )

        self.assertEqual(len(master_parts), 1)
        self.assertEqual(len(package_ids), len(set(package_ids)))

    def test_slide_relationship_targets_the_merged_slide(self):
        source = self.make_deck(self.directory / "linked.pptx", ["First", "Second"])
        rewritten = self.directory / "linked-with-navigation.pptx"
        with zipfile.ZipFile(source) as source_archive, zipfile.ZipFile(rewritten, "w") as rewritten_archive:
            for entry in source_archive.infolist():
                data = source_archive.read(entry.filename)
                if entry.filename == "ppt/slides/_rels/slide1.xml.rels":
                    relationships = ET.fromstring(data)
                    ET.SubElement(
                        relationships,
                        f"{{{main.REL_NS}}}Relationship",
                        {
                            "Id": "rId999",
                            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
                            "Target": "slide2.xml",
                        },
                    )
                    data = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
                rewritten_archive.writestr(entry, data)
        rewritten.replace(source)

        output = self.directory / "linked-merged.pptx"
        merge_presentations([source], output)

        with zipfile.ZipFile(output) as archive:
            relationships = ET.fromstring(archive.read("ppt/slides/_rels/slide1.xml.rels"))
            slide_relationship = next(
                relation
                for relation in relationships.findall(f"{{{main.REL_NS}}}Relationship")
                if relation.get("Id") == "rId999"
            )
            target_part = posixpath.normpath(
                posixpath.join("ppt/slides", slide_relationship.get("Target"))
            )
            self.assertIn(target_part, ordered_slide_parts(output))
            self.assertFalse(any("deck1_slide2.xml" in name for name in archive.namelist()))

    def test_preserves_picture_package_relationship(self):
        image_path = self.directory / "pixel.png"
        image_path.write_bytes(ONE_PIXEL_PNG)
        presentation = Presentation()
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_picture(str(image_path), 1000, 1000, width=500000)
        source = self.directory / "picture.pptx"
        presentation.save(source)

        output = self.directory / "picture-merged.pptx"
        merge_presentations([source], output)
        merged = Presentation(output)

        self.assertEqual(sum(shape.shape_type == 13 for shape in merged.slides[0].shapes), 1)
        with zipfile.ZipFile(output) as archive:
            self.assertIsNone(archive.testzip())
            self.assertTrue(any(name.startswith("ppt/media/") for name in archive.namelist()))

    def test_duplicates_are_kept_unless_requested(self):
        source = self.make_deck(self.directory / "same.pptx", ["Repeated"])
        kept = self.directory / "kept.pptx"
        deduplicated = self.directory / "deduplicated.pptx"

        merge_presentations([source, source], kept)
        skipped_slides = merge_presentations([source, source], deduplicated, deduplicate=True)

        self.assertEqual(len(Presentation(kept).slides), 2)
        self.assertEqual(len(Presentation(deduplicated).slides), 1)
        self.assertEqual(skipped_slides, [(2, 1)])

    def test_mixed_slide_sizes_are_scaled_to_fit_output_canvas(self):
        first = self.make_deck(self.directory / "portrait-ratio.pptx", ["First"])
        first_presentation = Presentation(first)
        first_presentation.slide_width = Inches(10)
        first_presentation.slide_height = Inches(7.5)
        first_presentation.save(first)

        second = self.make_deck(self.directory / "wide.pptx", ["Second"])
        second_presentation = Presentation(second)
        second_presentation.slide_width = Inches(13.333333)
        second_presentation.slide_height = Inches(7.5)
        second_title = second_presentation.slides[0].shapes.title
        second_title.left = Inches(2)
        second_title.width = Inches(6)
        second_presentation.save(second)

        output = self.directory / "scaled.pptx"
        merge_presentations([first, second], output)
        merged = Presentation(output)

        self.assertEqual(merged.slide_width, Inches(10))
        self.assertEqual(merged.slides[1].shapes.title.left, round(Inches(2) * 0.75))
        self.assertEqual(merged.slides[1].shapes.title.width, round(Inches(6) * 0.75))

    def test_scaling_preserves_markup_compatibility_prefix_values(self):
        first = self.make_deck(self.directory / "standard.pptx", ["First"])
        first_presentation = Presentation(first)
        first_presentation.slide_width = Inches(10)
        first_presentation.slide_height = Inches(7.5)
        first_presentation.save(first)

        source = self.make_deck(self.directory / "wide-with-extensions.pptx", ["Second"])
        source_presentation = Presentation(source)
        source_presentation.slide_width = Inches(13.333333)
        source_presentation.slide_height = Inches(7.5)
        source_presentation.save(source)

        rewritten = self.directory / "wide-with-extension-prefixes.pptx"
        with zipfile.ZipFile(source) as source_archive, zipfile.ZipFile(rewritten, "w") as target_archive:
            for entry in source_archive.infolist():
                data = source_archive.read(entry.filename)
                if entry.filename == "ppt/slides/slide1.xml":
                    data = data.replace(
                        b"<p:sld ",
                        b'<p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                        b'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" '
                        b'mc:Ignorable="p14" ',
                        1,
                    )
                    data = data.replace(
                        b"</p:sld>",
                        b'<mc:AlternateContent><mc:Choice Requires="p14"><p14:ext/></mc:Choice>'
                        b"<mc:Fallback/></mc:AlternateContent></p:sld>",
                        1,
                    )
                target_archive.writestr(entry, data)
        rewritten.replace(source)

        output = self.directory / "extension-prefixes-merged.pptx"
        merge_presentations([first, source], output)

        with zipfile.ZipFile(output) as archive:
            scaled_slide = archive.read("ppt/slides/slide2.xml")
        self.assertIn(b"xmlns:p14=", scaled_slide)
        self.assertIn(b'mc:Ignorable="p14"', scaled_slide)
        self.assertIn(b'Requires="p14"', scaled_slide)

    def test_identity_scale_leaves_source_xml_unchanged(self):
        source_xml = (
            f'<p:sld xmlns:p="{main.P_NS}" xmlns:p14="urn:test:p14" '
            f'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
            f'mc:Ignorable="p14"/>'
        ).encode("utf-8")
        self.assertIs(main._scale_xml_part(source_xml, 1, 0, 0), source_xml)

    def test_scaling_covers_grouped_text_tables_and_typographic_metrics(self):
        xml = f"""<p:sld xmlns:p="{main.P_NS}" xmlns:a="{main.A_NS}">
<p:cSld><p:spTree>
<p:nvGrpSpPr/><p:grpSpPr/>
<p:grpSp><p:nvGrpSpPr/><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000" cy="2000"/><a:chOff x="0" y="0"/><a:chExt cx="2000" cy="2000"/></a:xfrm></p:grpSpPr>
<p:sp><p:spPr><a:xfrm><a:off x="200" y="400"/><a:ext cx="400" cy="500"/></a:xfrm></p:spPr>
<p:txBody><a:bodyPr lIns="100" rIns="100" tIns="100" bIns="100"/><a:p><a:pPr><a:lnSpc><a:spcPts val="1200"/></a:lnSpc><a:tabLst><a:tab pos="200"/></a:tabLst></a:pPr><a:r><a:rPr sz="4000"/><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>
</p:grpSp>
<p:graphicFrame><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000" cy="1000"/></p:xfrm><a:graphic><a:graphicData>
<a:tbl><a:tblGrid><a:gridCol w="1000"/></a:tblGrid><a:tr h="800"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="3000"/><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr marL="100" marR="100" marT="100" marB="100"/></a:tc></a:tr></a:tbl>
</a:graphicData></a:graphic></p:graphicFrame>
</p:spTree></p:cSld></p:sld>""".encode("utf-8")

        scaled = ET.fromstring(main._scale_xml_part(xml, 0.5))
        namespace = {"p": main.P_NS, "a": main.A_NS}
        group = scaled.find(".//p:grpSp", namespace)
        self.assertEqual(group.find("./p:grpSpPr/a:xfrm/a:ext", namespace).get("cx"), "1000")
        self.assertEqual(group.find("./p:sp/p:spPr/a:xfrm/a:ext", namespace).get("cx"), "400")
        self.assertEqual(group.find(".//a:rPr", namespace).get("sz"), "2000")
        self.assertEqual(group.find(".//a:bodyPr", namespace).get("lIns"), "50")
        self.assertEqual(group.find(".//a:spcPts", namespace).get("val"), "600")
        self.assertEqual(group.find(".//a:tab", namespace).get("pos"), "100")
        grid_column = scaled.find(".//a:gridCol", namespace)
        table_row = scaled.find(".//a:tr", namespace)
        table_cell = scaled.find(".//a:tcPr", namespace)
        self.assertEqual(grid_column.get("w"), "500")
        self.assertEqual(table_row.get("h"), "400")
        self.assertEqual(table_cell.get("marL"), "50")

        chart_xml = (
            f'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
            f'xmlns:a="{main.A_NS}"><c:txPr><a:p><a:pPr><a:defRPr sz="4000"/>'
            f"</a:pPr></a:p></c:txPr></c:chartSpace>"
        ).encode("utf-8")
        scaled_chart = ET.fromstring(main._scale_xml_part(chart_xml, 0.5))
        self.assertEqual(scaled_chart.find(".//a:defRPr", namespace).get("sz"), "2000")

    def test_inherited_layout_placeholders_are_scaled(self):
        first = self.make_deck(self.directory / "standard-placeholder.pptx", ["First"])
        first_presentation = Presentation(first)
        first_presentation.slide_width = Inches(10)
        first_presentation.slide_height = Inches(7.5)
        first_presentation.save(first)

        second = self.directory / "wide-placeholder.pptx"
        second_presentation = Presentation()
        second_slide = second_presentation.slides.add_slide(second_presentation.slide_layouts[2])
        second_slide.shapes.title.text = "Second"
        second_presentation.slide_width = Inches(13.333333)
        second_presentation.slide_height = Inches(7.5)
        second_presentation.save(second)

        with zipfile.ZipFile(second) as source_archive:
            source_slide_rels = ET.fromstring(
                source_archive.read("ppt/slides/_rels/slide1.xml.rels")
            )
            source_layout_target = next(
                relation.get("Target")
                for relation in source_slide_rels.findall(f"{{{main.REL_NS}}}Relationship")
                if relation.get("Type", "").endswith("/slideLayout")
            )
            source_layout_part = posixpath.normpath(
                posixpath.join("ppt/slides", source_layout_target)
            )
            source_layout = ET.fromstring(source_archive.read(source_layout_part))

        def title_placeholder_x(layout):
            for shape in layout.findall(f".//{{{main.P_NS}}}sp"):
                placeholder = shape.find(f".//{{{main.P_NS}}}ph")
                if placeholder is not None and placeholder.get("type") == "title":
                    transform = shape.find(
                        f"./{{{main.P_NS}}}spPr/{{{main.A_NS}}}xfrm/{{{main.A_NS}}}off"
                    )
                    if transform is not None:
                        return int(transform.get("x"))
            self.fail("The source layout has no positioned title placeholder.")

        source_x = title_placeholder_x(source_layout)
        output = self.directory / "scaled-placeholder.pptx"
        merge_presentations([first, second], output)

        with zipfile.ZipFile(output) as archive:
            output_slide_rels = ET.fromstring(
                archive.read("ppt/slides/_rels/slide2.xml.rels")
            )
            output_layout_target = next(
                relation.get("Target")
                for relation in output_slide_rels.findall(f"{{{main.REL_NS}}}Relationship")
                if relation.get("Type", "").endswith("/slideLayout")
            )
            output_layout_part = posixpath.normpath(
                posixpath.join("ppt/slides", output_layout_target)
            )
            output_layout = ET.fromstring(archive.read(output_layout_part))

        self.assertEqual(title_placeholder_x(output_layout), round(source_x * 0.75))

    def test_table_chart_and_typographic_metrics_scale_with_slides(self):
        first = self.make_deck(self.directory / "standard-table-chart.pptx", ["First"])
        first_presentation = Presentation(first)
        first_presentation.slide_width = Inches(10)
        first_presentation.slide_height = Inches(7.5)
        first_presentation.save(first)

        second = self.directory / "wide-table-chart.pptx"
        second_presentation = Presentation()
        second_presentation.slide_width = Inches(13.333333)
        second_presentation.slide_height = Inches(7.5)
        slide = second_presentation.slides.add_slide(second_presentation.slide_layouts[6])
        table = slide.shapes.add_table(1, 2, Inches(1), Inches(1), Inches(6), Inches(1)).table
        table.columns[0].width = Inches(2)
        table.columns[1].width = Inches(4)
        chart_data = CategoryChartData()
        chart_data.categories = ["A", "B"]
        chart_data.add_series("Series", [1, 2])
        chart = slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(1),
            Inches(3),
            Inches(6),
            Inches(3),
            chart_data,
        ).chart
        chart.has_title = True
        chart.chart_title.text_frame.text = "Chart"
        chart.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
        text_shape = slide.shapes.add_textbox(
            Inches(1), Inches(6), Inches(5), Inches(1)
        )
        text_shape.text_frame.margin_left = Inches(0.2)
        paragraph = text_shape.text_frame.paragraphs[0]
        paragraph.line_spacing = Pt(24)
        paragraph.add_run().text = "Scale metrics"
        second_presentation.save(second)

        output = self.directory / "scaled-table-chart.pptx"
        merge_presentations([first, second], output)
        merged = Presentation(output)
        merged_shapes = merged.slides[1].shapes
        merged_table = next(shape.table for shape in merged_shapes if shape.has_table)
        merged_chart_shape = next(shape for shape in merged_shapes if shape.has_chart)

        self.assertEqual(merged_table.columns[0].width, round(Inches(2) * 0.75))
        self.assertEqual(merged_chart_shape.width, round(Inches(6) * 0.75))
        with zipfile.ZipFile(output) as archive:
            slide_rels = ET.fromstring(archive.read("ppt/slides/_rels/slide2.xml.rels"))
            chart_target = next(
                relation.get("Target")
                for relation in slide_rels.findall(f"{{{main.REL_NS}}}Relationship")
                if relation.get("Type", "").endswith("/chart")
            )
            chart_part = posixpath.normpath(
                posixpath.join("ppt/slides", chart_target)
            )
            chart_xml = ET.fromstring(archive.read(chart_part))
            slide_xml = ET.fromstring(archive.read("ppt/slides/slide2.xml"))
        self.assertIn(
            "1500",
            {
                element.get("sz")
                for element in chart_xml.iter()
                if element.tag in {f"{{{main.A_NS}}}rPr", f"{{{main.A_NS}}}defRPr"}
            },
        )
        text_shape_xml = next(
            shape
            for shape in slide_xml.findall(
                f".//{{{main.P_NS}}}sp"
            )
            if any(
                text.text == "Scale metrics"
                for text in shape.findall(f".//{{{main.A_NS}}}t")
            )
        )
        body_properties = text_shape_xml.find(f".//{{{main.A_NS}}}bodyPr")
        point_spacing = text_shape_xml.find(f".//{{{main.A_NS}}}spcPts")
        self.assertEqual(
            int(body_properties.get("lIns")),
            round(Inches(0.2) * 0.75),
        )
        self.assertEqual(point_spacing.get("val"), "1800")


if __name__ == "__main__":
    unittest.main()
