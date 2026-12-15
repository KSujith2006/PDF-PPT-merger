import base64
import posixpath
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

from pptx import Presentation
from pptx.util import Inches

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

    def test_omitted_speaker_notes_leave_no_slide_relationship(self):
        source = self.make_deck(self.directory / "with-notes.pptx", ["Slide"])
        presentation = Presentation(source)
        presentation.slides[0].notes_slide.notes_text_frame.text = "Speaker note"
        presentation.save(source)

        output = self.directory / "without-notes.pptx"
        merge_presentations([source], output)

        with zipfile.ZipFile(output) as archive:
            relationships = ET.fromstring(archive.read("ppt/slides/_rels/slide1.xml.rels"))
            self.assertFalse(
                any(
                    relation.get("Type", "").endswith("/notesSlide")
                    for relation in relationships.findall(f"{{{main.REL_NS}}}Relationship")
                )
            )
            self.assertFalse(any(name.startswith("ppt/notesSlides/") for name in archive.namelist()))

    def test_master_and_layout_ids_are_unique_across_merged_decks(self):
        first = self.make_deck(self.directory / "first.pptx", ["First"])
        second = self.make_deck(self.directory / "second.pptx", ["Second"])
        output = self.directory / "two-decks.pptx"
        merge_presentations([first, second], output)

        with zipfile.ZipFile(output) as archive:
            presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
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


if __name__ == "__main__":
    unittest.main()
