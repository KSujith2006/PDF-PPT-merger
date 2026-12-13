import base64
import tempfile
import unittest
import zipfile
from pathlib import Path

from pptx import Presentation

from main import merge_presentations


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
        self.assertGreaterEqual(len(merged.slide_masters), 2)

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
        merge_presentations([source, source], deduplicated, deduplicate=True)

        self.assertEqual(len(Presentation(kept).slides), 2)
        self.assertEqual(len(Presentation(deduplicated).slides), 1)


if __name__ == "__main__":
    unittest.main()
