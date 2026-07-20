import unittest
from pathlib import Path
import tempfile
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx_to_markdown.converter import PowerPointConverter


class TestPowerPointConverter(unittest.TestCase):

    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.temp_dir.cleanup()

    def create_test_presentation(self, filename):
        """Create a simple test presentation"""
        prs = Presentation()
        blank_slide_layout = prs.slide_layouts[6]

        # Slide 1 - with text
        slide = prs.slides.add_slide(blank_slide_layout)
        text_box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(2))
        text_frame = text_box.text_frame
        p = text_frame.paragraphs[0]
        p.text = "Title Slide"
        p.level = 0

        # Add more paragraphs
        p = text_frame.add_paragraph()
        p.text = "Subtitle"
        p.level = 1

        filepath = Path(self.temp_dir.name) / filename
        prs.save(str(filepath))
        return str(filepath)

    def test_converter_initialization(self):
        """Test converter initialization"""
        pptx_file = self.create_test_presentation("test.pptx")
        converter = PowerPointConverter(pptx_file)
        self.assertIsNotNone(converter.presentation)

    def test_file_not_found(self):
        """Test error when file doesn't exist"""
        with self.assertRaises(FileNotFoundError):
            PowerPointConverter("nonexistent_file.pptx")

    def test_convert_to_markdown(self):
        """Test conversion to markdown"""
        pptx_file = self.create_test_presentation("test.pptx")
        converter = PowerPointConverter(pptx_file)
        markdown = converter.convert_to_markdown()
        self.assertIsInstance(markdown, str)
        self.assertGreater(len(markdown), 0)

    def test_save_to_file(self):
        """Test saving markdown to file"""
        pptx_file = self.create_test_presentation("test.pptx")
        converter = PowerPointConverter(pptx_file)

        output_file = Path(self.temp_dir.name) / "output.md"
        converter.save_to_file(str(output_file))

        self.assertTrue(output_file.exists())
        with open(output_file, 'r', encoding='utf-8') as f:
            content = f.read()
            self.assertGreater(len(content), 0)


if __name__ == '__main__':
    unittest.main()
