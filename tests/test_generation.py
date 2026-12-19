import io
import runpy
import unittest
from pathlib import Path
from unittest.mock import patch

from pptx import Presentation

api = runpy.run_path(str(Path(__file__).parents[1] / "api/generate-ppt.py"))


class GenerationTests(unittest.TestCase):
    def setUp(self):
        deck = Presentation()
        for text in ("{{DATE}}", "{{LYRICS}}", "Prayer", "{{LYRICS}}"):
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide.shapes.add_textbox(0, 0, 8000000, 5000000).text = text
            if text == "{{LYRICS}}":
                slide.shapes.add_textbox(0, 0, 8000000, 500000).text = "{{TITLE}}"
        stream = io.BytesIO()
        deck.save(stream)
        download = patch("requests.get")
        self.response = download.start().return_value
        self.addCleanup(download.stop)
        self.response.content = stream.getvalue()

    def test_slide_order_and_optional_hymns(self):
        structure = [
            dict(type="hymn", label="Entrance", slide_index="1"),
            dict(type="hymn", label="Extra", isOptional=True),
            dict(type="hymn", label="Another", slide_index=None),
            dict(type="prayer", slide_index=2),
            dict(type="hymn", label="Final", slide_index=3),
        ]
        sections = [
            dict(name=name, song=dict(title=name, lyrics=[
                dict(label="Verse", text=line) for line in lines
            ]))
            for name, lines in [("Entrance", "AB"), ("Extra", "CD"),
                                ("Another", "E"), ("Final", "F")]
        ]
        for mode in ("fixed_split", "auto_fit"):
            with self.subTest(mode=mode):
                result = api["generate_presentation"](
                    "template", "Sunday", sections, structure=structure, formatting_mode=mode
                )
                slides = Presentation(result).slides
                self.assertEqual([s.shapes[0].text for s in slides],
                                 ["Sunday", "A", "B", "C", "D", "E", "Prayer", "F"])
                self.assertEqual([s.shapes[1].text for s in slides if len(s.shapes) == 2],
                                 ["Entrance", "Entrance", "Extra", "Extra", "Another", "Final"])

    def test_invalid_index(self):
        with self.assertRaisesRegex(api["TemplateError"], "Invalid slide index"):
            api["generate_presentation"]("template", "", [], structure=[
                dict(type="hymn", label="Entrance", slide_index="unknown")
            ])

    def test_invalid_download(self):
        self.response.content = b"<html>Missing</html>"
        with self.assertRaisesRegex(api["TemplateError"], "valid PPTX"):
            api["generate_presentation"]("template", "", [])
