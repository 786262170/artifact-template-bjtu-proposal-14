"""Check that the shipped template can be filled without source placeholders."""
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from fill import REFERENCE, fields, fill


class TemplateTest(unittest.TestCase):
    def test_complete_fill_replaces_template_hints(self):
        deck = Presentation(REFERENCE)
        values = {key: '' for key, _, _ in fields(deck)}
        values.update({'8.step3': '核对数据', '13.phase1': '试验',
                       '13.period1': '第一月', '13.period2': '第二月'})
        fill(deck, {'fields': values, 'timeline': [[1, 2], None, None]}, Path.cwd())
        for slide in deck.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    self.assertNotIn('【', shape.text)
        shapes = {shape.shape_id: shape for shape in deck.slides[7].shapes}
        self.assertEqual(shapes[15].text, '3')
        self.assertEqual(shapes[16].text, '核对数据')
        bars = [s.name for s in deck.slides[12].shapes if s.name.startswith('phase-bar-')]
        self.assertEqual(bars, ['phase-bar-1'])

    def test_public_reference_excludes_source_notes_and_pictures(self):
        with ZipFile(REFERENCE) as template:
            self.assertFalse(any(name.startswith(('ppt/notesSlides/', 'ppt/media/'))
                                 for name in template.namelist()))


if __name__ == '__main__':
    unittest.main()
