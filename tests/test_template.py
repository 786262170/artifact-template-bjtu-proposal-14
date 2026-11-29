"""Check that the shipped template can be filled without source placeholders."""
import hashlib
import sys
import unittest
from pathlib import Path
from zipfile import ZipFile

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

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

    def test_original_school_logos(self):
        expected = {
            1: (4216400, 482600, 3771900, 1003300),
            2: (457200, 342900, 2667000, 711200),
            14: (4203700, 762000, 3771900, 1003300),
        }
        digest = '5fc931d4f49c916818b1ed44b64647b1322d5e422ab018b7ffbf9a8e67523f78'
        deck = Presentation(REFERENCE)
        for page, slide in enumerate(deck.slides, 1):
            pictures = [s for s in slide.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
            self.assertEqual(len(pictures), int(page in expected), f'page {page}')
            if pictures:
                logo = pictures[0]
                self.assertEqual(hashlib.sha256(logo.image.blob).hexdigest(), digest)
                self.assertEqual((logo.left, logo.top, logo.width, logo.height), expected[page])
        with ZipFile(REFERENCE) as template:
            self.assertFalse(any(n.startswith('ppt/notesSlides/') for n in template.namelist()))
            media = [n for n in template.namelist() if n.startswith('ppt/media/')]
            self.assertEqual(len(media), 1)
            self.assertEqual(hashlib.sha256(template.read(media[0])).hexdigest(), digest)


if __name__ == '__main__':
    unittest.main()
