"""Business-level regressions using generated fictional data only."""
from pathlib import Path
import copy
import io
import sys
import tempfile
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from PySide6.QtWidgets import QApplication
from PIL import Image
import openpyxl
import engine
from scripts.create_demo import create_demo


class WorkflowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])
        cls.temp = tempfile.TemporaryDirectory()
        cls.folder = Path(cls.temp.name)
        cls.manifest = create_demo(cls.folder)

    @classmethod
    def tearDownClass(cls):
        cls.temp.cleanup()

    def review(self):
        return engine.analyze(self.folder / 'packing.xlsx', self.folder / 'barcodes.xlsx')

    def test_a4_adaptive_output_preserves_original_images(self):
        review = self.review()
        self.assertFalse(review.errors)
        self.assertEqual(review.qty, 370)
        batch = dict(self.manifest['batch'], colors=str(self.folder / 'colors.xlsx'))
        result = engine.generate(review, ROOT / 'assets/A4双份六行模板.xlsx', self.folder / 'output',
                                 make_pdf=False, batch=batch)
        sheet = openpyxl.load_workbook(result.xlsx, rich_text=True).active
        self.assertEqual(sheet.max_row, 393)
        self.assertEqual(len(sheet._images), 24)
        self.assertEqual([b.id for b in sheet.row_breaks.brk], [131, 262])
        self.assertFalse(any(d.has_style for d in sheet.column_dimensions.values()))
        self.assertEqual(str(sheet.page_setup.paperSize), '9')
        self.assertEqual(sheet.page_setup.scale, 50)
        self.assertAlmostEqual(sheet.page_margins.left, sheet.page_margins.right)
        for page, box in enumerate(review.cartons):
            rows = max(4, len(box.items))
            span = 60 // rows
            for half in (0, 66):
                offset = page * 131 + half
                self.assertEqual(sum(m.min_col == 6 and offset + 4 <= m.min_row <= offset + 63
                                     for m in sheet.merged_cells), rows)
                for index, item in enumerate(box.items):
                    self.assertEqual(sheet.cell(offset + 4 + index * span, 1).value, item.sku)
                self.assertIn(f'{page+1}  /  3', str(sheet.cell(offset + 4, 7).value))
        for image in sheet._images:
            marker = image.anchor._from
            page = marker.row // 131
            box = review.cartons[page]
            span = 60 // max(4, len(box.items))
            local = marker.row % 131
            if local >= 66:
                local -= 66
            sku = box.items[(local - 3) // span].sku
            data = image._data()
            self.assertEqual(data, review.barcodes[sku].data)
            picture = Image.open(io.BytesIO(data))
            self.assertAlmostEqual(image.anchor.ext.cx / image.anchor.ext.cy,
                                   picture.width / picture.height, places=4)
            r = marker.row + 1
            self.assertLessEqual(marker.rowOff + image.anchor.ext.cy,
                                 sum(sheet.row_dimensions[k].height for k in range(r, r + span)) * 96 / 72 * 9525 + 2)
        cached = openpyxl.load_workbook(result.xlsx, data_only=True).active
        self.assertEqual([cached.cell(p * 131 + 64, 5).value for p in range(3)], [10, 150, 210])
        self.assertIsNone(result.pdf)

    def test_missing_barcode_blocks_generation(self):
        empty = openpyxl.Workbook()
        empty.active.append(['SKU'])
        path = self.folder / 'empty-barcodes.xlsx'
        empty.save(path)
        review = engine.analyze(self.folder / 'packing.xlsx', path)
        self.assertTrue(review.errors)
        with self.assertRaises(ValueError):
            engine.generate(review, ROOT / 'assets/A4双份六行模板.xlsx', self.folder / 'blocked', make_pdf=False)

    def test_sample_keeps_batch_carton_number_and_avoids_overwrite(self):
        review = self.review()
        batch = dict(self.manifest['batch'], colors=str(self.folder / 'colors.xlsx'))
        kwargs = dict(selected=[review.cartons[2]], make_pdf=False, batch=batch)
        first = engine.generate(review, ROOT / 'assets/A4双份六行模板.xlsx', self.folder / 'sample', **kwargs)
        second = engine.generate(review, ROOT / 'assets/A4双份六行模板.xlsx', self.folder / 'sample', **kwargs)
        self.assertNotEqual(first.xlsx, second.xlsx)
        sheet = openpyxl.load_workbook(first.xlsx, rich_text=True).active
        self.assertIn('3  /  3', str(sheet['G4'].value))
        self.assertEqual(sheet.max_row, 131)


if __name__ == '__main__':
    unittest.main()
