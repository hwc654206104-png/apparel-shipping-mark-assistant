"""Create fictional packing, color and barcode workbooks. No customer data."""
from pathlib import Path
import io
import json
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image, ImageDraw, ImageFont
import zxingcpp


def create_demo(destination=None):
    destination = Path(destination or ROOT / 'examples')
    destination.mkdir(parents=True, exist_ok=True)
    skus = [f'DEMO-LE-{color}-{size}' for color, size in
            [('BK', 'S'), ('BK', 'M'), ('NB', 'S'), ('NB', 'M'), ('GR', 'S'), ('GR', 'M')]]
    packing = openpyxl.Workbook()
    sheet = packing.active
    sheet.title = 'Packing'
    sheet.append(['单号：DEMO-ORDER-001', None, None, None])
    sheet.append(['SKU', 'PS', 'CTN. NO.', 'KG'])
    for box, count in enumerate((1, 5, 6), 1):
        for index, sku in enumerate(skus[:count]):
            sheet.append([sku, (index + 1) * 10, f'DEMO-{box}', 12 + box if index == 0 else 0])
    sheet.column_dimensions['A'].width = 28
    packing.save(destination / 'packing.xlsx')

    colors = openpyxl.Workbook()
    sheet = colors.active
    sheet.title = 'Colors'
    sheet.append(['Fictional demo data'])
    sheet.append(['系列', 'SKU缩写', '无缝色号'])
    for code, color in [('BK', '黑色\nBLACK'), ('NB', '海军蓝\nNAVY BLUE'), ('GR', '灰色\nGREY')]:
        sheet.append(['DEMO', code, color])
    colors.save(destination / 'colors.xlsx')

    catalog = openpyxl.Workbook()
    sheet = catalog.active
    sheet.title = 'Barcodes'
    sheet.append(['Size', 'Full SKU', 'Barcode with caption'])
    sheet.column_dimensions['B'].width = 30
    sheet.column_dimensions['C'].width = 60
    for row, sku in enumerate(skus, 2):
        # These are new synthetic Code 128 examples, not replacements for user barcodes.
        code = zxingcpp.create_barcode(sku, zxingcpp.BarcodeFormat.Code128)
        raw = zxingcpp.write_barcode_to_image(code, scale=4, add_hrt=False)
        height, width = memoryview(raw).shape
        bars = Image.frombytes('L', (width, height), bytes(raw)).convert('RGB')
        picture = Image.new('RGB', (width, height + 64), 'white')
        picture.paste(bars, (0, 0))
        draw = ImageDraw.Draw(picture)
        font = ImageFont.load_default(size=30)
        bounds = draw.textbbox((0, 0), sku, font=font)
        draw.text(((width - bounds[2]) / 2, height + 10), sku, fill='black', font=font)
        assert [b.text for b in zxingcpp.read_barcodes(picture)] == [sku]
        data = io.BytesIO()
        picture.save(data, format='PNG')
        image = XLImage(io.BytesIO(data.getvalue()))
        image.width, image.height = 360, 130
        sheet.add_image(image, f'C{row}')
        sheet.cell(row, 1, sku.split('-')[-1])
        sheet.cell(row, 2, sku)
        sheet.row_dimensions[row].height = 105
    catalog.save(destination / 'barcodes.xlsx')
    manifest = {
        'notice': 'Entirely fictional demonstration data; not for commercial shipments.',
        'packing': 'packing.xlsx', 'barcode': 'barcodes.xlsx', 'colors': 'colors.xlsx',
        'batch': {'consignee': 'DEMO APPAREL LLC',
                  'address': 'Demo Warehouse\n100 Example Road\nDemo City, USA',
                  'factory': 'DEMO-FACTORY'},
        'expected': {'cartons': 3, 'product_rows': [1, 5, 6], 'pieces': 370, 'barcode_images': 24}
    }
    (destination / 'manifest.json').write_text(json.dumps(manifest, indent=2, ensure_ascii=False), encoding='utf-8')
    return manifest


if __name__ == '__main__':
    create_demo()
    print('Created fictional inputs under examples/.')
