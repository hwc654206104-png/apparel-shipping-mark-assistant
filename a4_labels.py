"""A4 portrait: six product positions, two identical copies per carton."""
from __future__ import annotations

import copy
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, Border, PatternFill
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.worksheet.pagebreak import Break, RowBreak
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D

TEMPLATE_NAME = 'A4双份六行模板.xlsx'
FIELDS = {'consignee': '收货人名称', 'address': '收货地址', 'factory': '工厂代码'}


def is_a4(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return str(wb.active['A1'].value or '').lstrip().startswith('CONSIGNEE')
    finally:
        wb.close()


def validate(ws):
    if not str(ws['A1'].value or '').lstrip().startswith('CONSIGNEE') or ws['A3'].value != 'SKU\n货号':
        raise ValueError('请选择 A4 双份六行模板。')
    # Each barcode is bounded by its own two-row merged cell.
    for r in range(4, 16, 2):
        if f'F{r}:F{r+1}' not in {str(m) for m in ws.merged_cells.ranges}:
            raise ValueError('A4 模板需要六个独立条码格，请使用内置六行模板。')


def make_template(source, output):
    """Keep supplied widths, styles and physical height; divide four rows into six."""
    srcbook = openpyxl.load_workbook(source, rich_text=True)
    src = srcbook.active
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '箱唛'
    wb._named_styles[0].font = copy.copy(srcbook._named_styles[0].font)
    for key, dim in src.column_dimensions.items():
        if key in 'ABCDEFGH':
            ws.column_dimensions[key] = copy.copy(dim)
    for attr in ('page_setup', 'page_margins', 'print_options', 'sheet_format'):
        setattr(ws, attr, copy.copy(getattr(src, attr)))
    ws.sheet_properties.pageSetUpPr = copy.copy(src.sheet_properties.pageSetUpPr)
    def style(target, origin):
        for attr in ('font', 'fill', 'border', 'alignment', 'protection'):
            setattr(target, attr, copy.copy(getattr(origin, attr)))
        target.number_format = origin.number_format
    # Twelve subrows permit six product cells and four unchanged right-hand blocks.
    mapping = {1: 1, 2: 2, 3: 3, **{r: 4 for r in range(4, 16)}, 16: 8, 17: 9}
    for off in (0, 18):
        for r, sr in mapping.items():
            height = src.row_dimensions[sr].height
            ws.row_dimensions[r+off].height = height / 3 if 4 <= r <= 15 else height
            for col in range(1, 9):
                a, b = src.cell(sr, col), ws.cell(r+off, col)
                style(b, a)
        merges = ['A1:F2', 'G1:H2', 'A3:B3', 'G3:H3', 'G4:H6', 'G7:H9', 'G10:H12', 'G13:G15', 'H13:H15', 'A16:D16', 'G16:H16', 'A17:H17']
        for r in range(4, 16, 2):
            merges.extend([f'A{r}:B{r+1}'] + [f'{c}{r}:{c}{r+1}' for c in 'CDEF'])
        for area in merges:
            ws.merge_cells(re.sub(r'\d+', lambda m: str(int(m[0])+off), area))
        for dst, source_cell in {'A1':'A1','G1':'G1','A3':'A3','C3':'C3','D3':'D3','E3':'E3','F3':'F3','G3':'G3','G4':'G4','G7':'G5','G10':'G6','G13':'G7','H13':'H7','A16':'A8','G16':'G8','A17':'A9'}.items():
            target = ws.cell(ws[dst].row+off, ws[dst].column)
            target.value = copy.deepcopy(src[source_cell].value)
            style(target, src[source_cell])
        ws.cell(16+off, 5, f'=SUM(E{4+off}:E{15+off})')
        for r in range(4, 16, 2):
            for col in (1, 3, 4, 5, 6):
                ws.cell(r+off,col).alignment = Alignment(horizontal='center',vertical='center',wrap_text=True)
    ws.row_dimensions[18].height = src.row_dimensions[10].height
    ws.merge_cells('A18:H18')
    for row in ws.iter_rows(min_row=18,max_row=18,max_col=8):
        for cell in row:
            cell.border=Border()
            cell.fill=PatternFill()
    ws.sheet_view.showGridLines = False
    _print(ws, 1)
    wb.save(output)
    _preserve_whitespace(output)
    srcbook.close()


def _preserve_whitespace(path):
    # Excel rejects whitespace-only rich-text runs without xml:space, although
    # openpyxl reads them back. Keep line breaks and underlined blanks explicit.
    with zipfile.ZipFile(path) as archive:
        parts = {name:archive.read(name) for name in archive.namelist()}
    for name, raw in list(parts.items()):
        if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
            root = ET.fromstring(raw)
            for text in root.iter('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t'):
                text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            parts[name] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name, raw in parts.items():
            archive.writestr(name, raw)


def _replace_runs(value, replacements):
    """Replace text within rich-text runs without flattening their fonts."""
    result = copy.deepcopy(value)
    if not isinstance(result, CellRichText):
        for old, new in replacements:
            result = str(result).replace(old, str(new), 1)
        return result
    for old, new in replacements:
        text = str(result)
        start = text.find(old)
        if start < 0:
            raise ValueError(f'模板缺少字段占位内容：{old!r}')
        end = start + len(old)
        pos = 0
        runs = []
        inserted = False
        for run in result:
            raw = run if isinstance(run, str) else run.text
            stop = pos + len(raw)
            def append(part):
                if part:
                    runs.append(part if isinstance(run, str) else TextBlock(copy.copy(run.font), part))
            if stop <= start or pos >= end:
                runs.append(copy.deepcopy(run))
            else:
                append(raw[:max(0, start-pos)])
                if not inserted:
                    append(str(new))
                    inserted = True
                append(raw[max(0,end-pos):])
            pos = stop
        result = CellRichText(runs)
    return result


def _fill(template_values, box, review, batch, serial, total, tare):
    result = {}
    def put(ref, replacements):
        result[ref] = _replace_runs(template_values[ref], replacements)
    put('A1', [(str(template_values['A1']).split('\n')[-1], batch['consignee'].strip())])
    address = str(template_values['G1'])
    put('G1', [(address[address.index('\n')+1:], batch['address'].strip())])
    put('G3', [(re.search(r'0+', str(template_values['G3']))[0], review.order)])
    # Preserve the separate underlined number runs on either side of the slash.
    result['G4'] = copy.deepcopy(template_values['G4'])
    number_runs = [r for r in result['G4'] if isinstance(r, TextBlock) and r.font.u == 'single']
    if len(number_runs) != 2:
        raise ValueError('模板箱号应保留两个带下划线的数字位置。')
    number_runs[0].text, number_runs[1].text = f'  {serial}  ', f'  {total}  '
    put('G7', [(re.search(r'0+', str(template_values['G7']))[0], batch['factory'].strip())])
    mixed = len({i.sku for i in box.items}) >= 2
    result['G10'] = copy.deepcopy(template_values['G10'])
    symbols = [r for r in result['G10'] if isinstance(r, TextBlock) and r.font.rFont == 'Wingdings']
    for index, run in enumerate(symbols):
        run.font = copy.copy(run.font)
        run.font.rFont = 'Segoe UI Symbol'
        run.text = '☑' if mixed == (index == 0) else '☐'
    put('G13', [('0', f'{box.gross:g}')])
    put('H13', [('0', f'{box.gross-tare:g}')])
    for ref in ('G13', 'H13'):
        for run in result[ref]:
            if not isinstance(run, TextBlock):
                continue
            if run.font.u == 'single':
                run.text = run.text.strip() or ' '
            elif '\n' in run.text:
                run.text = run.text.rstrip() + '\n'
    result['G16'] = copy.deepcopy(template_values['G16'])
    dimensions = iter(('50', '40', '40'))
    for run in result['G16']:
        if isinstance(run, TextBlock) and run.text.strip() == '0':
            run.text = next(dimensions)
    return result


def _print(ws, count):
    ws.print_area = f'A1:H{count*35}'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.paperSize = '9'
    ws.page_setup.scale = 50
    ws.page_setup.fitToWidth = 0
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.row_breaks = RowBreak()
    for page in range(1, count):
        ws.row_breaks.append(Break(id=page*35))


def read_colors(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    colors = {}
    try:
        for ws in wb:
            for _, code, name in ws.iter_rows(min_row=3, max_col=3, values_only=True):
                if code and name:
                    key = str(code).strip().upper()
                    name = str(name).strip()
                    if key in colors and colors[key] != name:
                        raise ValueError(f'颜色缩写 {key} 有多个不同名称。')
                    colors[key] = name
    finally:
        wb.close()
    return colors


def product(sku, colors):
    parts = sku.split('-')
    sizes = {'XS', 'S', 'M', 'L', 'XL', 'XXL', 'XXXL', '2XL', '3XL', '4XL', '5XL', 'XXS'}
    # -EX is a product suffix rather than the size. Other unknown shapes stop.
    index = len(parts)-2 if parts[-1].upper() == 'EX' else len(parts)-1
    if index < 2 or parts[index].upper() not in sizes:
        raise ValueError(f'{sku} 无法确定尺码，请核对 SKU。')
    code = parts[index-1].upper()
    if code not in colors:
        raise ValueError(f'颜色表缺少 {sku} 的颜色 {code}。')
    return colors[code], parts[index]


def check_batch(batch, review):
    import engine
    issues = []
    for key, label in FIELDS.items():
        if not str(batch.get(key, '')).strip():
            issues.append(engine.Issue('错误', '请填写本批' + label + '。'))
    path = batch.get('colors', '')
    if not path or not Path(path).is_file():
        issues.append(engine.Issue('错误', '请选择 MO 颜色对照表。'))
    else:
        colors = read_colors(path)
        for sku in sorted({i.sku for b in review.cartons for i in b.items}):
            try:
                product(sku, colors)
            except ValueError as exc:
                issues.append(engine.Issue('错误', str(exc)))
    return issues


def build(review, template, output, tare, selected, progress, batch):
    from adaptive_labels import build as adaptive_build
    return adaptive_build(review, template, output, tare, selected, progress, batch)
