"""Reusable packing-list -> shipping mark engine. No network or Excel macros."""
from __future__ import annotations

import copy
import csv
import datetime as dt
import io
import json
import math
import os
import posixpath
import re
import subprocess
import sys
import tempfile
import zipfile
from collections import OrderedDict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.worksheet.page import PageMargins
from openpyxl.workbook.properties import CalcProperties
from PIL import Image
import zxingcpp

M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
D = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
HK = dt.timezone(dt.timedelta(hours=8))
SLOTS = ('B16', 'C16', 'D16', 'B17', 'C17', 'D17')


def today():
    return dt.datetime.now(HK).date()


def resource(name):
    return Path(getattr(sys, '_MEIPASS', Path(__file__).parent)) / 'assets' / name


def normalized(value):
    return str(value or '').strip()


def number(value):
    if isinstance(value, bool) or value is None or value == '':
        raise ValueError('缺少数值')
    n = float(str(value).replace(',', '').strip())
    if not math.isfinite(n):
        raise ValueError('无效数值')
    return n


@dataclass
class Issue:
    level: str
    message: str
    location: str = ''


@dataclass
class Item:
    sku: str
    qty: int
    kg: float
    row: int


@dataclass
class Carton:
    name: str
    items: list[Item] = field(default_factory=list)
    gross: float | None = None


@dataclass
class Barcode:
    sku: str
    data: bytes
    width: int
    height: int
    row: int
    sheet: str
    decoded: str | None = None


@dataclass
class Review:
    order: str
    cartons: list[Carton]
    barcodes: dict[str, Barcode]
    issues: list[Issue]
    sheet: str

    @property
    def errors(self):
        return [i for i in self.issues if i.level == '错误']

    @property
    def qty(self):
        return sum(item.qty for box in self.cartons for item in box.items)


@dataclass
class Result:
    xlsx: Path
    pdf: Path | None
    report: Path
    cartons: int
    qty: int
    warnings: list[str]


def _header(ws):
    """Both supplied formats: SKU header in row 2 or order + PS/CTN in row 1."""
    for row in ws.iter_rows(max_row=min(ws.max_row, 30), max_col=min(ws.max_column, 20)):
        tokens = {c.column: re.sub(r'\s+', '', normalized(c.value)).upper() for c in row}
        qty = next((col for col, v in tokens.items() if v in ('PS', 'PCS', 'PIECES', '数量', '件数', 'PS数量') or v.startswith('PS数量')), None)
        box = next((col for col, v in tokens.items() if v.startswith('CTN') or v in ('箱号', 'CARTONNUMBER', 'CARTONNO.')), None)
        kg = next((col for col, v in tokens.items() if v in ('KG', '重量', '毛重', '毛重KG', 'GROSSWEIGHT')), None)
        sku = next((col for col, v in tokens.items() if v in ('SKU', 'PRODUCTSKU', '产品SKU', '货号')), None)
        if qty and box and kg:
            return row[0].row, sku or 1, qty, box, kg
    return None


def read_packing(path, order_override='', sheet_name=''):
    wb = openpyxl.load_workbook(path, data_only=True)
    try:
        matches = [(ws, _header(ws)) for ws in wb if (not sheet_name or ws.title == sheet_name) and _header(ws)]
        if not matches:
            raise ValueError('装箱单中未找到 PS/数量、CTN/箱号、KG 列。请使用已约定的四列表头。')
        if len(matches) > 1:
            raise ValueError('多个工作表包含装箱数据，请在“装箱单工作表”中指定：' + '、'.join(ws.title for ws, _ in matches))
        ws, (head, sku_col, qty_col, box_col, kg_col) = matches[0]
        order = normalized(order_override)
        if not order:
            for row in ws.iter_rows(max_row=head, max_col=min(ws.max_column, 20)):
                for cell in row:
                    match = re.search(r'(?:单号|订单号|ORDER\s*(?:NUMBER|NO\.?))\s*[:：]\s*(.+)', normalized(cell.value), re.I)
                    if match:
                        order = match.group(1).strip()
                        break
                if order:
                    break
        issues = []
        if not order:
            issues.append(Issue('错误', '未找到单号，请在 A1 填写“单号：…”或填写订单号覆盖值。'))
        merged = {}
        for area in ws.merged_cells.ranges:
            if area.min_col <= kg_col <= area.max_col or area.min_col <= box_col <= area.max_col:
                for r in range(area.min_row, area.max_row + 1):
                    for c in (box_col, kg_col):
                        if area.min_col <= c <= area.max_col:
                            merged[(r, c)] = ws.cell(area.min_row, area.min_col).value
        cartons = OrderedDict()
        previous = None
        for r in range(head + 1, ws.max_row + 1):
            sku = normalized(ws.cell(r, sku_col).value)
            raw_qty = ws.cell(r, qty_col).value
            if not sku or sku.upper() in ('TOTAL', '合计', '总计', '汇总'):
                if not sku and raw_qty is not None and not ws.cell(r, box_col).value and not merged.get((r, box_col)):
                    try:
                        subtotal = number(raw_qty)
                        actual = sum(i.qty for b in cartons.values() for i in b.items)
                        if abs(subtotal - actual) > 0.00001:
                            issues.append(Issue('错误', f'表尾数量合计 {subtotal:g} 与明细 {actual:g} 不一致。', f'{ws.title}!{r}'))
                    except ValueError:
                        pass
                continue
            location = f'{ws.title}!第{r}行'
            box = normalized(ws.cell(r, box_col).value or merged.get((r, box_col)))
            if not box:
                issues.append(Issue('错误', f'{sku} 缺少箱号；只允许明确填写或合并单元格中的箱号。', location))
                continue
            try:
                qty = number(raw_qty)
                if qty <= 0 or not qty.is_integer():
                    raise ValueError()
            except ValueError:
                issues.append(Issue('错误', f'{sku} 件数必须为正整数。', location))
                continue
            raw_kg = ws.cell(r, kg_col).value
            inherited = merged.get((r, kg_col))
            try:
                detail_kg = 0.0 if raw_kg is None or raw_kg == '' else number(raw_kg)
                if detail_kg < 0:
                    raise ValueError()
            except ValueError:
                issues.append(Issue('错误', f'{sku} 重量格式不正确。', location))
                continue
            if box not in cartons:
                cartons[box] = Carton(box)
            elif previous is not None and previous != box:
                issues.append(Issue('提示', f'{box} 在多段出现，已按箱号合并，商品按原行序排列。', location))
            current = cartons[box]
            current.items.append(Item(sku, int(qty), detail_kg, r))
            # One positive weight per carton; a merged weight is not counted twice.
            supplied_kg = detail_kg if detail_kg > 0 else (number(inherited) if inherited is not None else None)
            if supplied_kg is not None and supplied_kg > 0:
                if current.gross is None:
                    current.gross = supplied_kg
                elif detail_kg > 0:
                    issues.append(Issue('错误', f'{box} 多行填写了正重量，无法确定整箱毛重；请每箱仅填一次。', location))
                elif abs(current.gross - supplied_kg) > 0.00001:
                    issues.append(Issue('错误', f'{box} 合并区域的重量不一致。', location))
            previous = box
        if not cartons:
            issues.append(Issue('错误', '装箱单没有有效商品行。'))
        for box in cartons.values():
            if box.gross is None:
                issues.append(Issue('错误', f'{box.name} 未提供整箱毛重。'))
            if len(box.items) > 6:
                issues.append(Issue('错误', f'{box.name} 有 {len(box.items)} 行商品，当前模板最多支持 6 行。'))
        # The older DE format puts totals above a separate header.
        if head > 1:
            for column, actual, label in [(qty_col, sum(i.qty for b in cartons.values() for i in b.items), '数量'), (kg_col, sum(b.gross or 0 for b in cartons.values()), '毛重')]:
                raw = ws.cell(head - 1, column).value
                if isinstance(raw, (int, float)) and abs(float(raw) - actual) > 0.005:
                    issues.append(Issue('错误', f'表头{label}合计 {raw:g} 与明细 {actual:g} 不一致。'))
        return order, list(cartons.values()), issues, ws.title
    finally:
        wb.close()


def read_catalog(path, needed):
    """Read both floating pictures and WPS DISPIMG cell pictures without Excel."""
    with zipfile.ZipFile(path) as archive:
        image_ids = {}
        if 'xl/cellimages.xml' in archive.namelist():
            rels_root = ET.fromstring(archive.read('xl/_rels/cellimages.xml.rels'))
            rels = {r.get('Id'): posixpath.normpath(posixpath.join('xl', r.get('Target').lstrip('/'))) for r in rels_root}
            ns = {'d': D, 'a': A}
            for element in ET.fromstring(archive.read('xl/cellimages.xml')):
                desc = element.find('.//d:cNvPr', ns)
                blip = element.find('.//a:blip', ns)
                if desc is not None and blip is not None:
                    target = rels.get(blip.get('{' + R + '}embed'))
                    if target and target in archive.namelist():
                        image_ids[desc.get('name')] = target
        wb = openpyxl.load_workbook(path, data_only=False)
        try:
            candidates = []
            for sheet_index, ws in enumerate(wb):
                rows = {}
                # Identify by full SKU content, never by fuzzy name or color.
                for cells in ws.iter_rows():
                    for cell in cells:
                        sku = normalized(cell.value)
                        if sku in needed:
                            rows.setdefault(cell.row, []).append(sku)
                for image_index, image in enumerate(ws._images):
                    anchor = getattr(image.anchor, '_from', None)
                    if anchor is None:
                        continue
                    row = anchor.row + 1
                    for sku in rows.get(row, []):
                        candidates.append((sheet_index, row, image_index, sku, image._data(), ws.title))
                for row, skus in rows.items():
                    for cell in ws[row]:
                        match = re.search(r'DISPIMG\s*\(\s*"([^"]+)"', str(cell.value), re.I)
                        if match and match.group(1) in image_ids:
                            raw = archive.read(image_ids[match.group(1)])
                            for sku in skus:
                                candidates.append((sheet_index, row, cell.column, sku, raw, ws.title))
            catalog, counts, issues = {}, {}, []
            for _, row, _, sku, raw, sheet in sorted(candidates, key=lambda e: e[:3]):
                counts[sku] = counts.get(sku, 0) + 1
                if sku in catalog:
                    continue
                try:
                    picture = Image.open(io.BytesIO(raw)).convert('RGB')
                    found = zxingcpp.read_barcodes(picture)
                    decoded = found[0].text if len(found) == 1 else None
                    if found and (len(found) != 1 or decoded != sku):
                        issues.append(Issue('错误', f'{sku} 图片解码内容不一致：' + '、'.join(x.text for x in found), f'{sheet}!第{row}行'))
                    elif not found:
                        issues.append(Issue('提示', f'{sku} 原图软件未能解码，需核对图片并试打扫码。', f'{sheet}!第{row}行'))
                    buf = io.BytesIO()
                    picture.save(buf, format='PNG')
                    catalog[sku] = Barcode(sku, buf.getvalue(), picture.width, picture.height, row, sheet, decoded)
                except (OSError, ValueError) as exc:
                    issues.append(Issue('错误', f'{sku} 图片无法读取：{exc}', f'{sheet}!第{row}行'))
            for sku in sorted(needed - catalog.keys()):
                issues.append(Issue('错误', f'条码表缺少 {sku} 的对应图片。'))
            duplicate_keys = [sku for sku, count in counts.items() if count > 1]
            if duplicate_keys:
                issues.append(Issue('提示', f'{len(duplicate_keys)} 个 SKU 有重复图片，已按表内顺序使用首次出现项：' + '、'.join(duplicate_keys)))
            return catalog, issues
        finally:
            wb.close()


def analyze(packing, barcode, order_override='', sheet_name=''):
    order, cartons, issues, sheet = read_packing(packing, order_override, sheet_name)
    needed = {item.sku for box in cartons for item in box.items}
    catalog, more = read_catalog(barcode, needed)
    return Review(order, cartons, catalog, issues + more, sheet)


def clean_template_bytes(path):
    """Remove old picture anchors and excess dimensions before opening a template."""
    from a4_labels import is_a4
    a4 = is_a4(path)
    limit_row, limit_col = (35, 8) if a4 else (17, 5)
    q = lambda t: '{' + M + '}' + t
    with zipfile.ZipFile(path) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    book = ET.fromstring(parts['xl/workbook.xml'])
    sheets = book.find(q('sheets'))
    if len(sheets) != 1:
        raise ValueError('模板请只保留一个工作表，第一张标签位于 A1:E17。')
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(parts['xl/_rels/workbook.xml.rels'])}
    target = rels[sheets[0].get('{' + R + '}id')]
    part = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
    root = ET.fromstring(parts[part])
    data = root.find(q('sheetData'))
    for row in list(data):
        if int(row.get('r')) > limit_row:
            data.remove(row)
            continue
        for cell in list(row):
            if cell.get('r').rstrip('0123456789') not in tuple('ABCDEFGH'[:limit_col]):
                row.remove(cell)
    for tag in ('drawing', 'legacyDrawing', 'legacyDrawingHF'):
        node = root.find(q(tag))
        if node is not None:
            root.remove(node)
    for tag in ('conditionalFormatting', 'dataValidations'):
        for node in list(root.findall(q(tag))):
            root.remove(node)
    merges = root.find(q('mergeCells'))
    if merges is not None:
        from openpyxl.utils.cell import range_boundaries
        for merge in list(merges):
            left, top, right, bottom = range_boundaries(merge.get('ref'))
            if right > limit_col or bottom > limit_row:
                merges.remove(merge)
        merges.set('count', str(len(merges)))
    dimension = root.find(q('dimension'))
    if dimension is not None:
        dimension.set('ref', f'A1:{"H" if a4 else "E"}{limit_row}')
    parts[part] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    sheet_rels = posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part) + '.rels')
    if sheet_rels in parts:
        relroot = ET.fromstring(parts[sheet_rels])
        for relationship in list(relroot):
            if relationship.get('Type', '').endswith(('/drawing', '/vmlDrawing')):
                relroot.remove(relationship)
        parts[sheet_rels] = ET.tostring(relroot, encoding='utf-8', xml_declaration=True)
    names = book.find(q('definedNames'))
    if names is not None:
        book.remove(names)
    parts['xl/workbook.xml'] = ET.tostring(book, encoding='utf-8', xml_declaration=True)
    result = io.BytesIO()
    with zipfile.ZipFile(result, 'w', zipfile.ZIP_DEFLATED) as out:
        for name, raw in parts.items():
            # No images are read because the worksheet drawing pointer was removed.
            if not name.startswith(('xl/media/', 'xl/drawings/')):
                out.writestr(name, raw)
    return result.getvalue()


def validate_template(ws):
    if str(ws['A1'].value or '').lstrip().startswith('CONSIGNEE'):
        from a4_labels import validate
        return validate(ws)
    expected = {'A2': 'Ship to:', 'A3': 'Order number:', 'A4': 'Date sent:', 'A6': 'Net weight:', 'A7': 'Gross weight:', 'A8': 'Carton number:', 'A16': 'Barcode:'}
    for ref, text in expected.items():
        if normalized(ws[ref].value).lower() != text.lower():
            raise ValueError(f'模板 {ref} 应为“{text}”，请使用已确认的 17 行固定格模板。')
    for merge in ws.merged_cells.ranges:
        if merge.max_col >= 2 and merge.min_row >= 16:
            raise ValueError('条码格不能合并；请保留 B16、C16、D16、B17、C17、D17 六个独立位置。')


def column_px(ws, col):
    # The supplied Normal style is DengXian 12 pt; its Excel digit width is 8.6px.
    width = ws.sheet_format.defaultColWidth or 11
    for dim in ws.column_dimensions.values():
        if dim.min <= col <= dim.max and dim.width is not None:
            width = dim.width
            break
    normal = ws.parent._named_styles[0].font
    digit = 8.6 if normal.name in ('等线', 'DengXian') and (normal.sz or 12) == 12 else 7 * (normal.sz or 11) / 11
    return math.floor(width * digit + 5)


def place_in_cell(picture, width, height, padding=6):
    usable_w, usable_h = width - padding * 2, height - padding * 2
    if min(usable_w, usable_h) <= 0:
        raise ValueError('模板条码格太小，无法留出边距。')
    scale = min(usable_w / picture.width, usable_h / picture.height)
    w, h = picture.width * scale, picture.height * scale
    return (width - w) / 2, (height - h) / 2, w, h


def write_issue_report(path, issues):
    with Path(path).open('w', encoding='utf-8-sig', newline='') as file:
        writer = csv.writer(file)
        writer.writerow(['级别', '位置', '说明'])
        for issue in issues:
            writer.writerow([issue.level, issue.location, issue.message])


def _save_with_caches(wb, output, cartons, tare):
    wb.save(output)
    # A readable cached result also supports viewers that do not recalculate.
    with zipfile.ZipFile(output) as archive:
        parts = {n: archive.read(n) for n in archive.namelist()}
    root = ET.fromstring(parts['xl/worksheets/sheet1.xml'])
    cells = {c.get('r'): c for c in root.iter('{' + M + '}c')}
    for index, box in enumerate(cartons):
        c = cells[f'C{index * 17 + 6}']
        val = c.find('{' + M + '}v')
        if val is None:
            val = ET.SubElement(c, '{' + M + '}v')
        val.text = str(round(box.gross - tare, 6))
    parts['xl/worksheets/sheet1.xml'] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name, raw in parts.items():
            archive.writestr(name, raw)


def build_workbook(review, template, output, date, tare=1.0, selected=None, progress=lambda *_: None, batch=None):
    if review.errors:
        raise ValueError('资料检查未通过，请先解决错误。')
    from a4_labels import is_a4, build
    if is_a4(template):
        return build(review, template, output, tare, selected, progress, batch or {})
    cartons = selected if selected is not None else review.cartons
    if not cartons:
        raise ValueError('没有选择箱号。')
    if tare < 0 or any(box.gross < tare for box in cartons):
        raise ValueError('扣重不得为负数，且不能超过任何一箱毛重。')
    wb = openpyxl.load_workbook(io.BytesIO(clean_template_bytes(template)))
    ws = wb.active
    validate_template(ws)
    # Use only the first original label. Retain the chosen template's typography.
    merges = [str(m) for m in ws.merged_cells.ranges]
    row_heights = {r: ws.row_dimensions[r].height or ws.sheet_format.defaultRowHeight for r in range(1, 18)}
    widths = {col: column_px(ws, col) for col in range(2, 5)}
    fixed = {(c.row, c.column): (c.value, copy.copy(c._style), c.number_format) for row in ws.iter_rows(min_row=1, max_row=17, min_col=1, max_col=5) for c in row}
    ws.title = '箱唛'
    for index, box in enumerate(cartons):
        off = index * 17
        for (r, col), (value, style, fmt) in fixed.items():
            if index:
                target = ws.cell(r + off, col)
                target.value, target._style = value, copy.copy(style)
        for r, height in row_heights.items():
            ws.row_dimensions[r + off].height = height
        if index:
            from openpyxl.formula.translate import Translator
            for address in merges:
                # Translate cell references only; template text is literal.
                shifted = re.sub(r'(\d+)', lambda m: str(int(m.group()) + off), address)
                ws.merge_cells(shifted)
        for r in range(10, 16):
            for c in range(2, 6):
                ws.cell(r + off, c).value = None
        for r in (16, 17):
            for c in range(2, 6):
                ws.cell(r + off, c).value = None
        ws.cell(3 + off, 2, review.order)
        ws.cell(4 + off, 2, date).number_format = 'd.m.yyyy'
        ws.cell(6 + off, 3, f'=C{7 + off}-{tare:g}').number_format = '0.0'
        ws.cell(7 + off, 3, box.gross).number_format = '0.0'
        ws.cell(8 + off, 2, box.name)
        for j, item in enumerate(box.items):
            for c, value in enumerate((item.sku, item.qty, box.name, item.kg), 2):
                ws.cell(10 + off + j, c, value)
            picture = review.barcodes[item.sku]
            col, row = 2 + j % 3, 16 + off + j // 3
            # Bottom-row images need extra clearance from the print area's edge.
            x, y, w, h = place_in_cell(picture, widths[col], row_heights[16 + j // 3] * 96 / 72, padding=12 if j >= 3 else 6)
            image = XLImage(io.BytesIO(picture.data))
            image.anchor = OneCellAnchor(_from=AnchorMarker(col=col - 1, row=row - 1, colOff=round(x * 9525), rowOff=round(y * 9525)), ext=XDRPositiveSize2D(round(w * 9525), round(h * 9525)))
            ws.add_image(image)
        progress(15 + int((index + 1) / len(cartons) * 50), f'正在生成 {box.name}（{index + 1}/{len(cartons)}）')
    ws.sheet_view.showGridLines = False
    ws.print_area = [f'A{index * 17 + 2}:E{index * 17 + 17}' for index in range(len(cartons))]
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = '11'  # A5, matching the confirmed template.
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_setup.scale = None
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(left=0.3930555556, right=0.3930555556, top=0.3930555556, bottom=0.3930555556, header=0, footer=0)
    wb.calculation = CalcProperties(calcMode='autoNoTable', iterate=True, iterateCount=100, iterateDelta=0.001)
    _save_with_caches(wb, output, cartons, tare)
    return cartons


def preserve_pdf_images(pdf, review, cartons, double_copy=False):
    from pypdf import PdfReader, PdfWriter
    from pypdf.generic import ContentStream, NameObject, NumberObject, DecodedStreamObject
    # Do not retain a Windows file handle while replacing the optimized PDF.
    reader = PdfReader(io.BytesIO(Path(pdf).read_bytes()))
    if len(reader.pages) != len(cartons):
        raise ValueError(f'PDF 有 {len(reader.pages)} 页，应为 {len(cartons)} 页，分页检查未通过。')
    writer = PdfWriter()
    writer.clone_document_from_reader(reader)
    warnings = []
    for index, page in enumerate(writer.pages):
        names = []
        operations = ContentStream(page.get_contents(), writer).operations
        for args, operator in operations:
            if operator == b'Do' and page['/Resources']['/XObject'][args[0]].get_object().get('/Subtype') == '/Image':
                names.append(args[0])
        items = cartons[index].items * (2 if double_copy else 1)
        if len(names) != len(items):
            raise ValueError(f'{cartons[index].name} 的 PDF 图片数量与商品行数不符。')
        for name, item in zip(names, items):
            picture = Image.open(io.BytesIO(review.barcodes[item.sku].data)).convert('RGB')
            stream = DecodedStreamObject()
            stream.set_data(picture.tobytes())
            for key, value in {'/Type': NameObject('/XObject'), '/Subtype': NameObject('/Image'), '/Width': NumberObject(picture.width), '/Height': NumberObject(picture.height), '/BitsPerComponent': NumberObject(8), '/ColorSpace': NameObject('/DeviceRGB')}.items():
                stream[NameObject(key)] = value
            page['/Resources']['/XObject'][name] = writer._add_object(stream.flate_encode())
        # Diagnose clipping of either bars or captions in Excel's final print output.
        for opidx, (args, op) in enumerate(operations):
            if op != b'Do':
                continue
            recent = operations[max(0, opidx - 7):opidx]
            rects = [vals for vals, oper in recent if oper == b're']
            matrices = [vals for vals, oper in recent if oper == b'cm']
            if rects and matrices:
                x, y, width, height = map(float, rects[-1])
                a, b, c, d, tx, ty = map(float, matrices[-1])
                if tx < x - .1 or ty < y - .1 or tx + a > x + width + .1 or ty + d > y + height + .1:
                    raise ValueError(f'{cartons[index].name} 条码在 PDF 中被裁切，请检查模板条码格大小。')
    temp = Path(pdf).with_suffix('.part.pdf')
    with temp.open('wb') as file:
        writer.write(file)
    os.replace(temp, pdf)
    return warnings


def excel_available():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r'Excel.Application\CLSID'):
            return True
    except (ImportError, OSError):
        return False


def export_pdf(xlsx, pdf, review, cartons, progress, double_copy=False):
    manifest = {'xlsx': str(Path(xlsx).resolve()), 'pdf': str(Path(pdf).resolve())}
    with tempfile.TemporaryDirectory(prefix='shippingmark_') as temp:
        path = Path(temp) / 'export.json'
        path.write_text(json.dumps(manifest, ensure_ascii=False), encoding='utf-8-sig')
        progress(75, '正在通过 Excel 导出 PDF，请稍候…')
        flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        proc = subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', str(resource('export_pdf.ps1')), '-Manifest', str(path)], capture_output=True, creationflags=flags, timeout=600)
        if proc.returncode or not Path(pdf).is_file():
            msg = (proc.stderr or proc.stdout).decode('utf-8', errors='replace').strip()
            raise ValueError('Excel 导出失败，请确认电脑已安装 Microsoft Excel 且文件可正常打开。' + ('\n' + msg[-600:] if msg else ''))
    progress(88, '正在检查 PDF 分页并保留原始条码清晰度…')
    return preserve_pdf_images(pdf, review, cartons, double_copy)


def generate(review, template, output_dir, *, date=None, tare=1.0, selected=None, make_pdf=True, progress=lambda *_: None, batch=None):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    if review.errors:
        report = output_dir / ('资料检查_' + dt.datetime.now().strftime('%Y%m%d_%H%M%S') + '.csv')
        write_issue_report(report, review.issues)
        raise ValueError(f'资料有 {len(review.errors)} 个错误，未生成唛头。\n错误清单：{report}')
    date = date or today()
    safe = re.sub(r'[<>:"/\\|?*\x00-\x1f]', '-', review.order).strip(' .')[:65] or '未命名单号'
    prefix = f'箱唛_{safe}_{date:%Y%m%d}_' + ('样张' if selected is not None and len(selected) == 1 else '全部')
    run = output_dir / prefix
    seq = 2
    while run.exists():
        run = output_dir / f'{prefix}_{seq}'
        seq += 1
    run.mkdir()
    xlsx = run / (prefix + '.xlsx')
    pdf = run / (prefix + '.pdf')
    report = run / '资料检查.csv'
    cartons = build_workbook(review, template, xlsx, date, tare, selected, progress, batch)
    warnings = [issue.message for issue in review.issues if issue.level != '错误']
    result_pdf = None
    if make_pdf:
        try:
            from a4_labels import is_a4
            warnings.extend(export_pdf(xlsx, pdf, review, cartons, progress, double_copy=is_a4(template)))
            result_pdf = pdf
        except Exception as exc:
            # Keep the valid spreadsheet. Never offer an unverified PDF for printing.
            if pdf.exists():
                pdf.unlink()
            warnings.append('Excel 文件已生成；PDF 未完成：' + str(exc))
    write_issue_report(report, review.issues + [Issue('提示', msg) for msg in warnings if msg not in [i.message for i in review.issues]])
    progress(100, '生成完成' if not warnings else '生成完成，请查看提示')
    return Result(xlsx, result_pdf, report, len(cartons), sum(item.qty for box in cartons for item in box.items), warnings)
