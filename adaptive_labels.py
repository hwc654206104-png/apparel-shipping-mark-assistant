"""Production A4 adaptive layout and intact original barcode images."""
from pathlib import Path
import sys,copy,json,io,math,zipfile,xml.etree.ElementTree as ET
import openpyxl, engine, a4_labels
from openpyxl.styles import Border, PatternFill, Font, Alignment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.worksheet.pagebreak import Break, RowBreak
from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QFont, QFontMetricsF
from PySide6.QtCore import QRectF, Qt
from PIL import Image
import zxingcpp, dataclasses

def build(review, template, output, tare, selected, progress, batch):
    issues=a4_labels.check_batch(batch,review)
    if issues:raise ValueError('\n'.join(i.message for i in issues))
    cartons=selected if selected is not None else review.cartons
    if not cartons or tare<0 or any(b.gross is None or b.gross<tare or not 1<=len(b.items)<=6 for b in cartons):
        raise ValueError('重量无效、箱子为空或商品超过六行。')
    if QApplication.instance() is None:
        raise ValueError('自适应排版需要通过箱唛生成助手启动。')
    colors=a4_labels.read_colors(batch['colors'])
    source=openpyxl.load_workbook(template,rich_text=True).active
    wb=openpyxl.Workbook();ws=wb.active;ws.title='箱唛'
    wb._named_styles[0].font=copy.copy(source.parent._named_styles[0].font)
    for key,dim in source.column_dimensions.items():
        ws.column_dimensions[key]=copy.copy(dim)
        # Preserve widths without applying the template's border to a million rows.
        ws.column_dimensions[key]._style=None
        ws.column_dimensions[key].width=dim.width*1.13
    for attr in ('page_setup','page_margins','print_options','sheet_format'):setattr(ws,attr,copy.copy(getattr(source,attr)))
    ws.sheet_properties.pageSetUpPr=copy.copy(source.sheet_properties.pageSetUpPr)
    ws.page_margins.left=8/25.4
    ws.page_margins.right=8/25.4
    ws.print_options.horizontalCentered=True
    def style(target,origin):
        for attr in ('font','fill','border','alignment','protection'):setattr(target,attr,copy.copy(getattr(origin,attr)))
        target.number_format=origin.number_format
    fields={ref:copy.deepcopy(source[ref].value) for ref in ('A1','G1','G3','G4','G7','G10','G13','H13','G16')}
    total_height=sum(source.row_dimensions[r].height for r in range(4,16))
    # Excel rounds each row to screen-pixel units (0.75 pt at 96 DPI).
    # Distribute those units, rather than accumulating rounding over 60 subrows.
    block_units=round(total_height/4/0.75)
    micro=[(round((i+1)*block_units/15)-round(i*block_units/15))*0.75 for i in range(15)]
    rendered_height=sum(micro)*4
    column_widths={c:engine.column_px(ws,c) for c in range(1,9)}
    shrunk=[]
    def fit(cell,width,height):
        original=cell.font.sz or 18
        size=original
        while size>=10:
            f=QFont(cell.font.name or 'Arial');f.setPointSizeF(size);f.setBold(bool(cell.font.b))
            metrics=QFontMetricsF(f)
            rect=metrics.boundingRect(QRectF(0,0,max(1,width*.88-10),10000),int(Qt.TextFlag.TextWordWrap),str(cell.value or ''))
            single_fits=cell.column!=1 or metrics.horizontalAdvance(str(cell.value or ''))<=width*.9-10
            if single_fits and rect.height()<=height*.8-6 and rect.width()<=width-6:break
            size-=0.5
        if size<original:
            font=copy.copy(cell.font);font.sz=max(10,size);cell.font=font
            shrunk.append((cell.coordinate,original,font.sz))

    page_rows=131
    for page,box in enumerate(cartons):
        count=max(4,len(box.items));span=60//count
        assert count in (4,5,6)
        for half in (0,66):
            off=page*page_rows+half
            for r in (1,2,3,64,65):
                old={64:16,65:17}.get(r,r)
                ws.row_dimensions[off+r].height=source.row_dimensions[old].height
                for col in range(1,9):
                    cell=ws.cell(off+r,col);origin=source.cell(old,col)
                    style(cell,origin);cell.value=copy.deepcopy(origin.value)
            for r in range(4,64):
                ws.row_dimensions[off+r].height=micro[(r-4)%15]
                for col in range(1,9):
                    old=4 if col<=6 else 4+3*((r-4)//15)
                    style(ws.cell(off+r,col),source.cell(old,col))
            merges=['A1:F2','G1:H2','A3:B3','G3:H3','G4:H18','G19:H33','G34:H48','G49:G63','H49:H63','A64:D64','G64:H64','A65:H65']
            for j in range(count):
                r=4+j*span;end=r+span-1
                merges.append(f'A{r}:B{end}')
                merges.extend(f'{c}{r}:{c}{end}' for c in 'CDEF')
            import re
            for area in merges:ws.merge_cells(re.sub(r'\d+',lambda m:str(int(m[0])+off),area))
            values=a4_labels._fill(fields,box,review,batch,review.cartons.index(box)+1,len(review.cartons),tare)
            for ref,value in values.items():
                old=source[ref];row={7:19,10:34,13:49,16:64}.get(old.row,old.row)
                target=ws.cell(off+row,old.column);style(target,old);target.value=value
            ws.cell(off+64,5,f'=SUM(E{off+4}:E{off+63})')
            for j,item in enumerate(box.items):
                r=off+4+j*span;color,size=a4_labels.product(item.sku,colors)
                for col,value in ((1,item.sku),(3,color),(4,size),(5,item.qty)):
                    cell=ws.cell(r,col);cell.value=value
                    width=sum(column_widths[c] for c in (1,2)) if col==1 else column_widths[col]
                    actual_height=sum(ws.row_dimensions[k].height for k in range(r,r+span))
                    if count>4:
                        fit(cell,width,actual_height*96/72)
                picture=review.barcodes[item.sku]
                actual_height=sum(ws.row_dimensions[k].height for k in range(r,r+span))
                x,y,w,h=engine.place_in_cell(picture,column_widths[6],actual_height*96/72,padding=6)
                image=XLImage(io.BytesIO(picture.data))
                image.anchor=OneCellAnchor(_from=AnchorMarker(col=5,row=r-1,colOff=round(x*9525),rowOff=round(y*9525)),ext=XDRPositiveSize2D(round(w*9525),round(h*9525)))
                ws.add_image(image)
        progress(15+int((page+1)/len(cartons)*50),f'正在生成 {box.name}，商品区自适应，一箱两份')
        gap=page*page_rows+66;ws.row_dimensions[gap].height=source.row_dimensions[18].height
        ws.merge_cells(f'A{gap}:H{gap}')
        for col in range(1,9):ws.cell(gap,col).border=Border();ws.cell(gap,col).fill=PatternFill()

    ws.print_area=f'A1:H{len(cartons)*page_rows}'
    ws.page_setup.orientation='portrait';ws.page_setup.paperSize='9';ws.page_setup.scale=50
    ws.page_setup.fitToWidth=0;ws.page_setup.fitToHeight=0;ws.sheet_properties.pageSetUpPr.fitToPage=False
    ws.row_breaks=RowBreak()
    for p in range(1,len(cartons)):ws.row_breaks.append(Break(id=p*page_rows))
    ws.sheet_view.showGridLines=False
    out=Path(output)
    wb.save(out)
    with zipfile.ZipFile(out) as z:parts={n:z.read(n) for n in z.namelist()}
    xml=ET.fromstring(parts['xl/worksheets/sheet1.xml']);cells={c.get('r'):c for c in xml.iter('{'+engine.M+'}c')}
    for p,box in enumerate(cartons):
        for half in (0,66):cells[f'E{p*page_rows+half+64}'].find('{'+engine.M+'}v').text=str(sum(i.qty for i in box.items))
    for text in xml.iter('{'+engine.M+'}t'):text.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    parts['xl/worksheets/sheet1.xml']=ET.tostring(xml,encoding='utf-8',xml_declaration=True)
    with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
        for n,data in parts.items():z.writestr(n,data)
    source.parent.close()
    return cartons
