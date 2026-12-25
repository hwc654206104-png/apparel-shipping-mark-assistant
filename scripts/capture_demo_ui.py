"""Capture the real GUI with fictional inputs and no machine-specific paths."""
from pathlib import Path
import json
import os
import sys
import time

ROOT = Path(__file__).resolve().parents[1]
os.chdir(ROOT)
sys.path.insert(0, str(ROOT))
from PySide6.QtWidgets import QApplication
from PySide6.QtGui import QFont
from PySide6.QtTest import QTest
from app import Window

app = QApplication([])
app.setFont(QFont('Microsoft YaHei UI', 10))
window = Window(smoke={'public_demo': True})
window.show()
for key, value in {'packing': 'examples/packing.xlsx', 'barcode': 'examples/barcodes.xlsx',
                   'colors': 'examples/colors.xlsx', 'template': 'assets/A4双份六行模板.xlsx',
                   'output': 'demo-output'}.items():
    window.fields[key].edit.setText(value)
manifest = json.loads(Path('examples/manifest.json').read_text(encoding='utf-8'))
for key, field in window.batch_fields.items():
    value = manifest['batch'][key]
    field.setPlainText(value) if key == 'address' else field.setText(value)
window.order.setText('DEMO-ORDER-001')
window.start('all')
deadline = time.monotonic() + 120
while window.worker and window.worker.isRunning() and time.monotonic() < deadline:
    app.processEvents()
    QTest.qWait(50)
app.processEvents()
if window.worker and window.worker.isRunning():
    raise RuntimeError('Demo generation timed out')
if not window.result:
    raise RuntimeError(window.status.text())
window.result_label.setText('输出：demo-output/（虚构演示数据）')
window.result_label.setToolTip('')
window.fields['template'].edit.setCursorPosition(0)
app.processEvents()
# Capture the complete scroll content, including fields that are below the fold.
content = window.centralWidget().widget()
image = content.grab()
image.save(str(ROOT / 'docs/images/app.png'))
print('Captured real GUI with fictional inputs: docs/images/app.png')
window.close()
