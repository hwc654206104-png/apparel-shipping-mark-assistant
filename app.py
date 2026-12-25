from __future__ import annotations

import argparse
import dataclasses
import html
import json
import os
from pathlib import Path
import sys
import traceback

# Development runs use local dependencies. The packaged app has its own runtime.
if not getattr(sys, 'frozen', False):
    sys.path.insert(0, str(Path(__file__).parent / 'vendor'))

from PySide6.QtCore import Qt, QThread, Signal, QSettings, QUrl, QTimer, QSize
from PySide6.QtGui import QFont, QPixmap, QDesktopServices, QIcon
from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout,
    QHBoxLayout, QGridLayout, QFormLayout, QLabel, QPushButton, QLineEdit,
    QFileDialog, QFrame, QCheckBox, QComboBox, QProgressBar, QTabWidget,
    QTextBrowser, QTableWidget, QTableWidgetItem, QHeaderView, QSplitter,
    QScrollArea, QGroupBox, QSizePolicy, QLayout, QPlainTextEdit)

import engine

VERSION = '1.3.1'


class Worker(QThread):
    progress = Signal(int, str)
    completed = Signal(object, object)
    failed = Signal(str)

    def __init__(self, inputs, mode, box_name=''):
        super().__init__()
        self.inputs, self.mode, self.box_name = inputs, mode, box_name

    def run(self):
        try:
            self.progress.emit(3, '正在读取装箱单和条码表…')
            review = engine.analyze(self.inputs['packing'], self.inputs['barcode'], self.inputs['order'], self.inputs['sheet'])
            self.progress.emit(12, '资料读取完成，正在核对…')
            template = engine.openpyxl.load_workbook(engine.io.BytesIO(engine.clean_template_bytes(self.inputs['template'])))
            engine.validate_template(template.active)
            template.close()
            from a4_labels import is_a4, check_batch
            if is_a4(self.inputs['template']):
                review.issues.extend(check_batch(self.inputs['batch'], review))
            result = None
            if self.mode != 'check' and not review.errors:
                selected = None
                if self.mode == 'sample':
                    selected = [next((b for b in review.cartons if b.name == self.box_name), review.cartons[0])]
                result = engine.generate(review, self.inputs['template'], self.inputs['output'], make_pdf=self.inputs['pdf'], selected=selected, progress=self.progress.emit, batch=self.inputs['batch'])
            self.completed.emit(review, result)
        except Exception as exc:
            self.failed.emit(str(exc))


class FileField(QWidget):
    changed = Signal()

    def __init__(self, title, folder=False, initial=''):
        super().__init__()
        self.folder = folder
        self.title = title
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(10)
        layout.setSizeConstraint(QLayout.SizeConstraint.SetMinimumSize)
        self.edit = QLineEdit(initial)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.edit.setAccessibleName(title)
        self.edit.setPlaceholderText('选择文件夹' if folder else '选择 .xlsx 文件')
        self.button = QPushButton('浏览…')
        self.button.setAccessibleName('选择' + title)
        self.button.setFixedWidth(84)
        self.button.clicked.connect(self.browse)
        self.edit.textChanged.connect(lambda _text: self.changed.emit())
        layout.addWidget(self.edit, 1)
        layout.addWidget(self.button)

    def sizeHint(self):
        hint = super().sizeHint()
        height = max(44, self.edit.sizeHint().height(), self.button.sizeHint().height()) + 4
        return QSize(hint.width(), height)

    def minimumSizeHint(self):
        return self.sizeHint()

    def browse(self):
        if self.folder:
            path = QFileDialog.getExistingDirectory(self, self.title, self.edit.text())
        else:
            path, _ = QFileDialog.getOpenFileName(self, self.title, self.edit.text(), 'Excel 文件 (*.xlsx)')
        if path:
            self.edit.setText(path)

    def value(self):
        return self.edit.text().strip().strip('"')


class Window(QMainWindow):
    def __init__(self, smoke=None):
        super().__init__()
        self.smoke = smoke
        self.settings = QSettings('ShippingMarkTools', 'ShippingMarkAssistant')
        self.worker = None
        self.review = None
        self.result = None
        self.preview_pixmap = None
        self.setWindowTitle('箱唛生成助手')
        self.setWindowIcon(QIcon(str(engine.resource('app.ico'))))
        self.resize(1080, 860)
        self.setMinimumSize(900, 740)
        container = QWidget()
        container.setObjectName('workspace')
        page_scroll = QScrollArea()
        page_scroll.setWidgetResizable(True)
        page_scroll.setFrameShape(QFrame.Shape.NoFrame)
        page_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        page_scroll.setWidget(container)
        self.setCentralWidget(page_scroll)
        outer = QVBoxLayout(container)
        outer.setSizeConstraint(QLayout.SizeConstraint.SetMinimumSize)
        outer.setContentsMargins(28, 24, 28, 20)
        outer.setSpacing(12)

        top = QHBoxLayout()
        titles = QVBoxLayout()
        heading = QLabel('箱唛生成助手')
        heading.setObjectName('heading')
        titles.addWidget(heading)
        caption = QLabel('核对装箱资料，生成可直接用 Excel / WPS 打印的箱唛。')
        caption.setObjectName('muted')
        titles.addWidget(caption)
        top.addLayout(titles, 1)
        version = QLabel('玫瑰奶油版  /  ' + VERSION)
        version.setObjectName('version')
        top.addWidget(version, 0, Qt.AlignmentFlag.AlignTop)
        outer.addLayout(top)

        inputs_card = QGroupBox('选择资料')
        self.inputs_card = inputs_card
        form = QFormLayout(inputs_card)
        form.setHorizontalSpacing(16)
        form.setVerticalSpacing(18)
        form.setFieldGrowthPolicy(QFormLayout.FieldGrowthPolicy.AllNonFixedFieldsGrow)
        form.setContentsMargins(18, 24, 18, 16)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignVCenter)
        self.fields = {}
        defaults = {
            'packing': '', 'barcode': '', 'colors': '',
            'template': str(engine.resource('A4双份六行模板.xlsx')),
            'output': str(Path.home() / 'Desktop' / '箱唛输出')
        }
        for key, title in [('packing', '出货装箱单'), ('barcode', 'SKU 条码表'), ('colors', '颜色对照表'), ('template', '箱唛模板'), ('output', '输出文件夹')]:
            initial = self.settings.value(key, defaults[key]) if not smoke else defaults[key]
            if key == 'template' and self.settings.value('template_layout_version', '') != VERSION:
                initial = defaults[key]
            # A bundled path from a previous installed version may no longer exist.
            if key == 'template' and not Path(initial).exists():
                initial = defaults[key]
            field = FileField(title, folder=key == 'output', initial=initial)
            field.setObjectName(key)
            self.fields[key] = field
            form.addRow(title, field)
            field.changed.connect(self.invalidate)
        outer.addWidget(inputs_card)

        self.batch_card = QGroupBox('本批订单信息（每批生成前请核对）')
        bf = QFormLayout(self.batch_card)
        bf.setContentsMargins(18, 24, 18, 16)
        bf.setVerticalSpacing(14)
        self.batch_fields = {}
        for key, title in [('consignee', '收货人名称'), ('address', '收货地址'), ('factory', '工厂代码')]:
            field = QPlainTextEdit() if key == 'address' else QLineEdit()
            field.setAccessibleName(title)
            if key == 'address':
                field.setFixedHeight(100)
                field.setPlaceholderText('按实际地址分行填写，将保留换行')
                field.setPlainText('' if smoke else self.settings.value('batch_'+key, ''))
            else:
                field.setPlaceholderText('请填写本批'+title)
                field.setText('' if smoke else self.settings.value('batch_'+key, ''))
            bf.addRow(title, field)
            self.batch_fields[key] = field
            field.textChanged.connect(self.invalidate)
        bf.addRow('外箱尺寸', QLabel('50 × 40 × 40 CM（固定）'))
        outer.addWidget(self.batch_card)

        options = QHBoxLayout()
        self.date_label = QLabel('A4 纵向 · 一箱两份 · 商品行自适应 · 打印缩放 50%')
        options.addWidget(self.date_label)
        options.addStretch()
        self.pdf_option = QCheckBox('同时生成 PDF')
        self.pdf_option.setChecked(False)
        self.pdf_option.hide()
        self.pdf_option.setToolTip('PDF 导出需要本机安装 Microsoft Excel；只生成 Excel 文件无需安装 Office。')
        outer.addLayout(options)
        rule = QLabel('净重自动扣除 1 KG。条码按商品顺序固定在对应格子内，保持原图比例。')
        rule.setWordWrap(True)
        rule.setObjectName('rule')
        outer.addWidget(rule)

        advanced = QGroupBox('订单号与可选工作表')
        self.advanced = advanced
        advanced.setCheckable(True)
        advanced.setChecked(True)
        al = QHBoxLayout(advanced)
        self.order = QLineEdit()
        self.order.setText('' if smoke else self.settings.value('batch_order', ''))
        self.order.setPlaceholderText('订单号留空时，自动读取装箱单中的单号')
        self.order.setAccessibleName('订单号覆盖值')
        self.sheet = QLineEdit()
        self.sheet.setPlaceholderText('工作表名称，默认自动识别')
        self.sheet.setAccessibleName('装箱单工作表')
        self.order.setEnabled(True)
        self.sheet.setEnabled(True)
        advanced.toggled.connect(self.order.setEnabled)
        advanced.toggled.connect(self.sheet.setEnabled)
        advanced.toggled.connect(self.order.setVisible)
        advanced.toggled.connect(self.sheet.setVisible)
        advanced.toggled.connect(self.invalidate)
        al.addWidget(self.order, 3)
        al.addWidget(self.sheet, 2)
        self.order.textChanged.connect(self.invalidate)
        self.sheet.textChanged.connect(self.invalidate)
        outer.addWidget(advanced)

        actions = QHBoxLayout()
        self.check_button = QPushButton('检查资料')
        self.sample_box = QComboBox()
        self.sample_box.setMinimumWidth(110)
        self.sample_box.setAccessibleName('样张箱号')
        self.sample_box.addItem('首箱样张', '')
        self.sample_button = QPushButton('生成样张')
        self.generate_button = QPushButton('生成全部唛头')
        self.generate_button.setObjectName('primary')
        self.check_button.clicked.connect(lambda: self.start('check'))
        self.sample_button.clicked.connect(lambda: self.start('sample'))
        self.generate_button.clicked.connect(lambda: self.start('all'))
        actions.addWidget(self.check_button)
        actions.addStretch()
        actions.addWidget(self.sample_box)
        actions.addWidget(self.sample_button)
        actions.addWidget(self.generate_button)
        outer.addLayout(actions)
        self.status = QLabel('请选择装箱单和条码表。可先检查资料，或直接生成样张。')
        self.status.setWordWrap(True)
        self.status.setAccessibleName('任务状态')
        outer.addWidget(self.status)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.progress.setTextVisible(False)
        self.progress.setFixedHeight(6)
        outer.addWidget(self.progress)

        self.tabs = QTabWidget()
        self.tabs.setMinimumHeight(190)
        results = QWidget()
        rl = QVBoxLayout(results)
        rl.setContentsMargins(0, 8, 0, 0)
        self.table = QTableWidget(0, 4)
        self.table.setHorizontalHeaderLabels(['箱号', '商品行数', '件数', '毛重 / KG'])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.verticalHeader().hide()
        self.table.setAlternatingRowColors(True)
        self.notes = QTextBrowser()
        self.notes.setMaximumHeight(110)
        self.notes.setHtml('<span style="color:#475569">检查结果会显示在这里。缺失或错误的资料会指出具体箱号或 SKU。</span>')
        rl.addWidget(self.table, 2)
        rl.addWidget(self.notes, 1)
        self.tabs.addTab(results, '资料核对')
        self.preview = QLabel('生成 PDF 后，这里显示第一页预览。')
        self.preview.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.preview.setObjectName('preview')
        self.preview_scroll = QScrollArea()
        self.preview_scroll.setWidgetResizable(True)
        self.preview_scroll.setWidget(self.preview)
        self.preview_scroll.hide()
        outer.addWidget(self.tabs, 1)

        bottom = QHBoxLayout()
        self.result_label = QLabel('原文件保留，每次生成单独的输出文件夹。')
        self.result_label.setObjectName('muted')
        self.result_label.setWordWrap(True)
        bottom.addWidget(self.result_label, 1)
        self.open_pdf_button = QPushButton('打开 PDF')
        self.open_pdf_button.setEnabled(False)
        self.open_pdf_button.clicked.connect(self.open_pdf)
        self.open_button = QPushButton('打开输出目录')
        self.open_button.clicked.connect(self.open_output)
        self.open_pdf_button.hide()
        bottom.addWidget(self.open_button)
        outer.addLayout(bottom)
        self.setStyleSheet('''
            QWidget { font-family:"Microsoft YaHei UI"; font-size:13px; color:#493b43; }
            QMainWindow, QWidget#workspace { background:#fbf6f3; }
            QLabel#heading { font-size:25px; font-weight:600; color:#603c4c; }
            QLabel#muted { color:#796871; }
            QLabel#version { color:#795369; background:#f2e8ef; border-radius:12px; padding:7px 12px; }
            QGroupBox { background:#fffdfc; border:1px solid #e6d7dc; border-radius:12px; margin-top:10px; padding-top:8px; }
            QGroupBox::title { subcontrol-origin:margin; left:14px; padding:0 6px; font-weight:600; }
            QLineEdit, QComboBox, QPlainTextEdit { background:#fffdfc; padding:7px 10px; border:1px solid #cdb9c2; border-radius:8px; min-height:20px; selection-background-color:#955368; selection-color:white; }
            QLineEdit:focus, QComboBox:focus { border:2px solid #955368; padding:6px 9px; }
            QLineEdit:disabled { background:#f3efef; color:#91838b; }
            QPushButton { background:#fffaf9; padding:9px 16px; border:1px solid #c8adb9; border-radius:8px; min-height:20px; color:#704758; }
            QPushButton:hover { background:#f7e7eb; border-color:#955368; }
            QPushButton:pressed { background:#ecd4dc; }
            QPushButton:focus { border:2px solid #955368; padding:8px 15px; }
            QPushButton#primary { background:#955368; border-color:#955368; color:white; font-weight:600; }
            QPushButton#primary:hover { background:#7e4054; }
            QPushButton:disabled { background:#f1eaed; color:#97848d; border-color:#e2d5dc; }
            QLabel#rule { background:#f3edf5; border:1px solid #e5dbea; border-radius:8px; padding:10px; color:#6d536d; }
            QTabWidget::pane { border:1px solid #e6d7dc; background:#fffdfc; border-radius:8px; }
            QTabBar::tab { padding:9px 18px; background:#f3e9ed; color:#795c69; border-top-left-radius:8px; border-top-right-radius:8px; margin-right:4px; }
            QTabBar::tab:selected { background:#fffdfc; color:#87485f; font-weight:600; }
            QTableWidget { background:#fffdfc; alternate-background-color:#fbf4f5; gridline-color:#eee1e6; border:0; selection-background-color:#eed9e1; selection-color:#493b43; }
            QHeaderView::section { background:#f4e9ed; color:#674a59; border:0; padding:7px; font-weight:600; }
            QTextBrowser { background:#fffdfc; border:0; padding:6px; }
            QProgressBar { background:#ecdee4; border:0; border-radius:3px; }
            QProgressBar::chunk { background:#ac7386; border-radius:3px; }
            QLabel#preview { background:#f1e9ed; padding:12px; }
            QScrollArea { border:0; background:#f1e9ed; }
            QCheckBox::indicator, QGroupBox::indicator { width:16px; height:16px; border:1px solid #b99aa9; border-radius:4px; background:#fffdfc; }
            QCheckBox::indicator:checked, QGroupBox::indicator:checked { background:#955368; border:3px solid #eacdd8; }
            QToolTip { background:#fffaf9; color:#493b43; border:1px solid #c8adb9; padding:5px; }
        ''')
        self.ensurePolished()
        row_height = max(field.minimumSizeHint().height() for field in self.fields.values())
        # Reserve the rows' full size even when the preview competes for height.
        # QFormLayout otherwise compresses the row containers below their styled
        # children's height on some Windows DPI/window-size combinations.
        inputs_card.setMinimumHeight(row_height * len(self.fields) + form.verticalSpacing() * (len(self.fields)-1) + 64)
        self.batch_card.setMinimumHeight(bf.sizeHint().height()+24)

    def invalidate(self):
        if self.worker and self.worker.isRunning():
            return
        self.review = None
        self.result = None
        self.table.setRowCount(0)
        self.sample_box.clear()
        self.sample_box.addItem('首箱样张', '')
        self.open_pdf_button.setEnabled(False)
        self.preview_pixmap = None
        self.preview.clear()
        self.preview.setText('生成 PDF 后，这里显示第一页预览。')
        self.status.setText('资料已更改，生成时将重新读取并检查。')
        self.progress.setValue(0)

    def inputs(self):
        data = {key: field.value() for key, field in self.fields.items()}
        data.update(order=self.order.text().strip() if self.order.isEnabled() else '', sheet=self.sheet.text().strip() if self.sheet.isEnabled() else '', pdf=False)
        data['batch'] = {key:(field.toPlainText() if key == 'address' else field.text()).strip() for key,field in self.batch_fields.items()}
        data['batch']['colors'] = data['colors']
        for key, label in [('packing', '出货装箱单'), ('barcode', 'SKU 条码表'), ('template', '箱唛模板')]:
            if not data[key] or not Path(data[key]).is_file():
                self.fields[key].edit.setFocus()
                raise ValueError('请选择有效的' + label + '。')
            if Path(data[key]).suffix.lower() != '.xlsx':
                raise ValueError(label + '请使用 .xlsx 格式。')
        if not data['output']:
            raise ValueError('请选择输出文件夹。')
        return data

    def set_busy(self, busy):
        for widget in [*self.fields.values(), self.batch_card, self.check_button, self.sample_button, self.generate_button, self.pdf_option, self.sample_box, self.advanced]:
            widget.setEnabled(not busy)
        if busy:
            self.open_pdf_button.setEnabled(False)

    def start(self, mode):
        if self.worker and self.worker.isRunning():
            return
        try:
            data = self.inputs()
        except ValueError as exc:
            self.failed(str(exc))
            return
        self.set_busy(True)
        if not self.smoke:
            for key, field in self.fields.items():
                self.settings.setValue(key, field.value())
            for key, value in data['batch'].items():
                if key != 'colors':
                    self.settings.setValue('batch_'+key, value)
            self.settings.setValue('batch_order', data['order'])
            self.settings.setValue('template_layout_version', VERSION)
        self.result = None
        self.progress.setValue(0)
        self.status.setText('正在检查资料…')
        from a4_labels import is_a4
        self.date_label.setText('A4 纵向 · 一箱两份 · 商品行自适应 · 打印缩放 50%' if is_a4(data['template']) else '旧版 A5 模板 · 一箱一页')
        self.worker = Worker(data, mode, self.sample_box.currentData() or '')
        self.worker.progress.connect(self.update_progress)
        self.worker.completed.connect(self.completed)
        self.worker.failed.connect(self.failed)
        self.worker.finished.connect(lambda: self.set_busy(False))
        self.worker.start()

    def update_progress(self, value, text):
        self.progress.setValue(value)
        self.status.setText(text)

    def completed(self, review, result):
        self.set_busy(False)
        self.review, self.result = review, result
        old_box = self.sample_box.currentData()
        self.sample_box.clear()
        for box in review.cartons:
            self.sample_box.addItem(box.name, box.name)
        if old_box:
            self.sample_box.setCurrentIndex(max(0, self.sample_box.findData(old_box)))
        self.table.setRowCount(len(review.cartons))
        for r, box in enumerate(review.cartons):
            for c, value in enumerate((box.name, len(box.items), sum(item.qty for item in box.items), f'{box.gross:g}' if box.gross is not None else '缺失')):
                item = QTableWidgetItem(str(value))
                item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(r, c, item)
        notices = []
        for issue in review.issues:
            color = '#b91c1c' if issue.level == '错误' else '#765516'
            notices.append(f'<p style="color:{color}">{html.escape(issue.level + "：" + issue.location + " " + issue.message)}</p>')
        if review.errors:
            self.status.setText(f'发现 {len(review.errors)} 个错误，尚未生成文件。请按下方提示修正资料。')
            self.progress.setValue(0)
            output = Path(self.fields['output'].value())
            output.mkdir(parents=True, exist_ok=True)
            report = output / '资料检查.csv'
            engine.write_issue_report(report, review.issues)
            self.result_label.setText('错误清单已保存到输出目录。')
        elif result:
            self.progress.setValue(100)
            self.status.setText(f'已生成 {result.cartons} 箱，共 {result.qty:,} 件。' + ('Excel 与 PDF 均已完成。' if result.pdf else 'Excel 已完成。'))
            for warning in result.warnings:
                if warning not in [i.message for i in review.issues]:
                    notices.append('<p style="color:#765516">' + html.escape(warning) + '</p>')
            self.open_pdf_button.setEnabled(result.pdf is not None)
            self.result_label.setText('输出：' + str(result.xlsx.parent))
            self.result_label.setToolTip(str(result.xlsx.parent))
            if result.pdf:
                self.show_preview(result.pdf)
            if not self.smoke:
                for key, field in self.fields.items():
                    if key != 'template' or field.value() != str(engine.resource('A4双份六行模板.xlsx')):
                        self.settings.setValue(key, field.value())
                self.settings.setValue('template_layout_version', VERSION)
                for key,field in self.batch_fields.items():
                    self.settings.setValue('batch_'+key, field.toPlainText() if key == 'address' else field.text())
                self.settings.setValue('batch_order', self.order.text())
        else:
            self.progress.setValue(100)
            self.status.setText(f'检查完成：单号 {review.order}，{len(review.cartons)} 箱，{review.qty:,} 件。')
        self.notes.setHtml(''.join(notices) or '<p style="color:#166534">资料检查通过，未发现缺失条码或重量冲突。</p>')
        if not result or not result.pdf:
            self.tabs.setCurrentIndex(0)
        if self.smoke:
            self.smoke_finished = True

    def show_preview(self, pdf):
        try:
            import pypdfium2
            doc = pypdfium2.PdfDocument(str(pdf))
            page = doc[0]
            pil = page.render(scale=1.6).to_pil()
            buf = engine.io.BytesIO()
            pil.save(buf, format='PNG')
            pixmap = QPixmap()
            pixmap.loadFromData(buf.getvalue())
            self.preview_pixmap = pixmap
            self.preview.setPixmap(pixmap.scaled(max(600, self.tabs.width() - 45), max(170, self.tabs.height() - 65), Qt.AspectRatioMode.KeepAspectRatio, Qt.TransformationMode.SmoothTransformation))
            page.close()
            doc.close()
            self.tabs.setCurrentIndex(1)
        except Exception as exc:
            self.preview.setText('PDF 已生成，可点击“打开 PDF”查看。\n预览未能加载：' + str(exc))

    def failed(self, message):
        self.status.setText('未完成：' + message)
        self.notes.setPlainText(message)
        self.tabs.setCurrentIndex(0)
        self.progress.setValue(0)
        self.set_busy(False)
        if self.smoke:
            self.smoke_error = message
            self.smoke_finished = True

    def open_output(self):
        path = self.result.xlsx.parent if self.result else Path(self.fields['output'].value())
        if path.is_dir():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))
        else:
            self.status.setText('输出目录尚未创建，请先生成文件。')

    def open_pdf(self):
        if self.result and self.result.pdf:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.result.pdf)))

    def closeEvent(self, event):
        if self.worker and self.worker.isRunning():
            self.status.setText('正在生成文件，请完成后再关闭窗口。')
            event.ignore()
            return
        event.accept()


def run_smoke(window, config, app):
    from PySide6.QtTest import QTest
    window.smoke_finished = False
    window.smoke_error = None
    for key in ('packing', 'barcode', 'output'):
        window.fields[key].edit.setText(config[key])
    if config.get('colors'):
        window.fields['colors'].edit.setText(config['colors'])
    window.order.setText(config.get('order', ''))
    for key, field in window.batch_fields.items():
        value = config.get('batch', {}).get(key, '')
        field.setPlainText(value) if key == 'address' else field.setText(value)
    if config.get('template'):
        window.fields['template'].edit.setText(config['template'])
    window.pdf_option.setChecked(False)
    QTest.mouseClick(window.sample_button if config.get('sample') else window.generate_button, Qt.MouseButton.LeftButton)
    elapsed = 0

    def poll():
        nonlocal elapsed
        elapsed += 250
        if window.smoke_finished and not window.worker.isRunning():
            screenshot = Path(config['screenshot'])
            window.set_busy(False)
            window.grab().save(str(screenshot))
            result = {'error': window.smoke_error, 'status': window.status.text(), 'rows': window.table.rowCount(), 'result': dataclasses.asdict(window.result) if window.result else None, 'screenshot': str(screenshot)}
            Path(config['report']).write_text(json.dumps(result, ensure_ascii=False, default=str, indent=2), encoding='utf-8')
            app.exit(0 if not window.smoke_error and window.result else 1)
        elif elapsed > 540000:
            Path(config['report']).write_text('{"error":"GUI test timed out"}', encoding='utf-8')
            app.exit(2)
        else:
            QTimer.singleShot(250, poll)
    QTimer.singleShot(250, poll)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--smoke-ui', type=Path)
    parser.add_argument('--check-json', type=Path)
    args = parser.parse_args()
    if args.check_json:
        config = json.loads(args.check_json.read_text(encoding='utf-8'))
        review = engine.analyze(config['packing'], config['barcode'])
        Path(config['report']).write_text(json.dumps({'order': review.order, 'cartons': len(review.cartons), 'qty': review.qty, 'issues': [dataclasses.asdict(i) for i in review.issues]}, ensure_ascii=False, indent=2), encoding='utf-8')
        return 1 if review.errors else 0
    app = QApplication(sys.argv[:1])
    app.setFont(QFont('Microsoft YaHei UI', 10))
    app.setApplicationName('箱唛生成助手')
    smoke = json.loads(args.smoke_ui.read_text(encoding='utf-8')) if args.smoke_ui else None
    window = Window(smoke)
    window.show()
    if smoke:
        QTimer.singleShot(500, lambda: run_smoke(window, smoke, app))
    return app.exec()


if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except Exception:
        crash = Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'ShippingMarkAssistant'
        crash.mkdir(parents=True, exist_ok=True)
        (crash / 'error.log').write_text(traceback.format_exc(), encoding='utf-8')
        raise
