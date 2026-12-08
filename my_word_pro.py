import sys
import os
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QTextEdit, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QPushButton, QFontComboBox, QSpinBox, QFileDialog, QMessageBox,
    QColorDialog, QStatusBar, QInputDialog, QLabel, QScrollArea, QFrame,
    QSlider, QDialog, QLineEdit, QGridLayout
)
from PyQt5.QtGui import (
    QFont, QTextListFormat, QTextTableFormat, QColor, QKeySequence,
    QTextCharFormat, QTextBlockFormat
)
from PyQt5.QtCore import Qt
from PyQt5.QtPrintSupport import QPrinter, QPrintDialog

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


MODERN_STYLESHEET = """
QMainWindow {
    background-color: #E6E6E6;
}
/* الشريط العلوي الأزرق */
QWidget#TopHeader {
    background-color: #2B579A;
}
QLabel#AppTitle {
    color: white;
    font-size: 14px;
    font-weight: bold;
    padding: 6px 12px;
}
QPushButton#QuickBtn {
    background-color: transparent;
    color: white;
    border: none;
    padding: 6px 10px;
    font-size: 12px;
    border-radius: 3px;
}
QPushButton#QuickBtn:hover {
    background-color: #3E6DB5;
}

/* شريط التبويبات Ribbon */
QTabWidget::pane {
    border: none;
    border-bottom: 1px solid #C8C6C4;
    background-color: #F3F2F1;
}
QTabBar::tab {
    background-color: #2B579A;
    color: #E1DFDD;
    padding: 7px 18px;
    font-size: 13px;
    border: none;
}
QTabBar::tab:selected {
    background-color: #F3F2F1;
    color: #2B579A;
    font-weight: bold;
    border-top-left-radius: 3px;
    border-top-right-radius: 3px;
}
QTabBar::tab:hover:!selected {
    background-color: #3E6DB5;
    color: white;
}

/* أزرار الأدوات داخل الريبون */
QPushButton.RibbonBtn {
    background-color: transparent;
    color: #323130;
    border: 1px solid transparent;
    border-radius: 4px;
    padding: 6px 10px;
    font-size: 12px;
}
QPushButton.RibbonBtn:hover {
    background-color: #E1DFDD;
    border: 1px solid #C8C6C4;
}
QPushButton.RibbonBtn:pressed {
    background-color: #D2D0CE;
}
QPushButton.PrimaryBtn {
    background-color: #2B579A;
    color: white;
    border: none;
    border-radius: 4px;
    padding: 6px 14px;
    font-size: 12px;
    font-weight: bold;
}
QPushButton.PrimaryBtn:hover {
    background-color: #1E3F72;
}

/* القوائم المنسدلة ومربعات الأرقام */
QFontComboBox, QSpinBox {
    background-color: white;
    border: 1px solid #C8C6C4;
    border-radius: 3px;
    padding: 4px 6px;
    font-size: 12px;
    color: #323130;
}

/* منطقة العمل والورقة */
QScrollArea {
    background-color: #E6E6E6;
    border: none;
}
QFrame#PageContainer {
    background-color: white;
    border: 1px solid #BDBDBD;
}
QTextEdit#PageEditor {
    background-color: white;
    border: none;
    color: #1A1A1A;
    selection-background-color: #B4D5FE;
}

/* شريط الحالة السفلي */
QStatusBar {
    background-color: #2B579A;
    color: white;
    font-size: 12px;
}
QStatusBar QLabel {
    color: white;
    padding: 2px 8px;
}
"""


class FindReplaceDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("بحث واستبدال")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setFixedSize(380, 150)

        layout = QGridLayout(self)
        layout.addWidget(QLabel("البحث عن:"), 0, 0)
        self.find_input = QLineEdit()
        layout.addWidget(self.find_input, 0, 1, 1, 2)

        layout.addWidget(QLabel("استبدال بـ:"), 1, 0)
        self.replace_input = QLineEdit()
        layout.addWidget(self.replace_input, 1, 1, 1, 2)

        btn_find = QPushButton("بحث عن التالي")
        btn_find.clicked.connect(self.find_next)
        btn_replace = QPushButton("استبدال الكل")
        btn_replace.clicked.connect(self.replace_all)

        layout.addWidget(btn_find, 2, 1)
        layout.addWidget(btn_replace, 2, 2)

    def find_next(self):
        text = self.find_input.text()
        if text and not self.editor.find(text):
            QMessageBox.information(self, "بحث", "لم يتم العثور على المزيد من النتائج.")

    def replace_all(self):
        find_text = self.find_input.text()
        replace_text = self.replace_input.text()
        if not find_text:
            return
        content = self.editor.toHtml()
        updated = content.replace(find_text, replace_text)
        self.editor.setHtml(updated)
        QMessageBox.information(self, "استبدال", "تم استبدال جميع النتائج بنجاح.")


class WordPro(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.current_zoom = 100
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle("Word Pro - مستند جديد")
        self.setGeometry(80, 50, 1200, 820)
        self.setLayoutDirection(Qt.RightToLeft)

        main_widget = QWidget()
        main_layout = QVBoxLayout(main_widget)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # 1. الشريط العلوي (شريط الوصول السريع)
        header = QWidget()
        header.setObjectName("TopHeader")
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(10, 4, 10, 4)

        self.title_label = QLabel("Word Pro  |  مستند جديد")
        self.title_label.setObjectName("AppTitle")
        header_layout.addWidget(self.title_label)
        header_layout.addStretch()

        for text, slot in [
            ("💾 حفظ", self.save_file),
            ("↩ تراجع", self.undo_action),
            ("↪ إعادة", self.redo_action),
            ("📄 تصدير PDF", self.export_pdf),
        ]:
            btn = QPushButton(text)
            btn.setObjectName("QuickBtn")
            btn.clicked.connect(slot)
            header_layout.addWidget(btn)

        main_layout.addWidget(header)

        # 2. شريط التبويبات (Ribbon)
        self.ribbon = QTabWidget()
        self.ribbon.setFixedHeight(96)
        self.ribbon.addTab(self.build_file_tab(), "ملف")
        self.ribbon.addTab(self.build_home_tab(), "الشريط الرئيسي")
        self.ribbon.addTab(self.build_insert_tab(), "إدراج")
        self.ribbon.addTab(self.build_review_tab(), "مراجعة وعرض")
        self.ribbon.setCurrentIndex(1)  # فتح الشريط الرئيسي افتراضياً
        main_layout.addWidget(self.ribbon)

        # 3. مساحة العمل والورقة (A4)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        workspace = QWidget()
        workspace_layout = QHBoxLayout(workspace)
        workspace_layout.setContentsMargins(30, 30, 30, 40)

        self.page_frame = QFrame()
        self.page_frame.setObjectName("PageContainer")
        self.page_frame.setFixedWidth(820)
        self.page_frame.setMinimumHeight(1050)

        page_layout = QVBoxLayout(self.page_frame)
        page_layout.setContentsMargins(65, 65, 65, 65)  # هوامش الورقة

        self.editor = QTextEdit()
        self.editor.setObjectName("PageEditor")
        self.editor.setFont(QFont("Arial", 14))
        self.editor.setAlignment(Qt.AlignRight)
        self.editor.textChanged.connect(self.update_status_bar)
        page_layout.addWidget(self.editor)

        workspace_layout.addStretch()
        workspace_layout.addWidget(self.page_frame)
        workspace_layout.addStretch()

        scroll.setWidget(workspace)
        main_layout.addWidget(scroll)

        self.setCentralWidget(main_widget)

        # 4. شريط الحالة السفلي + التكبير والتصغير
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)

        self.stats_label = QLabel("عدد الكلمات: 0  |  عدد الأحرف: 0")
        self.status_bar.addWidget(self.stats_label)

        zoom_widget = QWidget()
        zoom_layout = QHBoxLayout(zoom_widget)
        zoom_layout.setContentsMargins(0, 0, 10, 0)
        self.zoom_label = QLabel("100%")
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(70, 150)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(120)
        self.zoom_slider.valueChanged.connect(self.change_zoom)
        zoom_layout.addWidget(QLabel("تكبير:"))
        zoom_layout.addWidget(self.zoom_slider)
        zoom_layout.addWidget(self.zoom_label)
        self.status_bar.addPermanentWidget(zoom_widget)

        self.setup_shortcuts()

    def make_btn(self, text, slot, primary=False):
        btn = QPushButton(text)
        btn.setProperty("class", "PrimaryBtn" if primary else "RibbonBtn")
        btn.clicked.connect(slot)
        return btn

    def make_separator(self):
        sep = QFrame()
        sep.setFrameShape(QFrame.VLine)
        sep.setStyleSheet("color: #C8C6C4;")
        return sep

    # --- بناء تبويبات الريبون ---
    def build_file_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(15, 8, 15, 8)
        layout.addWidget(self.make_btn("📄 مستند جديد", self.new_file))
        layout.addWidget(self.make_btn("📂 فتح (.docx / .html / .txt)", self.open_file, primary=True))
        layout.addWidget(self.make_btn("💾 حفظ (.docx)", self.save_file))
        layout.addWidget(self.make_btn("💾 حفظ باسم...", self.save_file_as))
        layout.addWidget(self.make_separator())
        layout.addWidget(self.make_btn("📕 تصدير إلى PDF", self.export_pdf, primary=True))
        layout.addWidget(self.make_btn("🖨 طباعة", self.print_document))
        layout.addStretch()
        return tab

    def build_home_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(12, 8, 12, 8)
        layout.setSpacing(6)

        self.font_box = QFontComboBox()
        self.font_box.setCurrentFont(QFont("Arial"))
        self.font_box.setFixedWidth(160)
        self.font_box.currentFontChanged.connect(lambda f: self.editor.setCurrentFont(f))
        layout.addWidget(self.font_box)

        self.font_size = QSpinBox()
        self.font_size.setRange(8, 72)
        self.font_size.setValue(14)
        self.font_size.setFixedWidth(55)
        self.font_size.valueChanged.connect(lambda s: self.editor.setFontPointSize(s))
        layout.addWidget(self.font_size)

        layout.addWidget(self.make_separator())
        layout.addWidget(self.make_btn("B عريض", self.toggle_bold))
        layout.addWidget(self.make_btn("I مائل", self.toggle_italic))
        layout.addWidget(self.make_btn("U تسطير", self.toggle_underline))
        layout.addWidget(self.make_btn("🎨 لون النص", self.change_text_color))
        layout.addWidget(self.make_btn("🖍 تمييز", self.change_highlight_color))

        layout.addWidget(self.make_separator())
        layout.addWidget(self.make_btn("يمين", lambda: self.editor.setAlignment(Qt.AlignRight)))
        layout.addWidget(self.make_btn("وسط", lambda: self.editor.setAlignment(Qt.AlignCenter)))
        layout.addWidget(self.make_btn("يسار", lambda: self.editor.setAlignment(Qt.AlignLeft)))
        layout.addWidget(self.make_btn("ضبط", lambda: self.editor.setAlignment(Qt.AlignJustify)))

        layout.addWidget(self.make_separator())
        layout.addWidget(self.make_btn("• نقطية", lambda: self.editor.textCursor().insertList(QTextListFormat.ListDisc)))
        layout.addWidget(self.make_btn("1. مرقمة", lambda: self.editor.textCursor().insertList(QTextListFormat.ListDecimal)))
        layout.addStretch()
        return tab

    def build_insert_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(15, 8, 15, 8)
        layout.addWidget(self.make_btn("🖼 إدراج صورة", self.insert_image))
        layout.addWidget(self.make_btn("▦ إدراج جدول", self.insert_table))
        layout.addWidget(self.make_btn("— خط فاصل", lambda: self.editor.textCursor().insertHtml("<hr/>")))
        layout.addStretch()
        return tab

    def build_review_tab(self):
        tab = QWidget()
        layout = QHBoxLayout(tab)
        layout.setContentsMargins(15, 8, 15, 8)
        layout.addWidget(self.make_btn("🔍 بحث واستبدال (Ctrl+F)", self.open_find_replace))
        layout.addWidget(self.make_btn("✂ قص", lambda: self.editor.cut()))
        layout.addWidget(self.make_btn("📋 نسخ", lambda: self.editor.copy()))
        layout.addWidget(self.make_btn("📌 لصق", lambda: self.editor.paste()))
        layout.addStretch()
        return tab

    def setup_shortcuts(self):
        from PyQt5.QtWidgets import QShortcut
        QShortcut(QKeySequence("Ctrl+S"), self, self.save_file)
        QShortcut(QKeySequence("Ctrl+O"), self, self.open_file)
        QShortcut(QKeySequence("Ctrl+N"), self, self.new_file)
        QShortcut(QKeySequence("Ctrl+P"), self, self.print_document)
        QShortcut(QKeySequence("Ctrl+F"), self, self.open_find_replace)
        QShortcut(QKeySequence("Ctrl+B"), self, self.toggle_bold)
        QShortcut(QKeySequence("Ctrl+I"), self, self.toggle_italic)
        QShortcut(QKeySequence("Ctrl+U"), self, self.toggle_underline)

    # --- وظائف التحرير والتنسيق ---
    def undo_action(self):
        self.editor.undo()

    def redo_action(self):
        self.editor.redo()

    def toggle_bold(self):
        weight = QFont.Normal if self.editor.fontWeight() == QFont.Bold else QFont.Bold
        self.editor.setFontWeight(weight)

    def toggle_italic(self):
        self.editor.setFontItalic(not self.editor.fontItalic())

    def toggle_underline(self):
        self.editor.setFontUnderline(not self.editor.fontUnderline())

    def change_text_color(self):
        color = QColorDialog.getColor()
        if color.isValid():
            self.editor.setTextColor(color)

    def change_highlight_color(self):
        color = QColorDialog.getColor()
        if color.isValid():
            self.editor.setTextBackgroundColor(color)

    def change_zoom(self, value):
        self.zoom_label.setText(f"{value}%")
        new_width = int(820 * (value / 100.0))
        self.page_frame.setFixedWidth(new_width)

    def open_find_replace(self):
        dlg = FindReplaceDialog(self.editor, self)
        dlg.exec_()

    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "اختر صورة", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)"
        )
        if path:
            self.editor.textCursor().insertHtml(f'<img src="{path}" width="420"/>')

    def insert_table(self):
        rows, ok1 = QInputDialog.getInt(self, "إدراج جدول", "عدد الصفوف:", 3, 1, 50)
        if not ok1:
            return
        cols, ok2 = QInputDialog.getInt(self, "إدراج جدول", "عدد الأعمدة:", 3, 1, 20)
        if not ok2:
            return
        table_format = QTextTableFormat()
        table_format.setBorder(1)
        table_format.setCellPadding(8)
        self.editor.textCursor().insertTable(rows, cols, table_format)

    # --- دعم ملفات DOCX و PDF ---
    def new_file(self):
        self.editor.clear()
        self.current_file = None
        self.title_label.setText("Word Pro  |  مستند جديد")
        self.setWindowTitle("Word Pro - مستند جديد")

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "فتح مستند", "",
            "مستندات Word (*.docx);;مستندات منسقة (*.html *.htm);;ملفات نصية (*.txt)"
        )
        if not path:
            return
        try:
            if path.lower().endswith(".docx"):
                self.load_docx(path)
            elif path.lower().endswith((".html", ".htm")):
                with open(path, "r", encoding="utf-8") as f:
                    self.editor.setHtml(f.read())
            else:
                with open(path, "r", encoding="utf-8") as f:
                    self.editor.setPlainText(f.read())
            self.current_file = path
            name = os.path.basename(path)
            self.title_label.setText(f"Word Pro  |  {name}")
            self.setWindowTitle(f"Word Pro - {name}")
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"تعذر فتح الملف:\n{e}")

    def load_docx(self, path):
        doc = Document(path)
        self.editor.clear()
        cursor = self.editor.textCursor()

        align_map = {
            WD_ALIGN_PARAGRAPH.RIGHT: Qt.AlignRight,
            WD_ALIGN_PARAGRAPH.CENTER: Qt.AlignCenter,
            WD_ALIGN_PARAGRAPH.LEFT: Qt.AlignLeft,
            WD_ALIGN_PARAGRAPH.JUSTIFY: Qt.AlignJustify,
        }

        for idx, para in enumerate(doc.paragraphs):
            if idx > 0:
                cursor.insertBlock()
            block_fmt = QTextBlockFormat()
            block_fmt.setAlignment(align_map.get(para.alignment, Qt.AlignRight))
            cursor.setBlockFormat(block_fmt)

            for run in para.runs:
                char_fmt = QTextCharFormat()
                if run.bold:
                    char_fmt.setFontWeight(QFont.Bold)
                if run.italic:
                    char_fmt.setFontItalic(True)
                if run.underline:
                    char_fmt.setFontUnderline(True)
                if run.font.name:
                    char_fmt.setFontFamily(run.font.name)
                if run.font.size:
                    char_fmt.setFontPointSize(run.font.size.pt)
                else:
                    char_fmt.setFontPointSize(14)
                if run.font.color and run.font.color.rgb:
                    hex_color = str(run.font.color.rgb)
                    char_fmt.setForeground(QColor(f"#{hex_color}"))

                cursor.insertText(run.text, char_fmt)

    def save_docx(self, path):
        doc = Document()
        block = self.editor.document().begin()

        while block.isValid():
            p = doc.add_paragraph()
            align = block.blockFormat().alignment()
            if align & Qt.AlignCenter:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            elif align & Qt.AlignLeft:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            elif align & Qt.AlignJustify:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

            it = block.begin()
            while not it.atEnd():
                frag = it.fragment()
                if frag.isValid():
                    run = p.add_run(frag.text())
                    fmt = frag.charFormat()
                    run.bold = fmt.fontWeight() == QFont.Bold
                    run.italic = fmt.fontItalic()
                    run.underline = fmt.fontUnderline()
                    if fmt.fontFamily():
                        run.font.name = fmt.fontFamily()
                    if fmt.fontPointSize() > 0:
                        run.font.size = Pt(fmt.fontPointSize())
                    color = fmt.foreground().color()
                    if color.isValid() and color != QColor(0, 0, 0):
                        run.font.color.rgb = RGBColor(color.red(), color.green(), color.blue())
                it += 1
            block = block.next()

        doc.save(path)

    def save_file(self):
        if self.current_file:
            self._write_file(self.current_file)
        else:
            self.save_file_as()

    def save_file_as(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ المستند", "",
            "مستند Word (*.docx);;مستند منسق (*.html);;ملف نصي (*.txt)"
        )
        if path:
            self.current_file = path
            self._write_file(path)

    def _write_file(self, path):
        try:
            if path.lower().endswith(".docx"):
                self.save_docx(path)
            elif path.lower().endswith(".txt"):
                with open(path, "w", encoding="utf-8") as f:
                    f.write(self.editor.toPlainText())
            else:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(self.editor.toHtml())
            name = os.path.basename(path)
            self.title_label.setText(f"Word Pro  |  {name}")
            self.setWindowTitle(f"Word Pro - {name}")
            self.status_bar.showMessage("تم حفظ المستند بنجاح ✓", 3000)
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"تعذر حفظ الملف:\n{e}")

    def export_pdf(self):
        path, _ = QFileDialog.getSaveFileName(self, "تصدير إلى PDF", "", "PDF Files (*.pdf)")
        if path:
            printer = QPrinter(QPrinter.HighResolution)
            printer.setOutputFormat(QPrinter.PdfFormat)
            printer.setPageSize(QPrinter.A4)
            printer.setOutputFileName(path)
            self.editor.document().print_(printer)
            self.status_bar.showMessage("تم تصدير ملف PDF بنجاح ✓", 3000)

    def print_document(self):
        printer = QPrinter(QPrinter.HighResolution)
        printer.setPageSize(QPrinter.A4)
        dialog = QPrintDialog(printer, self)
        if dialog.exec_() == QPrintDialog.Accepted:
            self.editor.document().print_(printer)

    def update_status_bar(self):
        text = self.editor.toPlainText()
        words = len(text.split())
        chars = len(text)
        self.stats_label.setText(f"عدد الكلمات: {words}  |  عدد الأحرف: {chars}")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(MODERN_STYLESHEET)
    window = WordPro()
    window.show()
    sys.exit(app.exec_())
