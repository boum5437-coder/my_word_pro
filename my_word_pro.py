import sys
import os
from datetime import datetime
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QTextEdit, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QPushButton, QToolButton, QFontComboBox, QSpinBox, QFileDialog,
    QMessageBox, QColorDialog, QStatusBar, QInputDialog, QLabel, QScrollArea,
    QFrame, QSlider, QDialog, QLineEdit, QGridLayout, QGraphicsDropShadowEffect,
    QComboBox, QShortcut
)
from PyQt5.QtGui import (
    QFont, QTextListFormat, QTextTableFormat, QColor, QKeySequence,
    QTextCharFormat, QTextBlockFormat, QIcon, QPixmap, QPainter, QPen, QBrush
)
from PyQt5.QtCore import Qt, QSize
from PyQt5.QtPrintSupport import QPrinter, QPrintDialog, QPrintPreviewDialog

from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


WORD2016_STYLE = """
QMainWindow {
    background-color: #E6E6E6;
    font-family: "Segoe UI", "Tahoma", "Arial";
}
QWidget#TitleBar {
    background-color: #2B579A;
}
QLabel#DocTitle {
    color: #FFFFFF;
    font-size: 13px;
    font-weight: bold;
}
QToolButton#QuickTool {
    background-color: transparent;
    color: white;
    border: none;
    padding: 4px 6px;
    border-radius: 2px;
}
QToolButton#QuickTool:hover {
    background-color: #3E6DB5;
}

/* شريط التبويبات Word 2016 */
QTabWidget::pane {
    border: none;
    border-bottom: 1px solid #C6C6C6;
    background-color: #F3F2F1;
}
QTabBar {
    background-color: #2B579A;
}
QTabBar::tab {
    background-color: #2B579A;
    color: #FFFFFF;
    padding: 6px 18px;
    font-size: 12px;
    border: none;
    margin-left: 2px;
}
QTabBar::tab:selected {
    background-color: #F3F2F1;
    color: #2B579A;
    font-weight: bold;
}
QTabBar::tab:hover:!selected {
    background-color: #3E6DB5;
}

/* مجموعات الريبون */
QLabel#GroupLabel {
    color: #666666;
    font-size: 10px;
}
QFrame#GroupSep {
    background-color: #D1D1D1;
    max-width: 1px;
    margin-top: 6px;
    margin-bottom: 6px;
}

/* أزرار الريبون */
QToolButton.BigRibbonBtn {
    background-color: transparent;
    color: #262626;
    border: 1px solid transparent;
    border-radius: 2px;
    padding: 4px 6px;
    font-size: 11px;
}
QToolButton.BigRibbonBtn:hover {
    background-color: #D5E1F2;
    border: 1px solid #A3BDE3;
}
QToolButton.SmallRibbonBtn {
    background-color: transparent;
    color: #262626;
    border: 1px solid transparent;
    border-radius: 2px;
    padding: 3px 5px;
    font-size: 11px;
}
QToolButton.SmallRibbonBtn:hover {
    background-color: #D5E1F2;
    border: 1px solid #A3BDE3;
}
QPushButton.StyleCard {
    background-color: #FFFFFF;
    border: 1px solid #D1D1D1;
    border-radius: 2px;
    padding: 4px 10px;
    color: #262626;
}
QPushButton.StyleCard:hover {
    border: 1px solid #2B579A;
    background-color: #EDF3FA;
}

QFontComboBox, QSpinBox, QComboBox {
    background-color: #FFFFFF;
    border: 1px solid #C6C6C6;
    padding: 2px 5px;
    font-size: 11px;
    color: #262626;
    min-height: 22px;
}

/* مساحة العمل والورقة */
QScrollArea {
    background-color: #E6E6E6;
    border: none;
}
QFrame#PageContainer {
    background-color: #FFFFFF;
    border: 1px solid #C6C6C6;
}
QTextEdit#PageEditor {
    background-color: transparent;
    border: none;
    color: #1A1A1A;
    selection-background-color: #B4D5FE;
}

/* شريط الحالة Word 2016 */
QStatusBar {
    background-color: #2B579A;
    color: #FFFFFF;
    font-size: 11px;
    max-height: 26px;
}
QStatusBar QLabel {
    color: #FFFFFF;
    padding: 0px 8px;
}
"""


def draw_icon(kind, color="#2B579A", size=24):
    """رسم أيقونات احترافية برمجياً تعمل على جميع إصدارات ويندوز بدون مربعات"""
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    p = QPainter(pix)
    p.setRenderHint(QPainter.Antialiasing)
    pen = QPen(QColor(color), 1.8)
    p.setPen(pen)

    if kind == "save":
        p.drawRect(4, 4, size - 8, size - 8)
        p.fillRect(7, 4, size - 14, 6, QColor(color))
        p.drawRect(7, size - 10, size - 14, 6)
    elif kind == "open":
        p.drawRect(3, 7, size - 6, size - 11)
        p.drawLine(3, 7, 9, 4)
        p.drawLine(9, 4, 13, 7)
    elif kind == "new":
        p.drawRect(5, 3, size - 10, size - 6)
        p.drawLine(8, 9, size - 8, 9)
        p.drawLine(8, 13, size - 8, 13)
    elif kind == "pdf":
        p.setBrush(QBrush(QColor("#C43E1C")))
        p.setPen(Qt.NoPen)
        p.drawRoundedRect(2, 3, size - 4, size - 6, 3, 3)
        p.setPen(QColor("#FFFFFF"))
        p.setFont(QFont("Arial", 7, QFont.Bold))
        p.drawText(pix.rect(), Qt.AlignCenter, "PDF")
    elif kind == "print":
        p.drawRect(6, 3, size - 12, 6)
        p.drawRect(3, 9, size - 6, 8)
        p.drawRect(6, 14, size - 12, 6)
    elif kind == "undo":
        p.drawArc(6, 7, size - 12, size - 12, 0, 180 * 16)
        p.drawLine(6, 13, 3, 10)
        p.drawLine(6, 13, 10, 10)
    elif kind == "redo":
        p.drawArc(6, 7, size - 12, size - 12, 0, 180 * 16)
        p.drawLine(size - 6, 13, size - 3, 10)
        p.drawLine(size - 6, 13, size - 10, 10)
    elif kind == "paste":
        p.drawRect(5, 5, size - 10, size - 8)
        p.fillRect(8, 3, size - 16, 4, QColor(color))
    elif kind == "copy":
        p.drawRect(4, 4, size - 11, size - 11)
        p.drawRect(8, 8, size - 11, size - 11)
    elif kind == "cut":
        p.drawEllipse(4, size - 9, 5, 5)
        p.drawEllipse(size - 9, size - 9, 5, 5)
        p.drawLine(7, size - 9, size - 6, 4)
        p.drawLine(size - 7, size - 9, 6, 4)
    elif kind == "image":
        p.drawRect(3, 4, size - 6, size - 8)
        p.drawEllipse(6, 7, 3, 3)
        p.drawLine(4, size - 5, 10, 11)
        p.drawLine(10, 11, 14, 15)
        p.drawLine(14, 15, 18, 10)
        p.drawLine(18, 10, size - 4, size - 5)
    elif kind == "table":
        p.drawRect(3, 4, size - 6, size - 8)
        p.drawLine(3, 10, size - 3, 10)
        p.drawLine(3, 15, size - 3, 15)
        p.drawLine(9, 4, 9, size - 4)
        p.drawLine(15, 4, 15, size - 4)
    elif kind == "find":
        p.drawEllipse(4, 4, 11, 11)
        p.drawLine(13, 13, size - 4, size - 4)
    elif kind.startswith("align_"):
        ys = [5, 9, 13, 17]
        for i, y in enumerate(ys):
            if kind == "align_right":
                x1 = 4 if i % 2 == 0 else 8
                p.drawLine(x1, y, size - 4, y)
            elif kind == "align_left":
                x2 = size - 4 if i % 2 == 0 else size - 8
                p.drawLine(4, y, x2, y)
            elif kind == "align_center":
                pad = 4 if i % 2 == 0 else 7
                p.drawLine(pad, y, size - pad, y)
            else:
                p.drawLine(4, y, size - 4, y)
    elif kind == "bullet":
        for y in [6, 12, 18]:
            p.drawEllipse(size - 6, y - 1, 2, 2)
            p.drawLine(4, y, size - 9, y)
    elif kind == "number":
        p.setFont(QFont("Arial", 6, QFont.Bold))
        for idx, y in enumerate([8, 14, 20], 1):
            p.drawText(size - 8, y, str(idx))
            p.drawLine(4, y - 2, size - 10, y - 2)
    p.end()
    return QIcon(pix)


class HorizontalRuler(QWidget):
    """مسطرة أفقية مشابهة لمسطرة Word 2016"""
    def __init__(self, width=820):
        super().__init__()
        self.setFixedSize(width, 22)

    def paintEvent(self, event):
        p = QPainter(self)
        p.fillRect(self.rect(), QColor("#FFFFFF"))
        p.setPen(QColor("#D0D0D0"))
        p.drawRect(0, 0, self.width() - 1, self.height() - 1)
        # الهوامش الرمادية
        p.fillRect(0, 0, 65, self.height(), QColor("#D9D9D9"))
        p.fillRect(self.width() - 65, 0, 65, self.height(), QColor("#D9D9D9"))

        p.setPen(QColor("#666666"))
        p.setFont(QFont("Arial", 7))
        step = 38  # تقريباً 1 سم
        num = 1
        for x in range(65 + step, self.width() - 65, step):
            p.drawLine(x, 14, x, 21)
            p.drawText(x - 4, 12, str(num))
            num += 1
        p.end()


class FindReplaceDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.editor = editor
        self.setWindowTitle("بحث واستبدال")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setFixedSize(400, 150)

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
            QMessageBox.information(self, "بحث", "تم الوصول إلى نهاية المستند.")

    def replace_all(self):
        find_text = self.find_input.text()
        replace_text = self.replace_input.text()
        if not find_text:
            return
        self.editor.setHtml(self.editor.toHtml().replace(find_text, replace_text))
        QMessageBox.information(self, "استبدال", "تم استبدال جميع النتائج بنجاح.")


class Word2016App(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle("Word 2016 - مستند 1")
        self.setGeometry(60, 40, 1240, 840)
        self.setLayoutDirection(Qt.RightToLeft)

        root = QWidget()
        root_layout = QVBoxLayout(root)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # 1. شريط العنوان والوصول السريع (Word 2016 Blue Header)
        title_bar = QWidget()
        title_bar.setObjectName("TitleBar")
        title_bar.setFixedHeight(34)
        tb_layout = QHBoxLayout(title_bar)
        tb_layout.setContentsMargins(10, 0, 10, 0)
        tb_layout.setSpacing(4)

        for icon_name, tip, slot in [
            ("save", "حفظ (Ctrl+S)", self.save_file),
            ("undo", "تراجع (Ctrl+Z)", lambda: self.editor.undo()),
            ("redo", "إعادة (Ctrl+Y)", lambda: self.editor.redo()),
            ("print", "طباعة (Ctrl+P)", self.print_document),
        ]:
            btn = QToolButton()
            btn.setObjectName("QuickTool")
            btn.setIcon(draw_icon(icon_name, "#FFFFFF", 18))
            btn.setToolTip(tip)
            btn.clicked.connect(slot)
            tb_layout.addWidget(btn)

        tb_layout.addStretch()
        self.doc_title = QLabel("مستند 1 - Word")
        self.doc_title.setObjectName("DocTitle")
        tb_layout.addWidget(self.doc_title)
        tb_layout.addStretch()
        root_layout.addWidget(title_bar)

        # 2. شريط التبويبات Word 2016 (Ribbon)
        self.ribbon = QTabWidget()
        self.ribbon.setFixedHeight(122)
        self.ribbon.addTab(self.build_file_tab(), "ملف")
        self.ribbon.addTab(self.build_home_tab(), "الشريط الرئيسي")
        self.ribbon.addTab(self.build_insert_tab(), "إدراج")
        self.ribbon.addTab(self.build_layout_tab(), "تخطيط")
        self.ribbon.addTab(self.build_view_tab(), "عرض")
        self.ribbon.setCurrentIndex(1)
        root_layout.addWidget(self.ribbon)

        # 3. مساحة العمل + المسطرة + الورقة A4 بدون شريط تمرير داخلي
        self.scroll = QScrollArea()
        self.scroll.setWidgetResizable(True)

        workspace = QWidget()
        ws_layout = QVBoxLayout(workspace)
        ws_layout.setContentsMargins(20, 12, 20, 40)
        ws_layout.setAlignment(Qt.AlignHCenter | Qt.AlignTop)

        self.ruler = HorizontalRuler(820)
        ws_layout.addWidget(self.ruler, alignment=Qt.AlignHCenter)

        self.page_frame = QFrame()
        self.page_frame.setObjectName("PageContainer")
        self.page_frame.setFixedWidth(820)
        self.page_frame.setMinimumHeight(1100)

        shadow = QGraphicsDropShadowEffect(self)
        shadow.setBlurRadius(18)
        shadow.setColor(QColor(0, 0, 0, 55))
        shadow.setOffset(0, 3)
        self.page_frame.setGraphicsEffect(shadow)

        self.page_layout = QVBoxLayout(self.page_frame)
        self.page_layout.setContentsMargins(65, 65, 65, 65)

        self.editor = QTextEdit()
        self.editor.setObjectName("PageEditor")
        self.editor.setFont(QFont("Arial", 14))
        self.editor.setAlignment(Qt.AlignRight)
        # إلغاء شريط التمرير الداخلي لتتمدد الورقة بسلاسة مثل Word
        self.editor.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.editor.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.editor.textChanged.connect(self.on_text_changed)
        self.page_layout.addWidget(self.editor)

        ws_layout.addWidget(self.page_frame, alignment=Qt.AlignHCenter)
        self.scroll.setWidget(workspace)
        root_layout.addWidget(self.scroll)

        self.setCentralWidget(root)

        # 4. شريط الحالة السفلي
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.stats_label = QLabel("الكلمات: 0   |   الأحرف: 0   |   العربية (RTL)")
        self.status_bar.addWidget(self.stats_label)

        zoom_box = QWidget()
        zl = QHBoxLayout(zoom_box)
        zl.setContentsMargins(0, 0, 10, 0)
        self.zoom_label = QLabel("100%")
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(70, 150)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(120)
        self.zoom_slider.valueChanged.connect(self.change_zoom)
        zl.addWidget(self.zoom_slider)
        zl.addWidget(self.zoom_label)
        self.status_bar.addPermanentWidget(zoom_box)

        self.setup_shortcuts()

    # --- أدوات بناء المجموعات ---
    def ribbon_group(self, title, content_widget):
        box = QWidget()
        v = QVBoxLayout(box)
        v.setContentsMargins(6, 4, 6, 2)
        v.setSpacing(2)
        v.addWidget(content_widget)
        lbl = QLabel(title)
        lbl.setObjectName("GroupLabel")
        lbl.setAlignment(Qt.AlignCenter)
        v.addWidget(lbl)
        return box

    def sep(self):
        s = QFrame()
        s.setObjectName("GroupSep")
        s.setFrameShape(QFrame.VLine)
        return s

    def big_btn(self, text, icon_kind, slot, color="#2B579A"):
        btn = QToolButton()
        btn.setProperty("class", "BigRibbonBtn")
        btn.setText(text)
        btn.setIcon(draw_icon(icon_kind, color, 26))
        btn.setIconSize(QSize(26, 26))
        btn.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
        btn.clicked.connect(slot)
        return btn

    def small_btn(self, text, slot, icon_kind=None, bold=False, italic=False, underline=False, tip=""):
        btn = QToolButton()
        btn.setProperty("class", "SmallRibbonBtn")
        if icon_kind:
            btn.setIcon(draw_icon(icon_kind, "#333333", 16))
            btn.setIconSize(QSize(16, 16))
        if text:
            btn.setText(text)
        f = QFont("Segoe UI", 9)
        f.setBold(bold)
        f.setItalic(italic)
        f.setUnderline(underline)
        btn.setFont(f)
        if tip:
            btn.setToolTip(tip)
        btn.clicked.connect(slot)
        return btn

    # --- بناء تبويبات Word 2016 ---
    def build_file_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("جديد", "new", self.new_file))
        l1.addWidget(self.big_btn("فتح ملف", "open", self.open_file))
        l1.addWidget(self.big_btn("حفظ", "save", self.save_file))
        l1.addWidget(self.big_btn("حفظ باسم", "save", self.save_file_as, "#107C10"))
        h.addWidget(self.ribbon_group("المستند", g1))
        h.addWidget(self.sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        l2.setContentsMargins(0, 0, 0, 0)
        l2.addWidget(self.big_btn("تصدير PDF", "pdf", self.export_pdf))
        l2.addWidget(self.big_btn("طباعة", "print", self.print_document))
        l2.addWidget(self.big_btn("معاينة", "find", self.print_preview))
        h.addWidget(self.ribbon_group("تصدير وطباعة", g2))
        h.addStretch()
        return tab

    def build_home_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(6, 2, 6, 2)
        h.setSpacing(4)

        # 1. الحافظة
        clip_w = QWidget()
        clip_l = QHBoxLayout(clip_w)
        clip_l.setContentsMargins(0, 0, 0, 0)
        clip_l.addWidget(self.big_btn("لصق", "paste", lambda: self.editor.paste()))
        col = QVBoxLayout()
        col.addWidget(self.small_btn("قص", lambda: self.editor.cut(), "cut"))
        col.addWidget(self.small_btn("نسخ", lambda: self.editor.copy(), "copy"))
        clip_l.addLayout(col)
        h.addWidget(self.ribbon_group("الحافظة", clip_w))
        h.addWidget(self.sep())

        # 2. خط
        font_w = QWidget()
        font_v = QVBoxLayout(font_w)
        font_v.setContentsMargins(0, 0, 0, 0)
        font_v.setSpacing(4)

        row1 = QHBoxLayout()
        self.font_box = QFontComboBox()
        self.font_box.setCurrentFont(QFont("Arial"))
        self.font_box.setFixedWidth(145)
        self.font_box.currentFontChanged.connect(lambda f: self.editor.setCurrentFont(f))
        row1.addWidget(self.font_box)

        self.font_size = QSpinBox()
        self.font_size.setRange(8, 72)
        self.font_size.setValue(14)
        self.font_size.setFixedWidth(48)
        self.font_size.valueChanged.connect(lambda s: self.editor.setFontPointSize(s))
        row1.addWidget(self.font_size)

        row1.addWidget(self.small_btn("A+", lambda: self.step_font_size(2), bold=True, tip="تكبير الخط"))
        row1.addWidget(self.small_btn("A-", lambda: self.step_font_size(-2), tip="تصغير الخط"))
        row1.addWidget(self.small_btn("مسح", self.clear_formatting, tip="مسح التنسيق"))
        font_v.addLayout(row1)

        row2 = QHBoxLayout()
        row2.addWidget(self.small_btn("B", self.toggle_bold, bold=True, tip="عريض"))
        row2.addWidget(self.small_btn("I", self.toggle_italic, italic=True, tip="مائل"))
        row2.addWidget(self.small_btn("U", self.toggle_underline, underline=True, tip="تسطير"))
        row2.addWidget(self.small_btn("ab", self.toggle_strike, tip="يتوسطه خط"))
        row2.addWidget(self.small_btn("X²", lambda: self.set_script(QTextCharFormat.AlignSuperScript), tip="مرتفع"))
        row2.addWidget(self.small_btn("X₂", lambda: self.set_script(QTextCharFormat.AlignSubScript), tip="منخفض"))
        row2.addWidget(self.small_btn("لون النص", self.change_text_color))
        row2.addWidget(self.small_btn("تمييز", self.change_highlight_color))
        font_v.addLayout(row2)
        h.addWidget(self.ribbon_group("خط", font_w))
        h.addWidget(self.sep())

        # 3. فقرة
        para_w = QWidget()
        para_v = QVBoxLayout(para_w)
        para_v.setContentsMargins(0, 0, 0, 0)
        para_v.setSpacing(4)

        prow1 = QHBoxLayout()
        prow1.addWidget(self.small_btn("", lambda: self.editor.textCursor().insertList(QTextListFormat.ListDisc), "bullet", tip="قائمة نقطية"))
        prow1.addWidget(self.small_btn("", lambda: self.editor.textCursor().insertList(QTextListFormat.ListDecimal), "number", tip="قائمة مرقمة"))
        prow1.addWidget(self.small_btn("RTL", lambda: self.set_direction(Qt.RightToLeft), tip="اتجاه من اليمين لليسار"))
        prow1.addWidget(self.small_btn("LTR", lambda: self.set_direction(Qt.LeftToRight), tip="اتجاه من اليسار لليمين"))

        spacing_cb = QComboBox()
        spacing_cb.addItems(["تباعد 1.0", "تباعد 1.15", "تباعد 1.5", "تباعد 2.0"])
        spacing_cb.setFixedWidth(82)
        spacing_cb.currentIndexChanged.connect(self.change_line_spacing)
        prow1.addWidget(spacing_cb)
        para_v.addLayout(prow1)

        prow2 = QHBoxLayout()
        prow2.addWidget(self.small_btn("", lambda: self.editor.setAlignment(Qt.AlignRight), "align_right", tip="محاذاة لليمين"))
        prow2.addWidget(self.small_btn("", lambda: self.editor.setAlignment(Qt.AlignCenter), "align_center", tip="توسيط"))
        prow2.addWidget(self.small_btn("", lambda: self.editor.setAlignment(Qt.AlignLeft), "align_left", tip="محاذاة لليسار"))
        prow2.addWidget(self.small_btn("", lambda: self.editor.setAlignment(Qt.AlignJustify), "align_justify", tip="ضبط"))
        para_v.addLayout(prow2)
        h.addWidget(self.ribbon_group("فقرة", para_w))
        h.addWidget(self.sep())

        # 4. أنماط
        styles_w = QWidget()
        styles_l = QHBoxLayout(styles_w)
        styles_l.setContentsMargins(0, 0, 0, 0)
        for name, size, color, bold in [
            ("عادي", 14, "#1A1A1A", False),
            ("عنوان 1", 20, "#2B579A", True),
            ("عنوان 2", 16, "#2E74B5", True),
            ("عنوان رئيسي", 26, "#1F3864", True),
        ]:
            btn = QPushButton(name)
            btn.setProperty("class", "StyleCard")
            btn.clicked.connect(lambda _, s=size, c=color, b=bold: self.apply_style(s, c, b))
            styles_l.addWidget(btn)
        h.addWidget(self.ribbon_group("أنماط", styles_w))
        h.addWidget(self.sep())

        # 5. تحرير
        edit_w = QWidget()
        edit_l = QHBoxLayout(edit_w)
        edit_l.setContentsMargins(0, 0, 0, 0)
        edit_l.addWidget(self.big_btn("بحث واستبدال", "find", self.open_find_replace))
        h.addWidget(self.ribbon_group("تحرير", edit_w))
        h.addStretch()
        return tab

    def build_insert_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("صورة", "image", self.insert_image))
        l1.addWidget(self.big_btn("جدول", "table", self.insert_table))
        l1.addWidget(self.big_btn("خط فاصل", "new", lambda: self.editor.textCursor().insertHtml("<hr/>")))
        l1.addWidget(self.big_btn("التاريخ والوقت", "new", self.insert_datetime))
        l1.addWidget(self.big_btn("رابط تشعبي", "open", self.insert_link))
        h.addWidget(self.ribbon_group("عناصر الإدراج", g1))
        h.addStretch()
        return tab

    def build_layout_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("هوامش عادية", "new", lambda: self.set_margins(65)))
        l1.addWidget(self.big_btn("هوامش ضيقة", "new", lambda: self.set_margins(30)))
        l1.addWidget(self.big_btn("هوامش عريضة", "new", lambda: self.set_margins(100)))
        l1.addWidget(self.big_btn("لون الصفحة", "image", self.change_page_color))
        h.addWidget(self.ribbon_group("إعداد الصفحة", g1))
        h.addStretch()
        return tab

    def build_view_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("تكبير 100%", "find", lambda: self.zoom_slider.setValue(100)))
        l1.addWidget(self.big_btn("إظهار/إخفاء المسطرة", "table", self.toggle_ruler))
        l1.addWidget(self.big_btn("إحصاءات المستند", "new", self.show_stats))
        h.addWidget(self.ribbon_group("العرض والمراجعة", g1))
        h.addStretch()
        return tab

    def setup_shortcuts(self):
        QShortcut(QKeySequence("Ctrl+S"), self, self.save_file)
        QShortcut(QKeySequence("Ctrl+O"), self, self.open_file)
        QShortcut(QKeySequence("Ctrl+N"), self, self.new_file)
        QShortcut(QKeySequence("Ctrl+P"), self, self.print_document)
        QShortcut(QKeySequence("Ctrl+F"), self, self.open_find_replace)
        QShortcut(QKeySequence("Ctrl+B"), self, self.toggle_bold)
        QShortcut(QKeySequence("Ctrl+I"), self, self.toggle_italic)
        QShortcut(QKeySequence("Ctrl+U"), self, self.toggle_underline)

    # --- وظائف التنسيق والتمدد التلقائي للورقة ---
    def on_text_changed(self):
        # تحديث عدد الكلمات والأحرف
        text = self.editor.toPlainText()
        words = len(text.split())
        chars = len(text)
        self.stats_label.setText(f"الكلمات: {words}   |   الأحرف: {chars}   |   العربية")
        # تمدد الورقة تلقائياً مع النص لإلغاء شريط التمرير الداخلي
        doc_height = int(self.editor.document().size().height()) + 150
        self.page_frame.setMinimumHeight(max(1100, doc_height))

    def step_font_size(self, delta):
        new_size = max(8, min(72, self.font_size.value() + delta))
        self.font_size.setValue(new_size)

    def clear_formatting(self):
        fmt = QTextCharFormat()
        fmt.setFont(QFont("Arial", 14))
        self.editor.setCurrentCharFormat(fmt)

    def toggle_bold(self):
        w = QFont.Normal if self.editor.fontWeight() == QFont.Bold else QFont.Bold
        self.editor.setFontWeight(w)

    def toggle_italic(self):
        self.editor.setFontItalic(not self.editor.fontItalic())

    def toggle_underline(self):
        self.editor.setFontUnderline(not self.editor.fontUnderline())

    def toggle_strike(self):
        fmt = self.editor.currentCharFormat()
        fmt.setFontStrikeOut(not fmt.fontStrikeOut())
        self.editor.setCurrentCharFormat(fmt)

    def set_script(self, align):
        fmt = self.editor.currentCharFormat()
        if fmt.verticalAlignment() == align:
            fmt.setVerticalAlignment(QTextCharFormat.AlignNormal)
        else:
            fmt.setVerticalAlignment(align)
        self.editor.setCurrentCharFormat(fmt)

    def change_text_color(self):
        c = QColorDialog.getColor()
        if c.isValid():
            self.editor.setTextColor(c)

    def change_highlight_color(self):
        c = QColorDialog.getColor()
        if c.isValid():
            self.editor.setTextBackgroundColor(c)

    def set_direction(self, direction):
        cursor = self.editor.textCursor()
        fmt = cursor.blockFormat()
        fmt.setLayoutDirection(direction)
        fmt.setAlignment(Qt.AlignRight if direction == Qt.RightToLeft else Qt.AlignLeft)
        cursor.setBlockFormat(fmt)

    def change_line_spacing(self, index):
        values = [100, 115, 150, 200]
        cursor = self.editor.textCursor()
        fmt = cursor.blockFormat()
        fmt.setLineHeight(values[index], QTextBlockFormat.ProportionalHeight)
        cursor.setBlockFormat(fmt)

    def apply_style(self, size, color, bold):
        fmt = QTextCharFormat()
        fmt.setFontPointSize(size)
        fmt.setForeground(QColor(color))
        fmt.setFontWeight(QFont.Bold if bold else QFont.Normal)
        self.editor.mergeCurrentCharFormat(fmt)
        self.font_size.setValue(size)

    def set_margins(self, m):
        self.page_layout.setContentsMargins(m, m, m, m)

    def change_page_color(self):
        c = QColorDialog.getColor()
        if c.isValid():
            self.page_frame.setStyleSheet(f"QFrame#PageContainer {{ background-color: {c.name()}; border: 1px solid #C6C6C6; }}")

    def toggle_ruler(self):
        self.ruler.setVisible(not self.ruler.isVisible())

    def show_stats(self):
        text = self.editor.toPlainText()
        QMessageBox.information(
            self, "إحصاءات المستند",
            f"عدد الكلمات: {len(text.split())}\n"
            f"عدد الأحرف (مع المسافات): {len(text)}\n"
            f"عدد الأحرف (بدون مسافات): {len(text.replace(' ', ''))}\n"
            f"عدد الفقرات: {self.editor.document().blockCount()}"
        )

    def change_zoom(self, value):
        self.zoom_label.setText(f"{value}%")
        w = int(820 * (value / 100.0))
        self.page_frame.setFixedWidth(w)
        self.ruler.setFixedWidth(w)

    def open_find_replace(self):
        FindReplaceDialog(self.editor, self).exec_()

    # --- الإدراج ---
    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(self, "إدراج صورة", "", "Images (*.png *.jpg *.jpeg *.bmp)")
        if path:
            self.editor.textCursor().insertHtml(f'<img src="{path}" width="450"/>')

    def insert_table(self):
        rows, ok1 = QInputDialog.getInt(self, "إدراج جدول", "عدد الصفوف:", 3, 1, 50)
        if not ok1:
            return
        cols, ok2 = QInputDialog.getInt(self, "إدراج جدول", "عدد الأعمدة:", 3, 1, 20)
        if not ok2:
            return
        fmt = QTextTableFormat()
        fmt.setBorder(1)
        fmt.setCellPadding(8)
        self.editor.textCursor().insertTable(rows, cols, fmt)

    def insert_datetime(self):
        now = datetime.now().strftime("%Y/%m/%d - %H:%M")
        self.editor.textCursor().insertText(now)

    def insert_link(self):
        url, ok = QInputDialog.getText(self, "إدراج ارتباط تشعبي", "أدخل الرابط (URL):")
        if ok and url:
            self.editor.textCursor().insertHtml(f'<a href="{url}">{url}</a>')

    # --- الملفات (DOCX / PDF / طباعة) ---
    def new_file(self):
        self.editor.clear()
        self.current_file = None
        self.doc_title.setText("مستند 1 - Word")
        self.setWindowTitle("Word 2016 - مستند 1")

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
            self.doc_title.setText(f"{name} - Word")
            self.setWindowTitle(f"Word 2016 - {name}")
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
            bf = QTextBlockFormat()
            bf.setAlignment(align_map.get(para.alignment, Qt.AlignRight))
            cursor.setBlockFormat(bf)
            for run in para.runs:
                cf = QTextCharFormat()
                if run.bold:
                    cf.setFontWeight(QFont.Bold)
                if run.italic:
                    cf.setFontItalic(True)
                if run.underline:
                    cf.setFontUnderline(True)
                if run.font.name:
                    cf.setFontFamily(run.font.name)
                cf.setFontPointSize(run.font.size.pt if run.font.size else 14)
                if run.font.color and run.font.color.rgb:
                    cf.setForeground(QColor(f"#{run.font.color.rgb}"))
                cursor.insertText(run.text, cf)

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
                    c = fmt.foreground().color()
                    if c.isValid() and c != QColor(0, 0, 0):
                        run.font.color.rgb = RGBColor(c.red(), c.green(), c.blue())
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
            self.doc_title.setText(f"{name} - Word")
            self.setWindowTitle(f"Word 2016 - {name}")
            self.status_bar.showMessage("تم الحفظ بنجاح", 3000)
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
            self.status_bar.showMessage("تم التصدير إلى PDF بنجاح", 3000)

    def print_document(self):
        printer = QPrinter(QPrinter.HighResolution)
        printer.setPageSize(QPrinter.A4)
        dlg = QPrintDialog(printer, self)
        if dlg.exec_() == QPrintDialog.Accepted:
            self.editor.document().print_(printer)

    def print_preview(self):
        printer = QPrinter(QPrinter.HighResolution)
        printer.setPageSize(QPrinter.A4)
        preview = QPrintPreviewDialog(printer, self)
        preview.paintRequested.connect(lambda p: self.editor.document().print_(p))
        preview.exec_()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(WORD2016_STYLE)
    win = Word2016App()
    win.show()
    sys.exit(app.exec_())
