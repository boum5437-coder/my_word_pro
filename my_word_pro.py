import sys
import os
import json
import base64
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QToolButton, QFontComboBox, QSpinBox, QFileDialog,
    QMessageBox, QColorDialog, QStatusBar, QInputDialog, QLabel,
    QFrame, QSlider, QComboBox
)
from PyQt6.QtGui import QFont, QKeySequence, QShortcut, QPageLayout, QPageSize
from PyQt6.QtCore import Qt, QSize, QObject, pyqtSlot, pyqtSignal, QMarginsF
from PyQt6.QtWebEngineWidgets import QWebEngineView
from PyQt6.QtWebChannel import QWebChannel
import qtawesome as qta


# =====================================================================
# 1. تنسيق واجهة Word 2016 (QSS)
# =====================================================================
WORD2016_QSS = """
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

/* شريط التبويبات Ribbon */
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
    padding: 7px 20px;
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

/* أزرار الريبون وحالة التفعيل التلقائي */
QToolButton.BigBtn {
    background-color: transparent;
    color: #262626;
    border: 1px solid transparent;
    border-radius: 3px;
    padding: 4px 7px;
    font-size: 11px;
}
QToolButton.BigBtn:hover {
    background-color: #D5E1F2;
    border: 1px solid #A3BDE3;
}
QToolButton.SmallBtn {
    background-color: transparent;
    color: #262626;
    border: 1px solid transparent;
    border-radius: 3px;
    padding: 3px 6px;
    font-size: 11px;
}
QToolButton.SmallBtn:hover {
    background-color: #D5E1F2;
    border: 1px solid #A3BDE3;
}
QToolButton.SmallBtn:checked {
    background-color: #B8D0EE;
    border: 1px solid #2B579A;
}

QFontComboBox, QSpinBox, QComboBox {
    background-color: #FFFFFF;
    border: 1px solid #C6C6C6;
    padding: 2px 6px;
    font-size: 11px;
    color: #262626;
    min-height: 23px;
}

/* شريط الحالة السفلي */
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


# =====================================================================
# 2. محرك الكتابة الداخلي المدمج (HTML + CSS + JS)
# =====================================================================
EDITOR_HTML = r"""
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<script src="qrc:///qtwebchannel/qwebchannel.js"></script>
<style>
    :root {
        --page-margin: 20mm;
        --page-bg: #FFFFFF;
        --zoom-scale: 1;
    }
    * {
        box-sizing: border-box;
    }
    html, body {
        margin: 0;
        padding: 0;
        background-color: #E6E6E6;
        font-family: "Arial", "Segoe UI", "Tahoma", sans-serif;
        overflow-x: auto;
    }
    #pages-wrapper {
        display: flex;
        flex-direction: column;
        align-items: center;
        padding: 24px 0 60px 0;
        transform-origin: top center;
        transform: scale(var(--zoom-scale));
        transition: transform 0.1s ease-out;
    }
    .a4-page {
        width: 210mm;
        min-height: 297mm;
        background-color: var(--page-bg);
        padding: var(--page-margin);
        margin-bottom: 22px;
        box-shadow: 0 3px 12px rgba(0, 0, 0, 0.18);
        border: 1px solid #C8C8C8;
        outline: none;
        color: #1A1A1A;
        font-size: 14pt;
        line-height: 1.6;
        word-wrap: break-word;
        overflow-wrap: break-word;
        position: relative;
    }
    .a4-page p, .a4-page div {
        margin: 0 0 6px 0;
    }

    /* جداول احترافية قابلة لتغيير الحجم */
    .word-table {
        width: 100%;
        border-collapse: collapse;
        margin: 12px 0;
        table-layout: fixed;
    }
    .word-table td, .word-table th {
        border: 1px solid #888888;
        padding: 8px;
        min-width: 40px;
        vertical-align: top;
        resize: horizontal;
        overflow: auto;
    }

    /* صور قابلة للتحريك وتغيير الحجم */
    .img-box {
        display: inline-block;
        position: relative;
        resize: both;
        overflow: hidden;
        border: 1px dashed transparent;
        width: 320px;
        max-width: 100%;
        cursor: move;
        margin: 6px;
        vertical-align: middle;
    }
    .img-box:hover, .img-box:focus-within {
        border: 1px dashed #2B579A;
    }
    .img-box img {
        width: 100%;
        height: 100%;
        display: block;
        pointer-events: none;
        object-fit: contain;
    }

    /* تنسيق الطباعة وتصدير PDF المطابق 100% */
    @media print {
        @page {
            size: A4;
            margin: 0;
        }
        html, body {
            background: white !important;
        }
        #pages-wrapper {
            padding: 0 !important;
            transform: none !important;
            display: block !important;
        }
        .a4-page {
            margin: 0 !important;
            border: none !important;
            box-shadow: none !important;
            width: 210mm !important;
            min-height: 297mm !important;
            page-break-after: always;
            break-after: page;
        }
        .a4-page:last-child {
            page-break-after: auto;
            break-after: auto;
        }
        .img-box {
            border: none !important;
            resize: none !important;
        }
    }
</style>
</head>
<body>
    <div id="pages-wrapper">
        <div class="a4-page" contenteditable="true" dir="auto" spellcheck="true">
            <p dir="auto"><br></p>
        </div>
    </div>

<script>
    let pyBridge = null;
    let activePage = document.querySelector('.a4-page');

    // تهيئة الجسر مع بايثون
    if (typeof qt !== 'undefined' && qt.webChannelTransport) {
        new QWebChannel(qt.webChannelTransport, function(channel) {
            pyBridge = channel.objects.pyBridge;
            notifyPythonState();
        });
    }

    // تتبع الصفحة النشطة
    document.addEventListener('focusin', (e) => {
        const page = e.target.closest('.a4-page');
        if (page) activePage = page;
    });

    // إنشاء صفحة A4 جديدة (فاصل صفحات أو امتلاء تلقائي)
    function createNewPage(focusNew = true) {
        const wrapper = document.getElementById('pages-wrapper');
        const page = document.createElement('div');
        page.className = 'a4-page';
        page.contentEditable = 'true';
        page.setAttribute('dir', 'auto');
        page.setAttribute('spellcheck', 'true');
        page.innerHTML = '<p dir="auto"><br></p>';
        wrapper.appendChild(page);
        if (focusNew) {
            page.focus();
            activePage = page;
            const range = document.createRange();
            const sel = window.getSelection();
            range.selectNodeContents(page.firstChild);
            range.collapse(true);
            sel.removeAllRanges();
            sel.addRange(range);
        }
        notifyPythonState();
        return page;
    }

    // فحص امتلاء الصفحة الحالية وإنشاء صفحة جديدة تلقائياً
    function checkAutoPagination(page) {
        if (!page) return;
        // 297mm ≈ 1123px عند 96dpi
        const maxHeightPx = 1125;
        if (page.scrollHeight > maxHeightPx + 10) {
            const nextPage = page.nextElementSibling;
            if (!nextPage) {
                createNewPage(false);
            }
        }
    }

    // تنفيذ أوامر التنسيق القادمة من بايثون
    function execCmd(cmd, value = null) {
        if (activePage) activePage.focus();
        document.execCommand(cmd, false, value);
        notifyPythonState();
    }

    function setFontSizePt(pt) {
        if (activePage) activePage.focus();
        const sel = window.getSelection();
        if (!sel.rangeCount) return;
        if (sel.isCollapsed) {
            document.execCommand('fontSize', false, '4');
        } else {
            document.execCommand('fontSize', false, '7');
            const fonts = document.querySelectorAll('font[size="7"]');
            fonts.forEach(f => {
                f.removeAttribute('size');
                f.style.fontSize = pt + 'pt';
            });
        }
        notifyPythonState();
    }

    function setParagraphDirection(dir) {
        if (activePage) activePage.focus();
        const sel = window.getSelection();
        if (sel.rangeCount > 0) {
            let node = sel.anchorNode;
            while (node && node !== activePage && node.nodeName !== 'P' && node.nodeName !== 'DIV') {
                node = node.parentNode;
            }
            if (node && node !== activePage) {
                node.setAttribute('dir', dir);
                node.style.textAlign = (dir === 'rtl') ? 'right' : 'left';
            } else if (activePage) {
                activePage.setAttribute('dir', dir);
                activePage.style.textAlign = (dir === 'rtl') ? 'right' : 'left';
            }
        }
        notifyPythonState();
    }

    function setLineHeight(val) {
        if (activePage) activePage.focus();
        document.querySelectorAll('.a4-page').forEach(p => {
            p.style.lineHeight = val;
        });
    }

    function setMargins(mmValue) {
        document.documentElement.style.setProperty('--page-margin', mmValue + 'mm');
    }

    function setPageColor(hex) {
        document.documentElement.style.setProperty('--page-bg', hex);
    }

    function setZoom(percent) {
        document.documentElement.style.setProperty('--zoom-scale', percent / 100.0);
    }

    // إدراج جدول قابل لتغيير حجم الأعمدة
    function insertTable(rows, cols) {
        if (activePage) activePage.focus();
        let html = '<table class="word-table"><tbody>';
        for (let r = 0; r < rows; r++) {
            html += '<tr>';
            for (let c = 0; c < cols; c++) {
                html += '<td>&nbsp;</td>';
            }
            html += '</tr>';
        }
        html += '</tbody></table><p dir="auto"><br></p>';
        document.execCommand('insertHTML', false, html);
        notifyPythonState();
    }

    // إدراج صورة قابلة للتحريك وتغيير الحجم
    function insertImage(dataUrl) {
        if (activePage) activePage.focus();
        const html = `<span class="img-box" contenteditable="false" draggable="true"><img src="${dataUrl}" /></span>&nbsp;`;
        document.execCommand('insertHTML', false, html);
        notifyPythonState();
    }

    // دعم السحب والإفلات للصور داخل الورقة
    let draggedImg = null;
    document.addEventListener('dragstart', (e) => {
        if (e.target.classList && e.target.classList.contains('img-box')) {
            draggedImg = e.target;
        }
    });
    document.addEventListener('dragover', (e) => {
        if (draggedImg) e.preventDefault();
    });
    document.addEventListener('drop', (e) => {
        if (draggedImg && e.target.closest('.a4-page')) {
            e.preventDefault();
            const range = document.caretRangeFromPoint(e.clientX, e.clientY);
            if (range) {
                draggedImg.remove();
                range.insertNode(draggedImg);
            }
            draggedImg = null;
        }
    });

    // استخراج وإعادة تحميل المحتوى للحفظ والفتح
    function getDocumentData() {
        const pages = Array.from(document.querySelectorAll('.a4-page')).map(p => p.innerHTML);
        const margin = getComputedStyle(document.documentElement).getPropertyValue('--page-margin').trim();
        const pageBg = getComputedStyle(document.documentElement).getPropertyValue('--page-bg').trim();
        return JSON.stringify({ pages: pages, margin: margin, pageBg: pageBg });
    }

    function loadDocumentData(jsonStr) {
        const data = JSON.parse(jsonStr);
        const wrapper = document.getElementById('pages-wrapper');
        wrapper.innerHTML = '';
        if (data.margin) document.documentElement.style.setProperty('--page-margin', data.margin);
        if (data.pageBg) document.documentElement.style.setProperty('--page-bg', data.pageBg);
        (data.pages || ['<p dir="auto"><br></p>']).forEach(html => {
            const page = document.createElement('div');
            page.className = 'a4-page';
            page.contentEditable = 'true';
            page.setAttribute('dir', 'auto');
            page.innerHTML = html;
            wrapper.appendChild(page);
        });
        activePage = document.querySelector('.a4-page');
        notifyPythonState();
    }

    function clearDocument() {
        loadDocumentData(JSON.stringify({ pages: ['<p dir="auto"><br></p>'], margin: '20mm', pageBg: '#FFFFFF' }));
    }

    // إرسال حالة التحديد وعدد الكلمات إلى بايثون (التحديث ثنائي الاتجاه)
    function notifyPythonState() {
        if (!pyBridge) return;
        const pages = document.querySelectorAll('.a4-page');
        let fullText = '';
        pages.forEach(p => { fullText += ' ' + (p.innerText || ''); });
        const trimmed = fullText.trim();
        const words = trimmed ? trimmed.split(/\s+/).length : 0;
        const chars = trimmed.length;

        const state = {
            bold: document.queryCommandState('bold'),
            italic: document.queryCommandState('italic'),
            underline: document.queryCommandState('underline'),
            strike: document.queryCommandState('strikeThrough'),
            alignRight: document.queryCommandState('justifyRight'),
            alignCenter: document.queryCommandState('justifyCenter'),
            alignLeft: document.queryCommandState('justifyLeft'),
            alignJustify: document.queryCommandState('justifyFull'),
            bullet: document.queryCommandState('insertUnorderedList'),
            number: document.queryCommandState('insertOrderedList'),
            fontName: (document.queryCommandValue('fontName') || 'Arial').replace(/['"]/g, ''),
            words: words,
            chars: chars,
            pages: pages.length
        };
        pyBridge.updateState(JSON.stringify(state));
    }

    document.addEventListener('selectionchange', notifyPythonState);
    document.addEventListener('input', (e) => {
        const page = e.target.closest('.a4-page');
        if (page) checkAutoPagination(page);
        notifyPythonState();
    });
</script>
</body>
</html>
"""


# =====================================================================
# 3. جسر التواصل بين JavaScript و Python
# =====================================================================
class EditorBridge(QObject):
    stateUpdated = pyqtSignal(dict)

    @pyqtSlot(str)
    def updateState(self, state_json):
        try:
            self.stateUpdated.emit(json.loads(state_json))
        except Exception:
            pass


# =====================================================================
# 4. النافذة الرئيسية للتطبيق (Word 2016)
# =====================================================================
class Word2016Pro(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_file = None
        self.init_ui()
        self.setup_bridge()
        self.setup_shortcuts()

    def init_ui(self):
        self.setWindowTitle("Word 2016 Pro - مستند 1")
        self.setGeometry(60, 40, 1280, 860)
        self.setLayoutDirection(Qt.LayoutDirection.RightToLeft)

        root = QWidget()
        root_layout = QVBoxLayout(root)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(0)

        # --- الشريط العلوي الأزرق ---
        title_bar = QWidget()
        title_bar.setObjectName("TitleBar")
        title_bar.setFixedHeight(34)
        tb_layout = QHBoxLayout(title_bar)
        tb_layout.setContentsMargins(10, 0, 10, 0)
        tb_layout.setSpacing(4)

        for icon_name, tip, slot in [
            ("fa5s.save", "حفظ (Ctrl+S)", self.save_file),
            ("fa5s.undo", "تراجع (Ctrl+Z)", lambda: self.run_js("execCmd('undo')")),
            ("fa5s.redo", "إعادة (Ctrl+Y)", lambda: self.run_js("execCmd('redo')")),
            ("fa5s.file-pdf", "تصدير PDF", self.export_pdf),
        ]:
            btn = QToolButton()
            btn.setObjectName("QuickTool")
            btn.setIcon(qta.icon(icon_name, color="#FFFFFF"))
            btn.setToolTip(tip)
            btn.clicked.connect(slot)
            tb_layout.addWidget(btn)

        tb_layout.addStretch()
        self.doc_title = QLabel("مستند 1 - Word")
        self.doc_title.setObjectName("DocTitle")
        tb_layout.addWidget(self.doc_title)
        tb_layout.addStretch()
        root_layout.addWidget(title_bar)

        # --- شريط التبويبات (Ribbon) ---
        self.ribbon = QTabWidget()
        self.ribbon.setFixedHeight(124)
        self.ribbon.addTab(self.build_file_tab(), "ملف")
        self.ribbon.addTab(self.build_home_tab(), "الشريط الرئيسي")
        self.ribbon.addTab(self.build_insert_tab(), "إدراج")
        self.ribbon.addTab(self.build_layout_tab(), "تخطيط")
        self.ribbon.setCurrentIndex(1)
        root_layout.addWidget(self.ribbon)

        # --- محرك الكتابة الداخلي (QWebEngineView) ---
        self.web = QWebEngineView()
        self.web.setHtml(EDITOR_HTML)
        root_layout.addWidget(self.web)

        self.setCentralWidget(root)

        # --- شريط الحالة السفلي ---
        self.status_bar = QStatusBar()
        self.setStatusBar(self.status_bar)
        self.stats_label = QLabel("صفحة 1   |   الكلمات: 0   |   الأحرف: 0")
        self.status_bar.addWidget(self.stats_label)

        zoom_box = QWidget()
        zl = QHBoxLayout(zoom_box)
        zl.setContentsMargins(0, 0, 10, 0)
        self.zoom_label = QLabel("100%")
        self.zoom_slider = QSlider(Qt.Orientation.Horizontal)
        self.zoom_slider.setRange(60, 160)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(130)
        self.zoom_slider.valueChanged.connect(self.change_zoom)
        zl.addWidget(self.zoom_slider)
        zl.addWidget(self.zoom_label)
        self.status_bar.addPermanentWidget(zoom_box)

    def setup_bridge(self):
        self.channel = QWebChannel()
        self.bridge = EditorBridge()
        self.bridge.stateUpdated.connect(self.sync_ribbon_state)
        self.channel.registerObject("pyBridge", self.bridge)
        self.web.page().setWebChannel(self.channel)

    def run_js(self, script):
        self.web.page().runJavaScript(script)

    # --- أدوات بناء الريبون ---
    def ribbon_group(self, title, widget):
        box = QWidget()
        v = QVBoxLayout(box)
        v.setContentsMargins(6, 4, 6, 2)
        v.setSpacing(2)
        v.addWidget(widget)
        lbl = QLabel(title)
        lbl.setObjectName("GroupLabel")
        lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        v.addWidget(lbl)
        return box

    def sep(self):
        s = QFrame()
        s.setObjectName("GroupSep")
        s.setFrameShape(QFrame.Shape.VLine)
        return s

    def big_btn(self, text, icon_name, color, slot):
        btn = QToolButton()
        btn.setProperty("class", "BigBtn")
        btn.setText(text)
        btn.setIcon(qta.icon(icon_name, color=color))
        btn.setIconSize(QSize(24, 24))
        btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextUnderIcon)
        btn.clicked.connect(slot)
        return btn

    def small_btn(self, icon_name, tip, slot, color="#333333", checkable=False, text=""):
        btn = QToolButton()
        btn.setProperty("class", "SmallBtn")
        if icon_name:
            btn.setIcon(qta.icon(icon_name, color=color))
            btn.setIconSize(QSize(15, 15))
        if text:
            btn.setText(text)
            btn.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon if icon_name else Qt.ToolButtonStyle.ToolButtonTextOnly)
        btn.setToolTip(tip)
        btn.setCheckable(checkable)
        btn.clicked.connect(slot)
        return btn

    # --- تبويب ملف ---
    def build_file_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("مستند جديد", "fa5s.file", "#2B579A", self.new_file))
        l1.addWidget(self.big_btn("فتح مشروع", "fa5s.folder-open", "#D89614", self.open_file))
        l1.addWidget(self.big_btn("حفظ", "fa5s.save", "#2B579A", self.save_file))
        l1.addWidget(self.big_btn("حفظ باسم", "fa5s.file-export", "#107C10", self.save_file_as))
        h.addWidget(self.ribbon_group("إدارة المستند", g1))
        h.addWidget(self.sep())

        g2 = QWidget()
        l2 = QHBoxLayout(g2)
        l2.setContentsMargins(0, 0, 0, 0)
        l2.addWidget(self.big_btn("تصدير PDF", "fa5s.file-pdf", "#C43E1C", self.export_pdf))
        h.addWidget(self.ribbon_group("تصدير وطباعة", g2))
        h.addStretch()
        return tab

    # --- تبويب الشريط الرئيسي ---
    def build_home_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(6, 2, 6, 2)
        h.setSpacing(4)

        # الحافظة
        clip_w = QWidget()
        clip_l = QHBoxLayout(clip_w)
        clip_l.setContentsMargins(0, 0, 0, 0)
        clip_l.addWidget(self.big_btn("لصق", "fa5s.paste", "#D89614", lambda: self.run_js("execCmd('paste')")))
        col = QVBoxLayout()
        col.addWidget(self.small_btn("fa5s.cut", "قص", lambda: self.run_js("execCmd('cut')"), "#2B579A", text="قص"))
        col.addWidget(self.small_btn("fa5s.copy", "نسخ", lambda: self.run_js("execCmd('copy')"), "#2B579A", text="نسخ"))
        clip_l.addLayout(col)
        h.addWidget(self.ribbon_group("الحافظة", clip_w))
        h.addWidget(self.sep())

        # خط
        font_w = QWidget()
        fv = QVBoxLayout(font_w)
        fv.setContentsMargins(0, 0, 0, 0)
        fv.setSpacing(4)

        r1 = QHBoxLayout()
        self.font_box = QFontComboBox()
        self.font_box.setCurrentFont(QFont("Arial"))
        self.font_box.setFixedWidth(150)
        self.font_box.currentFontChanged.connect(lambda f: self.run_js(f"execCmd('fontName', '{f.family()}')"))
        r1.addWidget(self.font_box)

        self.font_size = QSpinBox()
        self.font_size.setRange(8, 72)
        self.font_size.setValue(14)
        self.font_size.setFixedWidth(50)
        self.font_size.valueChanged.connect(lambda s: self.run_js(f"setFontSizePt({s})"))
        r1.addWidget(self.font_size)

        r1.addWidget(self.small_btn("fa5s.eraser", "مسح التنسيق", lambda: self.run_js("execCmd('removeFormat')"), "#C43E1C"))
        fv.addLayout(r1)

        r2 = QHBoxLayout()
        self.btn_bold = self.small_btn("fa5s.bold", "عريض (Ctrl+B)", lambda: self.run_js("execCmd('bold')"), checkable=True)
        self.btn_italic = self.small_btn("fa5s.italic", "مائل (Ctrl+I)", lambda: self.run_js("execCmd('italic')"), checkable=True)
        self.btn_underline = self.small_btn("fa5s.underline", "تسطير (Ctrl+U)", lambda: self.run_js("execCmd('underline')"), checkable=True)
        self.btn_strike = self.small_btn("fa5s.strikethrough", "يتوسطه خط", lambda: self.run_js("execCmd('strikeThrough')"), checkable=True)
        r2.addWidget(self.btn_bold)
        r2.addWidget(self.btn_italic)
        r2.addWidget(self.btn_underline)
        r2.addWidget(self.btn_strike)
        r2.addWidget(self.small_btn("fa5s.font", "لون النص", self.pick_text_color, "#C43E1C"))
        r2.addWidget(self.small_btn("fa5s.highlighter", "لون التمييز", self.pick_highlight_color, "#D89614"))
        fv.addLayout(r2)
        h.addWidget(self.ribbon_group("خط", font_w))
        h.addWidget(self.sep())

        # فقرة
        para_w = QWidget()
        pv = QVBoxLayout(para_w)
        pv.setContentsMargins(0, 0, 0, 0)
        pv.setSpacing(4)

        pr1 = QHBoxLayout()
        self.btn_bullet = self.small_btn("fa5s.list-ul", "قائمة نقطية", lambda: self.run_js("execCmd('insertUnorderedList')"), checkable=True)
        self.btn_number = self.small_btn("fa5s.list-ol", "قائمة مرقمة", lambda: self.run_js("execCmd('insertOrderedList')"), checkable=True)
        pr1.addWidget(self.btn_bullet)
        pr1.addWidget(self.btn_number)
        pr1.addWidget(self.small_btn("fa5s.paragraph", "اتجاه عربي (RTL)", lambda: self.run_js("setParagraphDirection('rtl')"), "#2B579A", text="RTL"))
        pr1.addWidget(self.small_btn("fa5s.paragraph", "اتجاه إنجليزي (LTR)", lambda: self.run_js("setParagraphDirection('ltr')"), "#555555", text="LTR"))
        pv.addLayout(pr1)

        pr2 = QHBoxLayout()
        self.btn_aright = self.small_btn("fa5s.align-right", "محاذاة لليمين", lambda: self.run_js("execCmd('justifyRight')"), checkable=True)
        self.btn_acenter = self.small_btn("fa5s.align-center", "توسيط", lambda: self.run_js("execCmd('justifyCenter')"), checkable=True)
        self.btn_aleft = self.small_btn("fa5s.align-left", "محاذاة لليسار", lambda: self.run_js("execCmd('justifyLeft')"), checkable=True)
        self.btn_ajustify = self.small_btn("fa5s.align-justify", "ضبط", lambda: self.run_js("execCmd('justifyFull')"), checkable=True)
        pr2.addWidget(self.btn_aright)
        pr2.addWidget(self.btn_acenter)
        pr2.addWidget(self.btn_aleft)
        pr2.addWidget(self.btn_ajustify)
        pv.addLayout(pr2)
        h.addWidget(self.ribbon_group("فقرة", para_w))
        h.addStretch()
        return tab

    # --- تبويب إدراج ---
    def build_insert_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("صفحة جديدة", "fa5s.file-medical", "#2B579A", lambda: self.run_js("createNewPage(true)")))
        l1.addWidget(self.big_btn("إدراج جدول", "fa5s.table", "#107C10", self.insert_table))
        l1.addWidget(self.big_btn("إدراج صورة", "fa5s.image", "#2E74B5", self.insert_image))
        l1.addWidget(self.big_btn("خط فاصل", "fa5s.minus", "#555555", lambda: self.run_js("execCmd('insertHorizontalRule')")))
        h.addWidget(self.ribbon_group("عناصر الإدراج", g1))
        h.addStretch()
        return tab

    # --- تبويب تخطيط ---
    def build_layout_tab(self):
        tab = QWidget()
        h = QHBoxLayout(tab)
        h.setContentsMargins(10, 4, 10, 4)

        g1 = QWidget()
        l1 = QHBoxLayout(g1)
        l1.setContentsMargins(0, 0, 0, 0)
        l1.addWidget(self.big_btn("هوامش عادية", "fa5s.expand-arrows-alt", "#2B579A", lambda: self.run_js("setMargins(20)")))
        l1.addWidget(self.big_btn("هوامش ضيقة", "fa5s.compress-arrows-alt", "#2B579A", lambda: self.run_js("setMargins(10)")))
        l1.addWidget(self.big_btn("هوامش عريضة", "fa5s.arrows-alt-h", "#2B579A", lambda: self.run_js("setMargins(32)")))
        l1.addWidget(self.big_btn("لون الصفحة", "fa5s.fill-drip", "#D89614", self.pick_page_color))

        spacing_cb = QComboBox()
        spacing_cb.addItems(["تباعد 1.0", "تباعد 1.5", "تباعد 1.6", "تباعد 2.0"])
        spacing_cb.setCurrentIndex(2)
        spacing_cb.currentIndexChanged.connect(lambda i: self.run_js(f"setLineHeight('{['1.0', '1.5', '1.6', '2.0'][i]}')"))
        l1.addWidget(spacing_cb)

        h.addWidget(self.ribbon_group("إعداد الصفحة", g1))
        h.addStretch()
        return tab

    # --- التحديث ثنائي الاتجاه من JS إلى Python ---
    def sync_ribbon_state(self, state):
        self.btn_bold.setChecked(bool(state.get("bold")))
        self.btn_italic.setChecked(bool(state.get("italic")))
        self.btn_underline.setChecked(bool(state.get("underline")))
        self.btn_strike.setChecked(bool(state.get("strike")))
        self.btn_aright.setChecked(bool(state.get("alignRight")))
        self.btn_acenter.setChecked(bool(state.get("alignCenter")))
        self.btn_aleft.setChecked(bool(state.get("alignLeft")))
        self.btn_ajustify.setChecked(bool(state.get("alignJustify")))
        self.btn_bullet.setChecked(bool(state.get("bullet")))
        self.btn_number.setChecked(bool(state.get("number")))

        font_name = state.get("fontName", "")
        if font_name:
            self.font_box.blockSignals(True)
            self.font_box.setCurrentFont(QFont(font_name))
            self.font_box.blockSignals(False)

        self.stats_label.setText(
            f"الصفحات: {state.get('pages', 1)}   |   الكلمات: {state.get('words', 0)}   |   الأحرف: {state.get('chars', 0)}"
        )

    # --- الألوان والإدراج والتكبير ---
    def pick_text_color(self):
        c = QColorDialog.getColor(parent=self)
        if c.isValid():
            self.run_js(f"execCmd('foreColor', '{c.name()}')")

    def pick_highlight_color(self):
        c = QColorDialog.getColor(parent=self)
        if c.isValid():
            self.run_js(f"execCmd('hiliteColor', '{c.name()}')")

    def pick_page_color(self):
        c = QColorDialog.getColor(parent=self)
        if c.isValid():
            self.run_js(f"setPageColor('{c.name()}')")

    def insert_table(self):
        rows, ok1 = QInputDialog.getInt(self, "إدراج جدول", "عدد الصفوف:", 3, 1, 30)
        if not ok1:
            return
        cols, ok2 = QInputDialog.getInt(self, "إدراج جدول", "عدد الأعمدة:", 3, 1, 15)
        if not ok2:
            return
        self.run_js(f"insertTable({rows}, {cols})")

    def insert_image(self):
        path, _ = QFileDialog.getOpenFileName(self, "اختر صورة", "", "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
        if path:
            ext = os.path.splitext(path)[1].lstrip('.').lower() or 'png'
            with open(path, "rb") as f:
                b64 = base64.b64encode(f.read()).decode("utf-8")
            self.run_js(f"insertImage('data:image/{ext};base64,{b64}')")

    def change_zoom(self, val):
        self.zoom_label.setText(f"{val}%")
        self.run_js(f"setZoom({val})")

    # --- إدارة الملفات و PDF ---
    def new_file(self):
        self.run_js("clearDocument()")
        self.current_file = None
        self.doc_title.setText("مستند 1 - Word")
        self.setWindowTitle("Word 2016 Pro - مستند 1")

    def save_file(self):
        if self.current_file:
            self._write_project(self.current_file)
        else:
            self.save_file_as()

    def save_file_as(self):
        path, _ = QFileDialog.getSaveFileName(
            self, "حفظ المشروع", "", "مشروع WordPro (*.json);;ملف ويب (*.html)"
        )
        if path:
            self.current_file = path
            self._write_project(path)

    def _write_project(self, path):
        def handle_data(data_json):
            try:
                if path.lower().endswith(".html"):
                    data = json.loads(data_json)
                    body = "\n".join(f'<div class="a4-page">{p}</div>' for p in data.get("pages", []))
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(f"<!DOCTYPE html><html dir='rtl'><meta charset='UTF-8'><body>{body}</body></html>")
                else:
                    with open(path, "w", encoding="utf-8") as f:
                        f.write(data_json)
                name = os.path.basename(path)
                self.doc_title.setText(f"{name} - Word")
                self.setWindowTitle(f"Word 2016 Pro - {name}")
                self.status_bar.showMessage("تم حفظ المشروع بنجاح", 3000)
            except Exception as e:
                QMessageBox.critical(self, "خطأ", f"تعذر الحفظ:\n{e}")

        self.web.page().runJavaScript("getDocumentData()", handle_data)

    def open_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "فتح مشروع", "", "مشروع WordPro (*.json);;ملف ويب (*.html)"
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                content = f.read()
            if path.lower().endswith(".json"):
                safe_js = json.dumps(content)
                self.run_js(f"loadDocumentData({safe_js})")
            else:
                payload = json.dumps({"pages": [content], "margin": "20mm", "pageBg": "#FFFFFF"})
                self.run_js(f"loadDocumentData({json.dumps(payload)})")
            self.current_file = path
            name = os.path.basename(path)
            self.doc_title.setText(f"{name} - Word")
            self.setWindowTitle(f"Word 2016 Pro - {name}")
        except Exception as e:
            QMessageBox.critical(self, "خطأ", f"تعذر فتح الملف:\n{e}")

    def export_pdf(self):
        path, _ = QFileDialog.getSaveFileName(self, "تصدير إلى PDF", "", "PDF Files (*.pdf)")
        if path:
            layout = QPageLayout(
                QPageSize(QPageSize.PageSizeId.A4),
                QPageLayout.Orientation.Portrait,
                QMarginsF(0, 0, 0, 0)
            )
            self.web.page().printToPdf(path, layout)
            self.status_bar.showMessage("تم تصدير ملف PDF بجودة عالية مطابقة للورقة", 4000)

    def setup_shortcuts(self):
        QShortcut(QKeySequence("Ctrl+S"), self, self.save_file)
        QShortcut(QKeySequence("Ctrl+O"), self, self.open_file)
        QShortcut(QKeySequence("Ctrl+N"), self, self.new_file)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(WORD2016_QSS)
    win = Word2016Pro()
    win.show()
    sys.exit(app.exec())
