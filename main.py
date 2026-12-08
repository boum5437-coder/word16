# -*- coding: utf-8 -*-
"""
main.py  -  Word Pro : معالج نصوص احترافي بتصميم Microsoft Word 2016
=====================================================================
بايثون 3.8 + PyQt5 + PyQtWebEngine (متوافق مع ويندوز 7 - 64 بت).

الملفات:
    main.py          النافذة الرئيسية: شريط العنوان + QAT + شريط الحالة + ربط الأوامر
    ribbon.py        شريط الأدوات (Ribbon) وواجهة "ملف" (Backstage)
    editor_html.py   محرك المحرر (QWebEngineView + QWebChannel + صفحات A4 + مسطرة)
    file_manager.py  فتح/حفظ docx و html، الملفات الأخيرة
    dialogs.py       نوافذ الحوار (جدول، رابط، بحث واستبدال، رموز ...)

التشغيل:   python main.py [ملف.docx]
"""
# ملاحظة مهمة: يجب استيراد QtWebEngineWidgets قبل إنشاء QApplication
import editor_html  # noqa: F401  (يستورد QtWebEngineWidgets داخلياً)

import base64
import json
import os
import sys
import time

from PyQt5.QtCore import (Qt, QSize, QTimer, QUrl, QByteArray, QBuffer, QIODevice, QSizeF,
                          QMarginsF, QPoint, QRect)
from PyQt5.QtGui import (QFont, QIcon, QImage, QKeySequence, QDesktopServices, QPageLayout,
                         QPageSize, QCursor)
from PyQt5.QtPrintSupport import QPrinter, QPrintDialog
from PyQt5.QtWidgets import (QApplication, QWidget, QFrame, QVBoxLayout, QHBoxLayout, QLabel,
                             QToolButton, QSlider, QStackedWidget, QFileDialog, QMessageBox,
                             QShortcut, QPushButton, QSizePolicy)

import file_manager as fm
from editor_html import EditorWidget
from ribbon import Ribbon, Backstage, ico
from dialogs import (TableDialog, LinkDialog, FindReplaceDialog, SymbolDialog, DateTimeDialog,
                     MarginsDialog, PageBorderDialog, StatsDialog, ImageSizeDialog)

APP_NAME = "Word Pro"
BLUE = "#2B579A"
BLUE_DARK = "#1E4381"
BORDER = 5                     # عرض حافة تغيير الحجم (بكسل)

DOC_FILTER = "مستند Word (*.docx);;صفحة ويب (*.html *.htm)"
OPEN_FILTER = "كل المستندات (*.docx *.html *.htm *.txt);;مستند Word (*.docx);;صفحة ويب (*.html *.htm);;نص (*.txt)"
IMG_FILTER = "صور (*.png *.jpg *.jpeg *.gif *.bmp *.webp);;كل الملفات (*.*)"

MARGIN_PRESETS = {                    # بالمليمتر
    "normal": dict(mt=25.4, mb=25.4, ml=25.4, mr=25.4),
    "narrow": dict(mt=12.7, mb=12.7, ml=12.7, mr=12.7),
    "moderate": dict(mt=25.4, mb=25.4, ml=19.1, mr=19.1),
    "wide": dict(mt=25.4, mb=25.4, ml=50.8, mr=50.8),
}

TITLE_QSS = """
#titlebar{background:#2B579A}
#titlebar QToolButton{background:transparent;border:none;padding:0}
#titlebar QToolButton:hover{background:#3E6DB5}
#titlebar QToolButton:pressed{background:#1E4381}
#titlebar QToolButton:disabled{background:transparent}
#titlebar QToolButton#closeBtn:hover{background:#E81123}
#titlebar QToolButton#closeBtn:pressed{background:#B50E1C}
#titlebar QLabel#docTitle{color:#FFFFFF;font-size:9.5pt}
"""

STATUS_QSS = """
#statusbar{background:#2B579A}
#statusbar QLabel{color:#FFFFFF;font-size:9pt;padding:0 10px}
#statusbar QToolButton{background:transparent;border:none;color:#FFFFFF;padding:0 6px;font-size:11pt}
#statusbar QToolButton:hover{background:#3E6DB5}
#statusbar QSlider::groove:horizontal{height:2px;background:#9DB6DE}
#statusbar QSlider::handle:horizontal{background:#FFFFFF;width:8px;height:16px;margin:-7px 0;
  border:1px solid #1E4381}
#statusbar QSlider::sub-page:horizontal{background:#FFFFFF}
"""


# ---------------------------------------------------------------------------
#  شريط العنوان الأزرق (#2B579A) مع QAT واسم المستند في المنتصف وأزرار النافذة
# ---------------------------------------------------------------------------
class TitleBar(QFrame):
    def __init__(self, win):
        super().__init__(win)
        self.win = win
        self.setObjectName("titlebar")
        self.setFixedHeight(32)
        self.setStyleSheet(TITLE_QSS)
        self.setLayoutDirection(Qt.LeftToRight)

        # اسم المستند: يُرسم فوق كامل الشريط لضمان التوسيط الدقيق ويتجاهل أحداث الفأرة
        self.title = QLabel("", self)
        self.title.setObjectName("docTitle")
        self.title.setAlignment(Qt.AlignCenter)
        self.title.setLayoutDirection(Qt.LeftToRight)
        self.title.setAttribute(Qt.WA_TransparentForMouseEvents)

        lay = QHBoxLayout(self)
        lay.setContentsMargins(6, 0, 0, 0)
        lay.setSpacing(0)

        logo = QLabel()
        logo.setPixmap(ico("fa5s.file-word", "#FFFFFF").pixmap(18, 18))
        logo.setContentsMargins(0, 0, 8, 0)
        lay.addWidget(logo)

        # --- شريط الوصول السريع Quick Access Toolbar
        self.b_save = self._tool("fa5s.save", "حفظ  (Ctrl+S)", lambda: win.run("save"))
        self.b_undo = self._tool("fa5s.undo", "تراجع  (Ctrl+Z)", lambda: win.run("undo"))
        self.b_redo = self._tool("fa5s.redo", "إعادة  (Ctrl+Y)", lambda: win.run("redo"))
        for b in (self.b_save, self.b_undo, self.b_redo):
            lay.addWidget(b)
        lay.addStretch(1)

        # --- أزرار النافذة
        self.b_min = self._ctl("fa5s.minus", "تصغير", win.showMinimized)
        self.b_max = self._ctl("fa5s.square", "تكبير", win.toggle_max)
        self.b_close = self._ctl("fa5s.times", "إغلاق", win.close)
        self.b_close.setObjectName("closeBtn")
        for b in (self.b_min, self.b_max, self.b_close):
            lay.addWidget(b)
        self.title.lower()
        self.set_undo_state(False, False)

    def _tool(self, icon, tip, fn):
        b = QToolButton()
        b.setFocusPolicy(Qt.NoFocus)
        b.setIcon(ico(icon, "#FFFFFF"))
        b.setIconSize(QSize(15, 15))
        b.setFixedSize(30, 32)
        b.setToolTip(tip)
        b.clicked.connect(lambda: fn())
        return b

    def _ctl(self, icon, tip, fn):
        b = QToolButton()
        b.setFocusPolicy(Qt.NoFocus)
        b.setIcon(ico(icon, "#FFFFFF", scale_factor=0.8))
        b.setIconSize(QSize(14, 14))
        b.setFixedSize(46, 32)
        b.setToolTip(tip)
        b.clicked.connect(lambda: fn())
        return b

    def resizeEvent(self, e):
        self.title.setGeometry(0, 0, self.width(), self.height())
        super().resizeEvent(e)

    def set_title(self, t):
        # U+202A (LRE) ... U+202C (PDF): يثبّت ترتيب العرض "اسم المستند - Word Pro" من اليسار لليمين
        self.title.setText("\u202a" + t + "\u202c")

    def set_maximized(self, mx):
        self.b_max.setIcon(ico("fa5s.window-restore" if mx else "fa5s.square", "#FFFFFF",
                               scale_factor=0.8))
        self.b_max.setToolTip("استعادة" if mx else "تكبير")

    def set_undo_state(self, can_undo, can_redo):
        self.b_undo.setEnabled(bool(can_undo))
        self.b_redo.setEnabled(bool(can_redo))
        self.b_undo.setIcon(ico("fa5s.undo", "#FFFFFF" if can_undo else "#7F9BCB"))
        self.b_redo.setIcon(ico("fa5s.redo", "#FFFFFF" if can_redo else "#7F9BCB"))

    # سحب النافذة / تكبير بالنقر المزدوج
    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton and not self.win.isMaximized():
            h = self.win.windowHandle()
            if h is not None:
                h.startSystemMove()
                e.accept()
                return
        super().mousePressEvent(e)

    def mouseDoubleClickEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.win.toggle_max()
            e.accept()


# ---------------------------------------------------------------------------
#  النافذة الرئيسية
# ---------------------------------------------------------------------------
class MainWindow(QWidget):
    def __init__(self, open_path=None):
        super().__init__()
        self.setWindowFlags(Qt.Window | Qt.FramelessWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground, False)
        self.setMouseTracking(True)
        self.setMinimumSize(900, 600)
        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(ico("fa5s.file-word", BLUE))
        self.setStyleSheet("MainWindow{background:%s}" % BLUE)

        # --- حالة المستند
        self.path = None
        self.doc_name = "مستند1"
        self.modified = False
        self.layout_info = {}
        self.fmt = {}
        self.stats = {}
        self.reading = False
        self._quiet_until = 0.0
        self._force_close = False
        self._pre_reading = None
        self._edge_cursor = False
        self.recent = fm.RecentFiles()
        self._find = None
        self._symbols = None

        # --- الواجهة
        outer = QVBoxLayout(self)
        self.outer = outer
        outer.setContentsMargins(BORDER, BORDER, BORDER, BORDER)
        outer.setSpacing(0)

        self.titlebar = TitleBar(self)
        outer.addWidget(self.titlebar)
        self.ribbon = Ribbon()
        outer.addWidget(self.ribbon)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack, 1)
        self.editor = EditorWidget()
        self.stack.addWidget(self.editor)
        self.backstage = Backstage()
        self.stack.addWidget(self.backstage)

        self.statusbar = self._build_status()
        outer.addWidget(self.statusbar)

        self._connect()
        self._shortcuts()
        self._build_commands()
        self.update_title()
        self.resize(1300, 820)
        self._center()

        self.editor.bridge.ready.connect(self._on_ready)
        if open_path:
            QTimer.singleShot(600, lambda: self.open_file(open_path))

    # ------------------------------------------------------------ بناء الأجزاء
    def _build_status(self):
        sb = QFrame()
        sb.setObjectName("statusbar")
        sb.setFixedHeight(24)
        sb.setStyleSheet(STATUS_QSS)
        sb.setLayoutDirection(Qt.RightToLeft)
        lay = QHBoxLayout(sb)
        lay.setContentsMargins(4, 0, 4, 0)
        lay.setSpacing(0)
        self.lbl_page = QLabel("الصفحة 1 من 1")
        self.lbl_words = QLabel("الكلمات: 0")
        self.lbl_chars = QLabel("الأحرف: 0")
        self.lbl_msg = QLabel("")
        self.lbl_lang = QLabel("العربية / English")
        for l in (self.lbl_page, self.lbl_words, self.lbl_chars, self.lbl_lang):
            lay.addWidget(l)
        lay.addWidget(self.lbl_msg, 1)

        # التحكم بالتكبير (يسار شريط الحالة)
        zl = QWidget()
        zl.setLayoutDirection(Qt.LeftToRight)
        zh = QHBoxLayout(zl)
        zh.setContentsMargins(0, 0, 0, 0)
        zh.setSpacing(0)
        self.b_read = QToolButton()
        self.b_read.setIcon(ico("fa5s.book-open", "#FFFFFF"))
        self.b_read.setToolTip("وضع القراءة")
        self.b_read.setFocusPolicy(Qt.NoFocus)
        self.b_read.clicked.connect(lambda: self.run("reading"))
        zh.addWidget(self.b_read)
        zm = QToolButton()
        zm.setText("−")
        zm.setFocusPolicy(Qt.NoFocus)
        zm.clicked.connect(lambda: self.run("zoom_out"))
        zp = QToolButton()
        zp.setText("+")
        zp.setFocusPolicy(Qt.NoFocus)
        zp.clicked.connect(lambda: self.run("zoom_in"))
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(25, 300)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(140)
        self.zoom_slider.setFocusPolicy(Qt.NoFocus)
        self.zoom_slider.valueChanged.connect(self._zoom_changed)
        self.lbl_zoom = QLabel("100%")
        self.lbl_zoom.setMinimumWidth(46)
        self.lbl_zoom.setAlignment(Qt.AlignCenter)
        for w in (zm, self.zoom_slider, zp, self.lbl_zoom):
            zh.addWidget(w)
        lay.addWidget(zl)
        return sb

    def _connect(self):
        r, b, br = self.ribbon, self.backstage, self.editor.bridge
        r.command.connect(self.run)
        b.action.connect(self._backstage_action)
        b.recentChosen.connect(lambda p: (self.show_backstage(False), self.guard(lambda: self.open_file(p))))
        br.formatState.connect(self._on_format)
        br.statsChanged.connect(self._on_stats)
        br.modified.connect(self._on_modified)
        br.painterDone.connect(lambda: r.set_painter(False))
        br.hfMode.connect(lambda on: r.set_hf_mode("x" if on else ""))
        br.openLink.connect(lambda u: QDesktopServices.openUrl(QUrl(u)))
        br.shortcut.connect(self._on_shortcut)
        br.layoutChanged.connect(lambda: QTimer.singleShot(150, self.refresh_layout))
        br.zoomWheel.connect(lambda d: self.set_zoom_percent(self.zoom_slider.value() + 10 * d))

    def _shortcuts(self):
        def sc(keys, fn):
            s = QShortcut(QKeySequence(keys), self)
            s.setContext(Qt.WindowShortcut)
            s.activated.connect(fn)
            return s
        sc("Ctrl+N", lambda: self.run("new"))
        sc("Ctrl+O", lambda: self.run("open"))
        sc("Ctrl+S", lambda: self.run("save"))
        sc("Ctrl+Shift+S", lambda: self.run("saveas"))
        sc("F12", lambda: self.run("saveas"))
        sc("Ctrl+P", lambda: self.run("print"))
        sc("Ctrl+F", lambda: self.run("find"))
        sc("Ctrl+H", lambda: self.run("find"))
        sc("Ctrl+]", lambda: self.run("grow"))
        sc("Ctrl+[", lambda: self.run("shrink"))
        sc("Ctrl+F1", self.ribbon.toggle_collapse)
        sc("Ctrl+=", lambda: self.run("sub"))
        sc("Ctrl+Shift+=", lambda: self.run("sup"))
        sc("Ctrl+Shift+L", lambda: self.run("ul"))

    # ------------------------------------------------------------ الأوامر
    def _build_commands(self):
        ed = self.editor

        def call(fn, *a):
            return lambda arg=None: ed.call(fn, *a)

        def exe(cmd):
            return lambda arg=None: ed.call("exec", cmd)

        self.cmds = {
            # ملف
            "backstage": lambda a: self.show_backstage(True),
            "new": lambda a: self.guard(self.new_document),
            "open": lambda a: self.guard(self.open_dialog),
            "save": lambda a: self.save(),
            "saveas": lambda a: self.save_as(),
            "pdf": lambda a: self.export_pdf(),
            "print": lambda a: self.print_doc(),
            "undo": lambda a: ed.call("undo"),
            "redo": lambda a: ed.call("redo"),
            # الحافظة
            "cut": lambda a: ed.trigger("cut"),
            "copy": lambda a: ed.trigger("copy"),
            "paste": lambda a: ed.trigger("paste"),
            "painter": self._painter,
            # الخط
            "font": lambda a: ed.call("setFont", a),
            "size": lambda a: ed.call("setSize", a),
            "grow": lambda a: ed.call("sizeStep", 1),
            "shrink": lambda a: ed.call("sizeStep", -1),
            "bold": exe("bold"), "italic": exe("italic"), "underline": exe("underline"),
            "strike": exe("strikeThrough"), "sub": exe("subscript"), "sup": exe("superscript"),
            "color": lambda a: ed.call("setColor", a),
            "hilite": lambda a: ed.call("setHilite", a),
            "clearfmt": lambda a: ed.call("clearFormat"),
            # الفقرة
            "ul": lambda a: ed.call("toggleList", "ul"),
            "ol": lambda a: ed.call("toggleList", "ol"),
            "indent": lambda a: ed.call("indent", 1),
            "outdent": lambda a: ed.call("indent", -1),
            "rtl": lambda a: ed.call("setDir", "rtl"),
            "ltr": lambda a: ed.call("setDir", "ltr"),
            "align": lambda a: ed.call("align", a),
            "linespacing": lambda a: ed.call("lineSpacing", a),
            "shade": lambda a: ed.call("shade", a),
            "style": lambda a: ed.call("setStyle", a),
            "find": self.show_find,
            "selectall": lambda a: ed.call("selectAll"),
            # إدراج
            "blankpage": lambda a: ed.call("blankPage"),
            "pagebreak": lambda a: ed.call("pageBreak"),
            "table": self.insert_table,
            "tableop": lambda a: ed.call("tableOp", a),
            "tableshade": lambda a: ed.call("tableShade", a),
            "image": self.insert_image,
            "imgsize": self.image_size,
            "imgfit": lambda a: ed.call("imageFit"),
            "shape": lambda a: ed.call("insertShape", a, None, None),
            "shapefill": lambda a: ed.call("shapeStyle", a, None),
            "shapestroke": lambda a: ed.call("shapeStyle", None, a),
            "textbox": lambda a: ed.call("insertTextBox"),
            "hf_edit": lambda a: ed.call("editHF", a),
            "hf_remove": lambda a: ed.call("removeHF", a),
            "hf_close": lambda a: ed.call("closeHF"),
            "pagenum": lambda a: ed.call("addPageNumber", a[0], a[1], a[2]),
            "datetime": self.insert_datetime,
            "symbol": self.show_symbols,
            "link": self.insert_link,
            # تصميم وتخطيط
            "margins": self.set_margins,
            "orient": lambda a: self.set_layout(orient=a),
            "paper": lambda a: self.set_layout(paper=a),
            "pagecolor": lambda a: self.set_layout(bg="#ffffff" if a == "none" else a),
            "pageborder": self.page_border,
            # مراجعة وعرض
            "stats": self.show_stats,
            "reading": lambda a: self.set_reading(not self.reading),
            "ruler": lambda a: ed.call("setRuler", bool(a)),
            "grid": lambda a: ed.call("setGrid", bool(a)),
            "zoom_in": lambda a: self.set_zoom_percent(self.zoom_slider.value() + 10),
            "zoom_out": lambda a: self.set_zoom_percent(self.zoom_slider.value() - 10),
            "zoom_100": lambda a: self.set_zoom_percent(100),
        }
        # أوامر لا تعيد التركيز إلى المحرر بعد تنفيذها (تفتح نوافذ أو تنقل الواجهة)
        self.no_focus = {"backstage", "new", "open", "save", "saveas", "pdf", "print", "find",
                         "table", "image", "imgsize", "datetime", "symbol", "link", "margins",
                         "pageborder", "stats", "reading", "ruler", "grid", "font", "size"}

    def run(self, name, arg=None):
        """منفّذ الأوامر المركزي: يُستدعى من الشريط وشريط العنوان والاختصارات."""
        fn = self.cmds.get(name)
        if fn is None:
            return
        try:
            fn(arg)
        except Exception as ex:                       # لا نترك أي خطأ يُسقط التطبيق
            self.msg("خطأ في تنفيذ الأمر: %s" % ex)
        if name not in self.no_focus and not self.reading:
            self.editor.focus_editor()
        elif name in ("font", "size"):
            QTimer.singleShot(0, self.editor.focus_editor)

    # ------------------------------------------------------------ رسائل مساعدة
    def msg(self, text, ms=6000):
        self.lbl_msg.setText(text)
        QTimer.singleShot(ms, lambda: self.lbl_msg.text() == text and self.lbl_msg.setText(""))

    def info(self, title, text, icon=QMessageBox.Information):
        m = QMessageBox(icon, title, text, QMessageBox.Ok, self)
        m.setLayoutDirection(Qt.RightToLeft)
        m.button(QMessageBox.Ok).setText("موافق")
        m.exec_()

    def _center(self):
        scr = QApplication.primaryScreen().availableGeometry()
        w, h = min(self.width(), scr.width()), min(self.height(), scr.height())
        self.resize(w, h)
        self.move(scr.left() + (scr.width() - w) // 2, scr.top() + (scr.height() - h) // 2)

    # ------------------------------------------------------------ حالة المحرر
    def _on_ready(self):
        QTimer.singleShot(150, self.refresh_layout)

    def _on_format(self, st):
        self.fmt = st
        self.ribbon.update_state(st)
        self.titlebar.set_undo_state(st.get("canUndo"), st.get("canRedo"))

    def _on_stats(self, st):
        self.stats = st
        self.lbl_page.setText("الصفحة %d من %d" % (st.get("page", 1), st.get("pages", 1)))
        self.lbl_words.setText("الكلمات: %d" % st.get("words", 0))
        self.lbl_chars.setText("الأحرف: %d" % st.get("chars", 0))

    def _on_modified(self):
        if time.monotonic() < self._quiet_until:
            return
        if not self.modified:
            self.modified = True
            self.update_title()

    def _on_shortcut(self, name):
        if name == "link":
            self.run("link")
        elif name == "escape" and self.reading:
            self.set_reading(False)

    def update_title(self):
        t = "%s%s - %s" % (self.doc_name, " *" if self.modified else "", APP_NAME)
        self.titlebar.set_title(t)
        self.setWindowTitle(t)

    def refresh_layout(self):
        def cb(js):
            try:
                self.layout_info = json.loads(js)
            except Exception:
                return
            self.ribbon.set_page_state(self.layout_info)
        self.editor.js("WP.getLayout()", cb)

    # ------------------------------------------------------------ ملفات
    def guard(self, then):
        """ينفّذ then() بعد التأكد من حفظ التغييرات (أو تجاهلها بموافقة المستخدم)."""
        if not self.modified:
            then()
            return
        m = QMessageBox(QMessageBox.Warning, APP_NAME,
                        "هل تريد حفظ التغييرات في «%s»؟" % self.doc_name, QMessageBox.NoButton, self)
        m.setLayoutDirection(Qt.RightToLeft)
        bs = m.addButton("حفظ", QMessageBox.AcceptRole)
        bd = m.addButton("عدم الحفظ", QMessageBox.DestructiveRole)
        m.addButton("إلغاء", QMessageBox.RejectRole)
        m.setDefaultButton(bs)
        m.exec_()
        c = m.clickedButton()
        if c is bs:
            self.save(lambda ok: ok and then())
        elif c is bd:
            then()

    def _loaded(self, path):
        """بعد تحميل مستند: تحديث الاسم والحالة وتجاهل إشارات التعديل الناتجة عن التحميل."""
        self._quiet_until = time.monotonic() + 0.8
        self.path = path
        self.doc_name = os.path.splitext(os.path.basename(path))[0] if path else "مستند1"
        self.modified = False
        self.update_title()
        QTimer.singleShot(250, self.refresh_layout)
        QTimer.singleShot(900, self._clear_modified_after_load)

    def _clear_modified_after_load(self):
        if time.monotonic() >= self._quiet_until:
            return
        self.modified = False
        self.update_title()

    def new_document(self):
        self.show_backstage(False)
        self.editor.load_doc(fm.new_doc())
        self._loaded(None)
        self.msg("تم إنشاء مستند جديد")

    def open_dialog(self):
        self.show_backstage(False)
        start = os.path.dirname(self.path) if self.path else ""
        p, _ = QFileDialog.getOpenFileName(self, "فتح مستند", start, OPEN_FILTER)
        if p:
            self.open_file(p)

    def open_file(self, p):
        self.show_backstage(False)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            doc = fm.open_any(p)
        except Exception as ex:
            QApplication.restoreOverrideCursor()
            self.info("تعذّر فتح الملف", "لا يمكن فتح الملف:\n%s\n\n%s" % (p, ex), QMessageBox.Critical)
            return
        QApplication.restoreOverrideCursor()
        self.editor.load_doc(doc)
        self._loaded(p)
        self.recent.add(p)
        self.msg("تم فتح: " + p)

    def save(self, cb=None):
        if not self.path:
            return self.save_as(cb)
        self._write(self.path, cb)

    def save_as(self, cb=None):
        self.show_backstage(False)
        start = self.path or os.path.join(os.path.expanduser("~"), self.doc_name + ".docx")
        p, flt = QFileDialog.getSaveFileName(self, "حفظ باسم", start, DOC_FILTER)
        if not p:
            if cb:
                cb(False)
            return
        ext = os.path.splitext(p)[1].lower()
        if ext not in (".docx", ".html", ".htm"):
            p += ".html" if "html" in flt else ".docx"
        self._write(p, cb)

    def _write(self, path, cb=None):
        def got(doc):
            if not doc:
                self.info("خطأ", "تعذّر قراءة محتوى المستند.", QMessageBox.Critical)
                return cb and cb(False)
            try:
                fm.save_any(path, doc)
            except Exception as ex:
                self.info("تعذّر الحفظ", "لا يمكن حفظ الملف:\n%s\n\n%s" % (path, ex), QMessageBox.Critical)
                return cb and cb(False)
            self.path = path
            self.doc_name = os.path.splitext(os.path.basename(path))[0]
            self.modified = False
            self.update_title()
            self.recent.add(path)
            self.msg("تم الحفظ: " + path)
            if cb:
                cb(True)
        self.editor.export_doc(got)

    def export_pdf(self):
        self.show_backstage(False)
        base = os.path.splitext(self.path)[0] + ".pdf" if self.path else \
            os.path.join(os.path.expanduser("~"), self.doc_name + ".pdf")
        p, _ = QFileDialog.getSaveFileName(self, "تصدير PDF", base, "ملف PDF (*.pdf)")
        if not p:
            return
        if not p.lower().endswith(".pdf"):
            p += ".pdf"
        self.msg("جارٍ تصدير PDF ...")
        QApplication.setOverrideCursor(Qt.WaitCursor)

        def done(ok):
            QApplication.restoreOverrideCursor()
            if ok:
                self.msg("تم تصدير PDF: " + p)
                if QMessageBox.question(self, APP_NAME, "تم التصدير بنجاح.\nهل تريد فتح الملف؟",
                                        QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes:
                    QDesktopServices.openUrl(QUrl.fromLocalFile(p))
            else:
                self.info("تعذّر التصدير", "فشل إنشاء ملف PDF.", QMessageBox.Critical)
        self.editor.export_pdf(p, done)

    def print_doc(self):
        self.show_backstage(False)

        def with_layout(js):
            try:
                lay = json.loads(js)
            except Exception:
                lay = {}
            w, h = float(lay.get("w", 210)), float(lay.get("h", 297))
            printer = QPrinter(QPrinter.HighResolution)
            printer.setFullPage(True)
            printer.setPageLayout(QPageLayout(QPageSize(QSizeF(w, h), QPageSize.Millimeter),
                                              QPageLayout.Portrait, QMarginsF(0, 0, 0, 0)))
            dlg = QPrintDialog(printer, self)
            dlg.setWindowTitle("طباعة")
            if dlg.exec_() != QPrintDialog.Accepted:
                return
            self.msg("جارٍ الطباعة ...")
            self.editor.print_to_printer(
                printer, lambda ok: self.msg("تمت الطباعة" if ok else "فشلت الطباعة"))
        self.editor.js("WP.getLayout()", with_layout)

    def _backstage_action(self, act):
        if act == "back":
            self.show_backstage(False)
        elif act == "exit":
            self.close()
        else:
            self.run(act)

    def show_backstage(self, on):
        if on:
            self.backstage.set_recent(self.recent.items())
            self.ribbon.hide()                      # الـ Backstage يغطي الشريط كما في Word
            self.stack.setCurrentWidget(self.backstage)
            self.backstage.setFocus()
        else:
            if not self.reading:
                self.ribbon.show()
            self.stack.setCurrentWidget(self.editor)
            self.editor.focus_editor()

    # ------------------------------------------------------------ أوامر الإدراج
    def _painter(self, _a=None):
        if self.ribbon.btn["painter"].isChecked():
            self.editor.call("copyFormat")
        else:
            self.editor.call("cancelPainter")

    def show_find(self, _a=None):
        if self._find is None:
            self._find = FindReplaceDialog(self.editor, self)
        self.editor.call("getSelectedText", cb=lambda t: self._find.prefill(t or ""))
        self._find.show()
        self._find.raise_()
        self._find.activateWindow()

    def insert_table(self, _a=None):
        d = TableDialog(self)
        if d.exec_():
            r, c, rtl = d.values()
            self.editor.call("insertTable", r, c, rtl)
        self.editor.focus_editor()

    def insert_image(self, _a=None):
        p, _ = QFileDialog.getOpenFileName(self, "إدراج صورة", "", IMG_FILTER)
        if not p:
            return
        img = QImage(p)
        if img.isNull():
            self.info("صورة غير صالحة", "تعذّر قراءة ملف الصورة.", QMessageBox.Warning)
            return
        w, h = img.width(), img.height()
        ext = os.path.splitext(p)[1].lower().lstrip(".")
        if max(w, h) > 2400:                       # تصغير الصور الضخمة لتخفيف المستند
            img = img.scaled(2400, 2400, Qt.KeepAspectRatio, Qt.SmoothTransformation)
            w, h = img.width(), img.height()
            ba = QByteArray()
            buf = QBuffer(ba)
            buf.open(QIODevice.WriteOnly)
            fmt = "PNG" if img.hasAlphaChannel() else "JPEG"
            img.save(buf, fmt, 88)
            data, mime = bytes(ba), "image/" + fmt.lower()
        else:
            with open(p, "rb") as f:
                data = f.read()
            mime = "image/" + {"jpg": "jpeg", "jpeg": "jpeg", "png": "png", "gif": "gif",
                               "bmp": "bmp", "webp": "webp"}.get(ext, "png")
        url = "data:%s;base64,%s" % (mime, base64.b64encode(data).decode("ascii"))
        self.editor.call("insertImage", url, w, h)
        self.editor.focus_editor()

    def image_size(self, _a=None):
        d = ImageSizeDialog(self, 100)
        if d.exec_():
            self.editor.call("imageScale", d.value())
        self.editor.focus_editor()

    def insert_datetime(self, _a=None):
        d = DateTimeDialog(self)
        if d.exec_() and d.value():
            self.editor.call("insertText", d.value())
        self.editor.focus_editor()

    def show_symbols(self, _a=None):
        if self._symbols is None:
            self._symbols = SymbolDialog(self)
            self._symbols.chosen.connect(lambda t: self.editor.call("insertText", t))
        self._symbols.show()
        self._symbols.raise_()

    def insert_link(self, _a=None):
        url = self.fmt.get("link", "")

        def with_text(sel):
            d = LinkDialog(self, sel or "", url)
            res = d.exec_()
            if res == 1:
                t, u = d.values()
                if u:
                    self.editor.call("insertLink", u, t)
            elif res == 2:
                self.editor.call("removeLink")
            self.editor.focus_editor()
        self.editor.call("getSelectedText", cb=with_text)

    # ------------------------------------------------------------ التخطيط
    def set_layout(self, **kw):
        self.editor.call("setLayout", json.dumps(kw))
        QTimer.singleShot(200, self.refresh_layout)

    def set_margins(self, key):
        if key in MARGIN_PRESETS:
            self.set_layout(**MARGIN_PRESETS[key])
            return
        L = self.layout_info or {}
        d = MarginsDialog(self, L.get("mt", 25.4), L.get("mb", 25.4), L.get("ml", 25.4),
                          L.get("mr", 25.4))
        if d.exec_():
            self.set_layout(**d.values())
        self.editor.focus_editor()

    def page_border(self, _a=None):
        d = PageBorderDialog(self, (self.layout_info or {}).get("border"))
        if d.exec_():
            self.set_layout(border=d.values())
        self.editor.focus_editor()

    def show_stats(self, _a=None):
        def cb(js):
            try:
                st = json.loads(js)
            except Exception:
                st = self.stats
            StatsDialog(st, self).exec_()
            self.editor.focus_editor()
        self.editor.js("WP.getStats()", cb)

    # ------------------------------------------------------------ التكبير
    def set_zoom_percent(self, v):
        self.zoom_slider.setValue(max(25, min(300, int(round(v / 5.0) * 5))))

    def _zoom_changed(self, v):
        self.lbl_zoom.setText("%d%%" % v)
        self.editor.set_zoom(v / 100.0)

    # ------------------------------------------------------------ وضع القراءة
    def set_reading(self, on):
        if on == self.reading:
            return
        self.reading = on
        self.ribbon.btn["reading"].setChecked(on)
        if on:
            self._pre_reading = self.isMaximized()
            self.titlebar.hide()
            self.ribbon.hide()
            self.statusbar.hide()
            self.outer.setContentsMargins(0, 0, 0, 0)
            self.showFullScreen()
            self.editor.call("setReading", True)
            if not hasattr(self, "_exit_btn"):
                b = QPushButton("✕  خروج من وضع القراءة", self)
                b.setFocusPolicy(Qt.NoFocus)
                b.setCursor(Qt.PointingHandCursor)
                b.setStyleSheet("QPushButton{background:%s;color:#fff;border:none;padding:6px 14px;"
                                "font-size:9.5pt}QPushButton:hover{background:%s}" % (BLUE, BLUE_DARK))
                b.clicked.connect(lambda: self.set_reading(False))
                self._exit_btn = b
            self._exit_btn.adjustSize()
            self._place_exit()
            self._exit_btn.show()
            self._exit_btn.raise_()
            self.editor.view.setFocus()
        else:
            self.editor.call("setReading", False)
            if hasattr(self, "_exit_btn"):
                self._exit_btn.hide()
            self.titlebar.show()
            self.ribbon.show()
            self.statusbar.show()
            self.outer.setContentsMargins(0, 0, 0, 0) if self._pre_reading else \
                self.outer.setContentsMargins(BORDER, BORDER, BORDER, BORDER)
            self.showMaximized() if self._pre_reading else self.showNormal()
            self.editor.focus_editor()

    def _place_exit(self):
        if hasattr(self, "_exit_btn"):
            self._exit_btn.move(self.width() - self._exit_btn.width() - 24, 8)

    # ------------------------------------------------------------ نافذة بلا إطار
    def toggle_max(self):
        if self.reading:
            return
        if self.isMaximized():
            self.showNormal()
        else:
            self.showMaximized()

    def changeEvent(self, e):
        if e.type() == e.WindowStateChange:
            mx = self.isMaximized()
            self.titlebar.set_maximized(mx)
            if not self.reading:
                m = 0 if mx else BORDER
                self.outer.setContentsMargins(m, m, m, m)
        super().changeEvent(e)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._place_exit()

    def _edges(self, pos):
        if self.isMaximized() or self.isFullScreen():
            return 0
        x, y, w, h = pos.x(), pos.y(), self.width(), self.height()
        ed = 0
        if x <= BORDER:
            ed |= Qt.LeftEdge
        if x >= w - BORDER:
            ed |= Qt.RightEdge
        if y <= BORDER:
            ed |= Qt.TopEdge
        if y >= h - BORDER:
            ed |= Qt.BottomEdge
        return ed

    def mouseMoveEvent(self, e):
        ed = self._edges(e.pos())
        if ed in (Qt.LeftEdge, Qt.RightEdge):
            self.setCursor(Qt.SizeHorCursor)
        elif ed in (Qt.TopEdge, Qt.BottomEdge):
            self.setCursor(Qt.SizeVerCursor)
        elif ed in (Qt.LeftEdge | Qt.TopEdge, Qt.RightEdge | Qt.BottomEdge):
            self.setCursor(Qt.SizeFDiagCursor)
        elif ed in (Qt.RightEdge | Qt.TopEdge, Qt.LeftEdge | Qt.BottomEdge):
            self.setCursor(Qt.SizeBDiagCursor)
        else:
            self.unsetCursor()
        super().mouseMoveEvent(e)

    def mousePressEvent(self, e):
        ed = self._edges(e.pos())
        if e.button() == Qt.LeftButton and ed:
            h = self.windowHandle()
            if h is not None:
                h.startSystemResize(Qt.Edges(ed))
                return
        super().mousePressEvent(e)

    # ------------------------------------------------------------ إغلاق
    def closeEvent(self, e):
        if self._force_close or not self.modified:
            e.accept()
            return
        e.ignore()

        def really():
            self._force_close = True
            self.close()
        self.guard(really)


# ---------------------------------------------------------------------------
#  نقطة الدخول
# ---------------------------------------------------------------------------
def main():
    # يجب ضبط هذه الخصائص قبل إنشاء QApplication (مطلوبة لـ QtWebEngine ودقة الشاشات العالية)
    QApplication.setAttribute(Qt.AA_ShareOpenGLContexts, True)
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("WordPro")
    f = QFont("Segoe UI", 9)
    f.setStyleHint(QFont.SansSerif)
    app.setFont(f)
    app.setLayoutDirection(Qt.RightToLeft)

    path = sys.argv[1] if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]) else None
    win = MainWindow(path)
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
