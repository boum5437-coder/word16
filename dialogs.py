# -*- coding: utf-8 -*-
"""
dialogs.py  -  نوافذ الحوار: جدول، رابط، بحث واستبدال، رموز، تاريخ ووقت، هوامش، حدود، إحصائيات
==========================================================================================
جميع النوافذ بنمط مسطح يشبه Word 2016 وتدعم الاتجاه RTL.
"""
import json
import datetime

from PyQt5.QtCore import Qt, QSize, pyqtSignal, QRect, QPoint
from PyQt5.QtGui import QColor, QPainter, QPen, QFont, QIntValidator
from PyQt5.QtWidgets import (QDialog, QVBoxLayout, QHBoxLayout, QGridLayout, QLabel, QSpinBox,
                             QPushButton, QLineEdit, QCheckBox, QDialogButtonBox, QListWidget,
                             QComboBox, QWidget, QColorDialog, QDoubleSpinBox, QGroupBox,
                             QRadioButton, QButtonGroup, QTableWidget, QTableWidgetItem,
                             QHeaderView, QFrame, QAbstractItemView, QSizePolicy)

BLUE = "#2B579A"
DIALOG_QSS = """
QDialog{background:#F3F3F3;font-family:'Segoe UI',Tahoma,Arial;font-size:9.5pt}
QLabel{color:#262626}
QGroupBox{border:1px solid #D0D0D0;margin-top:10px;padding:10px 8px 6px 8px;background:#FFFFFF}
QGroupBox::title{subcontrol-origin:margin;subcontrol-position:top right;padding:0 6px;color:#2B579A;left:-8px}
QLineEdit,QSpinBox,QDoubleSpinBox,QComboBox{border:1px solid #ABABAB;background:#fff;padding:3px 5px;
  min-height:20px;selection-background-color:#2B579A}
QLineEdit:focus,QSpinBox:focus,QDoubleSpinBox:focus,QComboBox:focus{border:1px solid #2B579A}
QPushButton{background:#E1E1E1;border:1px solid #ADADAD;padding:5px 18px;min-width:70px}
QPushButton:hover{background:#E5F1FB;border-color:#2B579A}
QPushButton:pressed{background:#CCE4F7}
QPushButton:default{border:1px solid #2B579A;background:#2B579A;color:#fff}
QPushButton:default:hover{background:#1E3F73}
QListWidget,QTableWidget{border:1px solid #ABABAB;background:#fff}
QCheckBox,QRadioButton{spacing:6px}
"""


def _dlg(parent, title, w=None):
    d = QDialog(parent)
    d.setWindowTitle(title)
    d.setLayoutDirection(Qt.RightToLeft)
    d.setStyleSheet(DIALOG_QSS)
    d.setWindowFlags(d.windowFlags() & ~Qt.WindowContextHelpButtonHint)
    if w:
        d.setMinimumWidth(w)
    return d


def _buttons(dlg, ok="موافق", cancel="إلغاء"):
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.button(QDialogButtonBox.Ok).setText(ok)
    bb.button(QDialogButtonBox.Cancel).setText(cancel)
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


# ---------------------------------------------------------------------------
#  منتقي شبكة الجدول (يشبه قائمة "جدول" في Word)
# ---------------------------------------------------------------------------
class GridPicker(QWidget):
    """شبكة 10x8 يمرّر عليها المستخدم الفأرة لتحديد الصفوف والأعمدة."""
    picked = pyqtSignal(int, int)      # rows, cols
    hovered = pyqtSignal(int, int)

    COLS, ROWS, CELL = 10, 8, 20

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setMouseTracking(True)
        self.r = self.c = 0
        self.setFixedSize(self.COLS * self.CELL + 1, self.ROWS * self.CELL + 1)
        self.setLayoutDirection(Qt.LeftToRight)

    def paintEvent(self, _):
        p = QPainter(self)
        for i in range(self.ROWS):
            for j in range(self.COLS):
                rc = QRect(j * self.CELL, i * self.CELL, self.CELL - 1, self.CELL - 1)
                on = i < self.r and j < self.c
                p.fillRect(rc, QColor("#CCE4F7") if on else QColor("#FFFFFF"))
                p.setPen(QPen(QColor("#2B579A") if on else QColor("#C8C8C8")))
                p.drawRect(rc)

    def mouseMoveEvent(self, e):
        c = min(self.COLS, max(1, e.x() // self.CELL + 1))
        r = min(self.ROWS, max(1, e.y() // self.CELL + 1))
        if (r, c) != (self.r, self.c):
            self.r, self.c = r, c
            self.hovered.emit(r, c)
            self.update()

    def leaveEvent(self, _):
        self.r = self.c = 0
        self.hovered.emit(0, 0)
        self.update()

    def mouseReleaseEvent(self, e):
        if self.r and self.c:
            self.picked.emit(self.r, self.c)


class TableDialog(QDialog):
    """إدراج جدول: تحديد الصفوف والأعمدة (يدوياً أو بالشبكة) واتجاه الجدول."""

    def __init__(self, parent=None, rows=3, cols=3):
        super().__init__(parent)
        self.setWindowTitle("إدراج جدول")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        lay = QVBoxLayout(self)
        self.lbl = QLabel("حدّد حجم الجدول بالفأرة أو أدخل القيم")
        self.lbl.setStyleSheet("color:#2B579A;font-weight:bold")
        lay.addWidget(self.lbl)
        self.grid = GridPicker()
        lay.addWidget(self.grid, 0, Qt.AlignHCenter)
        box = QGroupBox("حجم الجدول")
        g = QGridLayout(box)
        self.sr = QSpinBox(); self.sr.setRange(1, 100); self.sr.setValue(rows)
        self.sc = QSpinBox(); self.sc.setRange(1, 30); self.sc.setValue(cols)
        g.addWidget(QLabel("عدد الصفوف:"), 0, 0); g.addWidget(self.sr, 0, 1)
        g.addWidget(QLabel("عدد الأعمدة:"), 1, 0); g.addWidget(self.sc, 1, 1)
        lay.addWidget(box)
        self.rtl = QCheckBox("اتجاه الجدول من اليمين إلى اليسار")
        self.rtl.setChecked(True)
        lay.addWidget(self.rtl)
        lay.addWidget(_buttons(self, "إدراج"))
        self.grid.hovered.connect(self._hover)
        self.grid.picked.connect(self._pick)

    def _hover(self, r, c):
        if r:
            self.lbl.setText("%d × %d" % (c, r))
            self.sr.setValue(r)
            self.sc.setValue(c)

    def _pick(self, r, c):
        self.sr.setValue(r)
        self.sc.setValue(c)
        self.accept()

    def values(self):
        return self.sr.value(), self.sc.value(), self.rtl.isChecked()


class LinkDialog(QDialog):
    def __init__(self, parent=None, text="", url=""):
        super().__init__(parent)
        self.setWindowTitle("ارتباط تشعبي")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setMinimumWidth(420)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        g = QGridLayout(self)
        self.t = QLineEdit(text)
        self.u = QLineEdit(url or "https://")
        self.t.setLayoutDirection(Qt.LeftToRight)
        self.u.setLayoutDirection(Qt.LeftToRight)
        g.addWidget(QLabel("النص المعروض:"), 0, 0); g.addWidget(self.t, 0, 1)
        g.addWidget(QLabel("العنوان (URL):"), 1, 0); g.addWidget(self.u, 1, 1)
        self.rm = QPushButton("إزالة الارتباط")
        self.rm.clicked.connect(lambda: self.done(2))
        self.rm.setVisible(bool(url))
        g.addWidget(self.rm, 2, 0, 1, 2)
        g.addWidget(_buttons(self), 3, 0, 1, 2)

    def values(self):
        u = self.u.text().strip()
        if u and "://" not in u and not u.startswith(("mailto:", "#")):
            u = ("mailto:" + u) if "@" in u and " " not in u else "https://" + u
        return self.t.text().strip(), u


# ---------------------------------------------------------------------------
#  بحث واستبدال (غير مشروط بالنمط Modal)
# ---------------------------------------------------------------------------
class FindReplaceDialog(QDialog):
    def __init__(self, editor, parent=None):
        super().__init__(parent)
        self.ed = editor
        self.setWindowTitle("بحث واستبدال")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setMinimumWidth(430)
        self.setWindowFlags((self.windowFlags() | Qt.Tool) & ~Qt.WindowContextHelpButtonHint)
        g = QGridLayout(self)
        self.f = QLineEdit(); self.r = QLineEdit()
        self.f.setPlaceholderText("النص المراد البحث عنه")
        self.r.setPlaceholderText("النص البديل")
        g.addWidget(QLabel("بحث عن:"), 0, 0); g.addWidget(self.f, 0, 1, 1, 3)
        g.addWidget(QLabel("استبدال بـ:"), 1, 0); g.addWidget(self.r, 1, 1, 1, 3)
        self.case = QCheckBox("مطابقة حالة الأحرف")
        self.whole = QCheckBox("كلمة كاملة فقط")
        g.addWidget(self.case, 2, 1, 1, 2); g.addWidget(self.whole, 2, 3)
        self.status = QLabel("")
        self.status.setStyleSheet("color:#2B579A")
        g.addWidget(self.status, 3, 0, 1, 4)
        b1 = QPushButton("بحث عن التالي")
        b1.setDefault(True)
        b2 = QPushButton("السابق")
        b3 = QPushButton("استبدال")
        b4 = QPushButton("استبدال الكل")
        b5 = QPushButton("إغلاق")
        for i, b in enumerate((b1, b2, b3, b4)):
            g.addWidget(b, 4 + i // 2, 1 + (i % 2) * 2, 1, 2)
        g.addWidget(b5, 6, 3)
        b1.clicked.connect(self.find_next)
        b2.clicked.connect(self.find_prev)
        b3.clicked.connect(self.replace_one)
        b4.clicked.connect(self.replace_all)
        b5.clicked.connect(self.close)
        self.f.returnPressed.connect(self.find_next)
        self.f.textChanged.connect(self._changed)
        self._dirty = True

    def opts(self):
        return json.dumps({"matchCase": self.case.isChecked(), "whole": self.whole.isChecked()})

    def _changed(self):
        self._dirty = True

    def _show(self, js):
        try:
            r = json.loads(js)
        except Exception:
            return
        if r["count"]:
            self.status.setText("النتيجة %d من %d" % (r["index"], r["count"]))
        else:
            self.status.setText("لم يتم العثور على النص")

    def prefill(self, text):
        if text and "\n" not in text and len(text) < 80:
            self.f.setText(text)
        self.f.setFocus()
        self.f.selectAll()

    def find_next(self):
        q = self.f.text()
        if not q:
            return
        if self._dirty or not self.ed:
            self._dirty = False
            self.ed.call("find", q, self.opts(), True, cb=self._show)
        else:
            self.ed.call("findNext", 1, cb=self._show)

    def find_prev(self):
        q = self.f.text()
        if not q:
            return
        if self._dirty:
            self._dirty = False
            self.ed.call("find", q, self.opts(), True, cb=lambda js: (self._show(js), self.ed.call("findNext", -2, cb=self._show)))
        else:
            self.ed.call("findNext", -1, cb=self._show)

    def replace_one(self):
        q = self.f.text()
        if not q:
            return
        self._dirty = False
        self.ed.call("replaceOne", q, self.r.text(), self.opts(), cb=self._show)

    def replace_all(self):
        q = self.f.text()
        if not q:
            return
        self._dirty = True
        self.ed.call("replaceAll", q, self.r.text(), self.opts(),
                     cb=lambda n: self.status.setText("تم استبدال %s موضعاً" % n))

    def closeEvent(self, e):
        self.ed.call("clearFind")
        super().closeEvent(e)


# ---------------------------------------------------------------------------
#  رموز خاصة
# ---------------------------------------------------------------------------
SYMBOL_SETS = {
    "رموز شائعة": "©®™§¶†‡•…‰′″‹›«»¡¿¢£¤¥€₪₹₺¦°±×÷µ¼½¾¹²³ªº‐–—‘’“”„‚",
    "حروف عربية وعلامات": "ءآأؤإئابةتثجحخدذرزسشصضطظعغـفقكلمنهوىيًٌٍَُِّْٰ٪٫٬؛؟،٠١٢٣٤٥٦٧٨٩﷽﷼",
    "أسهم": "←↑→↓↔↕↖↗↘↙⇐⇑⇒⇓⇔⇕➔➜➤➡⬅⬆⬇↩↪↺↻",
    "رياضيات": "∀∂∃∅∇∈∉∋∏∑−∕∗√∝∞∠∧∨∩∪∫∴∼≅≈≠≡≤≥⊂⊃⊄⊆⊇⊕⊗⊥⋅αβγδεζηθλμπρσφψωΔΘΛΠΣΦΩ",
    "أشكال": "■□▢▣▤▥▦▧▨▩▪▫▲△▶▷▼▽◀◁◆◇○◎●◐◑◘◙◦★☆☎☑☒☐✓✔✗✘✚✜❤♠♣♥♦♪♫☀☁☂☃☺☻",
}


class SymbolDialog(QDialog):
    chosen = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("رموز")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        top.addWidget(QLabel("المجموعة:"))
        self.cb = QComboBox()
        self.cb.addItems(list(SYMBOL_SETS))
        top.addWidget(self.cb, 1)
        lay.addLayout(top)
        self.tbl = QTableWidget()
        self.tbl.setColumnCount(12)
        self.tbl.horizontalHeader().hide()
        self.tbl.verticalHeader().hide()
        self.tbl.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.tbl.setSelectionMode(QAbstractItemView.SingleSelection)
        self.tbl.setShowGrid(True)
        self.tbl.setLayoutDirection(Qt.LeftToRight)
        self.tbl.setMinimumSize(12 * 34 + 4, 8 * 32)
        f = QFont("Segoe UI Symbol", 13)
        self.tbl.setFont(f)
        lay.addWidget(self.tbl)
        self.big = QLabel("")
        self.big.setAlignment(Qt.AlignCenter)
        self.big.setStyleSheet("font-size:28pt;background:#fff;border:1px solid #ccc;min-height:56px")
        lay.addWidget(self.big)
        bb = QHBoxLayout()
        self.ins = QPushButton("إدراج"); self.ins.setDefault(True)
        close = QPushButton("إغلاق")
        bb.addWidget(self.ins); bb.addWidget(close)
        lay.addLayout(bb)
        self.cb.currentIndexChanged.connect(self.fill)
        self.tbl.currentCellChanged.connect(self._cur)
        self.tbl.cellDoubleClicked.connect(lambda *_: self._insert())
        self.ins.clicked.connect(self._insert)
        close.clicked.connect(self.close)
        self.fill()

    def fill(self):
        chars = list(SYMBOL_SETS[self.cb.currentText()])
        cols = self.tbl.columnCount()
        rows = (len(chars) + cols - 1) // cols
        self.tbl.clear()
        self.tbl.setRowCount(rows)
        for c in range(cols):
            self.tbl.setColumnWidth(c, 34)
        for r in range(rows):
            self.tbl.setRowHeight(r, 32)
        for i, ch in enumerate(chars):
            it = QTableWidgetItem(ch)
            it.setTextAlignment(Qt.AlignCenter)
            self.tbl.setItem(i // cols, i % cols, it)

    def _cur(self, r, c, *_):
        it = self.tbl.item(r, c)
        self.big.setText(it.text() if it else "")

    def _insert(self):
        t = self.big.text()
        if t:
            self.chosen.emit(t)


# ---------------------------------------------------------------------------
#  التاريخ والوقت
# ---------------------------------------------------------------------------
AR_MONTHS = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر",
             "أكتوبر", "نوفمبر", "ديسمبر"]
AR_DAYS = ["الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت", "الأحد"]


class DateTimeDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("التاريخ والوقت")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setMinimumWidth(360)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        n = datetime.datetime.now()
        fm = [
            n.strftime("%d/%m/%Y"),
            n.strftime("%Y-%m-%d"),
            n.strftime("%d-%m-%Y"),
            "%s %s %d" % (n.day, AR_MONTHS[n.month - 1], n.year),
            "%s، %s %s %d" % (AR_DAYS[n.weekday()], n.day, AR_MONTHS[n.month - 1], n.year),
            n.strftime("%A, %B %d, %Y"),
            n.strftime("%d %B %Y"),
            n.strftime("%H:%M"),
            n.strftime("%I:%M %p"),
            n.strftime("%H:%M:%S"),
            n.strftime("%d/%m/%Y %H:%M"),
        ]
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("التنسيقات المتاحة:"))
        self.lst = QListWidget()
        self.lst.addItems(fm)
        self.lst.setCurrentRow(0)
        self.lst.itemDoubleClicked.connect(lambda *_: self.accept())
        lay.addWidget(self.lst)
        lay.addWidget(_buttons(self, "إدراج"))

    def value(self):
        return self.lst.currentItem().text() if self.lst.currentItem() else ""


# ---------------------------------------------------------------------------
#  الهوامش المخصصة / حدود الصفحة / إحصائيات
# ---------------------------------------------------------------------------
class MarginsDialog(QDialog):
    def __init__(self, parent=None, mt=25.4, mb=25.4, ml=25.4, mr=25.4):
        super().__init__(parent)
        self.setWindowTitle("هوامش مخصصة")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        g = QGridLayout(self)
        self.sp = {}
        for i, (k, lbl, v) in enumerate((("mt", "العلوي (سم):", mt), ("mb", "السفلي (سم):", mb),
                                          ("mr", "الأيمن (سم):", mr), ("ml", "الأيسر (سم):", ml))):
            s = QDoubleSpinBox()
            s.setRange(0.0, 15.0)
            s.setDecimals(2)
            s.setSingleStep(0.1)
            s.setValue(round(v / 10.0, 2))
            self.sp[k] = s
            g.addWidget(QLabel(lbl), i, 0)
            g.addWidget(s, i, 1)
        g.addWidget(_buttons(self), 4, 0, 1, 2)

    def values(self):
        return {k: round(s.value() * 10, 2) for k, s in self.sp.items()}


class PageBorderDialog(QDialog):
    def __init__(self, parent=None, border=None):
        super().__init__(parent)
        b = {"on": False, "style": "solid", "w": 1, "color": "#000000", "inset": 8}
        b.update(border or {})
        self.color = b["color"]
        self.setWindowTitle("حدود الصفحة")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setMinimumWidth(340)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        g = QGridLayout(self)
        self.on = QCheckBox("إظهار حدود حول الصفحة")
        self.on.setChecked(b["on"] or not border)
        g.addWidget(self.on, 0, 0, 1, 2)
        self.style = QComboBox()
        for lbl, v in (("متصل", "solid"), ("متقطع", "dashed"), ("منقط", "dotted"), ("مزدوج", "double")):
            self.style.addItem(lbl, v)
        self.style.setCurrentIndex(max(0, self.style.findData(b["style"])))
        self.w = QSpinBox(); self.w.setRange(1, 12); self.w.setValue(int(b["w"]))
        self.inset = QSpinBox(); self.inset.setRange(2, 30); self.inset.setValue(int(b["inset"]))
        self.cbtn = QPushButton("  ")
        self._paint_btn()
        self.cbtn.clicked.connect(self._pick)
        for i, (lbl, w) in enumerate((("النمط:", self.style), ("السُّمك (px):", self.w),
                                      ("المسافة من الحافة (مم):", self.inset), ("اللون:", self.cbtn))):
            g.addWidget(QLabel(lbl), i + 1, 0)
            g.addWidget(w, i + 1, 1)
        g.addWidget(_buttons(self), 5, 0, 1, 2)

    def _paint_btn(self):
        self.cbtn.setStyleSheet("background:%s;border:1px solid #666;min-height:20px" % self.color)

    def _pick(self):
        c = QColorDialog.getColor(QColor(self.color), self, "لون الحد")
        if c.isValid():
            self.color = c.name()
            self._paint_btn()

    def values(self):
        return {"on": self.on.isChecked(), "style": self.style.currentData(),
                "w": self.w.value(), "inset": self.inset.value(), "color": self.color}


class StatsDialog(QDialog):
    def __init__(self, st, parent=None):
        super().__init__(parent)
        self.setWindowTitle("إحصائيات المستند")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setMinimumWidth(300)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        lay = QVBoxLayout(self)
        box = QGroupBox("إحصائيات")
        g = QGridLayout(box)
        rows = (("الصفحات", st.get("pages", 1)), ("الكلمات", st.get("words", 0)),
                ("الأحرف (بدون مسافات)", st.get("charsNS", 0)),
                ("الأحرف (مع المسافات)", st.get("chars", 0)), ("الفقرات", st.get("paras", 0)))
        for i, (k, v) in enumerate(rows):
            g.addWidget(QLabel(k + ":"), i, 0)
            val = QLabel(str(v))
            val.setStyleSheet("font-weight:bold;color:#2B579A")
            g.addWidget(val, i, 1)
        lay.addWidget(box)
        b = QPushButton("إغلاق")
        b.setDefault(True)
        b.clicked.connect(self.accept)
        lay.addWidget(b, 0, Qt.AlignLeft)


class ImageSizeDialog(QDialog):
    """تغيير حجم الصورة بنسبة مئوية."""

    def __init__(self, parent=None, pct=100):
        super().__init__(parent)
        self.setWindowTitle("حجم الصورة")
        self.setLayoutDirection(Qt.RightToLeft)
        self.setStyleSheet(DIALOG_QSS)
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowContextHelpButtonHint)
        g = QGridLayout(self)
        self.s = QSpinBox(); self.s.setRange(5, 400); self.s.setSuffix(" %"); self.s.setValue(pct)
        g.addWidget(QLabel("النسبة من الحجم الأصلي:"), 0, 0); g.addWidget(self.s, 0, 1)
        g.addWidget(_buttons(self), 1, 0, 1, 2)

    def value(self):
        return self.s.value()
