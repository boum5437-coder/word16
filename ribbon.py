# -*- coding: utf-8 -*-
"""
ribbon.py  -  شريط الأدوات (Ribbon) بتصميم Microsoft Word 2016
================================================================
* الشريط مبني بـ QGridLayout داخل مجموعات (Groups) بنمط QSS مسطّح حديث.
* الأيقونات متجهية ملوّنة من qtawesome (حادّة على أي دقة شاشة).
* جميع الأزرار لا تأخذ التركيز (NoFocus) حتى يبقى التحديد قائماً داخل المحرر.
* الشريط لا ينفّذ الأوامر بنفسه: يُصدر الإشارة  command(name, arg)  وتتولّى
  النافذة الرئيسية (main.py) تنفيذها؛ وتُحدَّث حالة الأزرار (التوهّج) عبر
  Ribbon.update_state(dict) المربوطة بقناة QWebChannel.
* Backstage: واجهة "ملف" بملء المساحة (جديد/فتح/حفظ/حفظ باسم/PDF/طباعة).
"""
import os
import tempfile

import qtawesome as qta

from PyQt5.QtCore import Qt, QSize, pyqtSignal, QPoint, QPointF, QRectF
from PyQt5.QtGui import (QColor, QIcon, QPixmap, QPainter, QPen, QBrush, QPolygonF,
                         QFont, QPainterPath, QDoubleValidator)
from PyQt5.QtWidgets import (QWidget, QFrame, QToolButton, QPushButton, QLabel, QHBoxLayout,
                             QVBoxLayout, QGridLayout, QMenu, QWidgetAction, QComboBox,
                             QFontComboBox, QStackedWidget, QButtonGroup, QCheckBox,
                             QScrollArea, QColorDialog, QActionGroup, QAction, QListWidget,
                             QListWidgetItem, QSizePolicy, QAbstractItemView)

BLUE = "#2B579A"
BLUE_DARK = "#1E4381"

RIBBON_QSS = """
#ribbonRoot{background:#F3F3F3}
#tabstrip{background:#2B579A}
#tabstrip QPushButton{background:transparent;color:#FFFFFF;border:none;padding:0 15px;
  min-height:30px;max-height:30px;font-size:9.5pt}
#tabstrip QPushButton:hover{background:#3E6DB5}
#tabstrip QPushButton:checked{background:#F3F3F3;color:#2B579A;font-weight:bold}
#tabstrip QPushButton#fileTab{background:#1E4381;font-weight:bold;padding:0 22px}
#tabstrip QPushButton#fileTab:hover{background:#17376C}
#tabstrip QToolButton{background:transparent;border:none;color:#FFFFFF;padding:4px 8px}
#tabstrip QToolButton:hover{background:#3E6DB5}
#pagearea{background:#F3F3F3;border-bottom:1px solid #D2D2D2}
QScrollArea{border:none;background:#F3F3F3}
QScrollArea > QWidget > QWidget{background:#F3F3F3}
QScrollBar:horizontal{height:6px;background:#F3F3F3;margin:0}
QScrollBar::handle:horizontal{background:#BDBDBD;min-width:30px;border-radius:3px}
QScrollBar::add-line:horizontal,QScrollBar::sub-line:horizontal{width:0}
QFrame#group{border:none;border-left:1px solid #D9D9D9;background:#F3F3F3}
QLabel#groupLabel{color:#555555;font-size:8pt;padding:1px 0 2px 0}
QToolButton{border:1px solid transparent;background:transparent;padding:1px;color:#262626;
  font-size:8.5pt}
QToolButton:hover{background:#DCE6F4;border:1px solid #A9C0E0}
QToolButton:pressed{background:#C3D5EE}
QToolButton:checked{background:#C5D7EF;border:1px solid #7FA3D6}
QToolButton:checked:hover{background:#B5CBE9}
QToolButton:disabled{color:#A6A6A6;background:transparent;border:1px solid transparent}
QToolButton::menu-indicator{image:none;width:0px}
QToolButton#styleBtn{background:#FFFFFF;border:1px solid #D0D0D0;padding:2px}
QToolButton#styleBtn:hover{border:1px solid #2B579A;background:#F0F5FB}
QToolButton#styleBtn:checked{background:#DCE8F7;border:2px solid #2B579A}
QToolButton#arrowBtn{font-size:7pt;padding:0;border-left:none}
QComboBox,QFontComboBox{border:1px solid #ABABAB;background:#FFFFFF;padding:0 4px;min-height:22px;
  max-height:22px;font-size:9pt;selection-background-color:#2B579A}
QComboBox:hover,QFontComboBox:hover{border:1px solid #2B579A}
QComboBox::drop-down{border:none;width:16px}
QComboBox QAbstractItemView{background:#FFFFFF;border:1px solid #ABABAB;
  selection-background-color:#CCE0F7;selection-color:#000000;outline:none}
QCheckBox{font-size:9pt;color:#262626;spacing:6px}
QCheckBox::indicator{width:14px;height:14px;border:1px solid #7A7A7A;background:#FFFFFF}
QCheckBox::indicator:checked{background:#2B579A;border:1px solid #2B579A;image:url(__CHECK__)}
QMenu{background:#FFFFFF;border:1px solid #C6C6C6;padding:2px;font-size:9pt}
QMenu::item{padding:5px 26px 5px 26px;color:#262626}
QMenu::item:selected{background:#DCE6F4;color:#000000}
QMenu::item:disabled{color:#A0A0A0}
QMenu::separator{height:1px;background:#DADADA;margin:3px 2px}
QMenu::icon{padding-left:6px}
QLabel#palLabel{color:#444444;font-size:8pt;padding:3px 2px;background:#EDEDED}
QToolButton#swatch{border:1px solid #BDBDBD;padding:0;min-width:16px;max-width:16px;
  min-height:16px;max-height:16px}
QToolButton#swatch:hover{border:2px solid #2B579A}
QToolButton#shapeCell{border:1px solid #D8D8D8;background:#FFFFFF}
QToolButton#shapeCell:hover{border:1px solid #2B579A;background:#E5EEF9}
"""

TIP_FONT = "Segoe UI"


def _check_image():
    """يولّد صورة علامة ✓ بيضاء في مجلد مؤقت لاستخدامها في مربعات الاختيار (QSS)."""
    path = os.path.join(tempfile.gettempdir(), "wordpro_check.png")
    try:
        ico("fa5s.check", "#FFFFFF").pixmap(12, 12).save(path, "PNG")
    except Exception:
        pass
    return path.replace("\\", "/")


def ico(name, color="#444444", **kw):
    """أيقونة qtawesome ملوّنة؛ ترجع أيقونة فارغة إن لم يوجد الاسم."""
    try:
        return qta.icon(name, color=color, **kw)
    except Exception:
        return QIcon()


def compose_icon(name, glyph_color, bar_color, size=20, bar=4):
    """أيقونة مع شريط لوني سفلي (مثل زر لون الخط/التمييز في Word)."""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    gl = ico(name, glyph_color).pixmap(size - bar - 1, size - bar - 1)
    p.drawPixmap((size - gl.width()) // 2, 0, gl)
    if bar_color:
        c = QColor(bar_color)
        p.fillRect(1, size - bar, size - 2, bar, c)
        if c.lightness() > 235:
            p.setPen(QPen(QColor("#A0A0A0")))
            p.drawRect(1, size - bar, size - 3, bar - 1)
    else:
        p.setPen(QPen(QColor("#A0A0A0")))
        p.drawRect(1, size - bar, size - 3, bar - 1)
    p.end()
    return QIcon(pm)


# ---------------------------------------------------------------------------
#  رسم أيقونات الأشكال الهندسية (نفس الأشكال المعرّفة في محرر الويب)
# ---------------------------------------------------------------------------
SHAPE_LIST = [
    ("rect", "مستطيل"), ("round", "مستطيل مستدير"), ("ellipse", "بيضاوي / دائرة"),
    ("triangle", "مثلث"), ("rtriangle", "مثلث قائم"), ("diamond", "معيّن"),
    ("pentagon", "خماسي"), ("hexagon", "سداسي"), ("star", "نجمة"),
    ("arrowr", "سهم أيمن"), ("arrowl", "سهم أيسر"), ("arrowu", "سهم لأعلى"),
    ("arrowd", "سهم لأسفل"), ("cross", "علامة زائد"), ("heart", "قلب"), ("line", "خط مستقيم"),
]

_SHAPE_POLY = {
    "triangle": [(50, 2), (98, 98), (2, 98)],
    "rtriangle": [(2, 2), (98, 98), (2, 98)],
    "diamond": [(50, 2), (98, 50), (50, 98), (2, 50)],
    "pentagon": [(50, 2), (98, 38), (80, 98), (20, 98), (2, 38)],
    "hexagon": [(25, 4), (75, 4), (98, 50), (75, 96), (25, 96), (2, 50)],
    "star": [(50, 3), (61, 37), (97, 37), (68, 58), (79, 93), (50, 72), (21, 93), (32, 58),
             (3, 37), (39, 37)],
    "arrowr": [(2, 35), (60, 35), (60, 10), (98, 50), (60, 90), (60, 65), (2, 65)],
    "arrowl": [(98, 35), (40, 35), (40, 10), (2, 50), (40, 90), (40, 65), (98, 65)],
    "arrowu": [(35, 98), (35, 40), (10, 40), (50, 2), (90, 40), (65, 40), (65, 98)],
    "arrowd": [(35, 2), (35, 60), (10, 60), (50, 98), (90, 60), (65, 60), (65, 2)],
    "cross": [(35, 2), (65, 2), (65, 35), (98, 35), (98, 65), (65, 65), (65, 98), (35, 98),
              (35, 65), (2, 65), (2, 35), (35, 35)],
}


def shape_icon(key, size=26, fill="#4472C4", stroke="#2F528F"):
    """يرسم أيقونة صغيرة للشكل المطلوب."""
    pm = QPixmap(size, size)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    k = (size - 4) / 100.0
    p.translate(2, 2)
    p.scale(k, k)
    p.setPen(QPen(QColor(stroke), 6))
    p.setBrush(QBrush(QColor(fill)))
    if key == "rect":
        p.drawRect(QRectF(3, 3, 94, 94))
    elif key == "round":
        p.drawRoundedRect(QRectF(3, 3, 94, 94), 16, 16)
    elif key == "ellipse":
        p.drawEllipse(QRectF(3, 3, 94, 94))
    elif key == "line":
        p.drawLine(QPointF(4, 96), QPointF(96, 4))
    elif key == "heart":
        path = QPainterPath()
        path.moveTo(50, 92)
        path.cubicTo(-10, 55, 8, 8, 50, 30)
        path.cubicTo(92, 8, 110, 55, 50, 92)
        p.drawPath(path)
    else:
        pts = _SHAPE_POLY.get(key, [])
        p.drawPolygon(QPolygonF([QPointF(x, y) for x, y in pts]))
    p.end()
    return QIcon(pm)


# ---------------------------------------------------------------------------
#  زر الشريط الأساسي
# ---------------------------------------------------------------------------
class RBtn(QToolButton):
    """زر مسطّح بنمط Word: كبير (أيقونة فوق النص) أو صغير (أيقونة فقط/بجانب النص)."""

    def __init__(self, text="", icon=None, tip="", large=False, checkable=False,
                 menu=None, parent=None):
        super().__init__(parent)
        self.setFocusPolicy(Qt.NoFocus)
        self.setAutoRaise(True)
        self.setCheckable(checkable)
        self.setToolTip(tip)
        self.large = large
        if icon is not None:
            self.setIcon(icon)
        self.setText(text + (" ▾" if (menu is not None and large) else ""))
        if large:
            self.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
            self.setIconSize(QSize(32, 32))
            self.setMinimumWidth(52)
            self.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Expanding)
        else:
            self.setIconSize(QSize(18, 18))
            if text:
                self.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
                self.setFixedHeight(26)
            else:
                self.setToolButtonStyle(Qt.ToolButtonIconOnly)
                self.setFixedSize(26, 26)
        if menu is not None:
            menu.setLayoutDirection(Qt.RightToLeft)
            self.setMenu(menu)
            self.setPopupMode(QToolButton.InstantPopup)


class SplitButton(QWidget):
    """زر أيقونة + سهم قائمة منسدلة (يُستخدم لتباعد الأسطر وغيره)."""
    clicked = pyqtSignal()

    def __init__(self, icon, tip, menu, menu_only=True, parent=None):
        super().__init__(parent)
        lay = QHBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.main = RBtn("", icon, tip)
        self.arrow = RBtn("▾", None, tip)
        self.arrow.setObjectName("arrowBtn")
        self.arrow.setFixedSize(13, 26)
        menu.setLayoutDirection(Qt.RightToLeft)
        self.arrow.setMenu(menu)
        self.arrow.setPopupMode(QToolButton.InstantPopup)
        if menu_only:
            self.main.setMenu(menu)
            self.main.setPopupMode(QToolButton.InstantPopup)
        else:
            self.main.clicked.connect(self.clicked.emit)
        lay.addWidget(self.main)
        lay.addWidget(self.arrow)
        self.setFixedHeight(26)


# ---------------------------------------------------------------------------
#  لوحات الألوان
# ---------------------------------------------------------------------------
def _mix(c1, c2, t):
    a, b = QColor(c1), QColor(c2)
    return QColor(int(a.red() * (1 - t) + b.red() * t), int(a.green() * (1 - t) + b.green() * t),
                  int(a.blue() * (1 - t) + b.blue() * t)).name()


THEME_BASE = ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5",
              "#FFC000", "#5B9BD5", "#70AD47"]
STD_COLORS = ["#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0",
              "#0070C0", "#002060", "#7030A0"]
HILITE_COLORS = ["#FFFF00", "#00FF00", "#00FFFF", "#FF00FF", "#0000FF", "#FF0000", "#000080",
                 "#008080", "#008000", "#800080", "#800000", "#808000", "#808080", "#C0C0C0",
                 "#000000"]


def _theme_rows():
    rows = [list(THEME_BASE)]
    for t in (0.8, 0.6, 0.4):                      # أفتح
        rows.append([_mix(c, "#FFFFFF", t) if c not in ("#FFFFFF",) else _mix(c, "#000000", 0.05 * (1 + (0.8 - t) * 5))
                     for c in THEME_BASE])
    for t in (0.25, 0.5):                          # أغمق
        rows.append([_mix(c, "#000000", t) if c != "#000000" else "#000000" for c in THEME_BASE])
    return rows


def _swatch(color, parent=None):
    b = QToolButton(parent)
    b.setObjectName("swatch")
    b.setFocusPolicy(Qt.NoFocus)
    b.setToolTip(color.upper())
    b.setStyleSheet("QToolButton#swatch{background:%s}" % color)
    return b


class PaletteWidget(QWidget):
    """لوحة ألوان داخل قائمة منسدلة: ألوان النسق + الألوان القياسية، أو ألوان التمييز."""
    picked = pyqtSignal(str)

    def __init__(self, hilite=False, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        v.setContentsMargins(4, 2, 4, 4)
        v.setSpacing(2)
        self.setLayoutDirection(Qt.LeftToRight)
        if hilite:
            v.addWidget(self._label("ألوان التمييز"))
            g = QGridLayout()
            g.setSpacing(3)
            for i, c in enumerate(HILITE_COLORS):
                b = _swatch(c)
                b.setFixedSize(24, 24)
                b.setStyleSheet("QToolButton#swatch{background:%s;min-width:22px;max-width:22px;"
                                "min-height:22px;max-height:22px}" % c)
                b.clicked.connect(lambda _=False, col=c: self.picked.emit(col))
                g.addWidget(b, i // 5, i % 5)
            v.addLayout(g)
            return
        v.addWidget(self._label("ألوان النسق"))
        g = QGridLayout()
        g.setSpacing(2)
        for r, row in enumerate(_theme_rows()):
            for c, col in enumerate(row):
                b = _swatch(col)
                b.clicked.connect(lambda _=False, cc=col: self.picked.emit(cc))
                g.addWidget(b, r, c)
        v.addLayout(g)
        v.addWidget(self._label("ألوان قياسية"))
        g2 = QGridLayout()
        g2.setSpacing(2)
        for c, col in enumerate(STD_COLORS):
            b = _swatch(col)
            b.clicked.connect(lambda _=False, cc=col: self.picked.emit(cc))
            g2.addWidget(b, 0, c)
        v.addLayout(g2)

    @staticmethod
    def _label(t):
        l = QLabel(t)
        l.setObjectName("palLabel")
        l.setLayoutDirection(Qt.RightToLeft)
        return l


class ColorButton(QWidget):
    """
    زر لون مقسوم: النقر على الأيقونة يطبّق اللون الحالي، والسهم يفتح لوحة الألوان.
    picked(str): لون hex أو 'none' لإزالة اللون.
    """
    picked = pyqtSignal(str)

    def __init__(self, icon_name, glyph_color, default, tip, none_text=None,
                 hilite=False, large=False, label="", parent=None):
        super().__init__(parent)
        self.icon_name, self.glyph_color, self.current, self.large = icon_name, glyph_color, default, large
        self.none_text = none_text
        self.setToolTip(tip)
        self.menu = QMenu(self)
        self.menu.setLayoutDirection(Qt.RightToLeft)
        wa = QWidgetAction(self.menu)
        self.pal = PaletteWidget(hilite)
        self.pal.picked.connect(self._chosen)
        wa.setDefaultWidget(self.pal)
        self.menu.addAction(wa)
        if none_text:
            a = self.menu.addAction(ico("fa5s.ban", "#C00000"), none_text)
            a.triggered.connect(lambda: self._chosen("none" if hilite or none_text.startswith("بلا") else "#000000"))
        am = self.menu.addAction(ico("fa5s.palette", "#2B579A"), "ألوان أخرى...")
        am.triggered.connect(self._more)

        if large:
            # زر كبير: النقر يفتح لوحة الألوان مباشرة
            lay = QVBoxLayout(self)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setSpacing(0)
            self.main = RBtn(label, None, tip, large=True)
            self.main.setText(label + " ▾")
            self.main.setMenu(self.menu)
            self.main.setPopupMode(QToolButton.InstantPopup)
            self.arrow = None
            lay.addWidget(self.main, 1)
        else:
            lay = QHBoxLayout(self)
            lay.setContentsMargins(0, 0, 0, 0)
            lay.setSpacing(0)
            self.main = RBtn("", None, tip)
            self.arrow = RBtn("▾", None, tip)
            self.arrow.setObjectName("arrowBtn")
            self.arrow.setFixedSize(13, 26)
            self.arrow.setMenu(self.menu)
            self.arrow.setPopupMode(QToolButton.InstantPopup)
            self.main.clicked.connect(lambda: self.picked.emit(self.current))
            lay.addWidget(self.main)
            lay.addWidget(self.arrow)
            self.setFixedHeight(26)
        self._refresh()

    def _refresh(self):
        size = 32 if self.large else 20
        self.main.setIcon(compose_icon(self.icon_name, self.glyph_color,
                                       self.current if self.current != "none" else None,
                                       size, 6 if self.large else 4))
        self.main.setIconSize(QSize(size, size))

    def set_color(self, c):
        self.current = c
        self._refresh()

    def _chosen(self, c):
        self.menu.close()
        if c != "none":
            self.current = c
            self._refresh()
        self.picked.emit(c)

    def _more(self):
        c = QColorDialog.getColor(QColor(self.current if self.current != "none" else "#000000"),
                                  self.window(), "اختيار لون")
        if c.isValid():
            self._chosen(c.name())


class ShapeMenuWidget(QWidget):
    """شبكة أيقونات الأشكال داخل قائمة الأشكال."""
    picked = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        v = QVBoxLayout(self)
        v.setContentsMargins(4, 2, 4, 4)
        v.setSpacing(2)
        l = QLabel("أشكال أساسية")
        l.setObjectName("palLabel")
        v.addWidget(l)
        g = QGridLayout()
        g.setSpacing(3)
        for i, (k, name) in enumerate(SHAPE_LIST):
            b = QToolButton()
            b.setObjectName("shapeCell")
            b.setFocusPolicy(Qt.NoFocus)
            b.setIcon(shape_icon(k, 28))
            b.setIconSize(QSize(28, 28))
            b.setFixedSize(36, 36)
            b.setToolTip(name)
            b.clicked.connect(lambda _=False, kk=k: self.picked.emit(kk))
            g.addWidget(b, i // 4, i % 4)
        v.addLayout(g)


# ---------------------------------------------------------------------------
#  مجموعة (Group) وصفحة (Tab page)
# ---------------------------------------------------------------------------
class Group(QFrame):
    """مجموعة أدوات: شبكة QGridLayout في الأعلى واسم المجموعة أسفلها."""

    def __init__(self, title, accent=None, parent=None):
        super().__init__(parent)
        self.setObjectName("group")
        v = QVBoxLayout(self)
        v.setContentsMargins(4, 3, 4, 0)
        v.setSpacing(0)
        self.body = QWidget()
        self.grid = QGridLayout(self.body)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setHorizontalSpacing(2)
        self.grid.setVerticalSpacing(3)
        v.addWidget(self.body, 1)
        self.label = QLabel(title)
        self.label.setObjectName("groupLabel")
        self.label.setAlignment(Qt.AlignCenter)
        if accent:
            self.label.setStyleSheet("color:%s;font-weight:bold" % accent)
        v.addWidget(self.label)

    def add(self, w, row, col, rs=1, cs=1, align=Qt.AlignCenter):
        self.grid.addWidget(w, row, col, rs, cs, align)
        return w


class RibbonPage(QScrollArea):
    """صفحة تبويب: صف أفقي من المجموعات داخل منطقة تمرير احتياطية للشاشات الضيقة."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setFrameShape(QFrame.NoFrame)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        inner = QWidget()
        inner.setObjectName("ribbonRoot")
        self.row = QHBoxLayout(inner)
        self.row.setContentsMargins(2, 0, 2, 0)
        self.row.setSpacing(0)
        self.setWidget(inner)

    def add(self, group):
        self.row.addWidget(group)
        return group

    def finish(self):
        self.row.addStretch(1)

    def wheelEvent(self, e):
        bar = self.horizontalScrollBar()
        bar.setValue(bar.value() - e.angleDelta().y())
        e.accept()


# ---------------------------------------------------------------------------
#  الشريط الكامل
# ---------------------------------------------------------------------------
STYLE_DEFS = [
    ("p", "عادي", "Calibri", 11, "#000000", False),
    ("h1", "عنوان 1", "Calibri Light", 15, "#2F5496", False),
    ("h2", "عنوان 2", "Calibri Light", 13, "#2F5496", False),
    ("h3", "عنوان 3", "Calibri Light", 12, "#1F3763", False),
    ("quote", "اقتباس", "Calibri", 11, "#404040", True),
]

FONT_SIZES = ["8", "9", "10", "10.5", "11", "12", "14", "16", "18", "20", "22", "24", "26", "28",
              "36", "48", "72"]


class Ribbon(QWidget):
    """شريط Word 2016: تبويبات (ملف، الرئيسية، إدراج، تصميم وتخطيط، مراجعة وعرض)."""
    command = pyqtSignal(str, object)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("ribbonRoot")
        self.setStyleSheet(RIBBON_QSS.replace("__CHECK__", _check_image()))
        self.setLayoutDirection(Qt.RightToLeft)
        self.btn = {}               # أزرار قابلة للتحديث حسب الحالة
        self._collapsed = False
        self._build_shell()
        self._build_home()
        self._build_insert()
        self._build_layout()
        self._build_view()
        self.tab_group.buttons()[0].setChecked(True)
        self.stack.setCurrentIndex(0)
        self.set_context(False, "")
        self.set_hf_mode("")

    # ------------------------------------------------------------ الهيكل
    def _build_shell(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        strip = QFrame()
        strip.setObjectName("tabstrip")
        sl = QHBoxLayout(strip)
        sl.setContentsMargins(6, 0, 6, 0)
        sl.setSpacing(1)
        self.tab_group = QButtonGroup(self)
        self.tab_group.setExclusive(True)

        self.file_tab = QPushButton("ملف")
        self.file_tab.setObjectName("fileTab")
        self.file_tab.setFocusPolicy(Qt.NoFocus)
        self.file_tab.setCursor(Qt.PointingHandCursor)
        self.file_tab.clicked.connect(lambda: self.command.emit("backstage", None))
        sl.addWidget(self.file_tab)

        names = ["الرئيسية", "إدراج", "تصميم وتخطيط", "مراجعة وعرض"]
        self.tabs = []
        for i, n in enumerate(names):
            b = QPushButton(n)
            b.setCheckable(True)
            b.setFocusPolicy(Qt.NoFocus)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _=False, k=i: self._select_tab(k))
            self.tab_group.addButton(b, i)
            sl.addWidget(b)
            self.tabs.append(b)
        sl.addStretch(1)
        self.collapse_btn = QToolButton()
        self.collapse_btn.setFocusPolicy(Qt.NoFocus)
        self.collapse_btn.setIcon(ico("fa5s.chevron-up", "#FFFFFF"))
        self.collapse_btn.setToolTip("طيّ/إظهار الشريط  (Ctrl+F1)")
        self.collapse_btn.clicked.connect(self.toggle_collapse)
        sl.addWidget(self.collapse_btn)
        root.addWidget(strip)

        self.area = QFrame()
        self.area.setObjectName("pagearea")
        al = QVBoxLayout(self.area)
        al.setContentsMargins(0, 0, 0, 0)
        self.stack = QStackedWidget()
        al.addWidget(self.stack)
        self.area.setFixedHeight(104)
        root.addWidget(self.area)

    def _select_tab(self, i):
        self.stack.setCurrentIndex(i)
        if self._collapsed:
            self.toggle_collapse()

    def select_tab(self, i):
        self.tabs[i].setChecked(True)
        self._select_tab(i)

    def toggle_collapse(self):
        self._collapsed = not self._collapsed
        self.area.setVisible(not self._collapsed)
        self.collapse_btn.setIcon(ico("fa5s.chevron-down" if self._collapsed else "fa5s.chevron-up",
                                      "#FFFFFF"))

    # ------------------------------------------------------------ أدوات بناء
    def _emit(self, name, arg=None):
        self.command.emit(name, arg)

    def _b(self, text, icon, tip, name, arg=None, large=False, checkable=False, key=None):
        """ينشئ زراً ويربطه بأمر؛ key لتسجيله في قاموس الحالة."""
        b = RBtn(text, icon, tip, large=large, checkable=checkable)
        b.clicked.connect(lambda *_a, n=name, a=arg: self._emit(n, a))
        if key:
            self.btn[key] = b
        return b

    def _menu_btn(self, text, icon, tip, menu, large=True):
        return RBtn(text, icon, tip, large=large, menu=menu)

    def _act(self, menu, text, name, arg=None, icon=None, checkable=False):
        a = menu.addAction(icon, text) if icon is not None else menu.addAction(text)
        a.setCheckable(checkable)
        a.triggered.connect(lambda _=False, n=name, v=arg: self._emit(n, v))
        return a

    def _page(self):
        p = RibbonPage()
        self.stack.addWidget(p)
        return p

    # ------------------------------------------------------------ الرئيسية
    def _build_home(self):
        pg = self._page()

        # --- الحافظة
        g = Group("الحافظة")
        g.add(self._b("لصق", ico("fa5s.paste", "#C55A11"), "لصق  Paste (Ctrl+V)", "paste", large=True),
              0, 0, 2, 1)
        g.add(self._b("قص", ico("fa5s.cut", "#C00000"), "قص  Cut (Ctrl+X)", "cut"), 0, 1)
        g.add(self._b("نسخ", ico("fa5s.copy", "#2B579A"), "نسخ  Copy (Ctrl+C)", "copy"), 0, 2)
        pb = self._b("", ico("fa5s.paint-brush", "#ED7D31"),
                     "نسخ التنسيق  Format Painter\nحدّد نصاً ثم انقر الزر ثم حدّد النص المراد تنسيقه",
                     "painter", checkable=True, key="painter")
        g.add(pb, 1, 1)
        pg.add(g)

        # --- التراجع / الإعادة (بجانب الحافظة)
        g = Group("تراجع")
        g.add(self._b("تراجع", ico("fa5s.undo-alt", "#2B579A"),
                      "تراجع  Undo (Ctrl+Z)\nإلغاء آخر إجراء", "undo", large=True, key="undo"), 0, 0, 2, 1)
        g.add(self._b("إعادة", ico("fa5s.redo-alt", "#2B579A"),
                      "إعادة  Redo (Ctrl+Y)\nإعادة الإجراء الذي تم التراجع عنه", "redo", large=True, key="redo"),
              0, 1, 2, 1)
        pg.add(g)

        # --- الخط
        g = Group("الخط")
        self.font_cb = QFontComboBox()
        self.font_cb.setFixedWidth(150)
        self.font_cb.setLayoutDirection(Qt.LeftToRight)
        self.font_cb.setMaxVisibleItems(18)
        self.font_cb.setToolTip("نوع الخط  Font")
        self.font_cb.activated[str].connect(lambda t: self._emit("font", t))
        self.font_cb.lineEdit().returnPressed.connect(
            lambda: self._emit("font", self.font_cb.currentText()))
        self.size_cb = QComboBox()
        self.size_cb.setEditable(True)
        self.size_cb.addItems(FONT_SIZES)
        self.size_cb.setFixedWidth(52)
        self.size_cb.setLayoutDirection(Qt.LeftToRight)
        self.size_cb.setToolTip("حجم الخط  Font Size")
        v = QDoubleValidator(1, 1638, 1)
        v.setLocale(self.size_cb.locale())
        self.size_cb.lineEdit().setValidator(v)
        self.size_cb.activated[str].connect(self._size_chosen)
        self.size_cb.lineEdit().returnPressed.connect(
            lambda: self._size_chosen(self.size_cb.currentText()))
        g.add(self.font_cb, 0, 0, 1, 3)
        g.add(self.size_cb, 0, 3, 1, 1)
        g.add(self._b("", ico("fa5s.text-height", "#2B579A"), "تكبير الخط  Grow Font (Ctrl+])", "grow"), 0, 4)
        g.add(self._b("", ico("fa5s.text-width", "#2B579A"), "تصغير الخط  Shrink Font (Ctrl+[)", "shrink"), 0, 5)
        g.add(self._b("", ico("fa5s.eraser", "#C00000"), "مسح كل التنسيقات  Clear Formatting", "clearfmt"), 0, 6)
        fmt = [("bold", "fa5s.bold", "#1F3864", "غامق  Bold (Ctrl+B)"),
               ("italic", "fa5s.italic", "#1F3864", "مائل  Italic (Ctrl+I)"),
               ("underline", "fa5s.underline", "#1F3864", "تسطير  Underline (Ctrl+U)"),
               ("strike", "fa5s.strikethrough", "#C00000", "يتوسطه خط  Strikethrough"),
               ("sub", "fa5s.subscript", "#2B579A", "منخفض  Subscript (Ctrl+=)"),
               ("sup", "fa5s.superscript", "#2B579A", "مرتفع  Superscript (Ctrl+Shift++)")]
        for i, (k, ic, col, tip) in enumerate(fmt):
            g.add(self._b("", ico(ic, col), tip, k, checkable=True, key=k), 1, i)
        self.hilite_btn = ColorButton("fa5s.highlighter", "#7F6000", "#FFFF00",
                                      "لون تمييز النص  Text Highlight Color", "بلا لون", hilite=True)
        self.hilite_btn.picked.connect(lambda c: self._emit("hilite", c))
        self.color_btn = ColorButton("fa5s.font", "#262626", "#FF0000",
                                     "لون الخط  Font Color", "تلقائي (أسود)")
        self.color_btn.picked.connect(lambda c: self._emit("color", c))
        g.add(self.hilite_btn, 1, 6, 1, 1)
        g.add(self.color_btn, 1, 7, 1, 1)
        pg.add(g)

        # --- الفقرة
        g = Group("الفقرة")
        for i, (k, ic, col, tip) in enumerate([
                ("ul", "fa5s.list-ul", "#2B579A", "تعداد نقطي  Bullets"),
                ("ol", "fa5s.list-ol", "#2B579A", "تعداد رقمي  Numbering")]):
            g.add(self._b("", ico(ic, col), tip, k, checkable=True, key=k), 0, i)
        g.add(self._b("", ico("fa5s.outdent", "#548235"), "تقليل المسافة البادئة  Decrease Indent", "outdent"), 0, 2)
        g.add(self._b("", ico("fa5s.indent", "#548235"), "زيادة المسافة البادئة  Increase Indent", "indent"), 0, 3)
        g.add(self._b("", ico("fa5s.long-arrow-alt-right", "#C55A11"),
                      "اتجاه النص من اليمين إلى اليسار  RTL", "rtl",
                      checkable=True, key="rtl"), 0, 4)
        g.add(self._b("", ico("fa5s.long-arrow-alt-left", "#7030A0"),
                      "اتجاه النص من اليسار إلى اليمين  LTR", "ltr",
                      checkable=True, key="ltr"), 0, 5)
        for i, (k, ic, tip) in enumerate([
                ("right", "fa5s.align-right", "محاذاة لليمين  Align Right (Ctrl+R)"),
                ("center", "fa5s.align-center", "توسيط  Center (Ctrl+E)"),
                ("left", "fa5s.align-left", "محاذاة لليسار  Align Left (Ctrl+L)"),
                ("justify", "fa5s.align-justify", "ضبط  Justify (Ctrl+J)")]):
            b = self._b("", ico(ic, "#2B579A"), tip, "align", k, checkable=True, key="al_" + k)
            g.add(b, 1, i)
        # تباعد الأسطر
        lm = QMenu(self)
        grp = QActionGroup(lm)
        self.ls_actions = {}
        for v in (1.0, 1.15, 1.5, 2.0, 2.5, 3.0):
            a = lm.addAction("%g" % v)
            a.setCheckable(True)
            grp.addAction(a)
            a.triggered.connect(lambda _=False, vv=v: self._emit("linespacing", vv))
            self.ls_actions[v] = a
        self.ls_btn = SplitButton(ico("fa5s.arrows-alt-v", "#2B579A"),
                                  "تباعد الأسطر  Line Spacing", lm)
        g.add(self.ls_btn, 1, 4, 1, 1)
        self.shade_btn = ColorButton("fa5s.fill-drip", "#2B579A", "#FFE699",
                                     "تظليل الفقرة  Shading", "بلا لون")
        self.shade_btn.picked.connect(lambda c: self._emit("shade", c))
        g.add(self.shade_btn, 1, 5, 1, 1)
        pg.add(g)

        # --- الأنماط
        g = Group("الأنماط")
        self.style_btns = {}
        for i, (k, label, fam, pt, col, it) in enumerate(STYLE_DEFS):
            b = QToolButton()
            b.setObjectName("styleBtn")
            b.setFocusPolicy(Qt.NoFocus)
            b.setCheckable(True)
            b.setText("Aaأب\n" + label)
            f = QFont(fam)
            f.setPointSizeF(max(9, pt - 2))
            f.setItalic(it)
            b.setFont(f)
            b.setStyleSheet("QToolButton#styleBtn{color:%s}" % col)
            b.setFixedSize(58, 56)
            b.setToolTip("نمط: " + label)
            b.clicked.connect(lambda _=False, kk=k: self._emit("style", kk))
            g.add(b, 0, i, 2, 1)
            self.style_btns[k] = b
        pg.add(g)

        # --- التحرير
        g = Group("التحرير")
        g.add(self._b("بحث\nواستبدال", ico("fa5s.search", "#2B579A"),
                      "بحث واستبدال  Find & Replace (Ctrl+F / Ctrl+H)", "find", large=True), 0, 0, 2, 1)
        g.add(self._b("تحديد الكل", ico("fa5s.mouse-pointer", "#548235"),
                      "تحديد الكل  Select All (Ctrl+A)", "selectall"), 0, 1)
        pg.add(g)
        pg.finish()

    def _size_chosen(self, t):
        try:
            v = float(t.replace(",", "."))
        except ValueError:
            return
        if v > 0:
            self._emit("size", v)

    # ------------------------------------------------------------ إدراج
    def _build_insert(self):
        pg = self._page()

        g = Group("الصفحات")
        g.add(self._b("صفحة\nفارغة", ico("fa5s.file", "#2B579A"), "إدراج صفحة فارغة  Blank Page",
                      "blankpage", large=True), 0, 0, 2, 1)
        g.add(self._b("فاصل\nصفحة", ico("fa5s.file-medical", "#C55A11"),
                      "فاصل صفحات  Page Break (Ctrl+Enter)", "pagebreak", large=True), 0, 1, 2, 1)
        pg.add(g)

        g = Group("جدول")
        g.add(self._b("جدول", ico("fa5s.table", "#2B579A"),
                      "إدراج جدول  Table: اختر عدد الصفوف والأعمدة", "table", large=True), 0, 0, 2, 1)
        pg.add(g)

        g = Group("الرسوم التوضيحية")
        g.add(self._b("صورة", ico("fa5s.image", "#548235"), "إدراج صورة  Picture", "image", large=True),
              0, 0, 2, 1)
        sm = QMenu(self)
        wa = QWidgetAction(sm)
        self.shape_w = ShapeMenuWidget()
        self.shape_w.picked.connect(lambda k: (sm.close(), self._emit("shape", k)))
        wa.setDefaultWidget(self.shape_w)
        sm.addAction(wa)
        g.add(self._menu_btn("أشكال", ico("fa5s.shapes", "#ED7D31"), "أشكال هندسية  Shapes", sm),
              0, 1, 2, 1)
        g.add(self._b("مربع\nنص", ico("fa5s.font", "#7030A0", options=[{"scale_factor": 0.85}]),
                      "مربع نص  Text Box", "textbox", large=True), 0, 2, 2, 1)
        pg.add(g)

        g = Group("الرأس والتذييل")
        hm = QMenu(self)
        self._act(hm, "تحرير الرأس", "hf_edit", "hdr", ico("fa5s.edit", "#2B579A"))
        self._act(hm, "حذف الرأس", "hf_remove", "hdr", ico("fa5s.trash-alt", "#C00000"))
        g.add(self._menu_btn("رأس\nالصفحة", ico("fa5s.window-maximize", "#2B579A"),
                             "رأس الصفحة  Header (انقر مزدوجاً على الهامش العلوي)", hm), 0, 0, 2, 1)
        fm = QMenu(self)
        self._act(fm, "تحرير التذييل", "hf_edit", "ftr", ico("fa5s.edit", "#2B579A"))
        self._act(fm, "حذف التذييل", "hf_remove", "ftr", ico("fa5s.trash-alt", "#C00000"))
        g.add(self._menu_btn("تذييل\nالصفحة", ico("fa5s.window-minimize", "#2B579A"),
                             "تذييل الصفحة  Footer (انقر مزدوجاً على الهامش السفلي)", fm), 0, 1, 2, 1)
        nm = QMenu(self)
        for where, wl in (("top", "أعلى الصفحة"), ("bottom", "أسفل الصفحة")):
            sub = nm.addMenu(ico("fa5s.hashtag", "#548235"), wl)
            sub.setLayoutDirection(Qt.RightToLeft)
            for al, all_ in (("right", "يمين"), ("center", "وسط"), ("left", "يسار")):
                self._act(sub, all_, "pagenum", (where, al, "n"))
            sub.addSeparator()
            self._act(sub, "الصفحة X من Y (وسط)", "pagenum", (where, "center", "xofy"))
        g.add(self._menu_btn("رقم\nالصفحة", ico("fa5s.hashtag", "#548235"),
                             "إدراج أرقام الصفحات  Page Number", nm), 0, 2, 2, 1)
        self.hf_close = self._b("إغلاق الرأس\nوالتذييل", ico("fa5s.times-circle", "#C00000"),
                                "إغلاق الرأس والتذييل  (Esc)", "hf_close", large=True)
        g.add(self.hf_close, 0, 3, 2, 1)
        pg.add(g)

        g = Group("نص ورموز")
        g.add(self._b("تاريخ\nووقت", ico("fa5s.calendar-alt", "#C55A11"), "تاريخ ووقت  Date & Time",
                      "datetime", large=True), 0, 0, 2, 1)
        g.add(self._b("رمز", ico("fa5s.infinity", "#7030A0"), "رموز خاصة  Symbols", "symbol", large=True),
              0, 1, 2, 1)
        g.add(self._b("رابط", ico("fa5s.link", "#0070C0"), "رابط تشعبي  Hyperlink (Ctrl+K)", "link",
                      large=True), 0, 2, 2, 1)
        pg.add(g)

        # --- أدوات الجدول (سياقية)
        self.table_group = Group("أدوات الجدول", accent="#C55A11")
        tops = [("صف أعلى", "fa5s.arrow-up", "#548235", "إدراج صف فوق", "rowAbove"),
                ("صف أسفل", "fa5s.arrow-down", "#548235", "إدراج صف تحت", "rowBelow"),
                ("عمود يمين", "fa5s.arrow-right", "#2B579A", "إدراج عمود على اليمين", "colRight"),
                ("عمود يسار", "fa5s.arrow-left", "#2B579A", "إدراج عمود على اليسار", "colLeft"),
                ("حذف صف", "fa5s.minus-circle", "#C00000", "حذف الصف الحالي", "delRow"),
                ("حذف عمود", "fa5s.minus-circle", "#C00000", "حذف العمود الحالي", "delCol"),
                ("حذف الجدول", "fa5s.trash-alt", "#C00000", "حذف الجدول كاملاً", "delTable")]
        for i, (t, ic, col, tip, op) in enumerate(tops):
            self.table_group.add(self._b(t, ico(ic, col), tip, "tableop", op), i // 4, i % 4,
                                 1, 1, Qt.AlignLeft | Qt.AlignVCenter)
        self.table_group.add(self._b("حدود", ico("fa5s.border-all", "#404040"),
                                     "إظهار/إخفاء حدود الجدول", "tableop", "borders"),
                             1, 3, 1, 1, Qt.AlignLeft | Qt.AlignVCenter)
        self.cell_shade = ColorButton("fa5s.fill-drip", "#2B579A", "#DDEBF7", "تظليل الخلية",
                                      "بلا لون")
        self.cell_shade.picked.connect(lambda c: self._emit("tableshade", c))
        self.table_group.add(self.cell_shade, 0, 4, 1, 1)
        self.table_group.add(self._b("", ico("fa5s.align-right", "#2B579A"), "محاذاة الجدول إلى اليمين",
                                     "tableop", "alignRight"), 0, 5, 1, 1)
        self.table_group.add(self._b("", ico("fa5s.align-center", "#2B579A"), "توسيط الجدول",
                                     "tableop", "alignCenter"), 0, 6, 1, 1)
        self.table_group.add(self._b("", ico("fa5s.align-left", "#2B579A"), "محاذاة الجدول إلى اليسار",
                                     "tableop", "alignLeft"), 0, 7, 1, 1)
        self.table_group.add(self._b("عرض كامل", ico("fa5s.arrows-alt-h", "#548235"),
                                     "جعل الجدول بعرض الصفحة", "tableop", "fitWidth"), 1, 5, 1, 2)
        self.table_group.add(self._b("أعمدة متساوية", ico("fa5s.columns", "#548235"),
                                     "توزيع الأعمدة بالتساوي", "tableop", "equalCols"), 1, 7, 1, 2)
        pg.add(self.table_group)

        # --- أدوات الصورة/الشكل (سياقية)
        self.obj_group = Group("أدوات الصورة والشكل", accent="#548235")
        self.obj_group.add(self._b("حجم الصورة", ico("fa5s.expand-arrows-alt", "#548235"),
                                   "تغيير حجم الصورة (نسبة مئوية)", "imgsize"),
                           0, 0, 1, 2, Qt.AlignLeft | Qt.AlignVCenter)
        self.obj_group.add(self._b("ملاءمة العرض", ico("fa5s.arrows-alt-h", "#2B579A"),
                                   "ملاءمة عرض الصورة لعرض الصفحة", "imgfit"),
                           0, 2, 1, 2, Qt.AlignLeft | Qt.AlignVCenter)
        for i, (k, ic, tip) in enumerate([("right", "fa5s.align-right", "محاذاة الصورة لليمين"),
                                          ("center", "fa5s.align-center", "توسيط الصورة"),
                                          ("left", "fa5s.align-left", "محاذاة الصورة لليسار")]):
            self.obj_group.add(self._b("", ico(ic, "#2B579A"), tip, "align", k), 1, i)
        self.fill_btn = ColorButton("fa5s.fill-drip", "#C55A11", "#4472C4", "تعبئة الشكل", None)
        self.fill_btn.picked.connect(lambda c: self._emit("shapefill", c))
        self.line_btn = ColorButton("fa5s.pen-nib", "#2B579A", "#2F528F", "حد الشكل", None)
        self.line_btn.picked.connect(lambda c: self._emit("shapestroke", c))
        self.obj_group.add(self.fill_btn, 1, 3)
        self.obj_group.add(self.line_btn, 1, 4)
        pg.add(self.obj_group)
        pg.finish()

    # ------------------------------------------------------------ تصميم وتخطيط
    def _build_layout(self):
        pg = self._page()

        g = Group("إعداد الصفحة")
        mm = QMenu(self)
        for key, label, ic in (("normal", "عادي  (2.54 سم من كل الجهات)", "fa5s.border-none"),
                               ("narrow", "ضيق  (1.27 سم)", "fa5s.compress"),
                               ("moderate", "متوسط  (أعلى/أسفل 2.54 - جانبان 1.91)", "fa5s.border-style"),
                               ("wide", "عريض  (أعلى/أسفل 2.54 - جانبان 5.08)", "fa5s.expand")):
            self._act(mm, label, "margins", key, ico(ic, "#2B579A"))
        mm.addSeparator()
        self._act(mm, "هوامش مخصصة...", "margins", "custom", ico("fa5s.sliders-h", "#C55A11"))
        g.add(self._menu_btn("الهوامش", ico("fa5s.border-none", "#2B579A"), "هوامش الصفحة  Margins", mm),
              0, 0, 2, 1)
        om = QMenu(self)
        self._act(om, "عمودي  Portrait", "orient", "portrait", ico("fa5s.file", "#2B579A"))
        self._act(om, "أفقي  Landscape", "orient", "landscape", ico("fa5s.file", "#C55A11", rotated=90))
        g.add(self._menu_btn("الاتجاه", ico("fa5s.sync-alt", "#C55A11"), "اتجاه الصفحة  Orientation", om),
              0, 1, 2, 1)
        sm = QMenu(self)
        self.paper_actions = {}
        pgrp = QActionGroup(sm)
        for key, label in (("A4", "A4  (21 × 29.7 سم)"), ("A3", "A3  (29.7 × 42 سم)"),
                           ("Letter", "Letter  (21.59 × 27.94 سم)"), ("A5", "A5  (14.8 × 21 سم)"),
                           ("Legal", "Legal  (21.59 × 35.56 سم)")):
            a = sm.addAction(label)
            a.setCheckable(True)
            pgrp.addAction(a)
            a.triggered.connect(lambda _=False, k=key: self._emit("paper", k))
            self.paper_actions[key] = a
        g.add(self._menu_btn("الحجم", ico("fa5s.file-alt", "#548235"), "حجم الورق  Size", sm),
              0, 2, 2, 1)
        pg.add(g)

        g = Group("خلفية الصفحة")
        self.page_color = ColorButton("fa5s.fill-drip", "#C55A11", "#FFFFFF", "لون الصفحة  Page Color",
                                      "بلا لون (أبيض)", large=True, label="لون\nالصفحة")
        self.page_color.picked.connect(lambda c: self._emit("pagecolor", c))
        g.add(self.page_color, 0, 0, 2, 1)
        g.add(self._b("حدود\nالصفحة", ico("fa5s.border-all", "#7030A0"),
                      "حدود الصفحة  Page Borders", "pageborder", large=True), 0, 1, 2, 1)
        pg.add(g)

        g = Group("الفقرة")
        g.add(self._b("زيادة\nمسافة بادئة", ico("fa5s.indent", "#548235"), "زيادة المسافة البادئة",
                      "indent", large=True), 0, 0, 2, 1)
        g.add(self._b("تقليل\nمسافة بادئة", ico("fa5s.outdent", "#548235"), "تقليل المسافة البادئة",
                      "outdent", large=True), 0, 1, 2, 1)
        pg.add(g)
        pg.finish()

    # ------------------------------------------------------------ مراجعة وعرض
    def _build_view(self):
        pg = self._page()

        g = Group("التدقيق")
        g.add(self._b("إحصائيات\nالمستند", ico("fa5s.chart-bar", "#2B579A"),
                      "عدد الكلمات والأحرف والفقرات  Word Count", "stats", large=True), 0, 0, 2, 1)
        g.add(self._b("بحث\nواستبدال", ico("fa5s.search", "#C55A11"), "بحث واستبدال", "find",
                      large=True), 0, 1, 2, 1)
        pg.add(g)

        g = Group("طرق العرض")
        self.reading_btn = self._b("وضع\nالقراءة", ico("fa5s.book-open", "#548235"),
                                   "وضع القراءة بملء الشاشة  Read Mode (Esc للخروج)", "reading",
                                   large=True, checkable=True, key="reading")
        g.add(self.reading_btn, 0, 0, 2, 1)
        pg.add(g)

        g = Group("إظهار")
        self.ruler_cb = QCheckBox("المسطرة")
        self.ruler_cb.setChecked(True)
        self.ruler_cb.setFocusPolicy(Qt.NoFocus)
        self.ruler_cb.toggled.connect(lambda v: self._emit("ruler", v))
        self.grid_cb = QCheckBox("خطوط الشبكة")
        self.grid_cb.setFocusPolicy(Qt.NoFocus)
        self.grid_cb.toggled.connect(lambda v: self._emit("grid", v))
        g.add(self.ruler_cb, 0, 0, 1, 1, Qt.AlignLeft | Qt.AlignVCenter)
        g.add(self.grid_cb, 1, 0, 1, 1, Qt.AlignLeft | Qt.AlignVCenter)
        pg.add(g)

        g = Group("التكبير/التصغير")
        g.add(self._b("تكبير", ico("fa5s.search-plus", "#2B579A"), "تكبير  Zoom In (Ctrl + عجلة الفأرة)",
                      "zoom_in", large=True), 0, 0, 2, 1)
        g.add(self._b("تصغير", ico("fa5s.search-minus", "#2B579A"), "تصغير  Zoom Out", "zoom_out",
                      large=True), 0, 1, 2, 1)
        g.add(self._b("100%", ico("fa5s.expand", "#C55A11"), "الحجم الطبيعي  100%", "zoom_100",
                      large=True), 0, 2, 2, 1)
        pg.add(g)
        pg.finish()

    # ------------------------------------------------------------ مزامنة الحالة
    def set_context(self, in_table, obj):
        """إظهار مجموعات الجدول/الصورة السياقية فقط عند الحاجة."""
        self.table_group.setVisible(bool(in_table))
        self.obj_group.setVisible(bool(obj))
        self.fill_btn.setEnabled(obj == "shp")      # تعبئة/حد الشكل للأشكال فقط
        self.line_btn.setEnabled(obj == "shp")

    def set_hf_mode(self, which):
        self.hf_close.setVisible(bool(which))

    def set_painter(self, on):
        self.btn["painter"].setChecked(bool(on))

    def update_state(self, st):
        """تحديث توهّج الأزرار وصناديق الخط/الحجم حسب حالة التحديد (من QWebChannel)."""
        for k in ("bold", "italic", "underline", "strike", "sub", "sup"):
            self.btn[k].setChecked(bool(st.get(k)))
        if "canUndo" in st:
            self.btn["undo"].setEnabled(bool(st.get("canUndo")))
            self.btn["redo"].setEnabled(bool(st.get("canRedo")))
        lst = st.get("list", "")
        self.btn["ul"].setChecked(lst == "ul")
        self.btn["ol"].setChecked(lst == "ol")
        d = st.get("dir", "")
        self.btn["rtl"].setChecked(d == "rtl")
        self.btn["ltr"].setChecked(d == "ltr")
        al = st.get("align", "")
        if al in ("start", "end", ""):
            al = ""
        for k in ("right", "center", "left", "justify"):
            self.btn["al_" + k].setChecked(al == k)
        sty = st.get("style", "p")
        for k, b in self.style_btns.items():
            b.setChecked(k == sty)
        if "ls" in st:
            near = min(self.ls_actions, key=lambda v: abs(v - st["ls"]))
            if abs(near - st["ls"]) < 0.08:
                self.ls_actions[near].setChecked(True)
            else:
                for a in self.ls_actions.values():
                    a.setChecked(False)
        font = st.get("font")
        if font and not self.font_cb.lineEdit().hasFocus():
            self.font_cb.blockSignals(True)
            self.font_cb.setEditText(font)
            self.font_cb.blockSignals(False)
        size = st.get("size")
        if size and not self.size_cb.lineEdit().hasFocus():
            txt = ("%g" % size)
            self.size_cb.blockSignals(True)
            self.size_cb.setEditText(txt)
            self.size_cb.blockSignals(False)
        self.set_context(st.get("inTable", False), st.get("obj", ""))
        self.set_hf_mode(st.get("hf", ""))

    def set_page_state(self, layout):
        """مزامنة قائمة حجم الورق مع تخطيط المستند الحالي."""
        p = layout.get("paper")
        if p in self.paper_actions:
            self.paper_actions[p].setChecked(True)
        pc = layout.get("bg")
        if pc:
            self.page_color.set_color(pc)


# ---------------------------------------------------------------------------
#  واجهة "ملف" (Backstage) بملء المساحة تحت شريط العنوان
# ---------------------------------------------------------------------------
BACKSTAGE_QSS = """
#backstage{background:#FFFFFF}
#bsSide{background:#2B579A}
#bsSide QPushButton{background:transparent;color:#FFFFFF;border:none;text-align:right;
  padding:11px 22px;font-size:11pt}
#bsSide QPushButton:hover{background:#3E6DB5}
#bsSide QPushButton:pressed{background:#1E4381}
#bsSide QPushButton#bsBack{font-size:13pt;padding:14px 18px}
#bsSide QFrame#bsSep{background:#6C8DC4;max-height:1px;min-height:1px;margin:6px 16px}
#bsMain QLabel#bsTitle{color:#2B579A;font-size:20pt;font-weight:300}
#bsMain QLabel#bsSub{color:#595959;font-size:12pt;padding-top:14px}
#bsMain QListWidget{border:none;background:#FFFFFF;font-size:10.5pt;outline:none}
#bsMain QListWidget::item{padding:9px 10px;border-bottom:1px solid #EEEEEE;color:#262626}
#bsMain QListWidget::item:hover{background:#E8F0FA}
#bsMain QListWidget::item:selected{background:#CFE0F5;color:#000000}
#bsMain QToolButton#bsCard{background:#F3F3F3;border:1px solid #D0D0D0;font-size:10pt;
  color:#262626;padding:6px}
#bsMain QToolButton#bsCard:hover{background:#E1ECF9;border:1px solid #2B579A}
"""


class Backstage(QWidget):
    """قائمة ملف: جديد، فتح، حفظ، حفظ باسم، تصدير PDF، طباعة، + الملفات الأخيرة."""
    action = pyqtSignal(str)        # new | open | save | saveas | pdf | print | exit | back
    recentChosen = pyqtSignal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("backstage")
        self.setStyleSheet(BACKSTAGE_QSS)
        self.setLayoutDirection(Qt.RightToLeft)
        self.setAttribute(Qt.WA_StyledBackground, True)
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        side = QFrame()
        side.setObjectName("bsSide")
        side.setFixedWidth(230)
        sv = QVBoxLayout(side)
        sv.setContentsMargins(0, 0, 0, 0)
        sv.setSpacing(0)
        items = [("bsBack", "رجوع", "fa5s.arrow-right", "back"), None,
                 ("", "جديد", "fa5s.file", "new"),
                 ("", "فتح", "fa5s.folder-open", "open"),
                 ("", "حفظ", "fa5s.save", "save"),
                 ("", "حفظ باسم", "fa5s.file-export", "saveas"),
                 None,
                 ("", "تصدير PDF", "fa5s.file-pdf", "pdf"),
                 ("", "طباعة", "fa5s.print", "print"),
                 None,
                 ("", "خروج", "fa5s.sign-out-alt", "exit")]
        for it in items:
            if it is None:
                sep = QFrame()
                sep.setObjectName("bsSep")
                sv.addWidget(sep)
                continue
            oid, text, icon, act = it
            b = QPushButton("  " + text)
            if oid:
                b.setObjectName(oid)
            b.setIcon(ico(icon, "#FFFFFF"))
            b.setIconSize(QSize(20, 20))
            b.setFocusPolicy(Qt.NoFocus)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _=False, a=act: self.action.emit(a))
            sv.addWidget(b)
        sv.addStretch(1)
        root.addWidget(side)

        main = QWidget()
        main.setObjectName("bsMain")
        mv = QVBoxLayout(main)
        mv.setContentsMargins(60, 36, 60, 24)
        t = QLabel("ملف")
        t.setObjectName("bsTitle")
        mv.addWidget(t)
        sub = QLabel("جديد")
        sub.setObjectName("bsSub")
        mv.addWidget(sub)
        row = QHBoxLayout()
        card = QToolButton()
        card.setObjectName("bsCard")
        card.setFocusPolicy(Qt.NoFocus)
        card.setText("مستند فارغ")
        card.setIcon(ico("fa5s.file-alt", "#2B579A"))
        card.setIconSize(QSize(54, 54))
        card.setToolButtonStyle(Qt.ToolButtonTextUnderIcon)
        card.setFixedSize(130, 120)
        card.clicked.connect(lambda: self.action.emit("new"))
        row.addWidget(card)
        row.addStretch(1)
        mv.addLayout(row)
        sub2 = QLabel("الملفات الأخيرة")
        sub2.setObjectName("bsSub")
        mv.addWidget(sub2)
        self.recent = QListWidget()
        self.recent.setFocusPolicy(Qt.NoFocus)
        self.recent.setLayoutDirection(Qt.LeftToRight)
        self.recent.itemClicked.connect(self._chosen)
        mv.addWidget(self.recent, 1)
        self.empty = QLabel("لا توجد ملفات حديثة")
        self.empty.setStyleSheet("color:#8A8A8A;font-size:10pt")
        mv.addWidget(self.empty)
        root.addWidget(main, 1)

    def set_recent(self, paths):
        import os
        self.recent.clear()
        for p in paths:
            it = QListWidgetItem(ico("fa5s.file-word" if p.lower().endswith(".docx") else "fa5s.file-code",
                                     "#2B579A"), "%s\n%s" % (os.path.basename(p), os.path.dirname(p)))
            it.setData(Qt.UserRole, p)
            self.recent.addItem(it)
        self.empty.setVisible(not paths)
        self.recent.setVisible(bool(paths))

    def _chosen(self, item):
        self.recentChosen.emit(item.data(Qt.UserRole))

    def keyPressEvent(self, e):
        if e.key() == Qt.Key_Escape:
            self.action.emit("back")
        else:
            super().keyPressEvent(e)
