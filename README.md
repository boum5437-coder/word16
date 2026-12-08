# Word Pro — معالج نصوص بتصميم Microsoft Word 2016

Python 3.8 + PyQt5 + PyQtWebEngine (Windows 7 64-bit) — عربي RTL / إنجليزي LTR.

## التشغيل
```
py -3.8 -m pip install -r requirements.txt
py -3.8 main.py [file.docx]
```

## الملفات
| الملف | الوظيفة |
|---|---|
| `main.py` | النافذة الرئيسية، شريط العنوان #2B579A مع QAT، شريط الحالة، ربط الأوامر، فتح/حفظ/PDF/طباعة |
| `ribbon.py` | الشريط (Ribbon) بـ QGridLayout + QSS + أيقونات qtawesome، وواجهة ملف (Backstage) |
| `editor_html.py` | محرك المحرر: QWebEngineView + QWebChannel، صفحات A4 منفصلة، مسطرة بالسم، ترقيم الصفحات |
| `file_manager.py` | قراءة/كتابة docx (python-docx) و html (BeautifulSoup)، الملفات الأخيرة |
| `dialogs.py` | نوافذ: جدول، رابط، بحث واستبدال، رموز، تاريخ ووقت، هوامش، حدود، إحصائيات |

## اختصارات
Ctrl+N/O/S/P، Ctrl+Shift+S، Ctrl+F/H، Ctrl+B/I/U، Ctrl+L/E/R/J، Ctrl+K (رابط)،
Ctrl+Enter (فاصل صفحة)، Ctrl+Z/Y، Ctrl+عجلة الفأرة (تكبير)، Esc (خروج من القراءة/الرأس والتذييل).
