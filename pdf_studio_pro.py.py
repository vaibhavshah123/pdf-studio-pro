"""
╔══════════════════════════════════════════════════════════╗
║               PDF Studio Pro  –  v2.0                   ║
║         Developed by Vaibhav Shah                        ║
║  Powered by pypdf · pdfplumber · python-docx             ║
║              · openpyxl · Pillow                         ║
╚══════════════════════════════════════════════════════════╝

Apple-inspired professional offline PDF desktop utility.

FEATURES
────────
Organise : Merge, Split, Extract Pages, Delete Pages,
           Rotate Pages, Reorder Pages
Secure   : Password Protect, Remove Password,
           Restrict Print/Copy
Optimise : Compress / Clean PDF
Convert  : PDF→Word, PDF→Excel, Images→PDF
OCR/Text : Extract Text (OCR layer)
Audit    : Extract Images, Page Count Report

Auto-installs all dependencies on first run.
"""

# ─── Auto-install ─────────────────────────────────────────────────────────────
import importlib, subprocess, sys

_DEPS = {
    "PyQt5":      "PyQt5",
    "pypdf":      "pypdf",
    "pdfplumber": "pdfplumber",
    "docx":       "python-docx",
    "openpyxl":   "openpyxl",
    "pandas":     "pandas",
    "PIL":        "Pillow",
}
for _mod, _pkg in _DEPS.items():
    try:
        importlib.import_module(_mod)
    except ImportError:
        print(f"[PDF Studio Pro]  Installing {_pkg} …")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install",
                                   _pkg, "--break-system-packages"],
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except Exception:
            subprocess.check_call([sys.executable, "-m", "pip", "install", _pkg],
                                  stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

# ─── Standard imports ─────────────────────────────────────────────────────────
import os, re

from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QFileDialog, QListWidget, QListWidgetItem,
    QLineEdit, QProgressBar, QFrame, QScrollArea, QAbstractItemView,
    QMessageBox, QStatusBar, QStackedWidget, QComboBox, QCheckBox,
    QSizePolicy,
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QSize
from PyQt5.QtGui  import QColor, QFont, QPainter, QLinearGradient

from pypdf import PdfReader, PdfWriter
import pdfplumber, openpyxl
from docx import Document
from docx.shared import Pt
from PIL import Image as PILImage


# ══════════════════════════════════════════════════════════════════════════════
#  DESIGN TOKENS  (Apple Human Interface Guidelines palette)
# ══════════════════════════════════════════════════════════════════════════════
BG_APP        = "#F2F2F7"   # iOS systemGroupedBackground
BG_CARD       = "#FFFFFF"
BG_SIDE       = "#1C1C1E"   # iOS systemBackground dark
SIDE_DIM      = "#8E8E93"
SIDE_HOVER    = "#2C2C2E"
SIDE_ACTIVE   = "#3A3A3C"

BLUE          = "#007AFF"   # iOS blue
TEAL          = "#32ADE6"
GREEN         = "#34C759"
ORANGE        = "#FF9500"
RED           = "#FF3B30"
PURPLE        = "#AF52DE"
INDIGO        = "#5856D6"
PINK          = "#FF2D55"

TXT_PRI       = "#1C1C1E"
TXT_SEC       = "#6C6C70"
TXT_TER       = "#AEAEB2"
BORDER        = "#C6C6C8"
HOVER         = "#E5E5EA"
INPUT_BG      = "#F9F9FB"


# ── Global stylesheet ─────────────────────────────────────────────────────────
QSS = f"""
* {{ font-family: 'Segoe UI', 'SF Pro Display', Arial, sans-serif; }}

QMainWindow, QWidget#root_central {{ background: {BG_APP}; }}

/* ── Scrollbars ── */
QScrollArea {{ border: none; background: transparent; }}
QScrollBar:vertical {{
    background: transparent; width: 7px; margin: 0;
}}
QScrollBar::handle:vertical {{
    background: {TXT_TER}; border-radius: 3px; min-height: 28px;
}}
QScrollBar::handle:vertical:hover {{ background: {TXT_SEC}; }}
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{ height: 0; }}
QScrollBar::add-page:vertical,  QScrollBar::sub-page:vertical {{ background: none; }}

/* ── List widget ── */
QListWidget {{
    background: {BG_CARD}; border: 1px solid {BORDER};
    border-radius: 10px; color: {TXT_PRI};
    font-size: 13px; padding: 4px; outline: none;
}}
QListWidget::item {{ padding: 7px 12px; border-radius: 7px; margin: 1px 2px; }}
QListWidget::item:selected {{ background: {BLUE}; color: white; }}
QListWidget::item:hover:!selected {{ background: {HOVER}; }}

/* ── Input ── */
QLineEdit {{
    background: {INPUT_BG}; border: 1.5px solid {BORDER};
    border-radius: 8px; color: {TXT_PRI};
    padding: 8px 12px; font-size: 13px;
    selection-background-color: {BLUE};
}}
QLineEdit:focus {{ border-color: {BLUE}; background: {BG_CARD}; }}
QLineEdit:read-only {{ color: {TXT_SEC}; }}

/* ── ComboBox ── */
QComboBox {{
    background: {BG_CARD}; border: 1.5px solid {BORDER};
    border-radius: 8px; padding: 7px 12px;
    color: {TXT_PRI}; font-size: 13px; min-height: 34px;
}}
QComboBox:focus {{ border-color: {BLUE}; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox QAbstractItemView {{
    background: {BG_CARD}; border: 1px solid {BORDER};
    border-radius: 8px; color: {TXT_PRI};
    selection-background-color: {BLUE}; selection-color: white;
}}

/* ── CheckBox ── */
QCheckBox {{
    color: {TXT_PRI}; font-size: 13px; spacing: 8px;
}}
QCheckBox::indicator {{
    width: 18px; height: 18px; border-radius: 5px;
    border: 1.5px solid {BORDER}; background: {INPUT_BG};
}}
QCheckBox::indicator:checked {{
    background: {BLUE}; border-color: {BLUE};
}}

/* ── Progress bar ── */
QProgressBar {{
    background: {BORDER}; border: none;
    border-radius: 4px; max-height: 8px; font-size: 0px;
}}
QProgressBar::chunk {{
    background: qlineargradient(x1:0,y1:0,x2:1,y2:0,
        stop:0 {BLUE}, stop:1 {TEAL});
    border-radius: 4px;
}}

/* ── Status bar ── */
QStatusBar {{
    background: {BG_CARD}; color: {TXT_SEC};
    font-size: 12px; border-top: 1px solid {BORDER};
    padding: 2px 14px;
}}
"""


# ══════════════════════════════════════════════════════════════════════════════
#  UI COMPONENT HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def _darken(hex_col: str, by: int = 28) -> str:
    c = QColor(hex_col)
    return QColor(max(0, c.red()-by), max(0, c.green()-by), max(0, c.blue()-by)).name()


def solid_btn(text: str, color: str = BLUE, size: str = "md", icon: str = "") -> QPushButton:
    """Filled pill button — Apple CTA style."""
    label = f"{icon}  {text}" if icon else text
    btn   = QPushButton(label)
    h     = {"sm": 32, "md": 38, "lg": 46}[size]
    fs    = {"sm": 12, "md": 13, "lg": 15}[size]
    r     = h // 2
    dk    = _darken(color)
    btn.setMinimumHeight(h)
    btn.setCursor(Qt.PointingHandCursor)
    btn.setStyleSheet(f"""
        QPushButton {{
            background: {color}; color: white; border: none;
            border-radius: {r}px; padding: 0 22px;
            font-size: {fs}px; font-weight: 600;
        }}
        QPushButton:hover   {{ background: {dk}; }}
        QPushButton:pressed {{ background: {dk}; padding-top: 2px; }}
        QPushButton:disabled {{ background: {BORDER}; color: {TXT_TER}; }}
    """)
    return btn


def outline_btn(text: str, color: str = BLUE, icon: str = "") -> QPushButton:
    """Ghost/outline button — secondary action."""
    label = f"{icon}  {text}" if icon else text
    btn   = QPushButton(label)
    btn.setMinimumHeight(34)
    btn.setCursor(Qt.PointingHandCursor)
    btn.setStyleSheet(f"""
        QPushButton {{
            background: transparent; color: {color};
            border: 1.5px solid {color}; border-radius: 17px;
            padding: 0 14px; font-size: 12px; font-weight: 600;
        }}
        QPushButton:hover   {{ background: {color}1A; }}
        QPushButton:pressed {{ background: {color}33; }}
        QPushButton:disabled {{ border-color: {BORDER}; color: {TXT_TER}; }}
    """)
    return btn


# ── Typography helpers ────────────────────────────────────────────────────────

def h1(text: str) -> QLabel:
    l = QLabel(text)
    l.setStyleSheet(f"color:{TXT_PRI}; font-size:22px; font-weight:700; letter-spacing:-0.4px;")
    return l


def caption(text: str) -> QLabel:
    l = QLabel(text)
    l.setStyleSheet(f"color:{TXT_SEC}; font-size:13px;")
    l.setWordWrap(True)
    return l


def overline(text: str) -> QLabel:
    l = QLabel(text)
    l.setStyleSheet(f"color:{TXT_SEC}; font-size:11px; font-weight:700;"
                    f" letter-spacing:0.8px; text-transform:uppercase;"
                    f" padding:8px 0 2px 0;")
    return l


def chip(text: str, color: str = BLUE) -> QLabel:
    l = QLabel(f"  {text}  ")
    l.setAlignment(Qt.AlignCenter)
    l.setStyleSheet(f"background:{color}18; color:{color}; border-radius:10px;"
                    f" padding:3px 8px; font-size:11px; font-weight:700;")
    return l


def rule() -> QFrame:
    f = QFrame()
    f.setFrameShape(QFrame.HLine)
    f.setStyleSheet(f"background:{BORDER}; max-height:1px; border:none; margin: 4px 0;")
    return f


# ── FilePicker ────────────────────────────────────────────────────────────────

class FilePicker(QWidget):
    def __init__(self, ph="No file selected", parent=None):
        super().__init__(parent)
        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        self.edit = QLineEdit()
        self.edit.setPlaceholderText(ph)
        self.edit.setReadOnly(True)
        self.btn  = outline_btn("Browse", BLUE, "📂")
        self.btn.setFixedWidth(106)
        row.addWidget(self.edit)
        row.addWidget(self.btn)

    def path(self)       -> str: return self.edit.text()
    def set_path(self, p: str):  self.edit.setText(p)


# ══════════════════════════════════════════════════════════════════════════════
#  PAGE-RANGE PARSER
# ══════════════════════════════════════════════════════════════════════════════

def parse_ranges(text: str, max_pg: int) -> list:
    groups = []
    for part in [p.strip() for p in text.split(",") if p.strip()]:
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        s = re.fullmatch(r"(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a < 1 or b > max_pg or a > b:
                raise ValueError(f"Range '{part}' out of bounds (1–{max_pg}).")
            groups.append(list(range(a - 1, b)))
        elif s:
            p = int(s.group(1))
            if p < 1 or p > max_pg:
                raise ValueError(f"Page {p} out of bounds (1–{max_pg}).")
            groups.append([p - 1])
        else:
            raise ValueError(f"Cannot parse '{part}'. Use: 1, 3-5, 8-10")
    if not groups:
        raise ValueError("No pages specified.")
    return groups


# ══════════════════════════════════════════════════════════════════════════════
#  WORKER THREADS  (keep UI responsive)
# ══════════════════════════════════════════════════════════════════════════════

class W(QThread):
    progress = pyqtSignal(int)
    finished = pyqtSignal(bool, str)


class MergeW(W):
    def __init__(self, paths, out): super().__init__(); self.paths=paths; self.out=out
    def run(self):
        try:
            wr=PdfWriter(); tot=sum(len(PdfReader(p).pages) for p in self.paths); done=0
            for p in self.paths:
                for pg in PdfReader(p).pages:
                    wr.add_page(pg); done+=1; self.progress.emit(int(done/tot*100))
            with open(self.out,"wb") as f: wr.write(f)
            self.finished.emit(True,f"Merged PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class SplitW(W):
    def __init__(self, path, groups, out_dir): super().__init__(); self.path=path; self.groups=groups; self.out_dir=out_dir
    def run(self):
        try:
            r=PdfReader(self.path); base=os.path.splitext(os.path.basename(self.path))[0]
            for i,pages in enumerate(self.groups,1):
                wr=PdfWriter()
                for pg in pages: wr.add_page(r.pages[pg])
                lbl=f"p{pages[0]+1}" if len(pages)==1 else f"p{pages[0]+1}-{pages[-1]+1}"
                with open(os.path.join(self.out_dir,f"{base}_part{i}_{lbl}.pdf"),"wb") as f: wr.write(f)
                self.progress.emit(int(i/len(self.groups)*100))
            self.finished.emit(True,f"Created {len(self.groups)} PDF(s) in:\n{self.out_dir}")
        except Exception as e: self.finished.emit(False,str(e))


class ExtractW(W):
    def __init__(self, path, groups, out): super().__init__(); self.path=path; self.groups=groups; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter()
            pages=[pg for g in self.groups for pg in g]
            for i,pg in enumerate(pages): wr.add_page(r.pages[pg]); self.progress.emit(int((i+1)/len(pages)*100))
            with open(self.out,"wb") as f: wr.write(f)
            self.finished.emit(True,f"Extracted PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class DeleteW(W):
    def __init__(self, path, del_set, out): super().__init__(); self.path=path; self.del_set=del_set; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter(); n=len(r.pages); kept=0
            for i in range(n):
                if i not in self.del_set: wr.add_page(r.pages[i]); kept+=1
                self.progress.emit(int((i+1)/n*100))
            with open(self.out,"wb") as f: wr.write(f)
            self.finished.emit(True,f"Saved with {kept} pages:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class RotateW(W):
    def __init__(self, path, rot_set, angle, out): super().__init__(); self.path=path; self.rot_set=rot_set; self.angle=angle; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter(); n=len(r.pages)
            for i,pg in enumerate(r.pages):
                if i in self.rot_set: pg.rotate(self.angle)
                wr.add_page(pg); self.progress.emit(int((i+1)/n*100))
            with open(self.out,"wb") as f: wr.write(f)
            self.finished.emit(True,f"Rotated PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class ReorderW(W):
    def __init__(self, path, order, out): super().__init__(); self.path=path; self.order=order; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter(); n=len(self.order)
            for i,pg_idx in enumerate(self.order):
                wr.add_page(r.pages[pg_idx]); self.progress.emit(int((i+1)/n*100))
            with open(self.out,"wb") as f: wr.write(f)
            self.finished.emit(True,f"Reordered PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class PwProtectW(W):
    def __init__(self, path, upw, opw, out): super().__init__(); self.path=path; self.upw=upw; self.opw=opw; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter()
            for pg in r.pages: wr.add_page(pg)
            wr.encrypt(self.upw, self.opw); self.progress.emit(80)
            with open(self.out,"wb") as f: wr.write(f); self.progress.emit(100)
            self.finished.emit(True,f"Password-protected PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class RemovePwW(W):
    def __init__(self, path, pw, out): super().__init__(); self.path=path; self.pw=pw; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path)
            if r.is_encrypted: r.decrypt(self.pw)
            wr=PdfWriter()
            for pg in r.pages: wr.add_page(pg)
            self.progress.emit(80)
            with open(self.out,"wb") as f: wr.write(f); self.progress.emit(100)
            self.finished.emit(True,f"Unlocked PDF saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class RestrictW(W):
    """Restrict print and/or copy via owner-password encryption."""
    def __init__(self, path, restrict_print, restrict_copy, out):
        super().__init__()
        self.path=path; self.restrict_print=restrict_print
        self.restrict_copy=restrict_copy; self.out=out
    def run(self):
        try:
            from pypdf import PdfReader, PdfWriter
            from pypdf.generic import NameObject, NumberObject
            r=PdfReader(self.path); wr=PdfWriter()
            for pg in r.pages: wr.add_page(pg)
            # Build permission flags (PDF spec)
            # Bit 3=print, Bit 5=copy; clear bits = restrict
            perm = -3904   # all allowed base
            if self.restrict_print: perm &= ~4    # clear bit 3
            if self.restrict_copy:  perm &= ~16   # clear bit 5
            wr.encrypt(user_password="", owner_password="OwnerPDFStudio",
                       permissions_flag=perm)
            self.progress.emit(80)
            with open(self.out,"wb") as f: wr.write(f); self.progress.emit(100)
            restrictions=[]
            if self.restrict_print: restrictions.append("printing")
            if self.restrict_copy:  restrictions.append("copying")
            msg = "Restricted: " + " & ".join(restrictions) if restrictions else "No restrictions applied."
            self.finished.emit(True,f"{msg}\nSaved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class CompressW(W):
    def __init__(self, path, out): super().__init__(); self.path=path; self.out=out
    def run(self):
        try:
            r=PdfReader(self.path); wr=PdfWriter(); n=len(r.pages)
            for i,pg in enumerate(r.pages):
                pg.compress_content_streams(); wr.add_page(pg)
                self.progress.emit(int((i+1)/n*100))
            with open(self.out,"wb") as f: wr.write(f)
            orig=os.path.getsize(self.path); comp=os.path.getsize(self.out)
            pct=int(max(0,orig-comp)/orig*100) if orig>0 else 0
            self.finished.emit(True,
                f"Compressed PDF saved:\n{self.out}\n\n"
                f"Before: {orig//1024} KB   →   After: {comp//1024} KB   ({pct}% smaller)")
        except Exception as e: self.finished.emit(False,str(e))


class ToWordW(W):
    def __init__(self, path, out): super().__init__(); self.path=path; self.out=out
    def run(self):
        try:
            doc=Document(); doc.add_heading("PDF Studio Pro – Converted Document",0)
            with pdfplumber.open(self.path) as pdf:
                n=len(pdf.pages)
                for i,pg in enumerate(pdf.pages):
                    doc.add_heading(f"Page {i+1}",level=2)
                    for line in (pg.extract_text() or "").split("\n"):
                        p=doc.add_paragraph(line); p.style.font.size=Pt(10)
                    doc.add_page_break(); self.progress.emit(int((i+1)/n*100))
            doc.save(self.out)
            self.finished.emit(True,f"Word document saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class ToExcelW(W):
    def __init__(self, path, out): super().__init__(); self.path=path; self.out=out
    def run(self):
        try:
            wb=openpyxl.Workbook(); wb.remove(wb.active); found=False
            with pdfplumber.open(self.path) as pdf:
                n=len(pdf.pages)
                for i,pg in enumerate(pdf.pages):
                    for j,tbl in enumerate(pg.extract_tables() or []):
                        found=True; ws=wb.create_sheet(f"P{i+1}_T{j+1}"[:31])
                        for row in tbl: ws.append([c or "" for c in row])
                    self.progress.emit(int((i+1)/n*100))
            if not found:
                ws=wb.create_sheet("Text Content")
                with pdfplumber.open(self.path) as pdf:
                    for i,pg in enumerate(pdf.pages):
                        ws.append([f"--- Page {i+1} ---"])
                        for line in (pg.extract_text() or "").split("\n"): ws.append([line])
                        ws.append([""])
            wb.save(self.out)
            self.finished.emit(True,f"Excel workbook saved:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class ImagesToPdfW(W):
    def __init__(self, paths, out): super().__init__(); self.paths=paths; self.out=out
    def run(self):
        try:
            imgs=[]
            for i,p in enumerate(self.paths):
                imgs.append(PILImage.open(p).convert("RGB"))
                self.progress.emit(int((i+1)/len(self.paths)*50))
            imgs[0].save(self.out,save_all=True,append_images=imgs[1:])
            self.progress.emit(100)
            self.finished.emit(True,f"PDF created from {len(imgs)} image(s):\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class ExtractTextW(W):
    def __init__(self, path, out): super().__init__(); self.path=path; self.out=out
    def run(self):
        try:
            lines=[]
            with pdfplumber.open(self.path) as pdf:
                n=len(pdf.pages)
                for i,pg in enumerate(pdf.pages):
                    lines.append(f"{'='*52}\nPage {i+1}\n{'='*52}")
                    lines.append(pg.extract_text() or "(no extractable text on this page)")
                    self.progress.emit(int((i+1)/n*100))
            with open(self.out,"w",encoding="utf-8") as f: f.write("\n\n".join(lines))
            self.finished.emit(True,f"Text extracted to:\n{self.out}")
        except Exception as e: self.finished.emit(False,str(e))


class ExtractImgW(W):
    def __init__(self, path, out_dir): super().__init__(); self.path=path; self.out_dir=out_dir
    def run(self):
        try:
            r=PdfReader(self.path); count=0; n=len(r.pages)
            for i,pg in enumerate(r.pages):
                for img in pg.images:
                    with open(os.path.join(self.out_dir,f"img_p{i+1}_{count+1}.png"),"wb") as f:
                        f.write(img.data)
                    count+=1
                self.progress.emit(int((i+1)/n*100))
            self.finished.emit(True,f"Extracted {count} image(s) to:\n{self.out_dir}")
        except Exception as e: self.finished.emit(False,str(e))


class PageCountW(W):
    def __init__(self, paths): super().__init__(); self.paths=paths
    def run(self):
        try:
            lines=["PDF Page Count Report","="*44,""]; total=0
            for i,p in enumerate(self.paths):
                n=len(PdfReader(p).pages); total+=n
                lines.append(f"  {os.path.basename(p)}   →   {n} pages")
                self.progress.emit(int((i+1)/len(self.paths)*100))
            lines+=["","─"*44,f"  Total files : {len(self.paths)}",
                    f"  Total pages : {total}"]
            self.finished.emit(True,"\n".join(lines))
        except Exception as e: self.finished.emit(False,str(e))


# ══════════════════════════════════════════════════════════════════════════════
#  BASE PANEL
# ══════════════════════════════════════════════════════════════════════════════

class Panel(QWidget):
    def __init__(self, sb: QStatusBar):
        super().__init__()
        self._sb = sb
        self._w  = None   # current worker ref
        self.setStyleSheet(f"background:{BG_APP};")

    # ── helpers ──────────────────────────────────────────────────────────────
    def _msg(self, t):  self._sb.showMessage(t)
    def _pdf(self):
        p,_ = QFileDialog.getOpenFileName(self,"Select PDF",
                   os.path.expanduser("~"),"PDF Files (*.pdf)"); return p
    def _folder(self):
        return QFileDialog.getExistingDirectory(self,"Select Folder",
                   os.path.expanduser("~"))
    def _save(self, title, default, filt):
        p,_ = QFileDialog.getSaveFileName(self, title, default, filt); return p

    def _go(self, worker, prog, btn):
        self._w = worker
        prog.setValue(0); btn.setEnabled(False)
        worker.progress.connect(prog.setValue)
        worker.finished.connect(lambda ok, msg: self._done(ok, msg, btn, prog))
        worker.start()

    def _done(self, ok, msg, btn, prog):
        btn.setEnabled(True); prog.setValue(100 if ok else 0)
        (QMessageBox.information if ok else QMessageBox.critical)(
            self, "✅  Done" if ok else "❌  Error", msg)
        self._msg("Ready.")

    # ── layout factories ─────────────────────────────────────────────────────
    def _body(self):
        """Returns (inner_widget, layout) — call _scrolled(inner_widget) to wrap."""
        inner = QWidget(); inner.setStyleSheet(f"background:{BG_APP};")
        lay   = QVBoxLayout(inner)
        lay.setSpacing(10); lay.setContentsMargins(30, 26, 30, 30)
        return inner, lay

    def _scrolled(self, w: QWidget) -> QScrollArea:
        sa = QScrollArea(); sa.setWidgetResizable(True); sa.setWidget(w)
        sa.setStyleSheet("border:none; background:transparent;"); return sa

    def _wrap(self, inner: QWidget):
        """Set self's layout to a single scrolled inner widget."""
        root = QVBoxLayout(self); root.setContentsMargins(0,0,0,0)
        root.addWidget(self._scrolled(inner))

    def _progress_block(self, lay):
        lay.addWidget(overline("Progress"))
        prog = QProgressBar(); lay.addWidget(prog); return prog


# ══════════════════════════════════════════════════════════════════════════════
#  PANELS
# ══════════════════════════════════════════════════════════════════════════════

# ── 1. Merge ─────────────────────────────────────────────────────────────────
class MergePanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Merge PDFs"))
        lay.addWidget(caption("Combine multiple PDF files into one. Drag rows to change order."))
        lay.addWidget(rule())
        lay.addWidget(overline("PDF Files"))
        self.lst = QListWidget(); self.lst.setMinimumHeight(170)
        self.lst.setDragDropMode(QAbstractItemView.InternalMove)
        self.lst.setSelectionMode(QAbstractItemView.ExtendedSelection)
        lay.addWidget(self.lst)
        row = QHBoxLayout(); row.setSpacing(8)
        b_add=outline_btn("Add PDFs",BLUE,"＋"); b_rem=outline_btn("Remove",RED,"−")
        b_up =outline_btn("↑ Up",ORANGE);       b_dn =outline_btn("↓ Down",ORANGE)
        for b in [b_add,b_rem,b_up,b_dn]: row.addWidget(b)
        lay.addLayout(row)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Merge PDFs", BLUE, "lg", "🔗")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner)
        b_add.clicked.connect(self._add)
        b_rem.clicked.connect(lambda: [self.lst.takeItem(self.lst.row(i)) for i in self.lst.selectedItems()])
        b_up.clicked.connect(self._up); b_dn.clicked.connect(self._dn)
        self.btn.clicked.connect(self._run)

    def _add(self):
        fs,_ = QFileDialog.getOpenFileNames(self,"Add PDFs",os.path.expanduser("~"),"PDF Files (*.pdf)")
        for f in fs: self.lst.addItem(QListWidgetItem(f))
    def _up(self):
        r = self.lst.currentRow()
        if r > 0: i=self.lst.takeItem(r); self.lst.insertItem(r-1,i); self.lst.setCurrentRow(r-1)
    def _dn(self):
        r = self.lst.currentRow()
        if r < self.lst.count()-1: i=self.lst.takeItem(r); self.lst.insertItem(r+1,i); self.lst.setCurrentRow(r+1)
    def _run(self):
        paths = [self.lst.item(i).text() for i in range(self.lst.count())]
        if len(paths) < 2: QMessageBox.warning(self,"","Add at least 2 PDFs."); return
        out = self._save("Save Merged PDF",os.path.join(os.path.expanduser("~"),"merged.pdf"),"PDF Files (*.pdf)")
        if out: self._go(MergeW(paths,out),self.prog,self.btn)


# ── 2. Split ─────────────────────────────────────────────────────────────────
class SplitPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Split PDF"))
        lay.addWidget(caption("Divide a PDF into separate files by page ranges.\n"
                               "Example:  1, 3-5, 8-10  →  creates 3 PDFs"))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp = FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.pg_chip = chip("No file loaded", ORANGE); lay.addWidget(self.pg_chip)
        lay.addWidget(overline("Page Ranges  (comma-separated)"))
        self.rng = QLineEdit(); self.rng.setPlaceholderText("e.g.  1, 3-5, 8-10"); lay.addWidget(self.rng)
        lay.addWidget(overline("Output Folder"))
        self.out_fp = FilePicker("Select output folder…")
        self.out_fp.btn.clicked.connect(lambda: self.out_fp.set_path(self._folder()))
        lay.addWidget(self.out_fp)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Split PDF", TEAL, "lg", "✂️")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p = self._pdf()
        if p:
            self.fp.set_path(p)
            self.pg_chip.setText(f"  {len(PdfReader(p).pages)} pages  ")
            self.out_fp.set_path(os.path.dirname(p))
    def _run(self):
        p=self.fp.path(); rng=self.rng.text().strip(); od=self.out_fp.path()
        if not p:   QMessageBox.warning(self,"","Select a PDF."); return
        if not rng: QMessageBox.warning(self,"","Enter page ranges."); return
        if not od:  QMessageBox.warning(self,"","Select output folder."); return
        try: groups=parse_ranges(rng,len(PdfReader(p).pages))
        except ValueError as e: QMessageBox.critical(self,"",str(e)); return
        self._go(SplitW(p,groups,od),self.prog,self.btn)


# ── 3. Extract Pages ─────────────────────────────────────────────────────────
class ExtractPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Extract Pages"))
        lay.addWidget(caption("Pull specific pages into one new PDF.\n"
                               "Example:  1, 3-5, 8-10  →  one PDF with pages 1,3,4,5,8,9,10"))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp = FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.pg_chip = chip("No file loaded", ORANGE); lay.addWidget(self.pg_chip)
        lay.addWidget(overline("Pages to Extract"))
        self.rng = QLineEdit(); self.rng.setPlaceholderText("e.g.  1, 3-5, 8-10"); lay.addWidget(self.rng)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Extract Pages", PURPLE, "lg", "📋")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p); self.pg_chip.setText(f"  {len(PdfReader(p).pages)} pages  ")
    def _run(self):
        p=self.fp.path(); rng=self.rng.text().strip()
        if not p:   QMessageBox.warning(self,"","Select a PDF."); return
        if not rng: QMessageBox.warning(self,"","Enter pages."); return
        try: groups=parse_ranges(rng,len(PdfReader(p).pages))
        except ValueError as e: QMessageBox.critical(self,"",str(e)); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Extracted PDF",os.path.join(os.path.dirname(p),f"{base}_extracted.pdf"),"PDF Files (*.pdf)")
        if out: self._go(ExtractW(p,groups,out),self.prog,self.btn)


# ── 4. Delete Pages ───────────────────────────────────────────────────────────
class DeletePanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Delete Pages"))
        lay.addWidget(caption("Remove specific pages from a PDF.\n"
                               "Example:  2, 4-6  →  deletes pages 2, 4, 5, 6"))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp = FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.pg_chip = chip("No file loaded", ORANGE); lay.addWidget(self.pg_chip)
        lay.addWidget(overline("Pages to Delete"))
        self.rng = QLineEdit(); self.rng.setPlaceholderText("e.g.  2, 4-6"); lay.addWidget(self.rng)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Delete Pages", RED, "lg", "🗑")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p); self.pg_chip.setText(f"  {len(PdfReader(p).pages)} pages  ")
    def _run(self):
        p=self.fp.path(); rng=self.rng.text().strip()
        if not p:   QMessageBox.warning(self,"","Select a PDF."); return
        if not rng: QMessageBox.warning(self,"","Enter pages to delete."); return
        try:
            groups=parse_ranges(rng,len(PdfReader(p).pages))
            del_set=set(pg for g in groups for pg in g)
        except ValueError as e: QMessageBox.critical(self,"",str(e)); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save PDF",os.path.join(os.path.dirname(p),f"{base}_deleted.pdf"),"PDF Files (*.pdf)")
        if out: self._go(DeleteW(p,del_set,out),self.prog,self.btn)


# ── 5. Rotate Pages ───────────────────────────────────────────────────────────
class RotatePanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Rotate Pages"))
        lay.addWidget(caption("Rotate specific pages or all pages by 90°, 180° or 270°.\n"
                               "Leave range blank to rotate all pages."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp = FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.pg_chip = chip("No file loaded", ORANGE); lay.addWidget(self.pg_chip)
        lay.addWidget(overline("Pages to Rotate  (blank = all)"))
        self.rng = QLineEdit(); self.rng.setPlaceholderText("e.g.  1, 3-5  or leave blank for all")
        lay.addWidget(self.rng)
        lay.addWidget(overline("Rotation Angle"))
        self.angle = QComboBox()
        self.angle.addItems(["90° Clockwise","180°","270°  (90° Counter-clockwise)"])
        lay.addWidget(self.angle)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Rotate Pages", ORANGE, "lg", "🔄")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p); self.pg_chip.setText(f"  {len(PdfReader(p).pages)} pages  ")
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        angle=[90,180,270][self.angle.currentIndex()]
        n=len(PdfReader(p).pages); rng=self.rng.text().strip()
        if rng:
            try: rot_set=set(pg for g in parse_ranges(rng,n) for pg in g)
            except ValueError as e: QMessageBox.critical(self,"",str(e)); return
        else: rot_set=set(range(n))
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save PDF",os.path.join(os.path.dirname(p),f"{base}_rotated.pdf"),"PDF Files (*.pdf)")
        if out: self._go(RotateW(p,rot_set,angle,out),self.prog,self.btn)


# ── 6. Reorder Pages ──────────────────────────────────────────────────────────
class ReorderPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        self._n = 0
        inner, lay = self._body()
        lay.addWidget(h1("Reorder Pages"))
        lay.addWidget(caption("Drag pages in the list to rearrange them, then save the reordered PDF."))
        lay.addWidget(rule())

        lay.addWidget(overline("Source PDF"))
        self.fp = FilePicker(); self.fp.btn.clicked.connect(self._browse)
        lay.addWidget(self.fp)
        self.pg_chip = chip("Load a PDF to see pages", ORANGE)
        lay.addWidget(self.pg_chip)

        lay.addWidget(overline("Page Order  (drag to reorder)"))
        self.lst = QListWidget(); self.lst.setMinimumHeight(200)
        self.lst.setDragDropMode(QAbstractItemView.InternalMove)
        lay.addWidget(self.lst)

        row = QHBoxLayout(); row.setSpacing(8)
        b_up = outline_btn("↑ Up", ORANGE); b_dn = outline_btn("↓ Down", ORANGE)
        b_rst= outline_btn("Reset Order", INDIGO)
        row.addWidget(b_up); row.addWidget(b_dn); row.addWidget(b_rst); row.addStretch()
        lay.addLayout(row)

        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Save Reordered PDF", INDIGO, "lg", "🔀")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner)

        b_up.clicked.connect(self._up); b_dn.clicked.connect(self._dn)
        b_rst.clicked.connect(self._reset); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if not p: return
        self.fp.set_path(p)
        r=PdfReader(p); self._n=len(r.pages)
        self.pg_chip.setText(f"  {self._n} pages  ")
        self.lst.clear()
        for i in range(self._n):
            self.lst.addItem(QListWidgetItem(f"Page {i+1}"))

    def _up(self):
        r=self.lst.currentRow()
        if r>0: i=self.lst.takeItem(r); self.lst.insertItem(r-1,i); self.lst.setCurrentRow(r-1)
    def _dn(self):
        r=self.lst.currentRow()
        if r<self.lst.count()-1: i=self.lst.takeItem(r); self.lst.insertItem(r+1,i); self.lst.setCurrentRow(r+1)
    def _reset(self):
        self.lst.clear()
        for i in range(self._n): self.lst.addItem(QListWidgetItem(f"Page {i+1}"))

    def _run(self):
        p=self.fp.path()
        if not p:             QMessageBox.warning(self,"","Load a PDF first."); return
        if self.lst.count()==0: QMessageBox.warning(self,"","No pages listed."); return
        # Parse "Page N" labels back to 0-based indices
        order=[]
        for i in range(self.lst.count()):
            txt=self.lst.item(i).text()
            m=re.search(r"(\d+)",txt)
            if m: order.append(int(m.group(1))-1)
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Reordered PDF",os.path.join(os.path.dirname(p),f"{base}_reordered.pdf"),"PDF Files (*.pdf)")
        if out: self._go(ReorderW(p,order,out),self.prog,self.btn)


# ── 7. Password Protect ───────────────────────────────────────────────────────
class PasswordPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Password Protect"))
        lay.addWidget(caption("Encrypt a PDF with a user password (required to open) and an "
                               "optional owner password (required to edit or print)."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        lay.addWidget(overline("User Password  (required to open)"))
        self.upw=QLineEdit(); self.upw.setEchoMode(QLineEdit.Password)
        self.upw.setPlaceholderText("Enter user password"); lay.addWidget(self.upw)
        lay.addWidget(overline("Owner Password  (optional — to restrict editing)"))
        self.opw=QLineEdit(); self.opw.setEchoMode(QLineEdit.Password)
        self.opw.setPlaceholderText("Leave blank to use same as user password")
        lay.addWidget(self.opw)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Encrypt PDF", RED, "lg", "🔒")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p)
    def _run(self):
        p=self.fp.path(); upw=self.upw.text(); opw=self.opw.text() or upw
        if not p:   QMessageBox.warning(self,"","Select a PDF."); return
        if not upw: QMessageBox.warning(self,"","Enter a user password."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Protected PDF",os.path.join(os.path.dirname(p),f"{base}_protected.pdf"),"PDF Files (*.pdf)")
        if out: self._go(PwProtectW(p,upw,opw,out),self.prog,self.btn)


# ── 8. Remove Password ────────────────────────────────────────────────────────
class RemovePwPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Remove Password"))
        lay.addWidget(caption("Unlock a password-protected PDF. You must provide the existing password."))
        lay.addWidget(rule())
        lay.addWidget(overline("Encrypted PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        lay.addWidget(overline("Existing Password"))
        self.pw=QLineEdit(); self.pw.setEchoMode(QLineEdit.Password)
        self.pw.setPlaceholderText("Enter current PDF password"); lay.addWidget(self.pw)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Remove Password", GREEN, "lg", "🔓")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p)
    def _run(self):
        p=self.fp.path(); pw=self.pw.text()
        if not p:  QMessageBox.warning(self,"","Select a PDF."); return
        if not pw: QMessageBox.warning(self,"","Enter the password."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Unlocked PDF",os.path.join(os.path.dirname(p),f"{base}_unlocked.pdf"),"PDF Files (*.pdf)")
        if out: self._go(RemovePwW(p,pw,out),self.prog,self.btn)


# ── 9. Restrict Print / Copy ─────────────────────────────────────────────────
class RestrictPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Restrict Print / Copy"))
        lay.addWidget(caption("Apply document restrictions using PDF permissions flags.\n"
                               "The PDF will open without a password but printing/copying will be disabled."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)

        lay.addWidget(overline("Restrictions to Apply"))
        self.chk_print = QCheckBox("  🖨   Restrict Printing")
        self.chk_copy  = QCheckBox("  📋   Restrict Copying / Selecting Text")
        self.chk_print.setChecked(True); self.chk_copy.setChecked(True)
        lay.addWidget(self.chk_print); lay.addWidget(self.chk_copy)

        info = caption("ℹ️  Restrictions are enforced by a hidden owner password. "
                       "The file opens normally for users but the restricted actions will be "
                       "disabled in compliant PDF readers (Adobe Acrobat, etc.).")
        info.setStyleSheet(f"color:{TXT_TER}; font-size:12px; font-style:italic;")
        lay.addWidget(info)

        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Apply Restrictions", INDIGO, "lg", "🛡")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p)
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        if not self.chk_print.isChecked() and not self.chk_copy.isChecked():
            QMessageBox.warning(self,"","Select at least one restriction."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Restricted PDF",os.path.join(os.path.dirname(p),f"{base}_restricted.pdf"),"PDF Files (*.pdf)")
        if out: self._go(RestrictW(p,self.chk_print.isChecked(),self.chk_copy.isChecked(),out),self.prog,self.btn)


# ── 10. Compress ─────────────────────────────────────────────────────────────
class CompressPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Compress / Clean PDF"))
        lay.addWidget(caption("Reduces file size by compressing content streams. "
                               "Ideal before sending by email or uploading online."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.info_chip=chip("No file loaded", BLUE); lay.addWidget(self.info_chip)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Compress PDF", GREEN, "lg", "⚡")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p:
            self.fp.set_path(p)
            sz=os.path.getsize(p)
            self.info_chip.setText(f"  {len(PdfReader(p).pages)} pages  •  {sz//1024} KB  ")
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Compressed PDF",os.path.join(os.path.dirname(p),f"{base}_compressed.pdf"),"PDF Files (*.pdf)")
        if out: self._go(CompressW(p,out),self.prog,self.btn)


# ── 11. PDF → Word ───────────────────────────────────────────────────────────
class ToWordPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("PDF  →  Word"))
        lay.addWidget(caption("Extracts text from each page into a Microsoft Word (.docx) document. "
                               "Works best with text-based (not scanned) PDFs."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Convert to Word", "#1A6BE0", "lg", "📝")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p)
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Word Document",os.path.join(os.path.dirname(p),f"{base}.docx"),"Word Documents (*.docx)")
        if out: self._go(ToWordW(p,out),self.prog,self.btn)


# ── 12. PDF → Excel ──────────────────────────────────────────────────────────
class ToExcelPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("PDF  →  Excel"))
        lay.addWidget(caption("Detects tables and exports each to a separate Excel worksheet. "
                               "Falls back to raw text export when no tables are found."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Convert to Excel", GREEN, "lg", "📊")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p)
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Excel Workbook",os.path.join(os.path.dirname(p),f"{base}.xlsx"),"Excel Workbooks (*.xlsx)")
        if out: self._go(ToExcelW(p,out),self.prog,self.btn)


# ── 13. Images → PDF ─────────────────────────────────────────────────────────
class ImagesToPdfPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Images  →  PDF"))
        lay.addWidget(caption("Combine JPG, PNG, BMP or TIFF images into a single PDF. "
                               "Each image becomes one page. Drag to reorder."))
        lay.addWidget(rule())
        lay.addWidget(overline("Image Files"))
        self.lst=QListWidget(); self.lst.setMinimumHeight(170)
        self.lst.setDragDropMode(QAbstractItemView.InternalMove)
        lay.addWidget(self.lst)
        row=QHBoxLayout(); row.setSpacing(8)
        b_add=outline_btn("Add Images",BLUE,"＋"); b_rem=outline_btn("Remove",RED,"−")
        row.addWidget(b_add); row.addWidget(b_rem); row.addStretch()
        lay.addLayout(row)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Create PDF", PURPLE, "lg", "🖼")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner)
        b_add.clicked.connect(self._add)
        b_rem.clicked.connect(lambda: [self.lst.takeItem(self.lst.row(i)) for i in self.lst.selectedItems()])
        self.btn.clicked.connect(self._run)

    def _add(self):
        fs,_=QFileDialog.getOpenFileNames(self,"Select Images",os.path.expanduser("~"),
            "Images (*.jpg *.jpeg *.png *.bmp *.tiff *.tif *.webp)")
        for f in fs: self.lst.addItem(QListWidgetItem(f))
    def _run(self):
        paths=[self.lst.item(i).text() for i in range(self.lst.count())]
        if not paths: QMessageBox.warning(self,"","Add at least one image."); return
        out=self._save("Save PDF",os.path.join(os.path.expanduser("~"),"images.pdf"),"PDF Files (*.pdf)")
        if out: self._go(ImagesToPdfW(paths,out),self.prog,self.btn)


# ── 14. OCR / Extract Text ────────────────────────────────────────────────────
class OCRPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("OCR  /  Extract Text"))
        lay.addWidget(caption("Extracts all readable text from a text-based PDF page-by-page "
                               "and saves it as a plain .txt file.\n\n"
                               "Note: For scanned image-only PDFs, install Tesseract OCR engine "
                               "separately for full OCR support."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        self.pg_chip=chip("No file loaded", ORANGE); lay.addWidget(self.pg_chip)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Extract Text", TEAL, "lg", "🔍")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p); self.pg_chip.setText(f"  {len(PdfReader(p).pages)} pages  ")
    def _run(self):
        p=self.fp.path()
        if not p: QMessageBox.warning(self,"","Select a PDF."); return
        base=os.path.splitext(os.path.basename(p))[0]
        out=self._save("Save Text File",os.path.join(os.path.dirname(p),f"{base}_text.txt"),"Text Files (*.txt)")
        if out: self._go(ExtractTextW(p,out),self.prog,self.btn)


# ── 15. Extract Images ────────────────────────────────────────────────────────
class ExtractImgPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Extract Images"))
        lay.addWidget(caption("Extracts all embedded images from a PDF and saves them as "
                               "individual PNG files in your chosen folder."))
        lay.addWidget(rule())
        lay.addWidget(overline("Source PDF"))
        self.fp=FilePicker(); self.fp.btn.clicked.connect(self._browse); lay.addWidget(self.fp)
        lay.addWidget(overline("Output Folder"))
        self.out_fp=FilePicker("Select output folder…")
        self.out_fp.btn.clicked.connect(lambda: self.out_fp.set_path(self._folder()))
        lay.addWidget(self.out_fp)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Extract Images", ORANGE, "lg", "🎨")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner); self.btn.clicked.connect(self._run)

    def _browse(self):
        p=self._pdf()
        if p: self.fp.set_path(p); self.out_fp.set_path(os.path.dirname(p))
    def _run(self):
        p=self.fp.path(); od=self.out_fp.path()
        if not p:  QMessageBox.warning(self,"","Select a PDF."); return
        if not od: QMessageBox.warning(self,"","Select output folder."); return
        self._go(ExtractImgW(p,od),self.prog,self.btn)


# ── 16. Page Count Report ─────────────────────────────────────────────────────
class PageCountPanel(Panel):
    def __init__(self, sb):
        super().__init__(sb)
        inner, lay = self._body()
        lay.addWidget(h1("Page Count Report"))
        lay.addWidget(caption("Generate a detailed page count report for one or multiple PDF files."))
        lay.addWidget(rule())
        lay.addWidget(overline("PDF Files"))
        self.lst=QListWidget(); self.lst.setMinimumHeight(150); lay.addWidget(self.lst)
        row=QHBoxLayout(); row.setSpacing(8)
        b_add=outline_btn("Add PDFs",BLUE,"＋"); b_rem=outline_btn("Remove",RED,"−")
        row.addWidget(b_add); row.addWidget(b_rem); row.addStretch()
        lay.addLayout(row)
        self.prog = self._progress_block(lay)
        self.btn  = solid_btn("Generate Report", TEAL, "lg", "📑")
        lay.addWidget(self.btn); lay.addStretch()
        self._wrap(inner)
        b_add.clicked.connect(self._add)
        b_rem.clicked.connect(lambda: [self.lst.takeItem(self.lst.row(i)) for i in self.lst.selectedItems()])
        self.btn.clicked.connect(self._run)

    def _add(self):
        fs,_=QFileDialog.getOpenFileNames(self,"Select PDFs",os.path.expanduser("~"),"PDF Files (*.pdf)")
        for f in fs: self.lst.addItem(QListWidgetItem(f))
    def _run(self):
        paths=[self.lst.item(i).text() for i in range(self.lst.count())]
        if not paths: QMessageBox.warning(self,"","Add at least one PDF."); return
        wk=PageCountW(paths); self.prog.setValue(0); self.btn.setEnabled(False)
        wk.progress.connect(self.prog.setValue)
        def done(ok,msg):
            self.btn.setEnabled(True); self.prog.setValue(100 if ok else 0)
            d=QMessageBox(self); d.setWindowTitle("📑  Page Count Report")
            d.setText(f"<pre style='font-family:Consolas,monospace;font-size:13px;'>{msg}</pre>")
            d.exec_()
        wk.finished.connect(done); wk.start(); self._w=wk


# ══════════════════════════════════════════════════════════════════════════════
#  SIDEBAR NAV BUTTON
# ══════════════════════════════════════════════════════════════════════════════

class NavBtn(QPushButton):
    def __init__(self, icon: str, label: str):
        super().__init__(f"  {icon}   {label}")
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(40)
        self.toggled.connect(self._style)
        self._style(False)

    def _style(self, on: bool):
        if on:
            self.setStyleSheet(f"""
                QPushButton {{
                    background: {SIDE_ACTIVE}; color: white;
                    border: none; border-radius: 9px;
                    text-align: left; padding: 0 14px;
                    font-size: 13px; font-weight: 600;
                }}
            """)
        else:
            self.setStyleSheet(f"""
                QPushButton {{
                    background: transparent; color: {SIDE_DIM};
                    border: none; border-radius: 9px;
                    text-align: left; padding: 0 14px;
                    font-size: 13px; font-weight: 500;
                }}
                QPushButton:hover {{ background: {SIDE_HOVER}; color: white; }}
            """)


def _grp(text: str) -> QLabel:
    l = QLabel(f"  {text}")
    l.setStyleSheet(f"color:{SIDE_DIM}; font-size:10px; font-weight:700;"
                    f" letter-spacing:1.5px; text-transform:uppercase;"
                    f" padding:12px 0 3px 6px;")
    return l


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN WINDOW
# ══════════════════════════════════════════════════════════════════════════════

NAV_TREE = [
    ("ORGANISE", [
        ("🔗", "Merge PDFs",      MergePanel),
        ("✂️", "Split PDF",       SplitPanel),
        ("📋", "Extract Pages",   ExtractPanel),
        ("🗑", "Delete Pages",   DeletePanel),
        ("🔄", "Rotate Pages",   RotatePanel),
        ("🔀", "Reorder Pages",  ReorderPanel),
    ]),
    ("SECURE", [
        ("🔒", "Password Protect",  PasswordPanel),
        ("🔓", "Remove Password",   RemovePwPanel),
        ("🛡", "Restrict Print/Copy", RestrictPanel),
    ]),
    ("OPTIMISE", [
        ("⚡", "Compress PDF",    CompressPanel),
    ]),
    ("CONVERT", [
        ("📝", "PDF → Word",      ToWordPanel),
        ("📊", "PDF → Excel",     ToExcelPanel),
        ("🖼", "Images → PDF",   ImagesToPdfPanel),
    ]),
    ("OCR", [
        ("🔍", "Extract Text",    OCRPanel),
    ]),
    ("AUDIT", [
        ("🎨", "Extract Images",  ExtractImgPanel),
        ("📑", "Page Count",      PageCountPanel),
    ]),
]


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF Studio Pro")
        self.setMinimumSize(1000, 660)
        self.resize(1120, 740)
        self.setStyleSheet(QSS)

        sb = QStatusBar()
        sb.showMessage("Ready  —  Select a tool from the sidebar")
        self.setStatusBar(sb)

        central = QWidget(); central.setObjectName("root_central")
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ── Sidebar ──────────────────────────────────────────────────────────
        side = QWidget(); side.setFixedWidth(214)
        side.setStyleSheet(f"background:{BG_SIDE};")
        sl = QVBoxLayout(side)
        sl.setContentsMargins(10, 0, 10, 14)
        sl.setSpacing(1)

        # Brand
        brand = QLabel("PDF Studio Pro")
        brand.setStyleSheet(f"color:white; font-size:15px; font-weight:800;"
                            f" letter-spacing:-0.4px; padding:22px 4px 14px 8px;")
        sl.addWidget(brand)

        # Scrollable nav area
        nav_scroll = QScrollArea()
        nav_scroll.setWidgetResizable(True)
        nav_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        nav_scroll.setStyleSheet("border:none; background:transparent;")
        nav_inner = QWidget(); nav_inner.setStyleSheet(f"background:{BG_SIDE};")
        nav_lay   = QVBoxLayout(nav_inner)
        nav_lay.setContentsMargins(0, 0, 0, 0)
        nav_lay.setSpacing(1)

        self._btns  = []
        self._stack = QStackedWidget()
        self._stack.setStyleSheet(f"background:{BG_APP};")
        idx = 0

        for grp, items in NAV_TREE:
            nav_lay.addWidget(_grp(grp))
            for icon, label, PanelClass in items:
                btn   = NavBtn(icon, label)
                panel = PanelClass(sb)
                self._stack.addWidget(panel)
                btn.setProperty("idx", idx)
                btn.clicked.connect(self._switch)
                self._btns.append(btn)
                nav_lay.addWidget(btn)
                idx += 1

        nav_lay.addStretch()
        nav_scroll.setWidget(nav_inner)
        sl.addWidget(nav_scroll, 1)

        # Credits
        sl.addWidget(_grp(""))
        dev = QLabel("Developed by  Vaibhav Shah")
        dev.setStyleSheet(f"color:{SIDE_DIM}; font-size:10px;"
                          f" padding:0 4px 2px 10px; font-weight:600;")
        dev.setWordWrap(True); sl.addWidget(dev)

        pw = QLabel("Powered by  pypdf · pdfplumber\n"
                    "python-docx · openpyxl · Pillow")
        pw.setStyleSheet(f"color:#3C3C3E; font-size:9px; padding:0 4px 10px 10px;")
        pw.setWordWrap(True); sl.addWidget(pw)

        # ── Separator ────────────────────────────────────────────────────────
        sep = QFrame(); sep.setFixedWidth(1)
        sep.setStyleSheet("background:#2C2C2E;")

        root.addWidget(side); root.addWidget(sep); root.addWidget(self._stack, 1)

        # Select first
        if self._btns:
            self._btns[0].setChecked(True)
            self._stack.setCurrentIndex(0)

    def _switch(self):
        sender = self.sender(); idx = sender.property("idx")
        for b in self._btns:
            if b is not sender: b.setChecked(False)
        sender.setChecked(True)
        self._stack.setCurrentIndex(idx)


# ══════════════════════════════════════════════════════════════════════════════
#  ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    app = QApplication(sys.argv)
    app.setApplicationName("PDF Studio Pro")
    try:
        app.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        app.setAttribute(Qt.AA_UseHighDpiPixmaps,    True)
    except AttributeError:
        pass
    win = MainWindow()
    win.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
