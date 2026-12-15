"""舊格式轉新格式：.doc/.odt → .docx，.xls/.ods → .xlsx。
優先用電腦上的 Microsoft Word／Excel（版面最接近原檔），沒有才用 LibreOffice。
轉好的檔放在快取資料夾，同一個檔案（路徑＋修改時間＋大小相同）不重轉。原檔絕不修改。"""
import hashlib
import os
import shutil
import subprocess
import tempfile
import threading
from pathlib import Path

from .paths import cache_dir

WORD_IN = {".doc", ".odt", ".rtf"}
EXCEL_IN = {".xls", ".ods"}
_lock = threading.Lock()


def _key(src):
    st = os.stat(src)
    h = hashlib.sha1(f"{os.path.abspath(src)}|{st.st_mtime_ns}|{st.st_size}".encode("utf-8")).hexdigest()
    return h[:20]


def find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.exists(p):
            return p
    return None


class _Office:
    """Word／Excel 背景執行個體；整批轉換共用一個，最後關閉。"""

    def __init__(self):
        self.word = self.excel = None
        self.ok_word = self.ok_excel = None

    def _com(self):
        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            return win32com.client
        except Exception:
            return None

    def get_word(self):
        if self.ok_word is False or os.environ.get("DLB_NO_WORD"):    # 測試用：模擬 GitHub 上沒有 Word，只用 LibreOffice
            return None
        if self.word is None:
            c = self._com()
            try:
                self.word = c.DispatchEx("Word.Application")
                self.word.Visible = False
                self.word.DisplayAlerts = 0
                self.ok_word = True
            except Exception:
                self.ok_word = False
                return None
        return self.word

    def get_excel(self):
        if self.ok_excel is False:
            return None
        if self.excel is None:
            c = self._com()
            try:
                self.excel = c.DispatchEx("Excel.Application")
                self.excel.Visible = False
                self.excel.DisplayAlerts = False
                self.ok_excel = True
            except Exception:
                self.ok_excel = False
                return None
        return self.excel

    def close(self):
        for app in (self.word, self.excel):
            try:
                if app is not None:
                    app.Quit()
            except Exception:
                pass
        self.word = self.excel = None


def _via_word(office, src, dst):
    w = office.get_word()
    if not w:
        return False
    try:
        d = w.Documents.Open(str(src), False, True, False)  # ReadOnly
        d.SaveAs2(str(dst), 16)  # wdFormatXMLDocument
        d.Close(0)
        return Path(dst).exists()
    except Exception:
        return False


def _via_excel(office, src, dst):
    x = office.get_excel()
    if not x:
        return False
    try:
        wb = x.Workbooks.Open(str(src), 0, True)
        wb.SaveAs(str(dst), 51)  # xlOpenXMLWorkbook
        wb.Close(False)
        return Path(dst).exists()
    except Exception:
        return False


def _via_soffice(src, dst, fmt):
    soffice = find_soffice()
    if not soffice:
        return False
    with tempfile.TemporaryDirectory() as tmp:
        prof = Path(tempfile.gettempdir()) / "eq_lo_profile"
        cmd = [soffice, f"-env:UserInstallation={prof.resolve().as_uri()}", "--headless",
               "--convert-to", fmt, "--outdir", tmp, str(src)]
        try:
            subprocess.run(cmd, capture_output=True, timeout=180,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception:
            return False
        out = Path(tmp) / (Path(src).stem + "." + fmt)
        if out.exists():
            shutil.move(str(out), str(dst))
            return True
    return False


class Converter:
    """用法：with Converter() as cv: path = cv.to_modern(src)"""

    def __init__(self):
        self.office = _Office()

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.office.close()

    def to_modern(self, src):
        """回傳可處理的新格式路徑（.docx/.xlsx），或 None（轉不了）。已是新格式就原樣回傳。"""
        src = Path(src)
        ext = src.suffix.lower()
        if ext in (".docx", ".xlsx"):
            return src
        if ext not in WORD_IN | EXCEL_IN:
            return None
        newext = ".docx" if ext in WORD_IN else ".xlsx"
        dst = cache_dir() / (_key(src) + newext)
        if dst.exists() and dst.stat().st_size > 0:
            return dst
        with _lock:
            ok = False
            if ext in WORD_IN:
                ok = _via_word(self.office, src, dst) or _via_soffice(src, dst, "docx")
            else:
                ok = _via_excel(self.office, src, dst) or _via_soffice(src, dst, "xlsx")
        return dst if ok else None


def tools_status():
    """給「學校設定」頁顯示：這台電腦能不能處理舊格式。"""
    o = _Office()
    word = o.get_word() is not None
    excel = o.get_excel() is not None
    o.close()
    return {"Word": word, "Excel": excel, "LibreOffice": bool(find_soffice())}
