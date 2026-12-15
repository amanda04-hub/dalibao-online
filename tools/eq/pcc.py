"""連到工程會網站查範本最新版、下載修正對照表。

只下載工程會公開的範本頁面與檔案，不送出任何案件資料。結果暫存在資料夾 cache/pcc，同一天不重複下載。
頁面格式（115.11.27 確認）：https://www.pcc.gov.tw/content/index?eid=<頁面>&type=C 裡，每個檔案是
<a href="/downloadFile?fpath=…&sname=…" title="投標須知範本（1150727）.docx[另開新視窗]">；
修正對照表的檔名含「對照」，例：投標須知範本_修正對照表（1150727）.docx、修正規定內容對照表 (1140604).docx。
"""
import datetime as dt
import hashlib
import html
import json
import re
import urllib.request
from pathlib import Path

from .paths import cache_dir

BASE = "https://www.pcc.gov.tw"
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
_EXT_PREF = {".docx": 0, ".doc": 1, ".odt": 2, ".pdf": 9}


def page_url(eid):
    return f"{BASE}/content/index?eid={eid}&type=C"


def _dir():
    p = cache_dir() / "pcc"
    p.mkdir(parents=True, exist_ok=True)
    return p


def _get(url, timeout=30, tries=4):
    """連不上先等一下再試（網路偶爾斷一下），試了幾次都不行才丟例外。"""
    import time
    for i in range(tries):
        try:
            req = urllib.request.Request(url, headers=UA)
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return r.read()
        except OSError:
            if i == tries - 1:
                raise
            time.sleep(30 * (i + 1))


def page_files(eid, refresh=False):
    """範本頁面上的所有檔案：[{title, ver, ext, href, table}]，新版在前。當天查過就用暫存。"""
    cache = _dir() / f"page-{eid}-{dt.date.today().isoformat()}.json"
    if cache.exists() and not refresh:
        return json.loads(cache.read_text(encoding="utf-8"))
    t = _get(page_url(eid)).decode("utf-8", "replace")
    out = []
    for a in re.finditer(r'<a([^>]+href="[^"]*downloadFile[^"]*"[^>]*)>', t):
        attrs = a.group(1)
        tm = re.search(r'title="([^"]*)"', attrs)
        href = html.unescape(re.search(r'href="([^"]*)"', attrs).group(1))
        if not tm:
            continue
        title = html.unescape(tm.group(1)).replace("[另開新視窗]", "").strip()
        vm = re.search(r"(?<!\d)(1\d{6})(?!\d)", title)
        ext = Path(title).suffix.lower()
        if not vm or ext not in _EXT_PREF:
            continue
        out.append({"title": title, "ver": vm.group(1), "ext": ext,
                    "href": href if href.startswith("http") else BASE + href, "table": "對照" in title})
    out.sort(key=lambda f: f["ver"], reverse=True)
    cache.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
    return out


def latest(eid):
    vers = [f["ver"] for f in page_files(eid) if not f["table"]]
    return max(vers) if vers else ""


def tables_after(eid, from_ver):
    """比 from_ver 新的每一版修正對照表（舊到新），每版挑最好處理的格式（docx > doc > odt）。"""
    best = {}
    for f in page_files(eid):
        if f["table"] and f["ver"] > (from_ver or "0") and f["ext"] != ".pdf":
            if f["ver"] not in best or _EXT_PREF[f["ext"]] < _EXT_PREF[best[f["ver"]]["ext"]]:
                best[f["ver"]] = f
    return [best[v] for v in sorted(best)]


def download_raw(f):
    """下載原檔到暫存區（同一個檔不重複下載）。回傳路徑。"""
    key = hashlib.sha1(f["href"].encode()).hexdigest()[:16]
    raw = _dir() / f"{key}{f['ext']}"
    if not raw.exists() or raw.stat().st_size == 0:
        raw.write_bytes(_get(f["href"], timeout=90))
    return raw


def download(f):
    """下載檔案到暫存區，舊格式（doc／odt）轉成 docx。回傳 docx 路徑（轉不了回傳 None）。"""
    raw = download_raw(f)
    if f["ext"] == ".docx":
        return raw
    from .convert import Converter
    with Converter() as cv:
        return cv.to_modern(raw)


def parse_table(docx_path):
    """修正對照表 → [{說明, 舊: [段落…], 新: [段落…], 標題}]。表頭找「修正」「現行／修正前／原」「說明」三欄。"""
    from docx import Document
    doc = Document(str(docx_path))
    out = []
    for tb in doc.tables:
        rows = tb.rows
        if not rows:
            continue
        head = [c.text.strip().replace(" ", "").replace("　", "") for c in rows[0].cells]
        ni = next((i for i, h in enumerate(head) if "修正" in h and "前" not in h), None)
        oi = next((i for i, h in enumerate(head) if any(k in h for k in ("現行", "修正前", "原條文", "原規定", "原"))
                   and i != ni), None)
        si = next((i for i, h in enumerate(head) if "說明" in h), None)
        if ni is None or oi is None:
            continue
        for r in rows[1:]:
            cells = r.cells
            if max(ni, oi) >= len(cells):
                continue

            def lines(c):
                return [p.text.strip() for p in c.paragraphs if p.text.strip()]
            new, old = lines(cells[ni]), lines(cells[oi])
            if not new and not old or new == old:
                continue
            note = cells[si].text.strip() if si is not None and si < len(cells) else ""
            out.append({"說明": note, "舊": old, "新": new, "標題": (new or old)[0][:40]})
    return out


def changes_for(eid, from_ver, progress=None):
    """從 from_ver 到最新版之間的所有修正（舊到新）。回傳 (最新版, [{版次, 對照表, 說明, 舊, 新, 標題}])。"""
    files = tables_after(eid, from_ver)
    out = []
    for i, f in enumerate(files):
        if progress:
            progress(i + 1, len(files), f["title"])
        p = download(f)
        if not p:
            continue
        for c in parse_table(p):
            c.update({"版次": f["ver"], "對照表": f["title"]})
            out.append(c)
    return latest(eid), out
