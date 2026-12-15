"""把工程會修正對照表的修正帶進本案文件，並把第一頁的版次換成最新版。

做法（以段落為單位）：
1. 修正對照表每一列有「現行」與「修正」兩段文字。比對兩者，找出哪些段落改了、刪了、新增了。
2. 在本案文件裡找「現行」那一段：文件裡的空格多半已填上機關名稱、案名，所以用相似度找（≥ 0.72）。
3. 找到就換成「修正」的文字，並把承辦人原本填的內容（例：「（招標機關）」→「○○國中」）照樣填回新文字。
4. 換上的字標藍字黃底（和一般換字分得出來，定稿時改回黑字）。找不到的，列給承辦人手動改。
"""
import copy
import difflib
import re

from docx import Document
from docx.oxml.ns import qn

from .wordx import MARK, _mark_rev, _run_text, _set_run_text, _text_runs, paragraph_text

_WS = re.compile(r"[\s　]+")
_PH = re.compile(r"[（(][^（）()]{1,14}[）)]|○{2,}|＿{2,}|_{3,}")
VER_RE = re.compile(r"(1\d{2})\s*[.．]\s*(\d{1,2})\s*[.．]\s*(\d{1,2})\s*(版|修正)")


def _n(s):
    return _WS.sub("", s or "")


def _body_paragraphs(doc):
    return list(doc.element.body.iter(qn("w:p")))


def _locate(paras, texts, line, start=0, used=(), end=None):
    """找最像 line 的段落（只在 start～end 之間找）。回傳索引或 None。"""
    t = _n(line)
    fixed = _PH.sub("", t)                 # 範本固定的字（拿掉「（招標機關）」這類要填的空格）
    if len(fixed) < 3:
        return None
    best, bi = float("-inf"), None
    short = len(t) < 15
    for i in range(start, min(end or len(paras), len(paras))):
        if i in used:
            continue
        u = texts[i]
        if not u or len(u) < len(fixed) * 0.8 or len(u) > len(t) * 2 + 60:
            continue
        if short and len(u) > len(t) + 6:            # 短句（立書人、投標廠商：）只配長度相近的段落
            continue
        sm = difflib.SequenceMatcher(None, fixed, u, autojunk=False)
        if sm.quick_ratio() * (len(fixed) + len(u)) / 2 < len(fixed) * 0.8:
            continue
        cover = sum(b.size for b in sm.get_matching_blocks()) / len(fixed)   # 範本固定的字有幾成出現在這段
        if cover < 0.85:
            continue
        # 一樣像時：長度越接近範本越好（「☐切結書1」不會冒充「切結書1（投標時檢附）」），再來取最近的
        if end is not None:              # 接在上一段後面找：照條文順序，第一個對得上的就是
            return i
        score = cover - 0.3 * abs(len(u) - len(t)) / max(len(t), 1) - 0.002 * (i - start)
        if score > best:
            best, bi = score, i
    return bi


def _fill(old_tpl, user, new_tpl):
    """把承辦人在舊範本空格填的內容，套到新範本同樣的空格。"""
    o, u = _n(old_tpl), _n(user)
    fills = {}
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, o, u, autojunk=False).get_opcodes():
        if tag in ("replace", "delete"):
            seg = o[i1:i2]
            m = _PH.search(seg)
            if m and u[j1:j2]:
                fills[m.group(0)] = u[j1:j2]
    out = new_tpl
    for ph, val in fills.items():
        out = out.replace(ph, val)
        out = out.replace(ph.replace("（", "(").replace("）", ")"), val)
    return out


def _set_para(p, text):
    runs = _text_runs(p)
    if not runs:
        r = p.makeelement(qn("w:r"), {})
        p.append(r)
        runs = [r]
    _set_run_text(runs[0], text)
    _mark_rev(runs[0])
    for r in runs[1:]:
        _set_run_text(r, "")


def _insert_after(p, text):
    np = copy.deepcopy(p)
    for r in _text_runs(np)[1:]:
        r.getparent().remove(r)
    _set_para(np, text)
    p.addnext(np)
    return np


def plan(doc, change):
    """一項修正在這份文件裡要怎麼改。回傳 (動作清單, 找不到的段落)。動作：('set'|'del'|'ins', 段落索引, 文字)。"""
    paras = _body_paragraphs(doc)
    texts = [_n(paragraph_text(p)) for p in paras]
    old, new = change["舊"], change["新"]
    acts, missing = [], []
    # 依順序找「現行」的每一段：第一段可能出現好幾次（例：第79點的清單和附件標題都寫「切結書1」），
    # 每個位置都試，看哪個位置後面的段落也對得上；之後每段只在上一段後面 30 段內找，
    # 範本常有很像的段落（例：切結書1～4），這樣才不會改到別的地方。
    def follow(first_ix):
        loc, prev = {}, None
        for k, line in enumerate(old):
            if prev is None:
                ix = first_ix if k == first_ix_k else _locate(paras, texts, line)
            else:
                ix = _locate(paras, texts, line, start=prev + 1, end=prev + 31)
            if ix is not None:
                loc[k] = prev = ix
        return loc

    first_ix_k = next((k for k, x in enumerate(old) if len(_PH.sub("", _n(x))) >= 3), 0)
    starts, s = [], 0
    while True:
        ix = _locate(paras, texts, old[first_ix_k], start=s) if old else None
        if ix is None or len(starts) >= 8:
            break
        starts.append(ix)
        s = ix + 1
    tries = [follow(ix) for ix in starts] or [{}]
    loc = max(tries, key=len)                    # 對得上最多段的那個位置
    sm = difflib.SequenceMatcher(None, [_n(x) for x in old], [_n(x) for x in new], autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag in ("replace", "delete"):
            idxs = []
            for k in range(i1, i2):
                if k in loc:
                    idxs.append((k, loc[k]))
                else:
                    missing.append(old[k])
            if tag == "delete":
                acts += [("del", ix, "") for _, ix in idxs]
                continue
            if not idxs:
                missing += [x for x in new[j1:j2]]
                continue
            k0, ix0 = idxs[0]
            body = [_fill(old[k0], paragraph_text(paras[ix0]), x) for x in new[j1:j2]]
            acts.append(("set", ix0, body[0]))
            for extra in reversed(body[1:]):
                acts.append(("ins", ix0, extra))
            acts += [("del", ix, "") for _, ix in idxs[1:]]
        else:  # insert：接在前一段後面
            anchor = loc.get(i1 - 1) if i1 > 0 else None
            if anchor is None and i1 in loc:
                anchor = loc[i1] - 1
            if anchor is None:
                missing += new[j1:j2]
                continue
            for x in reversed(new[j1:j2]):
                acts.append(("ins", anchor, x))
    return acts, missing


def preview(path, changes):
    """對話框用：每一項修正在這份文件裡找不找得到原文。回傳 [(找得到, 找不到的段落)]。"""
    doc = Document(str(path))
    out = []
    for c in changes:
        acts, missing = plan(doc, c)
        out.append((bool(acts) and not missing, missing))
    return out


def set_version(doc, new_ver, limit=40):
    """把前面幾段的版次（例：（114.12.31版）、(114.12.31修正)）換成最新版，寫法照原樣。回傳是否有換。"""
    y, m, d = int(new_ver[:3]), int(new_ver[3:5]), int(new_ver[5:])
    for p in _body_paragraphs(doc)[:limit]:
        for r in _text_runs(p):
            t = _run_text(r)
            mm = VER_RE.search(t)
            if mm:
                ds = f"{y}.{m}.{d}"                  # 工程會寫法：115.7.27
                _set_run_text(r, t[:mm.start()] + f"{ds}{mm.group(4)}" + t[mm.end():])
                _mark_rev(r)
                return True
        # 版次被拆在好幾個 run：整段處理
        full = paragraph_text(p)
        mm = VER_RE.search(full)
        if mm:
            _set_para(p, full[:mm.start()] + f"{y}.{m}.{d}{mm.group(4)}" + full[mm.end():])
            return True
    return False


def apply(path, changes, new_ver=None):
    """在 path（docx，就地修改）套用勾選的修正；new_ver 有值就把第一頁版次換掉。
    回傳 {"done": [標題…], "manual": [(標題, 找不到的段落)…], "version": bool}"""
    doc = Document(str(path))
    rep = {"done": [], "manual": [], "version": False}
    for c in changes:
        acts, missing = plan(doc, c)
        paras = _body_paragraphs(doc)
        for kind, ix, text in sorted(acts, key=lambda a: -a[1]):     # 從後面改，前面的索引不會跑掉
            p = paras[ix]
            if kind == "set":
                _set_para(p, text)
            elif kind == "ins":
                _insert_after(p, text)
            elif kind == "del" and p.getparent() is not None:
                p.getparent().remove(p)
        (rep["done"] if acts and not missing else rep["manual"]).append(
            c["標題"] if acts and not missing else (c["標題"], missing))
    if new_ver:
        rep["version"] = set_version(doc, new_ver)
    doc.save(str(path))
    return rep
