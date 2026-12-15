"""三方合併：工程會舊版原檔（base）× 大禮包範本（ours）× 工程會新版原檔（theirs）。

大禮包範本＝某一版工程會範本＋學校的勾選、填寫、增刪。做法：
1. 逐段比對 base 與 ours，找出學校改了哪些段落（勾選、填寫、刪掉的選項、加的段落）。
2. 逐段比對 base 與 theirs，找出工程會新版改了哪些段落。
3. 以工程會新版為底，把學校的改動搬過去：
   - 工程會沒改的段落：直接換成學校的寫法。
   - 兩邊都改了：把學校改的那幾個字（勾選、填空）在新條文裡找到同樣位置填回去；找不到就列為「要人看」。
4. 工程會新版改過或新增的段落標藍字黃底（工程會修正，不用問，但要看得出來）。
勾選方框有兩種寫法（Wingdings 符號 w:sym、文字 □■），一律當成同一種比對。
"""
import copy
import difflib
import re
import unicodedata

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

W_T, W_SYM, W_R, W_P = qn("w:t"), qn("w:sym"), qn("w:r"), qn("w:p")
EMPTY, FULL = "□☐", "■☑☒"
_VER = re.compile(r"\(?\d{3}\.\d{1,2}\.\d{1,2}(版本?|修正)\)?")
XML_SPACE ="{http://www.w3.org/XML/1998/namespace}space"


def canon(c):
    return "□" if c in EMPTY else "■" if c in FULL else c


def norm(s):
    s = unicodedata.normalize("NFKC", "".join(canon(c) for c in s))      # 全形半形括號、冒號一律當成一樣
    return re.sub(r"\s+", "", s)


def owner_p(el):
    a = el.getparent()
    while a is not None and a.tag != W_P:
        a = a.getparent()
    return a


def segs(p):
    """段落裡的文字片段（w:t 與 w:sym），依順序：[(節點, 文字, 起點, 終點)]。"""
    out, pos = [], 0
    for el in p.iter(W_T, W_SYM):
        if owner_p(el) is not p:
            continue
        if el.tag == W_T:
            s = el.text or ""
        else:
            try:
                s = chr(int(el.get(qn("w:char")), 16))
            except (TypeError, ValueError):
                s = "□"
        out.append((el, s, pos, pos + len(s)))
        pos += len(s)
    return out


def ptext(p):
    return "".join(s for _, s, _, _ in segs(p))


def _visible(s):
    return s.replace("", "□").replace("", "■")


def _sym_to_t(el, text):
    t = OxmlElement("w:t")
    t.text = text
    t.set(XML_SPACE, "preserve")
    el.addprevious(t)
    el.getparent().remove(el)
    return t


def _span(p, s, e, rep):
    rep = _visible(rep)
    sg = segs(p)
    if not sg:
        r = OxmlElement("w:r")
        p.append(r)
        t = OxmlElement("w:t")
        t.text = rep
        t.set(XML_SPACE, "preserve")
        r.append(t)
        return
    if s == e:                                    # 插入：放在 s 前一個字所在的片段
        for el, txt, a, b in sg:
            if a < s <= b or (s == 0 and a == 0):
                if el.tag == W_SYM:
                    el = _sym_to_t(el, txt)
                k = s - a
                el.text = (el.text or "")[:k] + rep + (el.text or "")[k:]
                el.set(XML_SPACE, "preserve")
                return
        el = sg[-1][0]
        if el.tag == W_SYM:
            el = _sym_to_t(el, sg[-1][1])
        el.text = (el.text or "") + rep
        el.set(XML_SPACE, "preserve")
        return
    first = True
    for el, txt, a, b in sg:
        if b <= s or a >= e:
            continue
        if el.tag == W_SYM:
            el = _sym_to_t(el, txt)
        x, y = max(s, a) - a, min(e, b) - a
        el.text = txt[:x] + (rep if first else "") + txt[y:]
        el.set(XML_SPACE, "preserve")
        first = False


def set_text(p, target):
    """把段落文字改成 target：只動不一樣的字，其他字的格式不變。"""
    cur = ptext(p)
    ops = difflib.SequenceMatcher(None, cur, target, autojunk=False).get_opcodes()
    for tag, i1, i2, j1, j2 in reversed(ops):
        if tag != "equal":
            _span(p, i1, i2, target[j1:j2])


def mark(p):
    """整段藍字黃底（工程會修正）。"""
    from eq.wordx import _mark_rev
    for r in p.iter(W_R):
        if owner_p(r) is p and (r.find(W_T) is not None or r.find(W_SYM) is not None):
            _mark_rev(r)


def transfer(b, o, t):
    """學校在 b（舊條文）上改的字，搬到 t（新條文）同樣的位置。搬不動回傳 None。"""
    res = t
    for tag, i1, i2, j1, j2 in reversed(difflib.SequenceMatcher(None, b, o, autojunk=False).get_opcodes()):
        if tag == "equal":
            continue
        U = "_＿╴"
        if any(c in U for c in b[max(0, i1 - 1):i2 + 1]):      # 改在空格線裡：整條空格線一起看
            while i1 > 0 and b[i1 - 1] in U:
                i1 -= 1
            while i2 < len(b) and b[i2] in U:
                i2 += 1
            while j1 > 0 and o[j1 - 1] in U:
                j1 -= 1
            while j2 < len(o) and o[j2] in U:
                j2 += 1
        seg, rep = b[i1:i2], o[j1:j2]
        if not seg.strip() and not rep.strip():               # 只差空白：不用搬
            continue
        done = False
        if re.fullmatch(r"[_＿╴○\s]+", seg or "_"):          # 空格線（長短不一）：用前後文找新條文的空格線
            for ctx in (6, 4, 3, 2):
                pat = (re.escape(b[max(0, i1 - ctx):i1]) + (r"[_＿╴○\s]+" if seg else "")
                       + re.escape(b[i2:i2 + ctx]))
                ms = list(re.finditer(pat, res))
                if len(ms) == 1:
                    m = ms[0]
                    lpart = b[max(0, i1 - ctx):i1]
                    rpart = b[i2:i2 + ctx]
                    res = res[:m.start()] + lpart + rep + rpart + res[m.end():]
                    done = True
                    break
            if done:
                continue
        for ctx in (12, 8, 5, 3):
            pat_l, pat_r = b[max(0, i1 - ctx):i1], b[i2:i2 + ctx]
            pat = pat_l + seg + pat_r
            if len(pat) >= 3 and res.count(pat) == 1:
                at = res.find(pat) + len(pat_l)
                res = res[:at] + rep + res[at + len(seg):]
                done = True
                break
        if not done:
            return None
    return res


def align(A, B):
    """兩串段落（已正規化）對齊：回傳 ({A索引: B索引}, [(A錨點, B索引) 只在 B 有的段落])。"""
    m, ins = {}, []
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, A, B, autojunk=False).get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                m[i1 + k] = j1 + k
        elif tag == "insert":
            ins += [(i1 - 1, j) for j in range(j1, j2)]
        elif tag == "replace":
            jj = j1
            for i in range(i1, i2):
                best = None
                for j in range(jj, min(j2, jj + 8)):
                    sm = difflib.SequenceMatcher(None, A[i], B[j], autojunk=False)
                    if sm.real_quick_ratio() < 0.5 or sm.quick_ratio() < 0.5:
                        continue
                    r = sm.ratio()
                    if r >= 0.5 and (best is None or r > best[0]):
                        best = (r, j)
                if best:
                    ins += [(i - 1, j) for j in range(jj, best[1])]
                    m[i] = best[1]
                    jj = best[1] + 1
            ins += [(i2 - 1, j) for j in range(jj, j2)]
    return m, ins


def body_paras(doc):
    return list(doc.element.body.iter(W_P))


def similarity(base_doc, ours_doc):
    """大禮包的段落有幾成跟這一版一模一樣（學校刪掉的選項不扣分）。"""
    A = [x for x in (norm(ptext(p)) for p in body_paras(base_doc)) if x]
    B = [x for x in (norm(ptext(p)) for p in body_paras(ours_doc)) if x]
    sm = difflib.SequenceMatcher(None, A, B, autojunk=False)
    return sum(b.size for b in sm.get_matching_blocks()) / max(len(B), 1)


def key(s):
    """比對用：拿掉勾選方框和條號（一、(一)、1.），只看條文本身。"""
    s = norm(s).replace("□", "").replace("■", "")
    return re.sub(r"^([一二三四五六七八九十百]+、|[(（][一二三四五六七八九十0-9-]+[)）]|\d+[.、])", "", s)


def _closest_old(o_raw, b_raw, olds):
    """大禮包這段比較像哪一版的條文：基準版或更舊的版本。回傳最像的那段原文。"""
    on = norm(o_raw)
    best, best_r = b_raw, difflib.SequenceMatcher(None, norm(b_raw), on, autojunk=False).ratio()
    for x in olds:
        xn = norm(x)
        sm = difflib.SequenceMatcher(None, xn, on, autojunk=False)
        if sm.real_quick_ratio() <= best_r or sm.quick_ratio() <= best_r:
            continue
        r = sm.ratio()
        if r > best_r:
            best, best_r = x, r
    return best


def merge(base_path, ours_path, theirs_path, out_path, stale=frozenset(), recent=frozenset(), olds=()):
    """stale：工程會舊版才有、新版已經沒有的條文（key 後）。大禮包裡出現這些，是舊條文不是學校改的，不搬。
    recent：近幾年工程會修正對照表裡的新條文。大禮包本身是舊版時，沒有這些段落不代表學校刪掉，一律保留。"""
    B, O, T = Document(str(base_path)), Document(str(ours_path)), Document(str(theirs_path))
    bp, op, tp = body_paras(B), body_paras(O), body_paras(T)
    bt, ot, tt = ([norm(ptext(p)) for p in ps] for ps in (bp, op, tp))
    ours_stale = [key(x) for x in ot if x and key(x) in stale]

    def is_stale(k):
        return key(ot[k]) in stale

    def replaced_by_old(i):                  # 學校看起來刪掉這段，其實是文件裡放的是這段的舊版條文
        kb = key(bt[i])
        if ours_stale and kb in recent:
            return True
        return any(difflib.SequenceMatcher(None, kb, s, autojunk=False).ratio() >= 0.6 for s in ours_stale)
    mBO, insO = align(bt, ot)
    mBT, insT = align(bt, tt)
    rep = {"學校改的段落": 0, "工程會改的段落": 0, "兩邊都改已合併": 0, "要人看": []}
    pcc_changed = {j for _, j in insT} | {j for i, j in mBT.items() if tt[j] != bt[i]}
    sets, dels = [], []
    for i in range(len(bt)):
        j, k = mBT.get(i), mBO.get(i)
        o_changed = k is not None and ot[k] != bt[i]
        t_changed = j is not None and tt[j] != bt[i]
        if j is None:                                         # 工程會新版刪掉這段
            if o_changed:
                rep["要人看"].append({"情形": "工程會新版刪掉了這段，大禮包原本有填寫", "大禮包": ptext(op[k])[:200]})
            continue
        if k is None:                                         # 學校刪掉這段
            if not bt[i]:
                continue
            if replaced_by_old(i):
                rep.setdefault("舊條文換新", 0)
                rep["舊條文換新"] += 1
                continue
            if not t_changed:
                dels.append(tp[j])
                rep["學校改的段落"] += 1
            else:
                rep["要人看"].append({"情形": "大禮包刪掉的段落，工程會新版有修改，先保留新版", "新版": ptext(tp[j])[:200]})
            continue
        if o_changed and is_stale(k):                         # 大禮包這段是工程會舊條文：用新版
            continue
        if o_changed:
            b_raw = ptext(bp[i])
            old = _closest_old(ptext(op[k]), b_raw, olds) if olds else b_raw
            if old is not b_raw:                              # 大禮包這段是照更舊的條文填的：以那一版為基準搬
                t_changed = True
                b_use = old
            else:
                b_use = b_raw
            if not t_changed:
                sets.append((tp[j], ptext(op[k])))
                rep["學校改的段落"] += 1
            else:
                new = transfer(b_use, ptext(op[k]), ptext(tp[j]))
                if new is not None:
                    sets.append((tp[j], new))
                    rep["兩邊都改已合併"] += 1
                elif _VER.fullmatch(ot[k]) and _VER.fullmatch(tt[j]):
                    pass                                      # 版次那一行：用新版的版次
                else:
                    rep["要人看"].append({"情形": "工程會改了條文，大禮包的勾選或填寫搬不過去，先用新版",
                                       "新版": ptext(tp[j])[:200], "大禮包": ptext(op[k])[:200]})
    for p, text in sets:
        set_text(p, text)
    # 學校加的段落：接在對應的新版段落後面
    groups = {}
    for a, k in insO:
        groups.setdefault(a, []).append(k)
    for a, ks in groups.items():
        aa = a
        while aa >= 0 and aa not in mBT:
            aa -= 1
        anchor = tp[mBT[aa]] if aa >= 0 else None
        for k in ks:
            src = op[k]
            if not ot[k] or is_stale(k):                      # 空段、工程會舊條文：不搬
                continue
            if anchor is None or anchor.getparent().tag != src.getparent().tag:
                rep["要人看"].append({"情形": "大禮包加的段落找不到位置放", "大禮包": ptext(src)[:200]})
                continue
            new = copy.deepcopy(src)
            anchor.addnext(new)
            anchor = new
            rep["學校改的段落"] += 1
    changed = [j for j in sorted(pcc_changed) if tt[j]]
    rep["工程會改的段落"] = len(changed)
    if len(changed) > 0.3 * sum(1 for x in tt if x):
        rep["工程會大幅修正"] = True           # 整份幾乎都改了：不標顏色（整份黃底反而看不出重點）
    else:
        for j in changed:
            mark(tp[j])
    for p in dels:
        par = p.getparent()
        if par is None:
            continue
        only_p = par.tag == qn("w:tc") and len(par.findall(W_P)) == 1
        if only_p or p.find(".//" + qn("w:sectPr")) is not None:   # 表格格子至少要一段、分節段不能刪：只清文字
            set_text(p, "")
        else:
            par.remove(p)
    T.save(str(out_path))
    return rep
