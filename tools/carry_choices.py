"""把大禮包舊範本的勾選與填空，搬到工程會新版（條文大改、或對不上任何一版時用）。

只搬兩種東西，其他文字一律用新版：
1. 勾選：舊範本 ■ 的選項，在新版同一條、同一個選項的 □ 改成 ■。
2. 填空：新版是空格線（＿＿、___）或「○」的地方，舊範本同一處有填字，就填進去。
對應方式：全文找最像的段落（新版常改成自動編號、條次也會變，所以不靠條號），
一樣像的取文件裡相對位置最近的；勾選看方框後面的選項文字，填空看空格線前後的字。
"""
import difflib
import re

from docx import Document

import merge3 as M

BOX_E, BOX_F = "□☐", "■☑☒"
BLANK = r"[_＿╴]{2,}|○{2,}|[　 ]{6,}"
def _bare(s):
    s = M.norm(s)
    s = re.sub(BLANK, "", s)
    s = re.sub(r"[□■☐☑☒○_＿╴]", "", s)
    s = re.sub(r"^([一二三四五六七八九十]+、|\([一二三四五六七八九十0-9-]+\)|\d+\.)", "", s)   # 條號、款號不算
    return s.rstrip(":：。.")


def _ctx(bare, i, n=4):
    """前面幾段的文字（短選項靠它分辨是哪一條、哪個附件底下的）。"""
    out, k = [], i - 1
    while k >= 0 and len(out) < n:
        if bare[k]:
            out.append(bare[k])
        k -= 1
    return "".join(reversed(out))[-80:]


def _opts(s):
    """段落裡每個方框和它後面的選項文字：[(位置, 是否勾選, 選項文字)]。"""
    out = []
    for i, c in enumerate(s):
        if c in BOX_E or c in BOX_F:
            nxt = re.split(r"[□■☐☑☒]", s[i + 1:i + 30])[0]
            out.append((i, c in BOX_F, M.norm(nxt)[:12]))
    return out


def _carry(t, o):
    """t＝新版段落文字，o＝舊範本段落文字。回傳搬好的新文字與搬了幾處。"""
    t, n = _fills(t, o)                             # 先填空，選項文字才會跟舊範本一樣（例：每日以＿＿元 → 每日以1,000元）
    res = list(t)
    # 勾選：o 裡每個選項的勾法，照搬到 t 同樣選項文字的方框
    to = _opts(t)
    used = set()
    for _, on, lab in _opts(o):                    # 整組照舊範本：有勾的勾、沒勾的取消（新版的預設勾選也照舊範本）
        if not lab:
            continue
        best = None
        for k, (pos, _, tl) in enumerate(to):
            if k in used or not tl:
                continue
            L = min(len(lab), len(tl))                 # 選項文字長短不一（「工作天」vs「工作天計算(由甲方…」）：比前面一樣長的部分
            r = difflib.SequenceMatcher(None, lab[:L], tl[:L], autojunk=False).ratio() if L >= 2 else 0
            if r >= 0.75 and (best is None or r > best[0]):
                best = (r, k, pos)
        if best:
            used.add(best[1])
            want = "■" if on else "□"
            if (res[best[2]] in BOX_F) != on:
                res[best[2]] = want
                n += 1
    return "".join(res), n


def _fills(t2, o):
    """填空：t2 的空格線，前後文在 o 找到同一處，換成 o 填的字。回傳 (新文字, 填了幾處)。"""
    n = 0
    out, last = [], 0
    for m in re.finditer(BLANK, t2):
        left, right = M.norm(t2[max(0, m.start() - 8):m.start()])[-5:], M.norm(t2[m.end():m.end() + 8])[:5]
        fill = None
        if left or right:
            on = o
            for lw in range(len(left), 1, -1):
                L = left[-lw:]
                i = on.find(L) if L else 0
                if i < 0:
                    continue
                start = i + len(L)
                if right:
                    j = on.find(right[:3], start)
                    if j < 0 or j - start > 40:
                        continue
                    cand = on[start:j]
                else:
                    cand = re.split(r"[，。；：\n]", on[start:start + 40])[0]
                cand = cand.strip("　 _＿╴")
                near = M.norm(t2[max(0, m.start() - 12):m.end() + 12])
                if (cand and not re.fullmatch(BLANK, cand) and M.norm(cand) not in near   # 填的字就在空格旁邊：不是填空
                        and not re.fullmatch(r"(新臺幣|新台幣|元|日|天|%)+", M.norm(cand))):  # 只有單位、沒有數字：不算填空
                    fill = cand
                break
        out.append(t2[last:m.start()])
        if fill:
            out.append(fill)
            n += 1
        else:
            out.append(m.group(0))
        last = m.end()
    out.append(t2[last:])
    return "".join(out), n


def carry(old_path, new_path):
    """就地改 new_path。回傳 {"搬了": 處數, "沒搬到": [舊範本打勾或填寫的段落…]}。"""
    O, T = Document(str(old_path)), Document(str(new_path))
    op, tp = M.body_paras(O), M.body_paras(T)
    ob = [_bare(M.ptext(p)) for p in op]
    tb = [_bare(M.ptext(p)) for p in tp]
    # 舊範本有勾選或填寫的段落
    todo = [k for k, p in enumerate(op)
            if any(c in BOX_F or c in BOX_E for c in M.ptext(p)) or re.search(r"○{2,}|\d", M.ptext(p))]
    rep = {"搬了": 0, "沒搬到": []}
    fillable = [j for j in range(len(tp)) if tb[j] and (re.search(BLANK, M.ptext(tp[j]))
                or any(c in BOX_E or c in BOX_F for c in M.ptext(tp[j])))]
    # 不用條號對（新版常改成自動編號、條次也會變）：全文找最像的段落，
    # 一樣像的（例：好幾條都有「□總包價法」），取在文件裡相對位置最接近的
    pairs = []
    nO, nT = max(len(op), 1), max(len(tp), 1)
    for k in todo:
        for j in fillable:
            sm = difflib.SequenceMatcher(None, ob[k], tb[j], autojunk=False)
            if sm.real_quick_ratio() < 0.5 or sm.quick_ratio() < 0.5:
                continue
            r = sm.ratio()
            short = min(len(ob[k]), len(tb[j])) < 20
            need = 0.85 if short else 0.6                # 短的選項（「○○附加條款」）要幾乎一樣才算
            if r >= need:
                ticked = any(c in BOX_F for c in M.ptext(op[k]))         # 同一句在舊範本出現好幾次：有勾的那次優先
                score = r - 0.3 * abs(k / nO - j / nT) + (0.3 if ticked else 0)
                if short:                                # 短選項（「設計」「總包價法」）：看前面幾段是不是同一條、同一個附件
                    cr = difflib.SequenceMatcher(None, _ctx(ob, k), _ctx(tb, j), autojunk=False).ratio()
                    if cr < 0.25 and abs(k / nO - j / nT) > 0.05:   # 前後文對不上、位置也差很遠：寧可列給人看，不亂勾
                        continue
                    score += 0.6 * cr
                pairs.append((score, k, j))
    pairs.sort(reverse=True)                                   # 最像的先配，一段只配一次
    match, used = {}, set()
    for r, k, j in pairs:
        if k not in match and j not in used:
            match[k] = j
            used.add(j)
    for k in todo:
        o = M.ptext(op[k])
        if k not in match:
            if any(c in BOX_F for c in o) or re.search(r"○{2,}", o):
                rep["沒搬到"].append(o.strip()[:80])
            continue
        j = match[k]
        new, n = _carry(M.ptext(tp[j]), o)
        if n:
            M.set_text(tp[j], new)
            rep["搬了"] += n
        elif any(c in BOX_F for c in o) and not any(c in BOX_F for c in M.ptext(tp[j])):
            rep["沒搬到"].append(o.strip()[:80])
    T.save(str(new_path))
    return rep
