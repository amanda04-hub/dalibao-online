"""範本庫換成工程會最新版：每次打包前由 build.py 呼叫（也可以單獨跑）。

1. 桌面的大禮包範本庫整份複製到 build/範本庫（原檔不動）。
2. 每份工程會範本（投標須知、各類契約、投標廠商聲明書）連到工程會網站查最新版。
3. 舊版的：找出大禮包是照哪一版做的（文件上寫的版次；寫錯或沒寫就逐版比對，取最像的），
   用三方合併（merge3.py）把大禮包的勾選與填寫搬到工程會最新版上，工程會修正的段落藍字黃底。
4. 結果寫在 build/範本更新紀錄.json，網頁和「請先看我.txt」會列出來。
只讀工程會公開網頁，不送出任何機關或案件資料。連不上工程會就停下來，不產出沒查過的版本。
"""
import datetime as dt
import json
import os
import pathlib
import re
import shutil
import sys

ROOT = pathlib.Path(__file__).resolve().parent.parent
os.environ.setdefault("EQ_DATA_DIR", str(ROOT / "build" / "eqdata"))   # 工程會下載的暫存
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))      # tools/eq：從阿標借來的模組

from docx import Document  # noqa: E402
from eq import pcc  # noqa: E402
from eq.templates import _ver_of, fmt_ver  # noqa: E402
import merge3  # noqa: E402
import carry_choices  # noqa: E402

# 檔名 → 工程會範本頁面
MAP = [
    (r"投標須知", r"評選須知|評審須知|審查須知", 9808, "投標須知範本"),
    (r"統包.*契約", r"變更|封面|用印", 9813, "統包工程採購契約範本"),
    (r"工程採購契約", r"統包|變更|封面|用印", 9812, "工程採購契約範本"),
    (r"財物採購契約", r"藝文", 9815, "財物採購契約範本"),
    (r"勞務採購契約", r"藝文", 9816, "勞務採購契約範本"),
    (r"技術服務契約", r"變更", 9817, "公共工程技術服務契約範本"),
    (r"投標廠商聲明書", r"電子報價", 9830, "投標廠商聲明書"),
]
_EXT = {".docx": 0, ".doc": 1, ".odt": 2}
SINCE = "1120101"          # 補修正時往回看到這一版（112 年起的修正對照表）


def which(name):
    for inc, exc, eid, title in MAP:
        if re.search(inc, name) and not re.search(exc, name):
            return eid, title
    return None, None


def versions(eid):
    """工程會頁面上每一版的範本原檔（Word 能開的），新到舊：{版次: 檔案資訊}。"""
    best = {}
    for f in pcc.page_files(eid):
        if f["table"] or f["ext"] not in _EXT or "揭露表" in f["title"]:
            continue
        if f["ver"] not in best or _EXT[f["ext"]] < _EXT[best[f["ver"]]["ext"]]:
            best[f["ver"]] = f
    return dict(sorted(best.items(), reverse=True))


_docs = {}


def fetch(f):
    key = f["href"]
    if key not in _docs:
        _docs[key] = pcc.download(f)              # doc／odt 會轉成 docx
    return _docs[key]


def _key(s):
    s = merge3.norm(s).replace("□", "").replace("■", "")
    return re.sub(r"^[一二三四五六七八九十百]+、|^[(（][一二三四五六七八九十0-9]+[)）]|^\d+[.、]", "", s)


_stale = {}


def stale_keys(eid, vs, latest):
    """工程會舊版才有、最新版已經沒有的條文：舊版原檔的段落＋修正對照表的「現行條文」，減掉最新版有的。"""
    if eid not in _stale:
        keys = lambda p: {merge3.key(merge3.ptext(x)) for x in merge3.body_paras(Document(str(p)))}
        now = keys(fetch(vs[latest]))
        old = set()
        for v, f in list(vs.items())[1:7]:
            old |= keys(fetch(f))
        for c in pcc.changes_for(eid, SINCE)[1]:
            old |= {merge3.key(x) for x in c["舊"]}
        _stale[eid] = frozenset(k for k in old - now if len(k) >= 8)
    return _stale[eid]


def old_texts(eid, vs, latest, base_v):
    """比基準版更舊的條文原文（舊版原檔＋修正對照表的現行條文），給合併時逐段找基準用。"""
    base_keys = {merge3.key(merge3.ptext(x)) for x in merge3.body_paras(Document(str(fetch(vs[base_v]))))}
    out, seen = [], set()
    srcs = []
    for v, f in vs.items():
        if v < base_v:
            srcs += [merge3.ptext(x) for x in merge3.body_paras(Document(str(fetch(f))))]
    for c in pcc.changes_for(eid, SINCE)[1]:
        srcs += c["舊"]
    srcs += [re.sub(r"^\s*[一二三四五六七八九十百]+、", "", s) for s in srcs]     # 條號是自動編號時，段落文字沒有「二十四、」
    for s in srcs:
        k = merge3.key(s)
        if len(k) >= 8 and k not in base_keys and s not in seen:
            seen.add(s)
            out.append(s)
    return out


def stale_changes(p, changes):
    """文件裡還找得到「舊條文」原句的修正（工程會改過、這份卻還是舊的）。原句一字不差才算，避免誤改。"""
    have = {_key(merge3.ptext(x)) for x in merge3.body_paras(Document(str(p)))}
    out = []
    for c in changes:
        news = {_key(x) for x in c["新"]}
        olds = [_key(x) for x in c["舊"] if len(_key(x)) >= 12 and _key(x) not in news]
        if olds and any(o in have for o in olds):
            out.append(c)
    return out


def fill_statement(p):
    """投標廠商聲明書整份換新版時：開頭那句填回機關與案名的占位。"""
    d = Document(str(p))
    for para in merge3.body_paras(d)[:6]:
        t = merge3.ptext(para)
        if "招標採購" in t and "聲明如下" in t:
            n = re.sub(r"[╴_＿]+\s*[（(]機關[)）]", "○○○○○學校", t)
            n = re.sub(r"招標採購[╴_＿]+", "招標採購○○○○○○○○（案名）", n)
            merge3.set_text(para, n)
            break
    d.save(str(p))


def run(src, dst):
    sys.stdout.reconfigure(encoding="utf-8")
    import stat

    def _rw(func, path, _):                   # 大禮包有些檔案、資料夾是唯讀：先取消唯讀再刪
        os.chmod(path, stat.S_IWRITE)
        func(path)
    if dst.exists():
        shutil.rmtree(dst, onexc=_rw)
    shutil.copytree(src, dst)
    report = []
    for p in sorted(dst.rglob("*.docx")):
        eid, title = which(p.name)
        if not eid:
            continue
        rel = p.relative_to(dst)
        vs = versions(eid)                                            # 連不上會丟例外：整個停下來
        latest = next(iter(vs))
        ours = Document(str(p))
        v_txt, _ = _ver_of(p.name, "\n".join(x.text for x in ours.paragraphs[:40]))
        rec = {"套": rel.parts[0][0], "檔名": p.name, "路徑": str(rel).replace("\\", "/"), "範本": title,
               "文件寫的版次": v_txt, "最新版": latest}
        # 大禮包是照哪一版做的：
        # 1. 文件寫的版次在工程會網站上找得到 → 用它。
        # 2. 寫了版次但網站只剩對照表、沒有原檔 → 用下一個新一點的原檔，合併後再把兩版之間的修正補回去。
        # 3. 沒寫版次 → 逐版比對，取最像的。
        fix_from = None
        if v_txt in vs:
            base_v = v_txt
        elif v_txt and v_txt < latest and any(v > v_txt for v in vs):
            base_v = min(v for v in vs if v > v_txt)
            fix_from = v_txt
        else:
            base_v = max(((merge3.similarity(Document(str(fetch(f))), ours), v) for v, f in list(vs.items())[:6]))[1]
        sim = merge3.similarity(Document(str(fetch(vs[base_v]))), ours)
        rec.update({"原版次": base_v, "相似度": round(sim, 3)})
        if base_v == latest and sim >= 0.7:
            rec["狀態"] = "最新"
            if not v_txt:                                            # 版次被占位成「○○○.○○.○○」：寫回真正的版次
                for para in merge3.body_paras(ours)[:6]:
                    t = merge3.ptext(para)
                    if re.search(r"○{3}\.○{2}\.○{2}", t):
                        merge3.set_text(para, re.sub(r"○{3}\.○{2}\.○{2}", fmt_ver(latest), t))
                        ours.save(str(p))
                        break
        elif title == "投標廠商聲明書" and v_txt not in vs:
            shutil.copy2(fetch(vs[latest]), p)                       # 舊版原檔找不到：整份換成新版，開頭填回占位
            fill_statement(p)
            rec["狀態"] = "整份換成新版"
        elif sim < 0.7 or merge3.similarity(Document(str(fetch(vs[base_v]))), Document(str(fetch(vs[latest])))) < 0.7:
            # 文件跟網站上任何一版都對不太起來，或工程會這次幾乎整份改寫：
            # 直接用工程會最新版原檔，只把原本的勾選與填空搬過去（逐段合併在這種情況會配錯段落）
            shutil.copy2(fetch(vs[latest]), p)
            c = carry_choices.carry(src / rel, p)                    # 原本的勾選與填空搬到新版
            rec["狀態"] = "改用工程會最新版，勾選已搬過來"
            rec["搬過來的勾選填寫"] = c["搬了"]
            rec["要人看"] = [{"情形": "大禮包原本勾選或填寫的這段，新版找不到對應的地方", "大禮包": x} for x in c["沒搬到"]]
        else:
            r = merge3.merge(fetch(vs[base_v]), p, fetch(vs[latest]), p, stale=stale_keys(eid, vs, latest),
                             recent=frozenset(merge3.key(x) for c in pcc.changes_for(eid, SINCE)[1] for x in c["新"]),
                             olds=old_texts(eid, vs, latest, base_v))
            # 保險：文件寫的版次不一定對（有的內容比寫的還舊），合併時可能把舊條文帶回來。
            # 把近幾年每一版修正對照表都套一次：文件裡還找得到舊條文的，換成新條文（找不到就是已經是新的）。
            from eq import tplupdate
            _, ch = pcc.changes_for(eid, min(fix_from or base_v, SINCE))
            stale = stale_changes(p, [c for c in ch if c["版次"] <= latest])
            fx = tplupdate.apply(p, stale) if stale else {"done": [], "manual": []}
            r["補回的修正"] = fx["done"]
            if r.get("工程會大幅修正"):                                # 條文大改：逐條把原本的勾選與填空搬過去
                c = carry_choices.carry(src / rel, p)
                r["搬過來的勾選填寫"] = c["搬了"]
                r["要人看"] = [m for m in r["要人看"] if "搬不過去" not in m["情形"] and "刪掉了這段" not in m["情形"]
                              and "刪掉的段落" not in m["情形"]]
                r["要人看"] += [{"情形": "大禮包原本勾選或填寫的這段，新版找不到對應的地方", "大禮包": x} for x in c["沒搬到"]]
            # 最後核對：近幾年每一條工程會修正的新條文，文件裡都要有（勾選項目學校可以刪，不算）
            have = {merge3.key(merge3.ptext(x)) for x in merge3.body_paras(Document(str(p)))}
            blank = lambda s: re.sub(r"[_＿╴○]+", "", s)
            text = blank("".join(have))
            now = {merge3.key(merge3.ptext(x)) for x in merge3.body_paras(Document(str(fetch(vs[latest]))))}
            for c in ch:
                if c["版次"] > latest:
                    continue
                for line in c["新"]:
                    k = merge3.key(line)
                    # 只核對最新版還有的主要條文；選項、子項、註（學校可依個案刪）不算
                    if (len(k) >= 12 and k in now and not re.match(r"\s*[□■(（\[［A-Za-z0-9註]", line)
                            and not (blank(k)[:15] in text and blank(k)[-15:] in text)):
                        r["要人看"].append({"情形": "工程會修正的新條文沒有出現在文件裡，請照修正對照表補上",
                                          "新版": line[:200], "對照表": c["對照表"]})
            rec.update({"狀態": "已換成新版", **r})
        print(f"{rec['套']} {p.name}：{rec['狀態']}　{fmt_ver(base_v)}（相似 {sim:.2f}）→ {fmt_ver(latest)}"
              + (f"　學校改的 {rec.get('學校改的段落')}、工程會改的 {rec.get('工程會改的段落')}、"
                 f"兩邊都改 {rec.get('兩邊都改已合併')}、要人看 {len(rec.get('要人看', []))}" if "要人看" in rec else ""))
        report.append(rec)
    out = {"查核日期": dt.date.today().isoformat(), "範本": report}
    (dst.parent / "範本更新紀錄.json").write_text(json.dumps(out, ensure_ascii=False, indent=1), encoding="utf-8")
    return out


def export_pcc(out):
    """給網頁「沿用舊案」用：每種工程會範本的最新版原檔、各版條文、舊條文與修正對照表。
    網頁在使用者電腦上用這些資料把舊案的範本換成最新版（舊案檔案不會上傳）。"""
    out.mkdir(parents=True, exist_ok=True)
    index = []
    for _, _, eid, title in MAP:
        vs = versions(eid)
        latest = next(iter(vs))
        paras = lambda f: [merge3.ptext(x) for x in merge3.body_paras(Document(str(fetch(f))))]
        chg = pcc.changes_for(eid, SINCE)[1]
        data = {"eid": eid, "title": title, "latest": latest,
                "vers": {v: paras(f) for v, f in vs.items()},
                "stale": sorted(stale_keys(eid, vs, latest)),
                "chg": [{"v": c["版次"], "舊": c["舊"], "新": c["新"], "表": c["對照表"]} for c in chg]}
        (out / f"{eid}.json").write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        shutil.copy2(fetch(vs[latest]), out / f"{eid}.docx")
        index.append({"eid": eid, "title": title, "latest": latest})
    (out / "index.json").write_text(json.dumps(index, ensure_ascii=False), encoding="utf-8")
    return index


if __name__ == "__main__":
    src = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else ROOT / "source" / "通用版MD" / "範本庫"
    run(src, ROOT / "build" / "範本庫")
