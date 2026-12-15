"""Word 段落文字的讀寫與標色（從阿標 eq/wordx.py 摘出 tplupdate 用得到的部分）。"""
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

MARK = "0000FE"


def _run_text(r):
    return "".join(t.text or "" for t in r.findall(qn("w:t")))


def _set_run_text(r, text):
    ts = r.findall(qn("w:t"))
    if not ts:
        t = OxmlElement("w:t")
        r.append(t)
        ts = [t]
    for extra in ts[1:]:
        r.remove(extra)
    ts[0].text = text
    ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _owner_p(r):
    a = r.getparent()
    while a is not None and a.tag != qn("w:p"):
        a = a.getparent()
    return a


def _text_runs(p):
    return [r for r in p.iter(qn("w:r")) if _owner_p(r) is p and r.findall(qn("w:t"))]


def _mark_blue(r):
    rpr = r.find(qn("w:rPr"))
    if rpr is None:
        rpr = OxmlElement("w:rPr")
        r.insert(0, rpr)
    c = rpr.find(qn("w:color"))
    if c is None:
        c = OxmlElement("w:color")
        rpr.append(c)
    c.set(qn("w:val"), MARK)
    for k in ("w:themeColor", "w:themeShade", "w:themeTint"):
        if c.get(qn(k)) is not None:
            del c.attrib[qn(k)]


def _mark_rev(r):
    """工程會範本修正帶進來的字：藍字＋黃底。"""
    _mark_blue(r)
    rpr = r.find(qn("w:rPr"))
    hl = rpr.find(qn("w:highlight"))
    if hl is None:
        hl = OxmlElement("w:highlight")
        after = ("u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
                 "specVanish", "oMath")                    # Word 規定的順序：highlight 要在這些前面
        nxt = next((e for e in rpr if e.tag in {qn("w:" + x) for x in after}), None)
        if nxt is not None:
            nxt.addprevious(hl)
        else:
            rpr.append(hl)
    hl.set(qn("w:val"), "yellow")


def paragraph_text(p):
    return "".join(_run_text(r) for r in _text_runs(p))
