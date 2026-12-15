"""範本版次：從檔名或內文找「114.12.31版」這類寫法（從阿標 eq/templates.py 摘出）。"""
import re

_V7 = re.compile(r"(?<!\d)(1\d{2})(\d{2})(\d{2})(?!\d)")
_VTXT = re.compile(r"(1\d{2})\s*[.．/年]\s*(\d{1,2})\s*[.．/月]\s*(\d{1,2})\s*日?\s*(?:修正)?\s*(?:版|修正)")


def fmt_ver(v):
    """1150727 → 115.7.27（工程會寫法）"""
    return f"{v[:3]}.{int(v[3:5])}.{int(v[5:])}" if v and len(v) == 7 else (v or "")


def _ver_of(name, text):
    m = _V7.search(name)
    if m and 1 <= int(m.group(2)) <= 12 and 1 <= int(m.group(3)) <= 31:
        return "".join(m.groups()), "檔名"
    vs = []
    for m in _VTXT.finditer(text or ""):
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            vs.append(f"{y}{mo:02d}{d:02d}")
    return (max(vs), "內文") if vs else ("", "")
