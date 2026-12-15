"""查工程會「招標相關文件及表格」各範本目前最新版，下載到 tools/pcc/（每次打包前跑一次）。
用法：python tools/pcc_check.py            → 列出最新版次、下載最新版 Word 與修正對照表
只讀工程會公開網頁，不送出任何機關或案件資料。"""
import json, pathlib, re, sys, urllib.parse, urllib.request, html

sys.stdout.reconfigure(encoding="utf-8")
HERE = pathlib.Path(__file__).resolve().parent
OUT = HERE / "pcc"
OUT.mkdir(exist_ok=True)
UA = {"User-Agent": "Mozilla/5.0"}

# 大禮包範本庫用到的工程會範本
EIDS = {
    "投標須知範本": 9808,
    "參考最有利標精神投標須知範本": 9809,
    "工程採購契約範本": 9812,
    "統包工程採購契約範本": 9813,
    "財物採購契約範本": 9815,
    "勞務採購契約範本": 9816,
    "公共工程技術服務契約範本": 9817,
    "投標廠商聲明書": 9830,
    "採購契約範本附記條款特別聲明": 10012,
}


def get(url):
    return urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=60).read()


def links(eid):
    h = get(f"https://www.pcc.gov.tw/content/index?type=C&eid={eid}").decode("utf-8", "ignore")
    out = []
    for m in re.finditer(r'href="(https://www\.pcc\.gov\.tw/downloadFile\?[^"]+)"', h):
        u = html.unescape(m.group(1))
        q = urllib.parse.parse_qs(urllib.parse.urlparse(u).query)
        out.append((q.get("sname", [""])[0], u))
    return out


def main():
    found = {}
    for name, eid in EIDS.items():
        ls = links(eid)
        word = [(s, u) for s, u in ls if re.search(r"\.docx?$", s, re.I)]
        main_ = [x for x in word if not x[0].startswith("修正")]
        if not main_:
            print(f"{name}：找不到下載連結（網站可能改版）"); continue
        sname, url = main_[0]                                   # 頁面最上方那一筆＝最新版
        ver = (re.findall(r"(1\d{6})", sname) or ["?"])[0]
        diff = next((x for x in word if x[0].startswith("修正") and ver in x[0]), None)
        ext = pathlib.Path(sname).suffix
        p = OUT / f"{name}_{ver}{ext}"
        if not p.exists():
            p.write_bytes(get(url))
        if diff:
            dp = OUT / f"{name}_{ver}_修正對照表{pathlib.Path(diff[0]).suffix}"
            if not dp.exists():
                dp.write_bytes(get(diff[1]))
        found[name] = {"ver": ver, "file": p.name, "sname": sname}
        print(f"{name}：最新 {ver}　{sname}")
    (OUT / "latest.json").write_text(json.dumps(found, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
