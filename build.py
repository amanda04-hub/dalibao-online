"""把大禮包（通用版 MD＋範本庫）包進一個網頁檔：大禮包線上版.html，另存一份 site/index.html（GitHub 網頁用）。
用法：python build.py [大禮包通用版MD資料夾]（沒給就用專案裡的 source/通用版MD）"""
import base64, json, pathlib, sys

HERE = pathlib.Path(__file__).resolve().parent
SRC = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "source" / "通用版MD"
LIB = HERE / "build" / "範本庫"

# 每次打包都先連到工程會查最新版、把範本換新（連不上就停，不產出沒查過的版本）
sys.path.insert(0, str(HERE / "tools"))
import update_templates  # noqa: E402
VER = update_templates.run(SRC / "範本庫", LIB)
VER_BY_PATH = {r["路徑"]: r for r in VER["範本"]}

tpl = []
for setdir in sorted(p for p in LIB.iterdir() if p.is_dir()):
    key = setdir.name[0]
    for f in sorted(setdir.rglob("*")):
        if f.suffix not in (".docx", ".xlsx") or f.name.startswith("~$"):
            continue
        parts = f.relative_to(setdir).parts
        shared = len(parts) == 1                       # 放在套別最上層的（審標、決標結果通知）：每一套都用得到
        item = {"set": "ALL" if shared else key, "stage": "" if shared else parts[0],
                "sub": "/".join(parts[1:-1]), "name": f.name,
                "b": base64.b64encode(f.read_bytes()).decode()}
        v = VER_BY_PATH.get(str(f.relative_to(LIB)).replace("\\", "/"))
        if v:
            item["ver"] = {k: v.get(k) for k in ("狀態", "範本", "原版次", "最新版", "說明", "工程會大幅修正")}
            item["ver"]["要人看"] = len(v.get("要人看", []))
            item["ver"]["要人看明細"] = [(m.get("新版") or m.get("大禮包") or "")[:60] for m in v.get("要人看", [])]
        tpl.append(item)
# 同名的共用檔只留一份
seen, uniq = set(), []
for t in tpl:
    k = (t["set"], t["stage"], t["sub"], t["name"])
    if k not in seen:
        seen.add(k); uniq.append(t)
mds = [{"name": p.name, "text": p.read_text(encoding="utf-8")} for p in sorted(SRC.glob("*.md"))]

data = "<script>window.CHECKED=" + json.dumps(VER["查核日期"]) + ";window.TPL=" + json.dumps(uniq, ensure_ascii=False) + ";window.MD=" + json.dumps(mds, ensure_ascii=False).replace("</", "<\\/") + ";</script>"
merge_js = "<script>" + (HERE / "src" / "merge.js").read_text(encoding="utf-8") + "</script>"
page = (HERE / "src" / "app.html").read_text(encoding="utf-8").replace("<!--DATA-->", data + merge_js)
out = HERE / "大禮包線上版.html"
out.write_text(page, encoding="utf-8")
site = HERE / "site"
site.mkdir(exist_ok=True)
(site / "index.html").write_text(page, encoding="utf-8")
update_templates.export_pcc(site / "pcc")          # 「沿用舊案」用的工程會各版條文（網頁連線時才讀）
# 舊格式一次轉檔小工具（.bat 要用 CRLF；包成 zip 下載，瀏覽器才不會擋）
import zipfile  # noqa: E402
bat = (HERE / "src" / "轉新格式.bat").read_text(encoding="utf-8").replace("\r\n", "\n").replace("\n", "\r\n")
with zipfile.ZipFile(site / "轉新格式.zip", "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("轉新格式.bat", bat.encode("utf-8"))
print(f"{len(uniq)} 份範本、{len(mds)} 份 md → {out}（{out.stat().st_size / 1e6:.1f} MB）")
