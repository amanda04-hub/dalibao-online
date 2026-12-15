"""每次自動更新後：跟上次比，工程會範本有沒有換新版、有沒有新的「要人看」。
有變動就寫 build/issue.md（GitHub 會開一則 issue，寄信通知專案擁有者）。
不管有沒有變動都更新 state/版次.json（含查核日期），每週都有一次提交，GitHub 才不會停掉排程。"""
import json
import os
import pathlib
import sys

sys.stdout.reconfigure(encoding="utf-8")
ROOT = pathlib.Path(__file__).resolve().parent.parent
rep = json.loads((ROOT / "build" / "範本更新紀錄.json").read_text(encoding="utf-8"))
state_p = ROOT / "state" / "版次.json"
old = json.loads(state_p.read_text(encoding="utf-8")) if state_p.exists() else None


def fmt(v):
    return f"{v[:3]}.{int(v[3:5])}.{int(v[5:])}" if v and len(v) == 7 else (v or "")


now = {r["路徑"]: {"最新版": r["最新版"], "狀態": r["狀態"],
                   "要人看": [(m.get("新版") or m.get("大禮包") or "")[:80] for m in r.get("要人看", [])]}
       for r in rep["範本"]}
lines = []
if old is not None:
    for path, n in now.items():
        o = old.get("範本", {}).get(path)
        name = path.split("/")[-1]
        if not o or o["最新版"] != n["最新版"]:
            lines.append(f"- **{path[0]} 套 {name}**：工程會出了新版 {fmt(o['最新版']) if o else ''} → **{fmt(n['最新版'])}**，網頁已自動換新。")
        new_items = [x for x in n["要人看"] if x not in (o or {}).get("要人看", [])]
        if new_items:
            lines.append(f"- **{path[0]} 套 {name}**：有 {len(new_items)} 處勾選或填寫沒有自動搬過去，要人看：")
            lines += [f"  - {x}" for x in new_items]

state_p.parent.mkdir(exist_ok=True)
state_p.write_text(json.dumps({"查核日期": rep["查核日期"], "範本": now}, ensure_ascii=False, indent=1), encoding="utf-8")

changed = bool(lines)
if changed:
    body = ["工程會範本有更新，大禮包線上版已經自動換成新版。", "",
            *lines, "",
            "網頁上的使用者打開就是新版，不用做任何事。",
            "上面列為「要人看」的地方，使用者產出文件時也會在「請先看我.txt」看到；如果想讓它以後自動處理，可以請 Claude 調整。"]
    (ROOT / "build" / "issue.md").write_text("\n".join(body), encoding="utf-8")
    (ROOT / "build" / "issue_title.txt").write_text(f"工程會範本有更新（{rep['查核日期']}）", encoding="utf-8")
print("有變動" if changed else "沒有變動", f"（{rep['查核日期']}）")
if os.environ.get("GITHUB_OUTPUT"):
    with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as f:
        f.write(f"changed={'true' if changed else 'false'}\n")
