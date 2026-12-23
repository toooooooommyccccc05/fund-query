"""發布前檢查：--rules 測試比對與命名規則；不加參數則檢查產生好的 data/ 與 docs/。有問題就以 1 結束，網站不更新。"""
import json
import re
import sys
from collections import Counter
from pathlib import Path

import blackrock_funds as bf

ROOT = Path(__file__).resolve().parent


def rules():
    def fund(nav_day, nav):
        return {"SHZ18": {"中文名稱": "貝萊德世界黃金基金 A2 美元", "計價幣別": "美元", "淨值日期": nav_day, "淨值": nav}}

    def match(state, master, day, nav):
        r = {"元大證代號": "W1", "名稱": "貝萊德世界黃金基金 A2 美元", "幣別": "美元", "淨值日期": day, "淨值": nav}
        bf.match_by_name(master, [r], state)
        return r.get("MoneyDJ代號", "")

    s = {}
    assert match(s, fund("2026/12/21", "91.24"), "2026/12/22", "91.39") == "", "日期不同不可直接採用"
    assert match(s, fund("2026/12/22", "91.39"), "2026/12/23", "92.00") == "SHZ18", "隔天 MoneyDJ 跟上後應核對成功"
    assert match(s, fund("2026/12/23", "50"), "2026/12/24", "93.00") == "SHZ18", "核對過的應沿用"
    assert match({}, fund("2026/12/22", "50"), "2026/12/22", "91.39") == "", "淨值不同不可採用"
    p = bf.parse_name("貝萊德歐洲價值型基金A4歐元")
    assert bf.display_name(p, False, "年配").endswith("A4 歐元年配息")
    assert bf.display_name(p, False, "月配").endswith("A4 歐元月配息")
    assert bf.display_name(bf.parse_name("貝萊德世界黃金基金A2美元"), False, "").endswith("A2 美元累積")
    print("規則測試通過")


def site():
    from openpyxl import load_workbook
    bad = []
    data = json.loads((ROOT / "data" / "last.json").read_text("utf-8"))
    total = 0
    for b in bf.QUERY_BANKS:
        rows = data["rows"].get(b, [])
        total += len(rows)
        if len(rows) < 20:
            bad.append(f"{b} 只有 {len(rows)} 檔")
        for k in ("name", "fund", "cur", "fee", "risk", "code", "mdj", "got"):
            n = sum(not r.get(k) for r in rows)
            if n:
                bad.append(f"{b} 有 {n} 檔缺 {k}")
        dup = [c for c, n in Counter(r["code"] for r in rows).items() if n > 1]
        if dup:
            bad.append(f"{b} 代碼重複：{dup[:5]}")
        odd = [r["code"] for r in rows if r["risk"] not in bf.RISK_LEVEL and r["risk"] != bf.CTBC_NEW_RISK]
        if odd:
            print(f"::warning::{b} 有 {len(odd)} 檔風險等級無法辨識：{odd[:5]}")
        if len(odd) > max(5, 0.05 * len(rows)):
            bad.append(f"{b} 有 {len(odd)} 檔風險等級無法辨識")
        for r in rows:
            if r["rate"] is not None and not (isinstance(r["rate"], (int, float)) and 0 <= r["rate"] <= 40):
                bad.append(f"{b} {r['code']} 配息率異常：{r['rate']}")
            if r["date"] and not re.fullmatch(r"\d{4}/\d\d/\d\d", r["date"]):
                bad.append(f"{b} {r['code']} 配息基準日異常：{r['date']}")
            if "\ufffd" in r["name"]:
                bad.append(f"{b} {r['code']} 名稱有亂碼")
    page = (ROOT / "docs" / "index.html").read_text("utf-8")
    m = re.search(r"^const D=(.*?),\$=i=>", page, re.M)
    if not m or len(json.loads(m[1])["rows"]) != total:
        bad.append("網頁內的資料筆數與 data/last.json 不符")
    wb = load_workbook(ROOT / "docs" / "fund-query.xlsx", read_only=True)
    if not {"查詢", "抓取日期", "查詢資料"} <= set(wb.sheetnames) or sum(1 for _ in wb["查詢資料"].iter_rows()) != total + 1:
        bad.append("Excel 工作表或筆數不符")
    for name, day, _, note in bf.source_dates(data["meta"]):
        print(f"{name}：{day}{'　' + note if note else ''}")
    if bad:
        print("\n".join("::error::" + x for x in bad[:30]))
        sys.exit(1)
    print(f"網站檢查通過，共 {total} 檔")


if __name__ == "__main__":
    rules() if "--rules" in sys.argv else site()
