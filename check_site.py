"""發布前檢查：--rules 測試比對與命名規則；不加參數則檢查產生好的 data/ 與 docs/。有問題就以 1 結束，網站不更新。"""
import json
import re
import sys
from pathlib import Path

import blackrock_funds as bf
import build_site as bs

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
    class Taishin:  # 台新：只列有「申購」按鈕的；整頁都沒有按鈕時要報錯，不可全部放行
        def __init__(self, button):
            self.button = button

        def fetch(self, url, **kw):
            row = "<a href=\"javascript:ChangeBaseURL('SHZB2-{0}');\">貝萊德環球資產配置</a>"
            return ((self.button + row.format("MSJ3") + row.format("MSZ1")) if "FundSearch" in url else "").encode("big5")
    detail, wait = bf.moneydj_detail, bf.time.sleep
    bf.moneydj_detail, bf.time.sleep = lambda *a: {}, lambda s: None
    try:
        assert [r["台新代號"] for r in bf.run_taishin(Taishin("<a href=\"javascript:Gen_ProductBuy('1','MSJ3');\">申購</a>"))] == ["MSJ3"]
        try:
            bf.run_taishin(Taishin(""))
        except RuntimeError:
            pass
        else:
            raise AssertionError("找不到申購按鈕時應報錯")
    finally:
        bf.moneydj_detail, bf.time.sleep = detail, wait
    gate()
    print("規則測試通過")


def gate():
    """資料閘門：壞資料要沿用上一版，而且只影響出問題的那一家。"""
    def row(b, i, **kw):
        return {"bank": b, "name": f"基金{i}", "fund": "世界科技", "cur": "美元", "fee": "後收", "code": f"{b}{i}", "mdj": f"X{i}",
                "risk": "RR4", "rate": 8.0, "date": "2026/11/27", "miss": False, **kw}

    def rows(**kw):
        return [row(b, i, **(kw if b == "玉山" else {})) for b in bf.QUERY_BANKS for i in range(50)]

    def last():
        return {"meta": {"run": "2026-12-01 07:00"}, "dates": dict.fromkeys(bf.QUERY_BANKS, "2026-12-01"),
                "rows": {b: [row(b, i, got="2026-12-01") for i in range(50)] for b in bf.QUERY_BANKS}}

    def run(new, accept=""):
        return bs.merge_with_last(new, last(), "2026-12-02", accept)

    by, dates, stale, why = run(rows())
    assert not stale and not why and set(dates.values()) == {"2026-12-02"}, "正常資料應全部更新"
    fewer = [r for r in rows() if r["bank"] != "玉山" or int(r["mdj"][1:]) < 40]
    by, dates, stale, _ = run(fewer)
    assert list(stale) == ["玉山"] and len(by["玉山"]) == 50 and dates["國泰"] == "2026-12-02", "少 20% 應只沿用該通路"
    assert not run(fewer, "玉山")[2] and len(run(fewer, "玉山")[0]["玉山"]) == 40, "人工放行後應採用新資料"
    for name, new in {"風險等級全空": rows(risk="未提供"), "代碼全空": rows(code=""), "整家抓不到": [r for r in rows() if r["bank"] != "玉山"],
                      "風險等級大量改變": rows(risk="RR5")}.items():
        assert list(run(new)[2]) == ["玉山"], name + "應沿用舊資料"
    assert "玉山" in run(rows(risk="未提供"), "全部")[2], "空白資料不可放行"
    assert not run(rows(risk="RR5"), "玉山")[2], "風險等級調整可放行"
    few = rows()
    few[0]["risk"] = "不明"
    assert run(few)[0]["彰銀" if few[0]["bank"] == "彰銀" else few[0]["bank"]][0]["risk"] == "RR4", "零星空白應用上次的補"
    for name, kw in {"配息率空白": {"rate": None}, "日期與配息率都空白": {"rate": None, "date": ""}, "日期倒退": {"date": "2026/01/01", "rate": 1.0},
                     "未來日期": {"date": "2099/01/01"}, "配息率離譜": {"rate": 999.0}, "未抓到": {"miss": True}}.items():
        by, _, stale, why = run([{**r, **kw} for r in rows()])
        assert why and not stale and all(r["rate"] == 8.0 and r["date"] == "2026/11/27" for rs in by.values() for r in rs), name + "應保留舊配息率"
    assert bs.merge_history({"X": [["2026/11/27", "a", "b", "0.1", "8"]]}, {"X": [["2026/11/27", "", "b", "", "9"]]}) == {"X": [["2026/11/27", "a", "b", "0.1", "9"]]}
    # 每次只少 6%：單看上一次都過得去，累積超過 10% 要擋下；放行後重新起算
    state, n, seen = last(), 50, []
    for day in range(2, 5):
        n -= 3
        today = f"2026-12-{day:02}"
        new = [r for r in rows() if r["bank"] != "玉山" or int(r["mdj"][1:]) < n]
        by, dates, stale, _ = bs.merge_with_last(new, state, today)
        state = {**state, "dates": dates, "rows": by, "counts": bs.update_counts(state, by, stale, today, "")}
        seen.append(len(by["玉山"]))
    assert seen == [47, 44, 44] and list(stale) == ["玉山"] and "逐漸減少" in stale["玉山"], f"慢慢變少應擋下：{seen}"
    by, _, stale, _ = bs.merge_with_last(new, state, "2026-12-08", "玉山")
    assert not stale and bs.update_counts(state, by, stale, "2026-12-08", "玉山")["玉山"] == [["2026-12-08", n]], "放行後應重新起算"
    pages = {1: [1, 2], 2: [3, 4], 3: [5]}
    calls = []

    def flaky(p):  # 每一頁第一次都回空頁
        calls.append(p)
        return pages.get(p, [5]) if calls.count(p) > 1 else []
    assert bf.all_pages(flaky, lambda x: x, 1, 0) == [1, 2, 3, 4, 5], "偶發空頁不可當成抓完"
    base = {"run": "2026-12-23 07:00", "bank": {}}
    names = lambda **kw: [x["name"] for x in bs.health({**base, **kw})[1]]  # noqa: E731
    assert names(ctbc="2026-09-01", div="2026/11/01") == ["中國信託", "MoneyDJ 配息"], "太久沒更新應提醒"
    assert not names(ctbc="2026-12-01", div="2026/11/27"), "正常時不應提醒"
    old = {f"X{i}": {"MoneyDJ代號": f"X{i}", "英文名稱": "E", "配息頻率": "年配", "淨值": "1", "淨值日期": "d"} for i in range(100)}
    m, why = bf.repair_master([], old)
    assert len(m) == 100 and why and m["X1"]["淨值"] == "", "主檔抓不到應用上次的"
    m, why = bf.repair_master([{"MoneyDJ代號": f"X{i}", "英文名稱": ""} for i in range(100)], old)
    assert not why and m["X1"]["配息頻率"] == "年配", "主檔空白欄位應用上次的補"


def site():
    from openpyxl import load_workbook
    bad = []
    data = json.loads((ROOT / "data" / "last.json").read_text("utf-8"))
    total = 0
    for b in bf.QUERY_BANKS:
        rows = data["rows"].get(b, [])
        total += len(rows)
        bad += [f"{b} {x}" for x in bs.bank_problems(rows)[0]]
        if len(rows) < 20:
            bad.append(f"{b} 只有 {len(rows)} 檔")
        bad += [f"{b} {r['code']} 配息資料異常：{r['date']} {r['rate']}" for r in rows if not r["miss"] and not bs.dividend_ok(r)]
        bad += [f"{b} {r['code']} 缺抓取日期" for r in rows if not r.get("got")]
    if "checked" not in json.loads((ROOT / "docs" / "health.json").read_text("utf-8")):
        bad.append("docs/health.json 缺少更新時間")
    page = (ROOT / "docs" / "index.html").read_text("utf-8")
    m = re.search(r"^const D=(.*?),\$=i=>", page, re.M)
    if not m or len(json.loads(m[1])["rows"]) != total:
        bad.append("網頁內的資料筆數與 data/last.json 不符")
    if "/*DATA*/null" in (ROOT / "docs" / "stats.html").read_text("utf-8"):
        bad.append("統計頁沒有帶入資料")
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
