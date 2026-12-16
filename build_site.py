"""跑爬蟲並產生 docs/（GitHub Pages 內容）。

某通路抓取失敗、或筆數比上次少 20% 以上時，沿用 data/last.json 內上次成功的資料，並在網頁標示。
"""
import json
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

import blackrock_funds as bf

ROOT = Path(__file__).resolve().parent
STATE, HISTORY = ROOT / "data" / "last.json", ROOT / "data" / "dividends.json"
DOCS, BUILD = ROOT / "docs", ROOT / "build"


def merge_with_last(rows, last, today):
    """回傳 (合併後的列, 各通路資料日期, 沿用舊資料的通路)。"""
    by_bank, dates, stale = {}, {}, []
    for b in bf.QUERY_BANKS:
        new = [r for r in rows if r["bank"] == b]
        old = last.get("rows", {}).get(b, [])
        if old and len(new) < 0.8 * len(old):
            by_bank[b], dates[b] = old, last["dates"][b]
            stale.append(b)
        else:
            by_bank[b], dates[b] = new, today
    # 配息以基金為單位：優先用這次抓到的，沒抓到（限流）才用上次的
    good = {}
    for r in [r for rs in last.get("rows", {}).values() for r in rs] + rows:
        if not r["miss"] and r["date"] >= good.get(r["mdj"], {"date": ""})["date"]:
            good[r["mdj"]] = r
    for rs in by_bank.values():
        for r in rs:
            g = good.get(r["mdj"])
            if g:
                r["rate"], r["date"], r["miss"] = g["rate"], g["date"], False
    return by_bank, dates, stale


def merge_history(old, new):
    """配息明細逐日累積（MoneyDJ 只給最近 24 筆）：同基準日以新抓到的為準，新到舊排序。"""
    out = {}
    for code in sorted(old.keys() | new.keys()):
        recs = {r[0]: r for r in old.get(code, [])}
        recs.update({r[0]: r for r in new.get(code, [])})
        out[code] = sorted(recs.values(), key=lambda r: bf._date_key(r[0]), reverse=True)
    return out


def main():
    now = datetime.now(timezone(timedelta(hours=8)))
    last = json.loads(STATE.read_text("utf-8")) if STATE.exists() else {}
    try:
        bf.main(["--out", str(BUILD), "--no-auto-install", *sys.argv[1:]])
    except SystemExit as e:  # 部分銀行失敗時程式以 1 結束，仍可用其餘資料
        print(f"爬蟲結束代碼 {e.code}")
    files = sorted(BUILD.glob("貝萊德境外基金_整合_*.xlsx"))
    if not files:
        sys.exit("沒有產生整合 Excel，網站維持原狀")
    rows, meta = bf.load_query(files[-1])
    by_bank, dates, stale = merge_with_last(rows, last, f"{now:%Y-%m-%d}")
    if "中信" not in stale and meta["ctbc"]:  # 中信清單是內建快照，日期以快照為準
        dates["中信"] = meta["ctbc"]
    merged = [r for rs in by_bank.values() for r in rs]
    if not merged:
        sys.exit("沒有任何資料，網站維持原狀")
    meta.update(run=f"{now:%Y-%m-%d %H:%M}", bank=dates, stale=stale, div=max((r["date"] for r in merged), default=""))

    hist = merge_history(json.loads(HISTORY.read_text("utf-8")) if HISTORY.exists() else {}, bf.load_history(files[-1]))
    DOCS.mkdir(exist_ok=True)
    bf.write_query_html(merged, meta, DOCS / "index.html", hist)
    from openpyxl import Workbook, load_workbook
    xlsx = DOCS / "fund-query.xlsx"
    Workbook().save(xlsx)
    bf.add_query_sheets(merged, meta, xlsx)
    wb = load_workbook(xlsx)
    del wb["Sheet"]
    wb.save(xlsx)
    (DOCS / ".nojekyll").touch()
    STATE.parent.mkdir(exist_ok=True)
    STATE.write_text(json.dumps({"dates": dates, "rows": by_bank}, ensure_ascii=False, indent=0), "utf-8")
    HISTORY.write_text("{\n" + ",\n".join(f"{json.dumps(c)}: {json.dumps(h, ensure_ascii=False)}" for c, h in hist.items()) + "\n}\n", "utf-8")
    print(f"配息明細：{sum(1 for h in hist.values() if h)} 檔，共 {sum(map(len, hist.values()))} 筆")
    for b in bf.QUERY_BANKS:
        print(f"{b}: {len(by_bank[b])} 檔，資料日 {dates[b]}")
    if stale:
        print(f"::warning::沿用上次資料的通路：{'、'.join(stale)}")


if __name__ == "__main__":
    main()
