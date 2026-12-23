"""跑爬蟲並產生 docs/（GitHub Pages 內容）。

--publish-only：不抓網站，用上次完整更新存下的 data/latest.xlsx 重建網頁與 Excel（改版面、格式時用，1～2 分鐘）。

資料閘門：逐家檢查筆數、空白欄位、風險等級（門檻在 sources.yaml 的 gate）。不合格的通路沿用 data/last.json 內
上次成功的資料，其他通路照常更新；異常寫進 data/health.json，由 alert.py 開 Issue，並在網頁標示。
確認資料真的變少時：Actions → 更新基金資料 → Run workflow → 選擇要放行的通路。
"""
import html
import json
import os
import re
import shutil
import sys
from collections import Counter
from datetime import datetime, timedelta, timezone
from pathlib import Path

import blackrock_funds as bf

ROOT = Path(__file__).resolve().parent
STATE, HISTORY, LATEST = ROOT / "data" / "last.json", ROOT / "data" / "dividends.json", ROOT / "data" / "latest.xlsx"
KNOWN = ROOT / "data" / "yuantasec_known.json"  # 元大證券已核對過的 MoneyDJ 代號
CTBC = ROOT / "data" / "ctbc_search.json"  # 中信人工擷取的清單（風險屬性），更新方式見 維護說明.md
CTBC_STATE = ROOT / "data" / "ctbc_state.json"  # 中信自動偵測上架的紀錄
CODE_MAP = ROOT / "data" / "moneydj_map.json"  # 國泰、北富、玉山已核對過的 MoneyDJ 代號
HEALTH = ROOT / "data" / "health.json"  # 這次更新的異常與提醒
DOCS, BUILD = ROOT / "docs", ROOT / "build"


REQUIRED = {"name": "名稱", "fund": "標的", "cur": "幣別", "fee": "收費方式", "code": "下單代碼", "mdj": "MoneyDJ 代號"}


def risk_known(r):
    return r["risk"] in bf.RISK_LEVEL or r["risk"] == bf.CTBC_NEW_RISK


def bank_problems(new, old=None, peak=0):
    """peak = 最近一段時間的最高檔數。回傳 (資料本身有問題, 與上次相差太多)；兩者都是說明文字的清單。後者可人工放行，前者不行。"""
    bad, jump = [], []
    if not new:
        return ["沒有抓到任何基金"], []
    limit = max(5, bf.GATE["max_blank_percent"] / 100 * len(new))
    for k, label in REQUIRED.items():
        n = sum(not r.get(k) for r in new)
        if n:
            bad.append(f"{n} 檔缺少{label}")
    n = sum(not risk_known(r) for r in new)
    if n > limit:
        bad.append(f"{n}／{len(new)} 檔風險等級空白或無法辨識（例如「{next(r['risk'] for r in new if not risk_known(r))}」）")
    dup = [c for c, n in Counter(r["code"] for r in new).items() if n > 1]
    if dup:
        bad.append(f"下單代碼重複：{'、'.join(dup[:5])}")
    if any("\ufffd" in r["name"] for r in new):
        bad.append("名稱有亂碼")
    if old:
        if len(new) < (1 - bf.GATE["max_drop_percent"] / 100) * len(old):
            jump.append(f"檔數由 {len(old)} 變成 {len(new)}")
        elif len(new) < (1 - bf.GATE["max_drop_percent"] / 100) * peak:
            jump.append(f"檔數逐漸減少，由 {peak}（{bf.GATE['peak_days']} 天內最高）變成 {len(new)}")
        was = {r["code"]: r["risk"] for r in old if risk_known(r) and r["risk"] != bf.CTBC_NEW_RISK}
        both = [r for r in new if r["code"] in was and risk_known(r) and r["risk"] != bf.CTBC_NEW_RISK]
        n = sum(r["risk"] != was[r["code"]] for r in both)
        if n > 10 and n > bf.GATE["max_risk_change_percent"] / 100 * len(both):
            jump.append(f"{n}／{len(both)} 檔的風險等級同時改變")
    return bad, jump


def dividend_ok(r):
    """有配息：基準日與配息率都合理；沒配息（累積型）：兩者都空白。只有其中一個代表欄位抓錯。"""
    if r["miss"]:
        return False
    if not r["date"] and r["rate"] is None:
        return True
    latest = f"{datetime.now(timezone.utc) + timedelta(days=60):%Y/%m/%d}"
    return bool(re.fullmatch(r"\d{4}/\d\d/\d\d", r["date"]) and r["date"] <= latest
                and isinstance(r["rate"], (int, float)) and 0 <= r["rate"] <= bf.GATE["max_rate"])


def recent_counts(last, b, today):
    """某通路最近 peak_days 天每次採用的檔數 [[日期, 檔數], ...]。"""
    since = f"{datetime.fromisoformat(today) - timedelta(days=bf.GATE['peak_days']):%Y-%m-%d}"
    return [x for x in last.get("counts", {}).get(b, []) if since <= x[0] < today]


def update_counts(last, by_bank, stale, today, accept):
    """記下這次採用的檔數；人工放行的通路從這次重新算起。"""
    out = {}
    for b, rows in by_bank.items():
        out[b] = [] if accept in (b, "全部") and b not in stale else recent_counts(last, b, today)
        if b not in stale:
            out[b].append([today, len(rows)])
    return out


def merge_with_last(rows, last, today, accept="", errors=None):
    """回傳 (合併後的列, 各通路資料日期, {沿用舊資料的通路: 原因}, 配息率異常說明)。today 空白 = 沒有重新抓取，日期沿用上次。
    每列的 got = 這檔基金的配息資料實際抓到的日期。"""
    errors = errors or {}
    last_run = last.get("meta", {}).get("run", "")[:10]
    old_rows = [r for rs in last.get("rows", {}).values() for r in rs]
    for r in old_rows:
        r["got"] = r.get("got") or last_run
    old_got = {r["mdj"]: r["got"] for r in old_rows}
    for r in rows:
        r["got"] = today or old_got.get(r["mdj"], last_run)
    by_bank, dates, stale = {}, {}, {}
    for b in bf.QUERY_BANKS:
        new = [r for r in rows if r["bank"] == b]
        old = last.get("rows", {}).get(b, [])
        peak = max((n for _, n in recent_counts(last, b, today)), default=0) if today else 0
        bad, jump = bank_problems(new, old, peak)
        if accept in (b, "全部"):
            jump = []
        if old and (bad or jump):
            by_bank[b], dates[b] = old, last["dates"][b]
            stale[b] = f"抓取失敗：{errors[b]}" if b in errors else "；".join(bad + jump)
            continue
        was = {r["code"]: r["risk"] for r in old if risk_known(r)}
        for r in new:  # 零星幾檔讀不到風險等級：用上次的
            if not risk_known(r):
                r["risk"] = was.get(r["code"], r["risk"])
        by_bank[b], dates[b] = new, today
    # 配息以基金為單位：優先用這次抓到的；沒抓到、欄位不完整或日期倒退，就用上次的
    good = {}
    for r in old_rows + rows:
        if dividend_ok(r) and r["date"] >= good.get(r["mdj"], {"date": ""})["date"]:
            good[r["mdj"]] = r
    for rs in by_bank.values():
        for r in rs:
            g = good.get(r["mdj"])
            if g:
                r["rate"], r["date"], r["miss"], r["got"] = g["rate"], g["date"], False, g["got"]
            elif not r["miss"]:  # 沒有可用的舊資料：寧可標「未抓到」，不顯示不完整的數字
                r["rate"], r["date"], r["miss"] = None, "", True
    paid = {r["mdj"] for r in old_rows if r["date"] and r["rate"] is not None} & {r["mdj"] for rs in by_bank.values() for r in rs}
    lost = {r["mdj"] for rs in by_bank.values() for r in rs if r["mdj"] in paid and r["got"] != today} if today else set()
    why = f"{len(lost)}／{len(paid)} 檔這次沒有取得完整的配息率，沿用上次的資料" if len(lost) > bf.GATE["max_drop_percent"] / 100 * max(1, len(paid)) else ""
    return by_bank, dates, stale, why


def merge_history(old, new):
    """配息明細逐日累積（MoneyDJ 只給最近 24 筆）：同基準日以新抓到的為準（空白欄位保留原值），新到舊排序。"""
    out = {}
    for code in sorted(old.keys() | new.keys()):
        recs = {r[0]: r for r in old.get(code, [])}
        for r in new.get(code, []):
            recs[r[0]] = [v or w for v, w in zip(r, recs.get(r[0], r))]
        out[code] = sorted(recs.values(), key=lambda r: bf._date_key(r[0]), reverse=True)
    return out


def health(meta):
    """整理成 (異常, 提醒)：name 哪裡、why 發生什麼、fix 怎麼處理。"""
    names, stale = bf.QUERY_BANKS, meta.get("stale") or {}
    base = lambda b: bf.SRC[b].get("page") or bf.SRC[b].get("base") or bf.SRC[b]["search"]  # noqa: E731
    problems = []
    if meta.get("master"):
        problems.append({"name": "MoneyDJ 主檔", "why": meta["master"],
                         "fix": f"開 {bf.SRC['彰銀']['base']} 看網站是否正常；網址有變就改 sources.yaml 的「彰銀」"})
    for b, why in stale.items():
        problems.append({"name": names[b], "why": f"{why}。網頁沿用 {meta['bank'][b]} 的資料",
                         "fix": f"先開 {base(b)} 看網站是否正常；正常就查 README「交接急救手冊」的對照表"})
    if meta.get("div_why"):
        problems.append({"name": "MoneyDJ 配息率", "why": meta["div_why"],
                         "fix": f"開 {bf.div_url('SHZ18')} 看頁面是否正常、欄名是否改變"})
    notes = [{"name": "基金未顯示", "why": x, "fix": "多半是新幣別或新的命名方式；新幣別加進 sources.yaml 的 currencies"} for x in meta.get("skipped", [])]
    notes += [{"name": "新的基金系列", "why": f"「{x}」不在分類表，暫歸「{bf.guess_asset(x)}」", "fix": "加進 sources.yaml 的 assets"} for x in meta.get("unknown", [])]
    run = datetime.fromisoformat(meta["run"][:10])
    if meta.get("ctbc") and (run - datetime.fromisoformat(meta["ctbc"])).days > bf.GATE["ctbc_max_days"]:
        notes.append({"name": "中國信託", "why": f"風險屬性是 {meta['ctbc']} 人工擷取的，已超過 {bf.GATE['ctbc_max_days']} 天", "fix": "依維護說明「更新中信清單」處理，約 5 分鐘"})
    if meta.get("div") and (run - datetime.strptime(meta["div"], "%Y/%m/%d")).days > bf.GATE["dividend_max_days"]:
        notes.append({"name": "MoneyDJ 配息", "why": f"全部基金最新的配息基準日停在 {meta['div']}，已超過 {bf.GATE['dividend_max_days']} 天",
                      "fix": f"開 {bf.div_url('SHZ18')} 看有沒有更新的配息；有的話代表頁面改版，見 README「第三步」"})
    if meta.get("ctbc_new"):
        notes.append({"name": "中國信託", "why": f"新上架 {meta['ctbc_new']} 檔的風險屬性待確認", "fix": "依維護說明「更新中信清單」處理"})
    if meta.get("ctbc_gone"):
        notes.append({"name": "中國信託", "why": f"可能已下架：{meta['ctbc_gone']}", "fix": "到中信網站確認，再依維護說明「更新中信清單」處理"})
    return problems, notes


def main():
    now = datetime.now(timezone(timedelta(hours=8)))
    last = json.loads(STATE.read_text("utf-8")) if STATE.exists() else {}
    if isinstance(last.get("meta", {}).get("stale"), list):  # 舊格式只有名稱，沒有原因
        last["meta"]["stale"] = dict.fromkeys(last["meta"]["stale"], "最近一次未取得完整資料")
    quick = "--publish-only" in sys.argv
    counts = last.get("counts", {})
    old_hist = json.loads(HISTORY.read_text("utf-8")) if HISTORY.exists() else {}
    if quick:
        if not (LATEST.exists() and last.get("meta")):
            print("::notice::還沒有 data/latest.xlsx（完整更新後才會有），這次不重建，網站維持原狀")
            return
        rows, meta = bf.load_query(LATEST)
        # 資料與上次完整更新相同：抓取日期、沿用狀態都照舊，只重新產生網頁與 Excel
        by_bank, _, _, _ = merge_with_last(rows, last, "")
        for b in last["meta"]["stale"]:  # 上次沿用舊資料的通路照舊
            by_bank[b] = last["rows"][b]
        dates, stale = last["dates"], last["meta"]["stale"]
        meta.update({k: v for k, v in last["meta"].items() if k not in ("skipped", "unknown")})
        hist = old_hist
    else:
        try:
            bf.main(["--out", str(BUILD), "--no-auto-install", "--known", str(KNOWN), "--ctbc-json", str(CTBC), "--ctbc-state", str(CTBC_STATE),
                     "--code-map", str(CODE_MAP), "--last", str(LATEST), *sys.argv[1:]])
        except SystemExit as e:  # 部分銀行失敗時程式以 1 結束，仍可用其餘資料
            print(f"爬蟲結束代碼 {e.code}")
        files = sorted(BUILD.glob("貝萊德境外基金_整合_*.xlsx"))
        if not files:
            sys.exit("沒有產生整合 Excel，網站維持原狀")
        rows, meta = bf.load_query(files[-1])
        today, accept = f"{now:%Y-%m-%d}", os.environ.get("ACCEPT", "")
        by_bank, dates, stale, div_why = merge_with_last(rows, last, today, accept, meta["errors"])
        counts = update_counts(last, by_bank, stale, today, accept)
        hist = merge_history(old_hist, bf.load_history(files[-1]))
    merged = [r for rs in by_bank.values() for r in rs]
    if not merged:
        sys.exit("沒有任何資料，網站維持原狀")
    if not quick:
        meta.update(run=f"{now:%Y-%m-%d %H:%M}", bank=dates, stale=stale, div_why=div_why, div=max((r["date"] for r in merged), default=""))

    got = {r["mdj"]: r["got"] for r in merged}
    meta["got"] = max(got.values())
    meta["got_old"] = {c: d for c, d in got.items() if d != meta["got"]}

    problems, notes = health(meta)
    meta["status"] = [p["name"] for p in problems]
    if not quick:
        HEALTH.write_text(json.dumps({"checked": meta["run"], "problems": problems, "notes": notes}, ensure_ascii=False, indent=1) + "\n", "utf-8")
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
    names = {}
    for r in merged:  # 統計頁把 MoneyDJ 代號換成基金名稱
        names.setdefault(r["mdj"].upper(), r["name"])
    data = {"counter": bf.COUNTER_URL, "portfolio": bf.SITE["portfolio_url"], "banks": bf.QUERY_BANKS, "names": names}
    page = (ROOT / "stats_page.html").read_text("utf-8").replace("__PORTFOLIO_URL__", html.escape(bf.SITE["portfolio_url"]))
    (DOCS / "stats.html").write_text(page.replace("/*DATA*/null", json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")), "utf-8")
    # 給另一個網站監看用：太久沒更新時，由對方的「互相監看」開 Issue
    (DOCS / "health.json").write_text(json.dumps({"checked": meta["run"], "max_age_days": bf.SITE["max_age_days"], "peer": bf.SITE["portfolio_url"]}) + "\n", "utf-8")
    STATE.parent.mkdir(exist_ok=True)
    STATE.write_text(json.dumps({"dates": dates, "counts": counts, "meta": meta, "rows": by_bank}, ensure_ascii=False, indent=0), "utf-8")
    if not quick:
        shutil.copyfile(files[-1], LATEST)
    HISTORY.write_text("{\n" + ",\n".join(f"{json.dumps(c)}: {json.dumps(h, ensure_ascii=False)}" for c, h in hist.items()) + "\n}\n", "utf-8")
    print(f"配息明細：{sum(1 for h in hist.values() if h)} 檔，共 {sum(map(len, hist.values()))} 筆")
    for b in bf.QUERY_BANKS:
        print(f"{b}: {len(by_bank[b])} 檔，資料日 {dates[b]}")
    for p in problems:
        print(f"::warning::{p['name']}：{p['why']}")


if __name__ == "__main__":
    main()
