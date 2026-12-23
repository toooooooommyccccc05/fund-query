"""更新異常時自動開 GitHub Issue，恢復後自動關閉。由「更新基金資料」最後一步執行，不需要手動跑。

兩個專案（fund-query、fund-portfolio）各有一份相同的檔案，要改請兩邊一起改。

用法一：python alert.py <這次工作的結果 success/failure>
- 工作失敗：Issue 附上執行紀錄連結
- 工作成功但 data/health.json 有異常或提醒：列出哪裡、發生什麼、怎麼處理
- 全部正常：關閉先前的 Issue
用法二：python alert.py --watch
- 由「互相監看」每天執行：讀另一個網站的 health.json，打不開或太久沒更新就在本專案開 Issue
  （對方的排程整個停掉時，對方自己不會發通知，所以要由這邊看）
同一種狀況同一時間只有一張 Issue；內容有變才留言，不會每次更新都寄信。
"""
import json
import os
import subprocess
import sys
import time
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

TITLE = "資料更新異常，需要處理"
WATCH_TITLE = "另一個網站很久沒更新，需要處理"
ROOT = Path(__file__).resolve().parent


def gh(*args, check=True):
    r = subprocess.run(["gh", *args], capture_output=True, text=True)
    if check and r.returncode:
        sys.exit(f"gh {args[0]} {args[1]} 失敗：{r.stderr.strip()}")
    return r.stdout.strip()


def body(status, health, run_url):
    """回傳 Issue 內容；一切正常時回傳空字串。"""
    problems, notes = health.get("problems", []), health.get("notes", [])
    lines = []
    if status != "success":
        lines += ["## 這次更新沒有完成", "", "網站維持上一版，沒有被改動。",
                  f"請看[執行紀錄]({run_url})裡第一個紅色 ✗ 的步驟，再對照 README 的「交接急救手冊」。", ""]
    else:
        for title, items in (("異常（網頁沿用上一版資料）", problems), ("提醒（不影響其他資料）", notes)):
            if items:
                lines += [f"## {title}", ""] + [f"- **{x['name']}**：{x['why']}\n  - 處理：{x['fix']}" for x in items] + [""]
    return "\n".join(lines) + "\n恢復正常後，這張 Issue 會自動關閉。" if lines else ""


def watch(peer, get=None, now=None, wait=20):
    """檢查另一個網站，回傳 Issue 內容；正常時回傳空字串。內容不寫「幾天」，避免每天都留言。"""
    get = get or (lambda url: urllib.request.urlopen(url, timeout=30).read())
    now = now or datetime.now(timezone(timedelta(hours=8)))
    why = f"{peer} 打不開，或缺少 health.json。"
    for i in range(3):
        try:
            h = json.loads(get(peer.rstrip("/") + "/health.json"))
            day = datetime.fromisoformat(h["checked"][:10]).replace(tzinfo=now.tzinfo)
            if (now - day).days < h["max_age_days"]:
                return ""
            why = f"{peer} 從 {h['checked'][:10]} 之後就沒有更新，可能是排程停了。"
            break
        except Exception as e:  # 連不上、找不到檔案、內容不對
            print(f"第 {i + 1} 次讀取失敗：{e}")
            time.sleep(wait if i < 2 else 0)
    return "\n".join(["## 另一個網站沒有正常更新", "", why, "", "處理方式：", "",
                      "1. 打開**那個專案**的 Actions 分頁，點「更新基金資料」。看到黃色的「This scheduled workflow is disabled」就按 **Enable workflow**。",
                      "2. 按 **Run workflow** 手動跑一次。",
                      "3. 專案搬家、網址變了的話，改本專案設定檔裡另一個網站的網址（fund-query 是 `sources.yaml` 的 `portfolio_url`，fund-portfolio 是 `config.py` 的 `QUERY_URL`）。",
                      "", "恢復正常後，這張 Issue 會自動關閉。"])


def main():
    repo = os.environ["GITHUB_REPOSITORY"]
    run_url = f"{os.environ.get('GITHUB_SERVER_URL', 'https://github.com')}/{repo}/actions/runs/{os.environ['GITHUB_RUN_ID']}"
    if sys.argv[1] == "--watch":
        peer = json.loads((ROOT / "docs" / "health.json").read_text("utf-8")).get("peer")
        return sync(repo, run_url, WATCH_TITLE, watch(peer) if peer else "")
    path = ROOT / "data" / "health.json"
    sync(repo, run_url, TITLE, body(sys.argv[1], json.loads(path.read_text("utf-8")) if path.exists() else {}, run_url))


def sync(repo, run_url, title, text):
    """text 有內容：開單或更新；空白：關閉先前的單。"""
    found = [x for x in json.loads(gh("issue", "list", "-R", repo, "--state", "open", "--limit", "100", "--json", "number,title,body")) if x["title"] == title]
    if not text:
        for x in found:
            gh("issue", "close", str(x["number"]), "-R", repo, "--comment", f"已恢復正常（[這次更新]({run_url})）。")
        print(f"正常{'，已關閉 Issue' if found else ''}")
    elif not found:
        url = gh("issue", "create", "-R", repo, "--title", title, "--body", text)
        gh("issue", "edit", url, "--add-assignee", repo.split("/")[0], check=False)  # 指派給擁有者會寄信；組織帳號不能指派，略過
        print(f"::warning::已開 Issue：{url}")
    else:
        n, strip = str(found[0]["number"]), lambda s: s.replace("\r", "").split("actions/runs/")[0].strip()
        if strip(found[0]["body"]) != strip(text):
            gh("issue", "edit", n, "-R", repo, "--body", text)
            gh("issue", "comment", n, "-R", repo, "--body", f"狀況有變，內容已更新（[這次更新]({run_url})）。")
        print(f"::warning::Issue #{n} 仍未解決")


if __name__ == "__main__":
    main()
