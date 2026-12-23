#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
貝萊德境外基金 × 12 家通路（7 家銀行＋凱基、永豐金、群益、元大、富邦證券）：爬蟲 + 通路查詢（單一程式碼版）

一列 = 一檔基金（MoneyDJ 代號為主鍵），彙整 彰銀 / 國泰 / 台新 / 北富 / 元大 / 玉山 / 中信 / 凱基證券 / 永豐金證券 / 群益證券 / 元大證券 / 富邦證券
的銀行代號、風險等級與 MoneyDJ 年化配息率。

產出（output 資料夾）：
    貝萊德境外基金_整合_日期.xlsx   第一頁「查詢」用下拉選單選通路與標的；其餘為整合表與各家原始資料
    基金查詢網頁.html               同樣的查詢做成網頁，雙擊開啟

用法：
    python 貝萊德基金_單檔版.py            # 全部重跑，輸出到 ./output
    python 貝萊德基金_單檔版.py --help     # 所有參數
    Colab / Jupyter：整份貼進一個儲存格執行，或上傳後 !python 貝萊德基金_單檔版.py

需求：Python 3.9 以上。缺少的套件（requests、beautifulsoup4、openpyxl、playwright）與
Playwright 的 Chromium 會在第一次執行時自動安裝（--no-auto-install 可關閉）。
執行約 15～20 分鐘（MoneyDJ 限制速度，配息頁每 3 秒一檔）。
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import html
import importlib
import importlib.util
import json
import os
import platform
import re
import ssl
import subprocess
import sys
import threading
import time
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path
from urllib.parse import quote, urlparse

VERSION = "4.0 (2026-12-23)"

def load_config() -> dict:
    import yaml
    return yaml.safe_load((Path(__file__).resolve().parent / "sources.yaml").read_text("utf-8"))


CFG = load_config()  # 網址、公司代碼、分類、門檻都在 sources.yaml
SRC, GATE, SITE = CFG["banks"], CFG["gate"], CFG["site"]

BANK_KEYS = ["chb", "cathay", "taishin", "fubon", "yuanta", "esun", "ctbc", "kgi", "sino", "capital", "yuantasec", "fbs"]
# (key, 簡稱, 工作表名, 代號欄, 風險欄, 整合表風險欄名, 抓取範圍說明)
BANKS = [
    ("chb", "彰銀", "彰化銀行", "彰銀代號", "風險等級", "彰銀風險等級", "彰銀有上架的貝萊德基金"),
    ("cathay", "國泰", "國泰世華", "國泰代號", "風險屬性(本行)", "國泰風險屬性(本行)", "基金公司 貝萊德投信（不篩配息）"),
    ("taishin", "台新", "台新", "台新代號", "風險報酬等級", "台新風險報酬等級", "境外 / 貝萊德投信(境外)（前收＋後收，不篩配息；只列有「申購」按鈕的基金）"),
    ("fubon", "北富", "台北富邦", "北富代號", "風險等級", "北富風險等級", "關鍵字「貝萊德」（前收＋後收，不含新台幣計價的境內基金）"),
    ("yuanta", "元大", "元大", "元大代號", "風險等級", "元大風險等級", "基金公司 國外-貝萊德投信"),
    ("esun", "玉山", "玉山", "玉山代號", "風險報酬等級(本行)", "玉山風險報酬等級(本行)", "基金公司 貝萊德投信（前收＋後收）"),
    ("ctbc", "中信", "中國信託", "中信代號", "風險屬性", "中信風險屬性", "基金系列 貝萊德投信（境外系列）（不篩配息）"),
    ("kgi", "凱基", "凱基證券", "凱基代號", "風險等級", "凱基風險等級", "基金公司 國外＋國內-貝萊德投信（凱基有上架者；境內全部幣別）"),
    ("sino", "永豐", "永豐金證券", "永豐代號", "風險等級", "永豐風險等級",
     "基金公司 國外＋國內-貝萊德投信（境外只取外幣申購代號；境內全部幣別）"),
    ("capital", "群益", "群益證券", "群益代號", "風險等級", "群益風險等級", "境外基金搜尋，名稱含「貝萊德」"),
    ("yuantasec", "元大證", "元大證券", "元大證代號", "風險等級", "元大證風險等級",
     "基金公司 貝萊德投信＋貝萊德(境外基金)＋(境外基金)-B；網站無 MoneyDJ 代號，以名稱＋級別＋幣別＋淨值日期＋淨值比對"),
    ("fbs", "富邦證", "富邦證券", "富邦證代號", "風險等級", "富邦證風險等級", "境外基金搜尋，名稱含「貝萊德」且有富邦代號（FM 開頭）"),
]
CHANNEL_MARKERS = ("樂退GO",)  # 同級別的特殊銷售通路代號：同一銀行重複時改用一般版
WARNING_WORDS = ("本金", "配息來源", "非投資等級", "高風險", "本基金", "警語")

# 個別網站的請求間隔（秒）；www.moneydj.com 有較嚴的限流（太快會回 429 並封鎖一段時間）
HOST_INTERVALS = {"www.moneydj.com": float(CFG["moneydj"]["interval_seconds"])}
RATE_LIMIT_WAIT = 60      # 收到 429 後暫停秒數（伺服器有給 Retry-After 則依它）
RATE_LIMIT_STRIKES = 3    # 連續幾次 429 就停止打該網站（本次執行）
HOST_FAILS = 5            # 同一網站連續幾個網址都失敗，就判定網站故障，本次不再請求

UA = ("Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/130.0 Safari/537.36")
PACKAGES = {"requests": "requests", "bs4": "beautifulsoup4", "openpyxl": "openpyxl", "playwright": "playwright", "yaml": "pyyaml"}

IN_NOTEBOOK = "ipykernel" in sys.modules
IN_COLAB = "google.colab" in sys.modules or os.path.isdir("/content") and "COLAB_RELEASE_TAG" in os.environ

for _stream in (sys.stdout, sys.stderr):  # Windows 主控台中文
    try:
        _stream.reconfigure(encoding="utf-8")
    except Exception:
        pass

_print_lock = threading.Lock()


def log(tag: str, msg: str) -> None:
    with _print_lock:
        print(f"[{datetime.now():%H:%M:%S}] [{tag}] {msg}", flush=True)


# ====================================================================== 安裝

def ensure_packages(auto: bool) -> None:
    missing = [pip for mod, pip in PACKAGES.items() if importlib.util.find_spec(mod) is None]
    if not missing:
        return
    cmd = [sys.executable, "-m", "pip", "install", *missing]
    if not auto:
        sys.exit("缺少套件，請先執行：\n  " + " ".join(cmd))
    log("setup", "安裝缺少的套件：" + " ".join(missing))
    subprocess.check_call(cmd)
    importlib.invalidate_caches()


def launch_chromium(pw, auto: bool):
    """啟動 Chromium；沒裝過就自動執行 playwright install chromium。
    Linux 以 root 執行時（Colab、Docker）連同系統函式庫一起裝（--with-deps）。"""
    try:
        return pw.chromium.launch()
    except Exception as e:  # noqa: BLE001
        msg = str(e)
        if not any(k in msg for k in ("playwright install", "Executable doesn't exist", "missing dependencies",
                                       "install-deps", "shared libraries")):
            raise
        cmd = [sys.executable, "-m", "playwright", "install"]
        if platform.system() == "Linux" and hasattr(os, "geteuid") and os.geteuid() == 0:
            cmd.append("--with-deps")
        cmd.append("chromium")
        for channel in ("msedge", "chrome"):  # 公司電腦常不能下載瀏覽器：先借用已安裝的 Edge / Chrome
            try:
                browser = pw.chromium.launch(channel=channel)
                log("setup", f"使用電腦上已安裝的 {channel}")
                return browser
            except Exception:  # noqa: BLE001
                pass
        if not auto:
            raise RuntimeError("尚未安裝 Playwright 瀏覽器，請執行：" + " ".join(cmd)) from e
        log("setup", "安裝 Playwright Chromium（約 100MB，只需一次）：" + " ".join(cmd[2:]))
        with _print_lock:
            subprocess.check_call(cmd)
        return pw.chromium.launch()


# ====================================================================== HTTP

class RateLimited(RuntimeError):
    """網站回 429 限流。"""


class Http:
    """依網站（host）排隊的 HTTP：同一網站一次一個請求、間隔 >= min_interval 秒；
    不同網站可同時進行。回應存磁碟快取（cache_hours 內有效，清單類請求不快取）。"""

    def __init__(self, cache_dir: Path, cache_hours: float, min_interval: float = 0.35):
        import requests
        from requests.adapters import HTTPAdapter

        class LenientX509Adapter(HTTPAdapter):
            # 仍驗證憑證，只關掉 Python 3.13+ 的 VERIFY_X509_STRICT（國泰憑證缺 Subject Key Identifier）
            def init_poolmanager(self, *args, **kwargs):
                ctx = ssl.create_default_context()
                ctx.verify_flags &= ~getattr(ssl, "VERIFY_X509_STRICT", 0)
                kwargs["ssl_context"] = ctx
                return super().init_poolmanager(*args, **kwargs)

        self._requests = requests
        self._adapter_cls = LenientX509Adapter
        self.cache_dir = cache_dir
        self.cache_seconds = cache_hours * 3600
        self.min_interval = min_interval
        self._local = threading.local()
        self._locks: dict[str, threading.Lock] = {}
        self._locks_guard = threading.Lock()
        self._last: dict[str, float] = {}
        self._strikes: dict[str, int] = {}
        self._fails: dict[str, int] = {}
        self.blocked: set[str] = set()   # 本次執行因限流停止的網站
        cache_dir.mkdir(parents=True, exist_ok=True)

    def _session(self):
        s = getattr(self._local, "session", None)
        if s is None:
            s = self._requests.Session()
            s.headers["User-Agent"] = UA
            s.mount("https://", self._adapter_cls())
            self._local.session = s
        return s

    def _host_lock(self, host: str) -> threading.Lock:
        with self._locks_guard:
            return self._locks.setdefault(host, threading.Lock())

    def fetch(self, url: str, *, method: str = "GET", data=None, json_body=None,
              headers: dict | None = None, cache: bool = True,
              allow_redirects: bool = True, retries: int = 5) -> bytes:
        key = json.dumps([method, url, data, json_body], ensure_ascii=False, sort_keys=True, default=repr)
        path = self.cache_dir / (hashlib.sha1(key.encode()).hexdigest() + ".bin")
        if cache and self.cache_seconds > 0 and path.exists() \
                and time.time() - path.stat().st_mtime < self.cache_seconds:
            return path.read_bytes()
        host = urlparse(url).hostname or ""
        interval = HOST_INTERVALS.get(host, self.min_interval)
        last_err = None
        attempt = 0
        while attempt < retries:
            with self._host_lock(host):
                if host in self.blocked:
                    raise RateLimited(f"{host} 限流或故障中，本次不再請求")
                wait = self._last.get(host, 0) + interval - time.time()
                if wait > 0:
                    time.sleep(wait)
                r = None
                try:
                    r = self._session().request(method, url, data=data, json=json_body, headers=headers,
                                                timeout=60, allow_redirects=allow_redirects)
                except self._requests.RequestException as e:
                    last_err = e
                finally:
                    self._last[host] = time.time()
                if r is not None and r.status_code == 429:
                    # 限流：持有該網站的鎖暫停，讓同網站的其他請求一起等
                    self._strikes[host] = self._strikes.get(host, 0) + 1
                    if self._strikes[host] >= RATE_LIMIT_STRIKES:
                        self.blocked.add(host)
                        log("http", f"{host} 連續 {RATE_LIMIT_STRIKES} 次 429，本次執行停止請求該網站")
                        raise RateLimited(f"{host} 回應 429（限流）")
                    pause = int(r.headers.get("Retry-After") or RATE_LIMIT_WAIT) if \
                        str(r.headers.get("Retry-After", "")).isdigit() else RATE_LIMIT_WAIT
                    log("http", f"{host} 回應 429（限流），暫停 {pause} 秒")
                    time.sleep(pause)
                    self._last[host] = time.time()
                    continue  # 429 不計入一般重試次數
                if r is not None:
                    self._strikes[host] = 0
                    try:
                        r.raise_for_status()
                    except self._requests.RequestException as e:
                        last_err, r = e, None
            if r is not None:
                self._fails[host] = 0
                if cache and self.cache_seconds > 0:
                    path.write_bytes(r.content)
                return r.content
            attempt += 1
            time.sleep(2 ** attempt)  # 2,4,8,16 秒後重試（網路暫斷、DNS 失敗）
        self._fails[host] = self._fails.get(host, 0) + 1
        if self._fails[host] >= HOST_FAILS:
            self.blocked.add(host)
            log("http", f"{host} 連續 {HOST_FAILS} 個網址失敗，本次執行停止請求該網站")
        raise RuntimeError(f"抓取失敗 {url}: {last_err}")


# ====================================================================== 文字處理

def big5(b: bytes) -> str:
    return b.decode("cp950", errors="replace")


def soup_of(text: str):
    from bs4 import BeautifulSoup
    return BeautifulSoup(text, "html.parser")


def nfkc(s: str | None) -> str:
    return unicodedata.normalize("NFKC", s or "").strip()


def strip_tags(s: str | None) -> str:
    return soup_of(s or "").get_text("", strip=True) if "<" in (s or "") else (s or "")


def clean_cn_name(s: str | None) -> str:
    """NFKC 轉半形，去掉括號內的警語，例如「(基金之配息來源可能為本金)」。"""
    s = nfkc(html.unescape(s or ""))
    s = re.sub(r"<span[^>]*fundname-warning[^>]*>.*?</span>", "", s, flags=re.S)
    s = strip_tags(s)

    def drop(m):
        return "" if any(w in m.group(0) for w in WARNING_WORDS) else m.group(0)
    s = re.sub(r"\([^()]*\)", drop, s)
    return re.sub(r"\s+", " ", s).strip()


def norm_en(s: str | None) -> str:
    """英文名稱比對用：小寫 → funds→fund → 去掉所有非英數字元。"""
    return re.sub(r"[^a-z0-9]", "", nfkc(s).lower().replace("funds", "fund"))


def share_class(en: str | None, cn: str | None = "") -> str:
    m = re.search(r"\b([A-Z]\d{1,2})\b", en or "") or re.search(r"([A-Z]\d{1,2})", nfkc(cn))
    return m.group(1) if m else ""


def core_cn(name: str) -> str:
    """候選查詢用：去括號內容，只留到「基金」為止的本名。"""
    s = re.sub(r"[(（][^()（）]*[)）]", "", nfkc(name))
    return s.split("基金")[0] + "基金" if "基金" in s else s


# ====================================================================== MoneyDJ

DETAIL_FIELDS = ("基金名稱", "基金英文名稱", "成立日期", "計價幣別", "風險報酬等級", "配息頻率")


def moneydj_detail(http: Http, base: str, a: str) -> dict:
    """MoneyDJ 明細頁（境外 wb01、境內 AC 開頭 wr01）：th 的下一個 td。
    網站偶爾回傳不完整的頁面（缺風險等級），缺的話不用快取重抓，最多兩次。"""
    page = "wr/wr01" if a.upper().startswith("AC") else "wb/wb01"
    out = {}
    for attempt in range(3):
        try:
            soup = soup_of(big5(http.fetch(f"{base}/w/{page}.djhtm?a={a}", cache=attempt == 0)))
        except RuntimeError as e:  # 單頁失敗不影響整家；缺太多時由資料閘門擋下
            log("明細", f"{a}：{str(e)[:120]}")
            break
        for th in soup.find_all("th"):
            k = th.get_text(strip=True)
            if k in DETAIL_FIELDS and not out.get(k):
                td = th.find_next_sibling("td")
                if td:
                    out[k] = td.get_text(" ", strip=True)
        for lab in soup.find_all("td"):  # 永豐、群益等舊版型：標題也是 td
            k = lab.get_text(strip=True)
            if k in DETAIL_FIELDS and not out.get(k):
                td = lab.find_next_sibling("td")
                if td:
                    out[k] = td.get_text(" ", strip=True)
        if out.get("風險報酬等級"):
            break
    return out


def moneydj_code_from_map(http: Http, url_tpl: str, code: str, downfiles=(2, 1, 5, 6, 7)) -> tuple[str, str]:
    """CustFundIDMap 回傳的 JS 內 fundreport.moneydj.com/...?A=<MoneyDJ代號>；依序換 DownFile 再試。
    不跟隨跳轉（最後是 PDF）。回傳 (代號, 備註)。"""
    notes = []
    for df in downfiles:
        try:
            t = big5(http.fetch(url_tpl.format(code=code, df=df), allow_redirects=False))
        except RuntimeError as e:
            notes.append(f"DownFile={df}: {e}")
            continue
        m = re.search(r"moneydj\.com/[^'\"]*?[?&]A=([A-Z0-9]+)", t, re.I) or re.search(r"A=([A-Z0-9]+)", t)
        if m:
            return m.group(1).upper(), ""
        notes.append(f"DownFile={df}: " + re.sub(r"\s+", " ", strip_tags(t))[:40])
    return "", "; ".join(notes)


def remembered(cache: dict, code: str, name: str, read) -> dict:
    """已核對過的 {代號: MoneyDJ代號…} 直接沿用，名稱有變或沒看過的才呼叫 read() 重新查。"""
    hit = cache.get(code)
    if hit and hit.get("名稱") == name and hit.get("MoneyDJ代號"):
        return {k: v for k, v in hit.items() if k != "名稱"}
    d = read()
    if d.get("MoneyDJ代號"):
        cache[code] = {"名稱": name, **{k: v for k, v in d.items() if v and k != "風險等級"}}
    return d


# ====================================================================== 1. 主檔 + 彰銀

CHB_BASE = SRC["彰銀"]["base"]
CHB_SEARCH = CHB_BASE + SRC["彰銀"]["search"]


_chb_list: list[dict] | None = None
_chb_list_lock = threading.Lock()


def chb_blackrock_list(http: Http) -> list[dict]:
    """彰銀 SearchJSON（約 9,500 筆）中名稱含「貝萊德」者；同一次執行只抓一次。"""
    global _chb_list
    with _chb_list_lock:
        if _chb_list is None:
            data = json.loads(big5(http.fetch(CHB_SEARCH, cache=False)))["ResultSet"]["Result"]
            _chb_list = [x for x in data if "貝萊德" in strip_tags(x["V3"])]
        return _chb_list


def run_master_and_chb(http: Http) -> tuple[list[dict], list[dict]]:
    """彰銀 SearchJSON 的貝萊德基金 = MoneyDJ 主檔；V29 != N/A 者 = 彰銀有上架。"""
    funds = chb_blackrock_list(http)
    master, chb = [], []
    for i, x in enumerate(funds, 1):
        v40 = x["V40"]
        code = v40.split("-")[0].upper()
        d = moneydj_detail(http, CHB_BASE, v40)
        master.append({
            "MoneyDJ代號": code,
            "中文名稱": clean_cn_name(d.get("基金名稱") or x["V3"]),
            "英文名稱": d.get("基金英文名稱", ""),
            "成立日期": d.get("成立日期", ""),
            "計價幣別": d.get("計價幣別") or x.get("V26", ""),
            "境內外": "境內" if code.startswith("AC") else "境外",
            "中文名稱(原始)": d.get("基金名稱") or strip_tags(x["V3"]),
            "主檔來源": "彰銀SearchJSON",
            "淨值日期": x.get("V1", ""), "淨值": x.get("V18", ""),
            "配息頻率": d.get("配息頻率", ""),
        })
        if x["V29"] not in ("", "N/A"):
            chb.append({
                "彰銀代號": x["V29"], "名稱": clean_cn_name(x["V3"]),
                "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": code,
                "幣別": x.get("V26", ""), "英文名稱": d.get("基金英文名稱", ""),
            })
        if i % 100 == 0:
            log("主檔", f"{i}/{len(funds)}")
    return master, chb


def load_master(xlsx: Path) -> dict[str, dict]:
    """上次成功的 MoneyDJ 主檔（data/latest.xlsx）。"""
    import openpyxl
    if not xlsx.exists():
        return {}
    it = openpyxl.load_workbook(xlsx, read_only=True)["MoneyDJ主檔"].iter_rows(values_only=True)
    head = list(next(it))
    return {r[0]: {k: "" if v is None else str(v) for k, v in zip(head, r)} for r in it if r[0]}


def repair_master(new: list[dict], old: dict[str, dict]) -> tuple[dict[str, dict], str]:
    """空白欄位用上次的補；檔數少太多就連同上次的一起用。回傳 (主檔, 異常說明)。"""
    master = {m["MoneyDJ代號"]: m for m in new}
    for code, m in master.items():
        for k in ("英文名稱", "成立日期", "計價幣別", "配息頻率"):
            m[k] = m.get(k) or old.get(code, {}).get(k, "")
    if old and len(master) < (1 - GATE["max_drop_percent"] / 100) * len(old):
        why = f"主檔由 {len(old)} 檔變成 {len(master)} 檔，改用上次的主檔補齊"
        # 淨值是上次的，不可拿來跟今天的淨值核對
        return {**{c: {**m, "淨值日期": "", "淨值": ""} for c, m in old.items()}, **master}, why
    return master, ""


def extend_master(http: Http, master: dict[str, dict], codes: set[str]) -> None:
    """銀行對到、但彰銀 SearchJSON 沒有的代號：直接抓 wb01 補進主檔。"""
    for code in sorted(c for c in codes if c and c not in master):
        d = moneydj_detail(http, CHB_BASE, code)
        if not d.get("基金名稱"):
            continue
        master[code] = {
            "MoneyDJ代號": code, "中文名稱": clean_cn_name(d["基金名稱"]),
            "英文名稱": d.get("基金英文名稱", ""), "成立日期": d.get("成立日期", ""),
            "計價幣別": d.get("計價幣別", ""), "境內外": "境內" if code.startswith("AC") else "境外",
            "中文名稱(原始)": d["基金名稱"], "主檔來源": "補抓wb01/wr01", "配息頻率": d.get("配息頻率", ""),
        }
        log("主檔", f"補進 {code} {master[code]['中文名稱']}")


# ====================================================================== MoneyDJ 配息

def div_url(code: str) -> str:
    dom = str(code).upper().startswith("AC")
    return CFG["moneydj"]["dividend_domestic" if dom else "dividend"].format(code=code)


HIST_KEEP = ("配息基準日", "除息日", "發放日", "每單位分配金額", "年化配息率%")  # 網頁展開的欄位
DIV_KEEP = ("配息基準日", "除息日", "發放日", "狀態", "每單位分配金額", "年化配息率%", "幣別", "備註")


def _date_key(s: str) -> tuple:
    return tuple(int(x) for x in re.findall(r"\d+", s)[:3])


def moneydj_dividend(http: Http, code: str) -> dict:
    """MoneyDJ 配息紀錄頁 wb05：取「配息基準日」最新的一筆。"""
    url = div_url(code)
    out = {"MoneyDJ代號": code, "網址": url}
    soup = soup_of(big5(http.fetch(url)))
    table = next((t for t in soup.find_all("table") if "配息基準日" in t.get_text()), None)
    if table is None:
        out["說明"] = "頁面找不到配息表"
        return out
    rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["th", "td"])] for tr in table.find_all("tr")]
    # 欄名去掉空白與括號後，用「包含」比對：境內頁為「年化配息率(%)」，小改名也認得
    plain = lambda s: re.sub(r"[\s()（）%％]", "", s)  # noqa: E731
    header = [next((k for k in DIV_KEEP if plain(k) in plain(h)), h) for h in rows[0]]
    data = [dict(zip(header, r)) for r in rows[1:]
            if len(r) == len(header) and re.match(r"\d{4}/\d{1,2}/\d{1,2}", r[0])]
    if not data:
        out["說明"] = rows[1][0] if len(rows) > 1 and rows[1] else "無配息資料"
        return out
    latest = max(data, key=lambda d: _date_key(d.get("配息基準日", "")))
    out.update({k: latest.get(k, "") for k in DIV_KEEP})
    out["配息紀錄筆數"] = len(data)
    out["紀錄"] = [[d.get(k, "") for k in HIST_KEEP] for d in data]
    return out


def run_dividends(http: Http, codes) -> dict[str, dict]:
    res = {}
    codes = list(codes)
    for i, c in enumerate(codes, 1):
        try:
            res[c] = moneydj_dividend(http, c)
        except RateLimited:
            res[c] = {"MoneyDJ代號": c, "網址": div_url(c), "未抓到": True,
                      "說明": "MoneyDJ 限流未抓到；稍後重跑可補（已抓到的會用快取）"}
        except RuntimeError as e:
            res[c] = {"MoneyDJ代號": c, "網址": div_url(c), "未抓到": True,
                      "說明": f"抓取失敗：{e}"[:200]}
        if i % 100 == 0:
            log("配息", f"{i}/{len(codes)}")
    return res


def rate_value(s: str):
    """年化配息率% 轉成數字（Excel 可排序）；不是數字就原樣。"""
    try:
        return float(s.replace(",", ""))
    except (AttributeError, ValueError):
        return s or ""


# ====================================================================== 2. 國泰

def all_pages(get, key, start: int, wait: float = 3) -> list:
    """依序翻頁到底。網站偶爾回傳空頁或重複頁，所以同一頁連續三次都沒有新項目才算抓完。"""
    seen, out, page, empty = set(), [], start, 0
    while True:
        new = 0
        for x in get(page):
            if key(x) not in seen:
                seen.add(key(x))
                out.append(x)
                new += 1
        if new:
            page, empty = page + 1, 0
        elif empty == 2:
            return out
        else:
            empty += 1
            time.sleep(wait)


CATHAY_SEARCH, CATHAY_DETAIL, CATHAY_MAP = (SRC["國泰"][k] for k in ("search", "detail", "map"))


def run_cathay(http: Http, cache: dict) -> list[dict]:
    """清單 JSON 已有風險等級；明細頁只在沒看過的基金、或清單沒給風險等級時才讀。"""
    total = 0

    def get(page):  # 每頁 10 筆；翻過最後一頁會重複最後一筆
        nonlocal total
        body = {"DataSource": SRC["國泰"]["data_source"], "Direction": "desc",
                "OrderBy": "FMRETURND_AR3M", "Buy": True, "Page": page,
                "Query": {"FUND_COMPANY": [SRC["國泰"]["company"]]}}
        res = json.loads(http.fetch(CATHAY_SEARCH, method="POST", json_body=body, cache=False))
        total = res.get("ShowCount") or 0
        return res["Results"]

    funds = all_pages(get, lambda x: x["CubFundId"], 0)
    if len(funds) < total:  # 網站自己寫的總檔數：翻頁途中排序變動會漏掉幾檔，再讀一輪補齊
        log("國泰", f"讀到 {len(funds)} 檔，網站寫 {total} 檔，再讀一輪")
        funds = list({x["CubFundId"]: x for x in funds + all_pages(get, lambda x: x["CubFundId"], 0)}.values())
        if len(funds) < total:
            raise RuntimeError(f"清單沒有抓齊：網站寫 {total} 檔，只讀到 {len(funds)} 檔")
    log("國泰", f"清單 {len(funds)} 檔，查 MoneyDJ 代號")

    def board(soup, label):
        span = soup.find("span", string=lambda s: s and s.strip() == label)
        lst = span.find_parent(class_="cubinvest-l-infoBoard__list") if span else None
        val = lst.select_one(".cubinvest-l-infoBoard__item--value") if lst else None
        return val.get_text(" ", strip=True) if val else ""

    def detail(fid):
        text = http.fetch(CATHAY_DETAIL.format(code=fid)).decode("utf-8", "replace")
        soup, en = soup_of(text), re.search(r"BlackRock[^<\"]{5,150}", text)
        return {"英文名稱": en.group(0).strip() if en else "", "ISIN": board(soup, "ISIN Code"),
                "成立日期": board(soup, "成立日期"), "風險等級": board(soup, "風險屬性(本行)")}

    def read(fid):
        code, note = moneydj_code_from_map(http, CATHAY_MAP, fid)
        return {**detail(fid), "MoneyDJ代號": code, "對應備註": note}

    rows = []
    for i, x in enumerate(funds, 1):
        fid, name = x["CubFundId"], clean_cn_name(x["FullName"])
        d = remembered(cache, fid, name, lambda: read(fid))
        risk = (x.get("RiskLevel_NameTC") or "").strip() or d.get("風險等級") or detail(fid)["風險等級"]
        rows.append({
            "國泰代號": fid, "名稱": name, "風險屬性(本行)": risk, "MoneyDJ代號": d.get("MoneyDJ代號", ""),
            "對應備註": d.get("對應備註", ""), "英文名稱": d.get("英文名稱", ""), "ISIN": d.get("ISIN", ""),
            "成立日期": d.get("成立日期", ""), "幣別": x.get("Currency", ""), "配息頻率": x.get("SJ_DIV_FREQ", ""),
        })
        if i % 50 == 0:
            log("國泰", f"{i}/{len(funds)}")
    return rows


# ====================================================================== 3. 台新

TAISHIN_BASE = SRC["台新"]["base"]
TAISHIN_SEARCH = TAISHIN_BASE + SRC["台新"]["search"]


def run_taishin(http: Http) -> list[dict]:
    row_re = re.compile(r"ChangeBaseURL\('([A-Z0-9]+)-([A-Z0-9]+)'\);\">(.*?)</a>", re.S)
    buyable = set()  # 清單最前面有「申購」按鈕的代號；沒有按鈕代表目前不能申購

    def get(page):
        text = big5(http.fetch(TAISHIN_SEARCH.format(page=page), cache=False))
        buyable.update(re.findall(r"Gen_ProductBuy\('[^']*','([A-Z0-9]+)'\)", text))
        return row_re.findall(text)

    listed = all_pages(get, lambda m: m[1], 1)
    if not buyable:
        raise RuntimeError("清單找不到「申購」按鈕，無法判斷哪些基金可以申購")
    funds = [m for m in listed if m[1] in buyable]
    log("台新", f"清單 {len(listed)} 檔，可申購 {len(funds)} 檔")
    rows = []
    for mdj, ts, name in funds:
        d = moneydj_detail(http, TAISHIN_BASE, f"{mdj}-{ts}")
        rows.append({"台新代號": ts, "名稱": clean_cn_name(strip_tags(name)),
                     "風險報酬等級": d.get("風險報酬等級", ""), "MoneyDJ代號": mdj.upper(),
                     "英文名稱": d.get("基金英文名稱", ""), "幣別": d.get("計價幣別", "")})
    return rows


# ====================================================================== 4. 台北富邦

FUBON_LIST, FUBON_DETAIL = SRC["北富"]["search"], SRC["北富"]["detail"]
FUBON_READY_JS = """() => {
  const r = document.querySelector('#riskRewardLevel');
  const t = r && r.textContent.trim();
  return t && t !== '--' && document.querySelector('a[href*="fundreport.moneydj.com"]');
}"""


FUBON_RETRY_WAITS = (30, 60, 120)  # 風險等級「不明」時，隔幾秒再重讀（共三輪）


def fubon_items(http: Http) -> list[dict]:
    """北富清單（XML，前收＋後收），排除境內基金與已下架的基金。"""
    body = ("pageSwitch=2&checkbox2=&checkbox1=&checkbox3=&checkbox4=&checkbox5=false"
            "&checkbox2_mo=false&checkbox1_mo=false&checkbox3_mo=false&checkbox4_mo=false"
            "&checkbox5_mo=false&radioButtonSelect=0&sortSelectOption=0"
            "&searchKeyword=" + quote(SRC["北富"]["keyword"]) + "&"
            + "&".join(f"selectBox{i}=0" for i in range(10)) + "&selectBox10=0")
    raw = http.fetch(FUBON_LIST, method="POST", data=body.encode(), cache=False,
                     headers={"Content-Type": "application/x-www-form-urlencoded; charset=UTF-8"})
    items = [{c.tag: html.unescape((c.text or "").strip()) for c in it}
             for it in ET.fromstring(raw.strip()).iter("item")]

    def keep(x):
        # 境內基金：新台幣計價，或外幣計價的證券投資信託／iShares 指數基金系列
        if x.get("CURRENCY_CODE") == "TWD" or x.get("ORG_FUND_NAME") == "貝萊德外幣計價系列":
            return False
        # 已下架：沒有淨值日期也沒有漲跌（-999）；這些明細頁全是「--」，開了只會等到逾時
        return bool(x.get("DATA_DATE")) or not x.get("DAY_VALUE", "").startswith("-999")

    kept = [x for x in items if keep(x)]
    log("北富", f"清單 {len(items)} 檔，排除境內與已下架 {len(items) - len(kept)} 檔")
    return kept


def run_fubon(http: Http, auto_install: bool, cache: dict) -> list[dict]:
    """風險等級取自清單（RAM_TYPE）。只有沒看過的基金、或清單沒給風險等級時，才開明細頁查 MoneyDJ 代號與風險等級。
    明細頁 JS 載入，用 Playwright 一次一頁依序開（同時開多頁網站會回錯風險等級）。
    網站 JS 內寫死的 API 帳密不使用。"""
    items = fubon_items(http)
    from playwright.sync_api import Error as PWError, sync_playwright

    def read_detail(browser, code: str) -> dict:
        page = browser.new_page()
        try:
            for attempt in range(3):
                try:
                    page.goto(FUBON_DETAIL.format(code=code), wait_until="domcontentloaded", timeout=60000)
                    page.wait_for_function(FUBON_READY_JS, timeout=30000)
                    break
                except PWError as e:  # 逾時或斷線：等一下再試，單頁失敗不影響整家
                    if attempt == 2:
                        return {"對應備註": f"明細頁載入失敗：{str(e).splitlines()[0][:80]}"}
                    time.sleep(5 * (attempt + 1))
            page.wait_for_timeout(500)

            def text(sel):
                loc = page.locator(sel)
                return (loc.first.text_content() or "").strip() if loc.count() else ""
            hrefs = [a.get_attribute("href") or "" for a in page.locator('a[href*="fundreport.moneydj.com"]').all()]
            codes = sorted({m.group(1).upper() for h in hrefs
                            for m in [re.search(r"[?&]A=([A-Za-z0-9]+)", h)] if m})
            return {"風險等級": text("#riskRewardLevel"), "英文名稱": text("#fundEngName"),
                    "成立日期": text("#estabDate"),
                    "MoneyDJ代號": codes[0] if len(codes) == 1 else "",
                    "對應備註": "" if len(codes) == 1 else f"公開說明書連結代號：{codes}"}
        finally:
            page.close()
            time.sleep(1)  # 網站較慢，放慢一點

    def risk_ok(d: dict, x: dict) -> bool:
        """明細頁風險等級有讀到，且與清單的 RAM_TYPE 一致（清單沒有時只看有沒有讀到）。"""
        risk = d.get("風險等級", "")
        return bool(re.fullmatch(r"P\d", risk)) and risk == (list_risk(x) or risk)

    def list_risk(x: dict) -> str:
        return "P" + x["RAM_TYPE"] if x.get("RAM_TYPE", "").isdigit() else ""

    names = {x["FUND_CODE"]: clean_cn_name(x.get("FUND_NAME", "")) for x in items}
    details: dict[str, dict] = {}
    for x in items:
        code = x["FUND_CODE"]
        if list_risk(x) and cache.get(code, {}).get("名稱") == names[code]:
            details[code] = {**remembered(cache, code, names[code], dict), "風險等級": list_risk(x)}
    unread = [x for x in items if x["FUND_CODE"] not in details]
    log("北富", f"沿用已核對的 {len(details)} 檔，用瀏覽器逐頁讀 {len(unread)} 檔")
    if unread:
        with sync_playwright() as pw:
            browser = launch_chromium(pw, auto_install)
            for i, x in enumerate(unread, 1):
                details[x["FUND_CODE"]] = read_detail(browser, x["FUND_CODE"])
                if i % 10 == 0:
                    log("北富", f"{i}/{len(unread)}")
            # 伺服器忙的時候不回傳風險等級，頁面就寫「不明」且不會再更新；等全部讀完、隔一段時間再重讀
            for wait in FUBON_RETRY_WAITS:
                again = [x["FUND_CODE"] for x in unread if not risk_ok(details[x["FUND_CODE"]], x)]
                if not again:
                    break
                log("北富", f"{len(again)} 檔風險等級未讀到或與清單不同，{wait} 秒後重讀：{'、'.join(again[:10])}")
                time.sleep(wait)
                for code in again:
                    d = read_detail(browser, code)
                    if d.get("風險等級") or not details[code].get("風險等級"):
                        details[code] = d
            browser.close()
        for x in unread:
            code = x["FUND_CODE"]
            if details[code].get("MoneyDJ代號"):
                cache.pop(code, None)
                remembered(cache, code, names[code], lambda: details[code])

    rows = []
    for x in items:
        code, listed = x["FUND_CODE"], list_risk(x)
        d, warn = details[code], ""
        if listed and not re.fullmatch(r"P\d", d.get("風險等級", "")):
            log("北富", f"{code} 重讀後仍無風險等級，採用清單的 {listed}")
            d["風險等級"] = listed
        if listed and d["風險等級"] != listed:
            warn = f"明細頁風險 {d['風險等級']} ≠ 清單 RAM_TYPE {listed}"
        rows.append({"北富代號": code, "名稱": clean_cn_name(x.get("FUND_NAME", "")),
                     "風險等級": d.get("風險等級", ""), "MoneyDJ代號": d.get("MoneyDJ代號", ""),
                     "對應備註": d.get("對應備註", ""), "英文名稱": d.get("英文名稱", ""),
                     "成立日期": d.get("成立日期", ""), "幣別": x.get("CURRENCY_CODE", ""),
                     "配息頻率": x.get("WITH_INTEREST_RATE_CHINESE", ""),
                     "系列": x.get("ORG_FUND_NAME", ""), "清單風險(RAM_TYPE)": listed, "警示": warn})
    return rows


# ====================================================================== 5. 元大

YUANTA_BASE = SRC["元大"]["base"]
YUANTA_SEARCH = YUANTA_BASE + SRC["元大"]["search"]


def run_yuanta(http: Http) -> list[dict]:
    rows = []
    for x in json.loads(big5(http.fetch(YUANTA_SEARCH, cache=False)))["ResultSet"]["Result"]:
        d = moneydj_detail(http, YUANTA_BASE, x["V40"])
        rows.append({"元大代號": x["V29"], "名稱": clean_cn_name(x["V3"]),
                     "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": x["V40"].split("-")[0].upper(),
                     "英文名稱": d.get("基金英文名稱", ""), "幣別": x.get("V26", "")})
    return rows


# ====================================================================== 6. 玉山

ESUN_CURS = set(CFG["currencies"]) | {"日幣", "新台幣", "南非蘭特"}
ESUN_SEARCH, ESUN_MAP = SRC["玉山"]["search"], SRC["玉山"]["map"]


def run_esun(http: Http, cache: dict) -> list[dict]:
    def body(page):
        return {
            "itemId": SRC["玉山"]["item_id"], "currencyType": 0,
            "parameter": {"isOrderOnline": False, "sharpeShowFlag": False, "betaShowFlag": False,
                          "asdShowFlag": False, "esgShowFlag": False, "currentPage": page,
                          "pageWidth": 677, "sortCondition": "month3", "sortOrder": "desc",
                          "tags": [SRC["玉山"]["company"] + "|subBrkrgAgncyList"],
                          "prodList": [], "doSearch": True, "isInitial": False},
            "searchCondition": {
                "keyWord": "", "themePlanList": [], "subBrkrgAgncyList": [SRC["玉山"]["company"]],
                "priceCurrList": [], "invstObjList": [],
                "dvdndAndExpns": {"dvdndFrqList": [], "cmsnFeeTypeList": []},
                "invstAreaList": [], "regAreaList": [], "fundTypList": [],
                "riskAndFlu": {"prdtRiskYieldLvlList": [],
                               "sharpeRatio": {"start": "", "end": "", "ynNoLimit": "Y"},
                               "betaRatio": {"start": "", "end": "", "ynNoLimit": "Y"},
                               "annSD": {"start": "", "end": "", "ynNoLimit": "Y"}},
                "ynEsgFundList": []},
        }

    seen, rows, page, empty = set(), [], 1, 0
    while True:  # 回傳 HTML 片段，每頁 20 筆
        soup = soup_of(http.fetch(ESUN_SEARCH, method="POST", json_body=body(page), cache=False)
                       .decode("utf-8", "replace"))
        new = 0
        for a in soup.select("a[href*=fundCode]"):  # 不靠樣式名稱：連結含基金代號、文字含「貝萊德」的那一列
            tr = a.find_parent("tr")
            if tr is None or "貝萊德" not in a.get_text():
                continue
            code = re.search(r"fundCode=([A-Za-z0-9]+)", a["href"]).group(1)
            if code in seen:
                continue
            seen.add(code)
            new += 1
            tds = tr.find_all("td", recursive=False)
            texts = [td.get_text(" ", strip=True) for td in tds]
            # 表頭比資料列多一欄，以內容辨識：「風險報酬等級（本行）」是該列唯一的 RR1~RR5
            risks = [t for t in texts if re.fullmatch(r"RR[1-5]", t)]
            name_i = next(i for i, td in enumerate(tds) if a in td.descendants)
            rows.append({"玉山代號": code, "名稱": clean_cn_name(a.get_text(strip=True)),
                         "風險報酬等級(本行)": risks[0] if len(risks) == 1 else "",
                         "幣別": next((x for x in texts if nfkc(x) in ESUN_CURS), texts[name_i + 1] if name_i + 1 < len(texts) else "")})
        if new:
            page, empty = page + 1, 0
        elif empty == 2:  # 網站偶爾回傳空頁：連續三次都沒有新基金才算抓完
            break
        else:
            empty += 1
            time.sleep(3)
    for r in rows:
        code = r["玉山代號"]
        r.update(remembered(cache, code, r["名稱"], lambda: dict(zip(("MoneyDJ代號", "對應備註"), moneydj_code_from_map(http, ESUN_MAP, code)))))
    return rows


# ====================================================================== 7. 中國信託

CTBC_PAGE, CTBC_MAP = SRC["中信"]["page"], SRC["中信"]["map"]
CTBC_KEYS = ["prodNo", "prodName", "prodRiskAttrName", "valueCurName", "dvdCycle"]


def normalize_ctbc(obj) -> list[dict]:
    """接受 {"resultList": [...]} 或 list；元素可為 list（CTBC_KEYS 順序）或 dict。"""
    lst = obj.get("resultList", obj) if isinstance(obj, dict) else obj
    return [dict(zip(CTBC_KEYS, x)) if isinstance(x, list) else x for x in lst]


def ctbc_playwright(auto_install: bool) -> list[dict] | None:
    """用 Playwright 正常操作搜尋頁並攔截回應。網站目前會擋自動化瀏覽器（APP-1053），被擋就回傳 None。
    不自行組 token、不規避防機器人機制。"""
    from playwright.sync_api import sync_playwright
    pages, total = {}, [None]

    def on_response(r):
        if "preLogin" not in r.url:
            return
        try:
            b = json.loads(r.request.post_data or "{}")
            rq = b.get("rqData") or {}
            if b.get("resource") == "/twrbo-mf/qu002/011" and rq.get("company") == "003" and not rq.get("div"):
                rs = r.json()["rsData"]
                pages[int(rq["paging"])] = rs["resultList"]
                total[0] = rs["resultCount"]
        except Exception:
            pass

    with sync_playwright() as pw:
        browser = launch_chromium(pw, auto_install)
        page = browser.new_page(locale="zh-TW", viewport={"width": 1400, "height": 900})
        page.on("response", on_response)
        page.goto(CTBC_PAGE, wait_until="networkidle", timeout=90000)
        if "APP-1053" in page.inner_text("body") or not page.locator('label[for="company_20"]').count():
            browser.close()
            return None
        page.locator('label[for="company_20"]').click()
        page.wait_for_timeout(3000)
        sel, n = page.locator(".twrbo-c-pagerSliderSelect select"), 2
        while total[0] and sum(map(len, pages.values())) < total[0] and n < 50:
            sel.select_option(str(n))
            page.wait_for_timeout(3000)
            n += 1
        browser.close()
    return [x for k in sorted(pages) for x in pages[k]] or None


CTBC_SCAN_AHEAD = SRC["中信"]["scan_ahead"]   # 往目前最大號碼之後再多查幾號
CTBC_MISS_DAYS = 3     # 連續幾天查不到才標示可能下架
CTBC_NEW_RISK = "待確認"


def run_ctbc(http: Http, ctbc_json: str | None, live: bool, auto_install: bool, state: dict | None = None) -> list[dict]:
    """中信搜尋頁不開放自動化程式，風險屬性來自人工擷取的清單；上架與否則用公開的基金文件網址（CTBC_MAP）逐號查：
    清單以外查得到的號碼 = 新上架（風險屬性待確認）；原本查得到、連續幾天查不到 = 可能下架。
    state：known = 查得到過的 {代號: MoneyDJ代號}，miss = {代號: [查不到的日期]}。"""
    state = state if state is not None else {}
    known, miss = state.setdefault("known", {}), state.setdefault("miss", {})
    funds, source = None, ""
    if ctbc_json:
        obj = json.loads(Path(ctbc_json).read_text(encoding="utf-8"))
        funds, day = normalize_ctbc(obj), obj.get("date", "") if isinstance(obj, dict) else ""
        if not re.fullmatch(r"\d{4}-\d\d-\d\d", day) or len(funds) != obj.get("resultCount"):
            raise RuntimeError(f"{Path(ctbc_json).name} 缺擷取日期，或筆數與中信顯示的總數不符，請重新擷取")
        source = f"人工擷取 {day}"
    elif live:
        try:
            funds = ctbc_playwright(auto_install)
            source = f"Playwright {datetime.now():%Y-%m-%d}"
        except Exception as e:  # noqa: BLE001
            log("中信", f"Playwright 失敗：{e}")
        if not funds:
            log("中信", "網站拒絕自動化瀏覽器，改用內建快照")
    if not funds:
        funds = normalize_ctbc(json.loads(CTBC_SNAPSHOT))
        source = f"內建快照 {CTBC_SNAPSHOT_DATE}"
    log("中信", f"清單 {len(funds)} 檔（{source}），抓 MoneyDJ 代號")
    today, rows, gone = f"{datetime.now():%Y-%m-%d}", [], []

    def row(code, name, risk, mdj, note, cur="", cycle=""):
        return {"中信代號": code, "名稱": name, "風險屬性": risk, "MoneyDJ代號": mdj, "對應備註": note,
                "幣別": cur, "配息週期": cycle, "清單來源": source, "狀態": ""}

    for x in funds:
        code, (mdj, note) = x["prodNo"], moneydj_code_from_map(http, CTBC_MAP, x["prodNo"], downfiles=(5, 1, 2, 6, 7))
        r = row(code, clean_cn_name(x["prodName"]), x.get("prodRiskAttrName", ""), mdj, note,
                x.get("valueCurName", ""), (x.get("dvdCycle") or "").strip())
        if not mdj and code in known:
            gone.append(r)
        rows.append(r)
    listed, have = {r["中信代號"] for r in rows}, {r["MoneyDJ代號"] for r in rows if r["MoneyDJ代號"]}
    have |= {known[r["中信代號"]] for r in gone}
    new, scan = 0, []
    for pre in SRC["中信"]["prefixes"]:
        top = max((int(c[5:]) for c in listed | set(known) if c.startswith(pre)), default=0)
        scan += [f"{pre}{i:03d}" for i in range(1, min(top + CTBC_SCAN_AHEAD, 999) + 1)]
    for code in scan:
        if code in listed:
            continue
        mdj, note = moneydj_code_from_map(http, CTBC_MAP, code, downfiles=(5,))
        r = row(code, "（自動偵測，不在人工清單）", CTBC_NEW_RISK, mdj, note)
        if not mdj and code in known:
            gone.append(r)
        elif not mdj:
            continue
        elif mdj in have:  # 與清單內的基金同一檔：不取代，列入待確認
            r["MoneyDJ代號"], r["對應備註"] = "", f"與清單內另一代號同為 {mdj}"
        else:
            have.add(mdj)
            new += 1
        rows.append(r)
    if len(gone) > 0.2 * max(1, len(known)):
        raise RuntimeError(f"{len(gone)} 檔原本查得到的基金這次查不到，判斷為網站異常")
    for r in rows:
        if r["MoneyDJ代號"]:
            known[r["中信代號"]] = r["MoneyDJ代號"]
            miss.pop(r["中信代號"], None)
    for r in gone:  # 先沿用原本的對應，連續幾天都查不到才標示
        code = r["中信代號"]
        r["MoneyDJ代號"], r["對應備註"] = known[code], "這次查不到，沿用先前的對應"
        miss[code] = sorted({*miss.get(code, []), today})[-30:]
        if len(miss[code]) >= CTBC_MISS_DAYS:
            r["狀態"] = "可能下架"
    log("中信", f"自動偵測到清單以外的上架基金 {new} 檔，可能下架 {sum(r['狀態'] == '可能下架' for r in rows)} 檔")
    return rows


# ====================================================================== 8. 凱基證券

KGI_BASE = SRC["凱基"]["base"]
KGI_SEARCH = KGI_BASE + SRC["凱基"]["search"]


def run_kgi(http: Http) -> list[dict]:
    """凱基基金查詢（MoneyDJ 代管）。V29 = 凱基代號（名稱最前面括號內的代碼 + @WM），N/A 表示凱基沒有上架；
    V40 = 「MoneyDJ代號-凱基代號」。另讀明細頁「財務報告書」連結內的 MoneyDJ 代號核對，不一致就放進待人工確認。
    境外、境內（全部幣別）都取。"""
    rows = []
    for comp in SRC["凱基"]["companies"]:
        for x in json.loads(big5(http.fetch(KGI_SEARCH.format(company=comp), cache=False)))["ResultSet"]["Result"]:
            if x.get("V29") in ("", "N/A", None) or "貝萊德" not in x.get("V3", ""):
                continue
            d = moneydj_detail(http, KGI_BASE, x["V40"])
            code, note, rep = report_code_check(http, KGI_BASE, x["V40"])
            rows.append({"凱基代號": x["V29"].split("@")[0], "名稱": clean_cn_name(re.sub(r"^\([A-Za-z0-9]+\)", "", x["V3"])),
                         "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": "" if note else code, "對應備註": note,
                         "英文名稱": d.get("基金英文名稱", ""), "幣別": x.get("V26", ""), "財務報告書代號": "、".join(rep),
                         "境內外": "境內" if code.startswith("AC") else "境外"})
    return rows

# ====================================================================== 9. 永豐金證券

SINO_BASE = SRC["永豐"]["base"]
SINO_SEARCH = SINO_BASE + SRC["永豐"]["search"]


def report_code_check(http: Http, base: str, v40: str) -> tuple[str, str, list[str]]:
    """明細頁「財務報告書」連結（fundreport.moneydj.com …?A=MoneyDJ代號）與清單代號核對；不跟著跳轉。"""
    code = v40.split("-")[0].upper()
    page = big5(http.fetch(f"{base}/w/{'wr/wr01' if code.startswith('AC') else 'wb/wb01'}.djhtm?a={v40}"))
    rep = sorted(set(re.findall(r"fundreport\.moneydj\.com/Get(?:TW)?FundInfo1\.asp\?A=([A-Za-z0-9]+)&(?:amp;)?b=2", page)))
    note = "" if rep == [code] else f"財務報告書連結代號 {rep or '無'} 與清單 {code} 不一致"
    return code, note, rep


def run_sino(http: Http) -> list[dict]:
    """永豐金證券基金總覽（MoneyDJ 代管）。V29 = 永豐代號，V40 = 「MoneyDJ代號-永豐代號」。
    境外：同一檔常有「台幣申購」「外幣申購」兩個代號，只取外幣申購（沒有純外幣時才取「外台幣申購」；
    仍有多個時，去掉 T 結尾＝台幣代號；還是多個就交給整合列入待人工確認）。境內：全部幣別都取。"""
    rows = []
    for comp in SRC["永豐"]["companies"]:
        items = [x for x in json.loads(big5(http.fetch(SINO_SEARCH.format(company=comp), cache=False)))["ResultSet"]["Result"]
                 if x.get("V29") not in ("", "N/A", None) and "貝萊德" in x.get("V3", "")]
        if not comp.startswith("1-"):  # 1- 開頭 = 境內
            by = defaultdict(list)
            for x in items:
                by[x["V40"].split("-")[0].upper()].append(x)
            items = []
            for xs in by.values():
                pick = [x for x in xs if "/外幣申購" in x["V3"]] or [x for x in xs if "外台幣申購" in x["V3"]]
                if len(pick) > 1:
                    pick = [x for x in pick if not x["V29"].upper().endswith("T")] or pick
                items += pick
        for x in items:
            d = moneydj_detail(http, SINO_BASE, x["V40"])
            code, note, rep = report_code_check(http, SINO_BASE, x["V40"])
            rows.append({"永豐代號": x["V29"], "名稱": clean_cn_name(x["V3"]),
                         "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": "" if note else code, "對應備註": note,
                         "英文名稱": d.get("基金英文名稱", ""), "幣別": x.get("V26", ""), "財務報告書代號": "、".join(rep),
                         "境內外": "境內" if code.startswith("AC") else "境外"})
    return rows

# ====================================================================== 10. 群益證券

CAPITAL_BASE = SRC["群益"]["base"]
CAPITAL_LIST = CAPITAL_BASE + SRC["群益"]["search"]  # 境外基金進階搜尋，全部列出（一頁）再挑名稱含「貝萊德」
WB01_LINK = r"""href=["'][^"']*wb01_([A-Za-z0-9]+)-(%s)\.djhtm["'][^>]*>(.*?)</a>"""


def run_capital(http: Http) -> list[dict]:
    """群益境外基金搜尋（MoneyDJ 代管）。連結 /w/wb/wb01_{MoneyDJ代號}-{群益代號}.djhtm；
    群益代號 = 名稱最前面的英文代碼。另以明細頁「財務報告書」連結核對 MoneyDJ 代號。"""
    page = big5(http.fetch(CAPITAL_LIST, cache=False))
    rows = []
    for mdj, code, name in re.findall(WB01_LINK % r"[^\"'.]+", page, re.S):
        if "貝萊德" not in name:
            continue
        v40 = f"{mdj}-{code}"
        d = moneydj_detail(http, CAPITAL_BASE, v40)
        c, note, rep = report_code_check(http, CAPITAL_BASE, v40)
        rows.append({"群益代號": code, "名稱": clean_cn_name(re.sub(r"^[A-Za-z0-9]+\s+", "", strip_tags(html.unescape(name)).strip())),
                     "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": "" if note else c, "對應備註": note,
                     "英文名稱": d.get("基金英文名稱", ""), "幣別": d.get("計價幣別", ""), "財務報告書代號": "、".join(rep)})
    return rows

# ====================================================================== 11. 元大證券

YSEC_BASE, YSEC_COMPANIES = SRC["元大證"]["base"], tuple(SRC["元大證"]["companies"])
YSEC_SKIP = set(SRC["元大證"]["skip"])  # 不列入的元大證代號（MoneyDJ 無對應）


def run_yuantasec(auto_install: bool) -> list[dict]:
    """元大證券財富管理基金搜尋（資料來源 Lipper，網站沒有 MoneyDJ 代號）。
    查詢表單帶 token，用 Playwright 開頁面操作、一次一頁依序抓。MoneyDJ 代號之後由 match_by_name 以
    「基金＋級別＋幣別＋避險」與 MoneyDJ 主檔比對、淨值日期＋淨值核對，唯一且一致才填入，否則待人工確認。"""
    from playwright.sync_api import sync_playwright
    rows = []
    with sync_playwright() as pw:
        browser = launch_chromium(pw, auto_install)
        page = browser.new_page()
        page.goto(YSEC_BASE + "/FundList_Query", wait_until="domcontentloaded", timeout=90000)
        page.wait_for_selector("#Qform", timeout=60000)
        page.evaluate("""cs => { document.querySelector('input[name=Keyword]').value='';
            document.querySelectorAll('.ywm_m_cell').forEach(e => { if (cs.includes(e.dataset.val)) e.click(); });
            SetSearchVal(); }""", list(YSEC_COMPANIES))
        if page.input_value("#Q_FundCompany") != ",".join(YSEC_COMPANIES):
            raise RuntimeError(f"基金公司條件設定失敗：{page.input_value('#Q_FundCompany')}")
        with page.expect_navigation(timeout=90000):
            page.evaluate("document.querySelector('#Qform').submit()")
        opened = 1  # 送出查詢後已經在第 1 頁

        def get(n):
            nonlocal opened
            if not opened:
                time.sleep(0.4)
                page.goto(f"{YSEC_BASE}/FundList_Query?page={n}&SortCol=FUNDSTD1Y&SortWay=ys_bottom&from=ChangePage",
                          wait_until="domcontentloaded", timeout=90000)
            opened = 0
            links = page.eval_on_selector_all('a[href*="FundPage/"]',
                                              "as => as.map(a => [a.getAttribute('href'), a.textContent.trim()])")
            return [(h.rsplit("/", 1)[-1], t) for h, t in links if t]

        items = dict(all_pages(get, lambda x: x[0], 1))
        log("元大證", f"清單 {len(items)} 檔，逐頁讀明細")
        for i, (lid, name) in enumerate(items.items(), 1):
            time.sleep(0.4)
            page.goto(f"{YSEC_BASE}/FundPage/{lid}", wait_until="domcontentloaded", timeout=90000)
            body = nfkc(page.inner_text("body"))
            nav = re.search(r"\n\s*([\d,]+\.?\d*)\s*[A-Z]{3}\s*\n\s*(\d{4}/\d{1,2}/\d{1,2})", body)

            def field(k):
                m = re.search(k + r"\s*([^\n]+)", body)
                return m.group(1).strip() if m else ""
            code = re.search(r"\b(WMF\d+|[A-Z]{2,4}\d{4,})\b", body)
            if code and code.group(1) in YSEC_SKIP:
                continue
            risk = re.search(r"RR\s*(\d)", field("風險屬性"))
            rows.append({"元大證代號": code.group(1) if code else "", "名稱": clean_cn_name(name), "Lipper頁碼": lid,
                         "風險等級": f"RR{risk.group(1)}" if risk else field("風險屬性"),
                         "成立日期": field("成立日期"), "幣別": field("計價幣別"), "基金公司": field("基金公司"),
                         "淨值": nav.group(1).replace(",", "") if nav else "", "淨值日期": nav.group(2) if nav else "",
                         "MoneyDJ代號": "", "對應備註": ""})
            if i % 20 == 0:
                log("元大證", f"{i}/{len(items)}")
        browser.close()
    return rows


def _name_key(name: str, cur: str = ""):
    s = re.sub(r"\s+", "", nfkc(name))
    s = re.sub(r"\((後收型|穩定配息|總報酬穩定配息|強化穩定配息)\)", "", s).replace("證券投資信託基金", "基金")
    try:
        if re.search(r"-[A-Z]?(累積|月配)?類型|寶利", s):
            p = parse_domestic(s, cur)
            return ("境內", p["fund"], p["letter"], p["kind"], p["cur"])
        p = parse_name(s)
        return ("境外", p["fund"], p["letter"], p["num"], p["cur"], p["hedge"])
    except ValueError:
        return None


def _same_nav(a: str, b: str) -> bool:
    """淨值相同：依位數較少的一方四捨五入後比較（元大證 2 位、MoneyDJ 可能 4 位）。"""
    try:
        dec = min(len(x.split(".")[1]) if "." in x else 0 for x in (a, b))
        return round(float(a), dec) == round(float(b), dec)
    except ValueError:
        return False


def match_by_name(master: dict[str, dict], rows: list[dict], state: dict | None = None) -> None:
    """沒有代號可對的通路：名稱拆成（基金, 級別, 幣別, 避險）與主檔比對，唯一一檔、且淨值日期與淨值都相同才填入。
    兩邊淨值更新時間不同（早上元大證常比 MoneyDJ 早一天），所以用 state 記住：
    known = 已核對過的 {代號: MoneyDJ代號}，名稱仍對到同一檔就沿用；pending = 未核對者最近幾天的淨值，等 MoneyDJ 跟上再比。"""
    state = state if state is not None else {}
    known, pending = state.setdefault("known", {}), state.setdefault("pending", {})
    index = defaultdict(list)
    for code, m in master.items():
        k = _name_key(m["中文名稱"], m.get("計價幣別", ""))
        if k:
            index[k].append(code)
    day = lambda s: "/".join(f"{int(x):02d}" for x in re.findall(r"\d+", str(s or ""))[:3])  # noqa: E731
    for r in rows:
        k = _name_key(r["名稱"], {"新台幣": "台幣"}.get(r.get("幣別", ""), r.get("幣別", "")))
        cands = index.get(k, []) if k else []
        if len(cands) != 1:
            r["對應備註"] = "名稱無法解析" if not k else ("主檔找不到同名同級別同幣別" if not cands else f"主檔多檔符合 {cands}")
            continue
        own, cand, m = r.get("元大證代號", ""), cands[0], master[cands[0]]
        if own and known.get(own) == cand:
            r["MoneyDJ代號"], r["對應方式"] = cand, "先前已用淨值核對"
            continue
        navs = dict(pending.get(own, {}))
        if r.get("淨值日期") and r.get("淨值"):
            navs[day(r["淨值日期"])] = str(r["淨值"])
        theirs = (day(m.get("淨值日期")), str(m.get("淨值") or ""))
        if theirs[0] in navs and _same_nav(navs[theirs[0]], theirs[1]):
            r["MoneyDJ代號"], r["對應方式"] = cand, "名稱＋級別＋幣別＋淨值日期＋淨值"
            if own:
                known[own] = cand
                pending.pop(own, None)
            continue
        r["對應備註"] = f"名稱對到 {cand}，但淨值尚未核對成功（元大證 {navs} / MoneyDJ {theirs[0]} {theirs[1]}）"
        if own and navs:
            pending[own] = dict(sorted(navs.items())[-7:])


# ====================================================================== 12. 富邦證券

FBS_BASE = SRC["富邦證"]["base"]
FBS_LIST = FBS_BASE + SRC["富邦證"]["search"]  # 同樣是 MoneyDJ 境外基金進階搜尋，全部列出


def run_fbs(http: Http) -> list[dict]:
    """富邦證券境外基金搜尋（MoneyDJ 代管）。有上架者連結為 /w/wb/wb01_{MoneyDJ代號}-{富邦代號 FM…}.djhtm，
    沒上架者只有 MoneyDJ 代號。另以明細頁「財務報告書」連結核對。"""
    page = big5(http.fetch(FBS_LIST, cache=False))
    rows = []
    for mdj, code, name in re.findall(WB01_LINK % "FM[A-Za-z0-9]+", page, re.S):
        if "貝萊德" not in name:
            continue
        v40 = f"{mdj}-{code}"
        d = moneydj_detail(http, FBS_BASE, v40)
        c, note, rep = report_code_check(http, FBS_BASE, v40)
        rows.append({"富邦證代號": code, "名稱": clean_cn_name(html.unescape(name)),
                     "風險等級": d.get("風險報酬等級", ""), "MoneyDJ代號": "" if note else c, "對應備註": note,
                     "英文名稱": d.get("基金英文名稱", ""), "幣別": d.get("計價幣別", ""), "財務報告書代號": "、".join(rep)})
    return rows


# ====================================================================== 整合

DOMESTIC_BANKS = {"kgi", "sino", "yuantasec"}  # 這些通路的境內基金（AC 開頭）也列入整合


def merge(master: dict[str, dict], bank_rows: dict[str, list[dict]]):
    en_index = defaultdict(list)
    for code, m in master.items():
        en_index[norm_en(m["英文名稱"])].append(code)

    merged = defaultdict(dict)
    review, stats = [], []
    for key, short, _sheet, code_col, risk_col, risk_out, _scope in BANKS:
        if key not in bank_rows:
            continue
        rows = bank_rows[key]
        by_code = defaultdict(list)
        n_dom = n_unmatched = n_multi = n_ok = n_channel = 0
        for r in rows:
            mdj = (r.get("MoneyDJ代號") or "").strip().upper()
            m = master.get(mdj)
            r["級別"] = share_class(m["英文名稱"], m["中文名稱"]) if m else ""
            if r.get("警示"):
                review.append({"銀行": short, "代號": r[code_col], "名稱": r["名稱"],
                               "候選MoneyDJ代號": mdj, "原因": "資料檢查：" + r["警示"]})
            if not mdj:
                # 退回英文名稱比對（只列候選，不自動配對），再退回中文基金名稱＋幣別
                cands = en_index.get(norm_en(r.get("英文名稱")), []) if r.get("英文名稱") else []
                reason = "取不到 MoneyDJ 代號" + (f"（{r['對應備註'][:50]}）" if r.get("對應備註") else "")
                if cands:
                    reason += "；候選依英文名稱正規化比對"
                else:
                    core, cur = core_cn(r["名稱"]), nfkc(r.get("幣別"))
                    cands = [c for c, mm in master.items() if core and mm["中文名稱"].startswith(core)
                             and (not cur or cur[:1] == mm["計價幣別"][:1])]
                    reason += "；候選依中文基金名稱＋幣別列出（僅供參考）" if cands else ""
                review.append({"銀行": short, "代號": r[code_col], "名稱": r["名稱"],
                               "候選MoneyDJ代號": "、".join(cands), "原因": reason})
                n_unmatched += 1
                continue
            if mdj.startswith("AC") and key not in DOMESTIC_BANKS:
                n_dom += 1
                continue
            if m is None:
                review.append({"銀行": short, "代號": r[code_col], "名稱": r["名稱"],
                               "候選MoneyDJ代號": mdj, "原因": "MoneyDJ 代號不在主檔"})
                n_unmatched += 1
                continue
            by_code[mdj].append(r)
        for mdj, rs in by_code.items():
            if len(rs) > 1:
                regular = [r for r in rs if not any(k in nfkc(r["名稱"]) for k in CHANNEL_MARKERS)]
                if len(regular) == 1:
                    n_channel += len(rs) - 1
                    rs = regular
            if len(rs) > 1:  # 同一銀行多檔對到同一代號 → 不猜
                for r in rs:
                    review.append({"銀行": short, "代號": r[code_col], "名稱": r["名稱"],
                                   "候選MoneyDJ代號": mdj, "原因": "同一銀行多檔對到同一個 MoneyDJ 代號"})
                n_multi += len(rs)
                continue
            merged[mdj][f"{short}代號"] = rs[0][code_col]
            merged[mdj][risk_out] = rs[0][risk_col]
            n_ok += 1
        stats.append({"銀行": short, "抓到檔數": len(rows), "境內(不列入整合)": n_dom,
                      "特殊通路重複(改用一般版)": n_channel, "配對成功(整合)": n_ok,
                      "對不上/待確認": n_unmatched + n_multi})

    cols = ["MoneyDJ代號", "中文名稱", "英文名稱"]
    for _key, short, _s, _c, _r, risk_out, _scope in BANKS:
        cols += [f"{short}代號", risk_out]
    table = [{"MoneyDJ代號": c, "中文名稱": master[c]["中文名稱"], "英文名稱": master[c]["英文名稱"], **v}
             for c, v in merged.items()]
    table.sort(key=lambda r: (r["中文名稱"], r["MoneyDJ代號"]))
    return cols, table, review, stats


def write_excel(path: Path, cols, table, review, stats, bank_rows, master, notes, divs=None) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    font, fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="305496")

    def sheet(ws, columns, rows, widths=None):
        ws.append(columns)
        for r in rows:
            ws.append([r.get(c, "") for c in columns])
        for cell in ws[1]:
            cell.font, cell.fill = font, fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "B2" if columns and columns[0] == "MoneyDJ代號" else "A2"
        if rows:
            ws.auto_filter.ref = ws.dimensions
        for i, c in enumerate(columns, 1):
            w = (widths or {}).get(c)
            if w is None:  # 中文字約兩個字元寬
                vals = [str(r.get(c, "")) for r in rows[:300]] + [c]
                w = min(max(8, max(len(v) + len(re.findall(r"[　-鿿＀-￯]", v))
                                   for v in vals) + 2), 60)
            ws.column_dimensions[get_column_letter(i)].width = w

    wb = Workbook()
    ws = wb.active
    ws.title = "整合"
    sheet(ws, cols, table, {"中文名稱": 46, "英文名稱": 70, "配息基準日": 12, "年化配息率%": 12})
    # MoneyDJ代號 連到 MoneyDJ 配息頁，方便用網址比對
    for i, r in enumerate(table, 2):
        cell = ws.cell(row=i, column=1)
        cell.hyperlink = div_url(r["MoneyDJ代號"])
        cell.style = "Hyperlink"
    if "年化配息率%" in cols:
        ci = cols.index("年化配息率%") + 1
        for i in range(2, len(table) + 2):
            ws.cell(row=i, column=ci).number_format = "0.00"
    sheet(wb.create_sheet("待人工確認"), ["銀行", "代號", "名稱", "候選MoneyDJ代號", "原因"], review,
          {"名稱": 60, "原因": 70, "候選MoneyDJ代號": 24})
    sheet(wb.create_sheet("統計"), list(stats[0].keys()) if stats else ["銀行"],
          stats + [{"銀行": "整合總列數", "抓到檔數": len(table)}])
    for key, short, sheet_name, *_ in BANKS:
        rows = bank_rows.get(key)
        if rows:
            keys = list(dict.fromkeys(k for r in rows for k in r))
            sheet(wb.create_sheet(sheet_name), keys, rows)
    mrows = sorted(master.values(), key=lambda r: r["MoneyDJ代號"])
    sheet(wb.create_sheet("MoneyDJ主檔"), list(mrows[0].keys()), mrows)
    if divs:
        drows = [{"中文名稱": master.get(c, {}).get("中文名稱", ""), **d} for c, d in sorted(divs.items())]
        dcols = ["MoneyDJ代號", "中文名稱", *DIV_KEEP, "配息紀錄筆數", "說明", "網址"]  # 「未抓到」旗標不輸出
        for r in drows:
            r["年化配息率%"] = rate_value(r.get("年化配息率%", ""))
        sheet(wb.create_sheet("MoneyDJ配息", 3), dcols, drows, {"中文名稱": 46, "網址": 55})
        hist = [dict(zip(("MoneyDJ代號", *HIST_KEEP), (c, *h))) for c, d in sorted(divs.items()) for h in d.get("紀錄", [])]
        sheet(wb.create_sheet("配息明細", 4), ["MoneyDJ代號", *HIST_KEEP], hist)
    sheet(wb.create_sheet("說明"), ["項目", "內容"], notes, {"項目": 22, "內容": 110})
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def write_csv(path: Path, rows: list[dict]) -> None:
    if not rows:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    keys = list(dict.fromkeys(k for r in rows for k in r))
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=keys)
        w.writeheader()
        w.writerows(rows)


# ====================================================================== main

# ====================================================================== 通路查詢（試算表 + 網頁）

# 通路：整合表欄位前綴 → 顯示名稱。LONG_NAME 內的通路用「總報酬穩定月配息」寫法，其餘用「月配息」
QUERY_BANKS = {"國泰": "國泰世華", "北富": "台北富邦", "玉山": "玉山銀行", "元大": "元大銀行",
         "台新": "台新銀行", "中信": "中國信託", "彰銀": "彰化銀行", "凱基": "凱基證券", "永豐": "永豐金證券", "群益": "群益證券", "元大證": "元大證券", "富邦證": "富邦證券"}
LONG_NAME = {"國泰"}

# 資產類別與顯示順序；沒列到的新基金由 guess_asset 依名稱判斷，並在執行時提醒
ASSETS = CFG["assets"]
ASSET_OF = {f: (a, i) for a, fs in ASSETS.items() for i, f in enumerate(fs)}
# 各通路標的順序，自訂；沒列到的排在後面，依 ASSETS 順序。未設定的通路用北富的順序
FUND_ORDER = CFG["fund_order"]
CURRENCIES = CFG["currencies"]
# 境內基金（凱基、永豐）：「貝萊德○○基金-A月配類型(台幣)」；N 類型為後收
DOMESTIC_RE = re.compile(r"^貝萊德(.+?)基金(?:-([A-Z])?(累積|月配)?類型)?\s*(?:\((台幣|新臺幣|美元|人民幣)\))?")
DOMESTIC_ASSET = CFG["domestic_assets"]
NAME_RE = re.compile(r"^貝萊德(.+?)基金\s*(Hedged)?\s*([A-Z])(\d+)(.*)$")


def guess_asset(fund: str) -> str:
    if "債" in fund:
        return "債券型"
    if re.search("多元|配置|收益成長", fund):
        return "平衡型"
    return "股票型"


def fund_rank(bank: str, fund: str, default: int) -> int:
    order = FUND_ORDER.get(bank, FUND_ORDER["北富"])
    return order.index(fund) if fund in order else 100 + default


def parse_domestic(cn: str, cur: str) -> dict:
    m = DOMESTIC_RE.match(cn)
    if not m:
        raise ValueError(f"無法解析境內基金名稱：{cn}")
    fund, letter, kind, c = m.groups()
    c = {"新臺幣": "台幣", "新台幣": "台幣"}.get(c or cur, c or cur)
    if c not in CURRENCIES:
        raise ValueError(f"無法判斷幣別：{cn}")
    return {"fund": fund, "letter": letter or "", "num": 1 if kind == "月配" else 0, "cur": c, "hedge": "",
            "status": "", "kind": kind or "", "domestic": True}


def parse_name(cn: str) -> dict:
    m = NAME_RE.match(cn)
    if not m:
        raise ValueError(f"無法解析基金名稱：{cn}")
    fund, hedged, letter, num, rest = m.groups()
    cur = next((c for c in CURRENCIES if c in rest), "")
    if not cur:
        raise ValueError(f"無法判斷幣別：{cn}")
    status = re.search(r"(已撤銷核備|未申報生效)", rest)
    return {"fund": fund, "letter": letter, "num": int(num), "cur": cur,
            "hedge": "避險" if hedged or "避險" in rest else "", "status": f"（{status[1]}）" if status else ""}


def display_name(p: dict, long: bool, freq: str = "") -> str:
    """freq：MoneyDJ 基本資料的「配息頻率」（月配、年配…；累積型為空白），名稱中的「月配息」依它調整。"""
    name = _display_name(p, long)
    if not re.fullmatch(r"\S{1,3}配", freq):
        return name
    if "月配息" in name:
        return name.replace("月配息", freq + "息")
    return name.replace("累積", freq + "息")


def _display_name(p: dict, long: bool) -> str:
    if p.get("domestic"):
        kind = {"月配": "月配息", "累積": "累積"}.get(p["kind"], "")
        return f"貝萊德{p['fund']}基金（境內）{(' ' + p['letter']) if p['letter'] else ''} {p['cur']}{kind}".replace("  ", " ")
    if p["num"] == 2:
        kind = "累積"
    elif p["num"] == 11:
        kind = "強化穩定月配息" if long else "強化月配息"
    elif p["num"] == 10:
        kind = "總報酬穩定月配息" if long else "月配息"
    elif p["num"] in (6, 8):
        kind = "穩定月配息" if long else "月配息"
    else:
        kind = "月配息"
    return f"貝萊德{p['fund']}基金 {p['letter']}{p['num']} {p['cur']}{p['hedge']}{kind}{p['status']}"


def load_query(xlsx: Path) -> tuple[list[dict], dict]:
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    it = wb["整合"].iter_rows(values_only=True)
    head = list(next(it))
    info = {r[0]: r[1] for r in wb["說明"].iter_rows(values_only=True) if r[0]}
    cur_of, freq_of = {}, {}  # MoneyDJ代號 → 計價幣別（境內基金名稱沒寫幣別時用）、配息頻率
    if "MoneyDJ主檔" in wb.sheetnames:
        mh = None
        for x in wb["MoneyDJ主檔"].iter_rows(values_only=True):
            if mh is None:
                mh = list(x)
            elif "計價幣別" in mh:
                cur_of[x[0]] = x[mh.index("計價幣別")] or ""
                if "配息頻率" in mh:
                    freq_of[x[0]] = nfkc(x[mh.index("配息頻率")]).strip()
    rows, unknown, skipped = [], set(), []
    for raw in it:
        r = dict(zip(head, raw))
        try:
            if str(r["MoneyDJ代號"]).upper().startswith("AC"):
                p = parse_domestic(r["中文名稱"], cur_of.get(r["MoneyDJ代號"], ""))
            else:
                p = parse_name(r["中文名稱"])
        except ValueError as e:
            log("查詢", f"略過：{e}（「整合」工作表仍有這檔）")
            skipped.append(str(e))
            continue
        if p.get("domestic"):
            asset, order = DOMESTIC_ASSET.get(p["fund"], guess_asset(p["fund"])), 800
            if p["fund"] not in DOMESTIC_ASSET:
                unknown.add(p["fund"])
        else:
            if p["fund"] not in ASSET_OF:
                unknown.add(p["fund"])
            asset, order = ASSET_OF.get(p["fund"], (guess_asset(p["fund"]), 900))
        for b in QUERY_BANKS:
            if b + "代號" not in head:
                continue
            i = head.index(b + "代號")
            if not r[head[i]]:
                continue
            base = r.get("配息基準日") or ""
            rows.append({"bank": b, "asset": asset, "fund": p["fund"], "cls": f"{p['letter']}{p['kind']}" if p.get("domestic") else f"{p['letter']}{p['num']}",
                         "cur": p["cur"], "fee": ("後收" if p["letter"] == "N" else "前收") if p.get("domestic") else ("前收" if p["letter"] == "A" else "後收"),
                         "name": display_name(p, b in LONG_NAME, freq_of.get(r["MoneyDJ代號"], "")), "rate": r.get("年化配息率%"),
                         "date": "" if "未抓到" in str(base) else str(base), "miss": "未抓到" in str(base),
                         "risk": str(r[head[i + 1]] or "未提供"), "code": str(r[head[i]]), "mdj": r["MoneyDJ代號"],
                         "_k": (list(QUERY_BANKS).index(b), list(theme(b)).index(asset), RISK_LEVEL.get(str(r[head[i + 1]]), 99),
                                str(r[head[i + 1]]), fund_rank(b, p["fund"], order), p["fund"],
                                (1 if p["letter"] != "N" else 0) if p.get("domestic") else (0 if p["letter"] != "A" else 1),
                                p["num"], CURRENCIES.index(p["cur"]))})
    # 排序：通路 → 資產類別 → 風險等級小到大 → 標的（FUND_ORDER）→ 後收在前 → 級別小到大 → 幣別
    rows.sort(key=lambda x: x["_k"])
    for f in sorted(unknown):
        log("查詢", f"新基金「{f}」不在資產類別對照表，暫歸「{guess_asset(f)}」；請確認並補進 ASSETS")
    meta = {"run": str(info.get("產生時間", ""))[:16], "ctbc": (re.search(r"\d{4}-\d\d-\d\d", str(info.get("中信清單來源", ""))) or [""])[0],
            "failed": info.get("失敗的銀行", "無"), "ctbc_gone": str(info.get("中信可能下架") or ""),
            "ctbc_new": sum(x["bank"] == "中信" and x["risk"] == CTBC_NEW_RISK for x in rows), "div": max((x["date"] for x in rows), default="")}
    meta["skipped"], meta["unknown"] = skipped, sorted(unknown)
    meta["errors"] = {}  # 整家抓取失敗的原因
    if "待人工確認" in wb.sheetnames:
        for b, _code, _name, _cand, why, *_ in wb["待人工確認"].iter_rows(min_row=2, max_col=5, values_only=True):
            if str(why or "").startswith("整家抓取失敗"):
                meta["errors"][b] = str(why).split("：", 1)[-1]
    meta["master"] = str(info.get("主檔異常") or "")
    return rows, meta


def load_history(xlsx: Path) -> dict[str, list[list[str]]]:
    """「配息明細」→ {MoneyDJ代號: [[基準日, 除息日, 發放日, 每單位, 年化%], …]}，新到舊。"""
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, read_only=True)
    out: dict[str, list[list[str]]] = {}
    if "配息明細" in wb.sheetnames:
        for code, *rec in wb["配息明細"].iter_rows(min_row=2, values_only=True):
            if code:
                out.setdefault(code, []).append([str(v or "") for v in rec])
    for recs in out.values():
        recs.sort(key=lambda x: _date_key(x[0]), reverse=True)
    return out


# ---------------------------------------------------------------- 試算表
# 配色
RISK_LEVEL = CFG["risk_levels"]  # 凱基證券為六級（RR6）
RISK_FILL = ["D0EBF7", "DDE2E5", "C3E4DA", "FBF0C3", "F9DDB0", "F5CBC0", "F0A08C"]  # 藍 灰 綠 米黃 淡橘 粉 橘紅
RED, GOLD, GREEN, PINK, GREY = "F91A1B", "FFB80D", "056439", "E86A97", "5B6670"
# 各通路的資產類別顏色；先後順序 = 表格排列順序。未設定的通路用預設
THEME_DEFAULT = {"股票型": RED, "平衡型": GOLD, "債券型": GREEN, "貨幣型": GREY}
THEME = {
    "國泰": {"股票型": RED, "債券型": PINK, "平衡型": GREEN, "貨幣型": GREY},
    "北富": {"平衡型": GOLD, "股票型": RED, "債券型": GREEN, "貨幣型": GREY},
    "玉山": {"平衡型": GOLD, "股票型": RED, "債券型": GREEN, "貨幣型": GREY},
    "元大": THEME_DEFAULT,
}


def theme(bank: str) -> dict:
    return THEME.get(bank, THEME_DEFAULT)


def text_on(fill: str) -> str:
    return "111111" if fill == GOLD else "FFFFFF"


CTBC_MAX_DAYS = GATE["ctbc_max_days"]  # 中信風險屬性超過這個天數就提醒更新


def source_dates(meta: dict) -> list[list[str]]:
    """各資料來源的抓取日期：[通路, 日期, 內容, 說明]；網頁與 Excel 共用。"""
    run = meta["run"][:10]
    dates, stale, out = meta.get("bank") or {}, meta.get("stale") or {}, []
    for b, name in QUERY_BANKS.items():
        d, notes = dates.get(b) or run, []
        if b in stale:
            notes.append("最近一次未取得完整資料，沿用上次成功的版本")
        if b == "中信" and meta.get("ctbc"):
            old = (datetime.fromisoformat(run) - datetime.fromisoformat(meta["ctbc"])).days > CTBC_MAX_DAYS
            notes.append(f"風險屬性為 {meta['ctbc']} 人工擷取" + (f"（已超過 {CTBC_MAX_DAYS} 天，待更新）" if old else ""))
            if meta.get("ctbc_new"):
                notes.append(f"新上架 {meta['ctbc_new']} 檔的風險屬性待確認")
            if meta.get("ctbc_gone"):
                notes.append(f"可能已下架，待確認：{meta['ctbc_gone']}")
        note = "；".join(notes)
        out.append([name, d, "上架清單、風險等級、下單代碼", note])
    got = meta.get("got") or run
    old = meta.get("got_old") or {}
    out.append(["MoneyDJ", got, "基金名稱、配息頻率、配息率、配息紀錄",
                f"{len(old)} 檔這次未取得，沿用 {min(old.values())} 起的資料" if old else ""])
    return out


def add_query_sheets(rows: list[dict], meta: dict, path: Path) -> None:
    from openpyxl import load_workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = load_workbook(path)
    q, d, o = wb.create_sheet("查詢", 0), wb.create_sheet("查詢資料", 1), wb.create_sheet("選項")
    s = wb.create_sheet("抓取日期", 1)
    for ws in wb:
        ws.sheet_view.tabSelected = False
    wb.active = 0
    fill = lambda c: PatternFill("solid", start_color=c, end_color=c)  # noqa: E731
    thin = Side(style="thin", color="808080")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    black, white = fill("1A1A1A"), Font(name="Microsoft JhengHei", bold=True, color="FFFFFF")
    font = Font(name="Microsoft JhengHei", bold=True)
    mid = Alignment(horizontal="center", vertical="center")

    heads = ["通路", "資產類別", "標的", "級別", "幣別", "收費", "基金名稱", "年化配息率", "風險等級", "下單代碼", "配息基準日", "MoneyDJ代號", "符合序號", "符合左側條件", "標的選單序號"]
    d.append(heads)
    last = len(rows) + 1
    for i, r in enumerate(rows, 2):
        rate = "未抓到" if r["miss"] else (r["rate"] / 100 if r["rate"] is not None else "-")
        d.append([QUERY_BANKS[r["bank"]], r["asset"], r["fund"], r["cls"], r["cur"], r["fee"], r["name"], rate, r["risk"], r["code"],
                  r["date"] or "-", r["mdj"],
                  # M：表格列序號（左側條件＋所選標的）；N：只看左側條件；O：標的下拉選單的序號（每個標的第一次出現）
                  f'=N(M{i-1})+IF(AND(N{i}=1,OR(COUNTA(查詢!$D$3:$D$8)=0,COUNTIF(查詢!$D$3:$D$8,C{i})>0)),1,0)',
                  f'=IF(AND(A{i}=查詢!$B$3,OR(查詢!$B$4="全部",B{i}=查詢!$B$4),OR(查詢!$B$5="全部",F{i}=查詢!$B$5),'
                  f'OR(查詢!$B$6="全部",E{i}=查詢!$B$6)),1,0)',
                  f'=N(O{i-1})+IF(AND(N{i}=1,COUNTIFS(C$1:C{i-1},C{i},N$1:N{i-1},1)=0),1,0)'])
        d.cell(i, 8).number_format = "0.00%"
        d.cell(i, 10).number_format = "@"
    for c in d[1]:
        c.fill, c.font = black, white
    d.freeze_panes, d.auto_filter.ref = "A2", f"A1:L{last}"
    for col, w in zip("ABCDEFGHIJKLMNO", (11, 10, 24, 7, 10, 7, 50, 12, 12, 12, 13, 13, 10, 12, 12)):
        d.column_dimensions[col].width = w

    present = {r["cur"] for r in rows}
    funds = list(dict.fromkeys(r["fund"] for r in sorted(rows, key=lambda x: (list(ASSETS).index(x["asset"]), ASSET_OF.get(x["fund"], ("", 900))[1]))))
    opts = [list(QUERY_BANKS.values()), ["全部"] + [a for a in ASSETS if any(r["asset"] == a for r in rows)], ["後收", "前收", "全部"],
            ["全部"] + [c for c in CURRENCIES if c in present], funds]
    for j, (h, vals) in enumerate(zip(("通路", "資產類別", "收費", "幣別", "標的"), opts), 1):
        for i, v in enumerate([h] + vals, 1):
            o.cell(i, j, v)
        o.column_dimensions["ABCDE"[j - 1]].width = 24
    # F：符合左側條件的標的（依表格順序），G2：個數；標的下拉選單只列這些
    o["F1"], o["G1"], o["G2"] = "標的（符合左側條件）", "個數", f"=MAX(查詢資料!$O$2:$O${last})"
    for i in range(2, len(funds) + 2):
        o.cell(i, 6, f'=IF(ROW()-1>$G$2,"",INDEX(查詢資料!$C$2:$C${last},MATCH(ROW()-1,查詢資料!$O$2:$O${last},0)))')
    o.column_dimensions["F"].width = 24
    o.sheet_state = "hidden"

    s.append(["資料來源", "抓取日期", "內容", "說明"])
    for rec in source_dates(meta):
        s.append(rec)
    for c in s[1]:
        c.fill, c.font = black, white
    for col, w in zip("ABCD", (14, 14, 40, 56)):
        s.column_dimensions[col].width = w
    s.freeze_panes = "A2"

    q.sheet_view.showGridLines = False
    q["A1"] = "貝萊德基金　通路查詢"
    q["A1"].font = Font(name="Microsoft JhengHei", bold=True, size=18)
    q["A2"] = "黃色格子用下拉選單選取；標的選單只列出符合左邊條件的標的，最多選 6 檔，全部留空 = 全部列出。標的變紅色 = 不符合目前條件"
    for i, (lab, val, col) in enumerate((("通路", "國泰世華", "A"), ("資產類別", "全部", "B"), ("收費", "後收", "C"), ("幣別", "全部", "D")), 3):
        q.cell(i, 1, lab)
        q.cell(i, 2, val)
        dv = DataValidation(type="list", formula1=f"選項!${col}$2:${col}${len(opts[i-3]) + 1}", allow_blank=False)
        q.add_data_validation(dv)
        dv.add(q.cell(i, 2))
    dv = DataValidation(type="list", formula1="OFFSET(選項!$F$2,0,0,MAX(1,選項!$G$2),1)", allow_blank=True)
    q.add_data_validation(dv)
    dv.add("D3:D8")
    for i in range(3, 9):
        q.cell(i, 3, f"標的 {i-2}")
        q.cell(i, 4).fill, q.cell(i, 4).border = fill("FFF3B0"), box
        q.cell(i, 3).alignment = Alignment(horizontal="right")
        if i < 7:
            q.cell(i, 2).fill, q.cell(i, 2).border, q.cell(i, 1).font, q.cell(i, 2).font = fill("FFF3B0"), box, font, font
    q["A7"], q["B7"] = "符合檔數", f"=查詢資料!M{last}"
    top, most = 11, max(sum(1 for r in rows if r["bank"] == b) for b in QUERY_BANKS)
    small = Font(name="Microsoft JhengHei", size=9, color="595959")
    n_src = len(QUERY_BANKS) + 2
    look = lambda col: f"INDEX(抓取日期!${col}$2:${col}${n_src},MATCH($B$3,抓取日期!$A$2:$A${n_src},0))"  # noqa: E731
    q.cell(9, 1, f'=$B$3&"上架清單、風險等級抓取日："&{look("B")}&IF({look("D")}="","","（"&{look("D")}&"）")'
                 f'&"；MoneyDJ 配息率抓取日：{meta.get("got") or meta["run"][:10]}，最新配息基準日 {meta["div"]}"').font = small
    q.cell(10, 1, "各通路的抓取日期見「抓取日期」工作表。基金配息率不代表基金報酬率，且過去配息率不代表未來配息率。").font = small
    for j, h in enumerate(("資產類別", "基金名稱", "年化配息率", "風險等級", "下單代碼", "配息基準日"), 1):
        c = q.cell(top, j, h)
        c.fill, c.font, c.alignment, c.border = black, white, mid, box
    # 欄寬需同時容納上方選單，基金名稱放 B 欄
    for i in range(top + 1, top + 1 + most + 20):
        n = f"ROW()-{top}"
        for j, col in enumerate("BGHIJK", 1):
            c = q.cell(i, j, f'=IF({n}>$B$7,"",INDEX(查詢資料!${col}$2:${col}${last},MATCH({n},查詢資料!$M$2:$M${last},0)))')
            c.font, c.alignment = font, (Alignment(vertical="center") if j == 2 else mid)
            if j == 3:
                c.number_format = "0.00%"
    rng = f"A{top+1}:F{top+most+20}"
    for a in ASSETS:  # 依所選通路套用該家配色
        for color in dict.fromkeys(theme(b)[a] for b in QUERY_BANKS):
            own = ",".join(f'$B$3="{n}"' for b, n in QUERY_BANKS.items() if theme(b)[a] == color)
            q.conditional_formatting.add(rng.replace("F", "A"), FormulaRule(
                formula=[f'AND($A{top+1}="{a}",OR({own}))'], fill=fill(color), font=Font(color=text_on(color), bold=True)))
    for lv, color in enumerate(RISK_FILL):
        names = [k for k, v in RISK_LEVEL.items() if v == lv]
        cond = "OR(" + ",".join(f'$D{top+1}="{k}"' for k in names) + ")"
        q.conditional_formatting.add(f"D{top+1}:D{top+most+20}", FormulaRule(formula=[cond], fill=fill(color)))
    q.conditional_formatting.add(rng, FormulaRule(formula=[f'$A{top+1}<>""'], border=box))
    q.conditional_formatting.add("D3:D8", FormulaRule(formula=[f'AND(D3<>"",COUNTIF(選項!$F$2:$F${len(funds) + 1},D3)=0)'],
                                                      fill=fill("F4B6B6"), font=Font(color="9C0006", bold=True)))
    for col, w in zip("ABCDEF", (12, 56, 13, 26, 14, 14)):
        q.column_dimensions[col].width = w
    q.freeze_panes = f"A{top+1}"
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


# ---------------------------------------------------------------- 網頁
COUNTER_URL = SITE["counter_url"]  # 計數服務網址（counter/worker.js）；空白 = 不顯示也不連線


def write_query_html(rows: list[dict], meta: dict, path: Path, hist: dict | None = None) -> None:
    keys = ["bank", "asset", "fund", "cls", "cur", "fee", "name", "rate", "risk", "code", "date", "miss", "mdj"]
    data = {"banks": [[b, n] for b, n in QUERY_BANKS.items()], "theme": {b: {a: [c, text_on(c)] for a, c in theme(b).items()} for b in QUERY_BANKS}, "curs": CURRENCIES, "meta": meta,
            "counter": COUNTER_URL, "maxage": SITE["max_age_days"], "divurl": [div_url("SHZ1")[:-4], div_url("AC1")[:-3]],
            "div": {c: h for c, h in (hist or {}).items() if c in {r["mdj"] for r in rows}},
            "order": {b: list(dict.fromkeys(f for _, f in sorted((r["_k"][4], r["fund"]) for r in rows if r["bank"] == b))) for b in QUERY_BANKS},
            "src": source_dates(meta), "level": RISK_LEVEL, "fill": RISK_FILL, "rows": [[r[k] for k in keys] for r in rows]}
    blob = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("<", "\\u003c")
    page = QUERY_HTML.replace("__SITE_URL__", html.escape(SITE["url"])).replace("__PORTFOLIO_URL__", html.escape(SITE["portfolio_url"]))
    path.write_text(page.replace("/*DATA*/null", blob), "utf-8")


QUERY_HTML = r'''<!DOCTYPE html>
<html lang="zh-Hant"><head><meta charset="utf-8"><title>貝萊德基金通路查詢｜配息率、風險等級、下單代碼</title>
<meta name="description" content="依銀行與證券通路查詢貝萊德基金的年化配息率、風險等級與下單代碼，涵蓋 12 家通路，每個工作日更新。非官方網站。">
<meta property="og:type" content="website"><meta property="og:locale" content="zh_TW"><meta property="og:title" content="貝萊德基金通路查詢">
<meta property="og:description" content="依銀行與證券通路查詢貝萊德基金的年化配息率、風險等級與下單代碼，涵蓋 12 家通路，每個工作日更新。非官方網站。">
<meta property="og:url" content="__SITE_URL__"><link rel="canonical" href="__SITE_URL__">
<meta name="twitter:card" content="summary"><meta name="theme-color" content="#000000">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='6'/%3E%3Cpath d='M7 24v-7h4v7zM14 24V8h4v16zM21 24V13h4v11z' fill='%23ffce00'/%3E%3C/svg%3E">
<meta name="claude:search" content="依銀行與證券通路查詢貝萊德基金的頁面。選擇通路與標的後，列出基金名稱、年化配息率、風險等級與下單代碼，表格可整張複製。">
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{color-scheme:light;--bg:#fff;--ink:#111;--sub:#555;--line:#c9c9c9;--soft:#f2f2f2;--on:#ffce00;--onink:#111}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.5 "Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif;overflow-x:clip}
header{background:#000;color:#fff;border-bottom:6px solid #ffce00}
.w{max-width:1320px;margin:auto;padding:0 20px}
header .w{padding-block:18px;display:flex;flex-wrap:wrap;gap:4px 24px;align-items:baseline;justify-content:space-between}
h1{font-size:clamp(24px,3.4vw,34px);line-height:1.15;margin:0;font-weight:800}
header p{margin:0;color:#d0d0d0;font-size:14px}
button,select,input{font:inherit;color:inherit}
button{cursor:pointer;min-height:44px;border:1px solid var(--line);background:var(--bg);border-radius:6px;padding:6px 14px}
button[aria-pressed=true]{background:var(--on);color:var(--onink);border-color:var(--on);font-weight:700}
:focus-visible{outline:3px solid #2f7de1;outline-offset:2px}
#banks{display:grid;grid-template-columns:repeat(7,minmax(0,1fr));gap:8px;padding-block:20px 14px}
#banks button{font-size:17px;font-weight:700;min-height:54px;padding:6px 4px}
/* 類別文字跟著捲動；字級 19px 粗體，白字在品牌色上符合大字對比 3:1 */
.cat{position:sticky;top:10px;display:block;font-size:19px;padding:4px 0}
.src{margin:0 0 10px;font-size:14px;color:var(--sub)}.src b{color:var(--ink)}.old{background:#fff3b0;color:#5c4300;border-radius:4px;padding:1px 6px}
#dates{margin-top:28px}#dates h2{font-size:18px;margin:0 0 8px}#dates table{width:100%;border-collapse:collapse;font-size:14px}
#dates th,#dates td{border-top:1px solid var(--line);padding:6px 8px;text-align:left;vertical-align:top}#dates thead th{background:var(--soft);border:0}#dates td:nth-child(2){white-space:nowrap;font-variant-numeric:tabular-nums}
.f{display:flex;flex-wrap:wrap;gap:10px 22px;align-items:center;padding-bottom:18px}
.f>div{display:flex;flex-wrap:wrap;gap:6px;align-items:center}.f span{color:var(--sub);font-size:14px;margin-right:2px}
select,input[type=search]{min-height:44px;border:1px solid var(--line);border-radius:6px;background:var(--bg);padding:6px 10px}
main{display:grid;grid-template-columns:290px minmax(0,1fr);gap:24px;padding-bottom:48px;align-items:start}
aside{background:var(--soft);border-radius:8px;padding:14px}
aside summary{font-weight:700;font-size:17px;cursor:pointer;min-height:32px}
aside input[type=search]{width:100%;margin:8px 0}
#funds{max-height:62vh;overflow:auto}
#funds h3{font-size:14px;margin:10px 0 2px;color:var(--sub)}
#funds label{display:flex;gap:9px;align-items:center;min-height:38px;cursor:pointer;font-size:15px;line-height:1.3}
#funds input{width:19px;height:19px;flex:none;accent-color:#111111}#funds i{margin-left:auto;font-style:normal;color:var(--sub);font-size:13px}
.bar{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;justify-content:space-between;margin-bottom:10px}
.bar h2{font-size:21px;margin:0}.bar div{display:flex;flex-wrap:wrap;gap:8px}
#copy{background:#111111;color:#fff;border-color:#111111;font-weight:700}
#t{width:100%;border-collapse:collapse;background:#fff;color:#111}
#t tbody tr{cursor:pointer}
.note{color:var(--sub);font-size:14px;margin:12px 0 0}
.empty{padding:40px 16px;background:var(--soft);border-radius:8px;text-align:center}
@media(max-width:860px){main{grid-template-columns:minmax(0,1fr)}#banks{grid-template-columns:repeat(4,minmax(0,1fr))}#funds{max-height:44vh}.w{padding-inline:14px}}
.x{all:unset;cursor:pointer;display:block;padding-left:1.1em}.x::before{content:"▸";display:inline-block;width:1.1em;margin-left:-1.1em;color:#777}.x[aria-expanded=true]::before{content:"▾"}
.x:focus-visible{outline:3px solid var(--on);outline-offset:2px}
#out tr.d>td{border:1px solid #333;background:#f7f7f7;padding:10px 12px}#out tr.d p{margin:0 0 8px;font-size:14px;color:#333}
.dv{max-height:340px;overflow:auto;border:1px solid var(--line);background:#fff}.dv table{width:100%;border-collapse:collapse;font-size:14px}
.dv th{position:sticky;top:0;background:#333;color:#fff;padding:5px 8px;white-space:nowrap}.dv td{padding:4px 8px;text-align:center;border-top:1px solid #e3e3e3;white-space:nowrap;font-variant-numeric:tabular-nums}
header .w{position:relative;padding-right:84px}#menu{position:absolute;right:20px;top:14px}
#menu summary{list-style:none;cursor:pointer;width:44px;height:44px;display:grid;place-items:center;border-radius:6px;color:#fff}#menu summary::-webkit-details-marker{display:none}#menu summary:hover,#menu[open] summary{background:#333}
#menu nav{position:absolute;right:0;top:50px;z-index:20;width:min(300px,calc(100vw - 28px));background:#fff;color:#111;border:1px solid var(--line);border-radius:8px;box-shadow:0 8px 24px #0004;overflow:hidden}
#menu a{display:block;padding:12px 16px;color:#111;text-decoration:none;font-weight:700}#menu a+a{border-top:1px solid var(--line)}#menu a:hover{background:var(--soft)}#menu a[aria-current]{box-shadow:inset 5px 0 #ffce00}#menu small{display:block;color:var(--sub);font-weight:400;font-size:13px}
@media(max-width:860px){#menu{right:14px;top:10px}header .w{padding-right:66px}}
.hd{text-align:right}.hd p{margin:0}#badge{display:inline-block;margin-top:4px;padding:1px 10px;border-radius:99px;font-size:13px;font-weight:700;text-decoration:none;background:#1d6b3a;color:#fff}#badge.warn{background:#ffce00;color:#111}#badge.bad{background:#c8102e;color:#fff}@media(max-width:860px){.hd{text-align:left}}
.btn{display:inline-flex;align-items:center;min-height:44px;border:1px solid var(--line);border-radius:6px;padding:6px 14px;color:var(--ink);text-decoration:none;white-space:nowrap}.btn:hover{background:var(--soft)}.btn:focus-visible{outline:3px solid var(--on);outline-offset:2px}
@media(max-width:600px){#banks button{font-size:15px;padding:6px 2px}
#t{table-layout:fixed}#t>thead th,#t>tbody>tr[data-c]>td{font-size:13px!important;padding:6px 4px!important;white-space:normal!important;overflow-wrap:anywhere}
#t>thead th:nth-child(1){width:34px}#t>thead th:nth-child(3){width:58px}#t>thead th:nth-child(4){width:50px}#t>thead th:nth-child(5){width:78px}#t>tbody>tr[data-c]>td:last-child{font-size:12px!important;padding:6px 2px!important}
.cat{writing-mode:vertical-rl;margin:auto;letter-spacing:.1em}#out tr.d>td{padding:8px 4px}.dv{overflow-x:auto}.dv table{font-size:11.5px}.dv th,.dv td{padding:4px 2px;white-space:normal}.dv td{white-space:nowrap}
#dates th,#dates td{padding:6px 4px;font-size:13px}#dates tr>:nth-child(3){display:none}}
</style></head><body><noscript><p style="padding:16px;background:#fff3b0">這個頁面需要開啟 JavaScript 才能查詢；也可以直接<a href="fund-query.xlsx">下載 Excel</a>。</p></noscript>
<header><div class="w"><h1>貝萊德基金通路查詢</h1><div class="hd"><p id="asof"></p><p id="cnt" hidden></p><p><a id="badge" href="#dates"></a></p></div>
<details id="menu"><summary aria-label="選單" title="選單"><svg width="22" height="18" viewBox="0 0 22 18" aria-hidden="true"><path d="M0 1.5h22M0 9h22M0 16.5h22" stroke="currentColor" stroke-width="3"/></svg></summary>
<nav aria-label="切換網站"><a href="./" aria-current="page">基金通路查詢<small>配息率、風險等級、下單代碼</small></a><a href="__PORTFOLIO_URL__">投資配置查詢<small>貝萊德官網資料：配置、參考指標、前十大持股</small></a><a href="stats.html">使用統計<small>兩個網站的人數與用量</small></a></nav></details></div></header>
<div class="w">
<div id="banks" role="group" aria-label="選擇通路"></div>
<div class="f"><div id="fee" role="group" aria-label="收費方式"><span>收費</span></div><div id="asset" role="group" aria-label="資產類別"><span>資產類別</span></div>
<div><span><label for="cur">幣別</label></span><select id="cur"></select></div></div>
<main><aside><input type="search" id="q" placeholder="搜尋標的、級別或下單代碼" aria-label="搜尋標的、級別或下單代碼"><details id="pick" open><summary>選擇標的 <span id="pn"></span></summary>
<button id="clear">清除選取</button><div id="funds"></div></details></aside>
<section><div class="bar"><h2 id="ttl" aria-live="polite"></h2><div><button id="sort" aria-pressed="false">配息率高到低</button><button id="copy">複製表格</button><a class="btn" id="xlsx" href="fund-query.xlsx" download>下載 Excel</a></div></div>
<p class="src" id="src"></p><div id="out"></div><p class="note" id="note"></p><p class="note">點任一列可展開最近的配息紀錄，再點一次收合。複製表格時不含展開的內容，可直接貼到 PowerPoint、Excel 或 Word。</p>
<p class="note">基金配息率不代表基金報酬率，且過去配息率不代表未來配息率；基金淨值可能因市場因素而上下波動。下單前請以各銀行公告為準。</p>
<p class="note">本網頁為個人整理的公開資料，非貝萊德或各銀行的官方網站，不構成投資建議。</p>
<p class="note" id="cntn" hidden>線上人數為最近約 2 分半內開著本頁的瀏覽器數，累計人數為不重複的瀏覽器數，同一瀏覽器隔 30 分鐘以上再使用則人次加 1。只記錄隨機編號、最後使用時間，以及各通路、基金與功能每天被點的總次數；不記錄是誰點的，也不記錄姓名、IP 或搜尋文字。<a href="stats.html">看使用統計</a></p>
<div id="dates"><h2>各資料來源的抓取日期</h2><table><thead><tr><th scope="col">來源</th><th scope="col">抓取日期</th><th scope="col">內容</th><th scope="col">說明</th></tr></thead><tbody id="dl"></tbody></table></div></section></main></div>
<script>{
const D=/*DATA*/null,$=i=>document.getElementById(i),KEY='brfund1';
const esc=s=>String(s).replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const R=D.rows.map(([bank,asset,fund,cls,cur,fee,name,rate,risk,code,date,miss,mdj])=>({bank,asset,fund,cls,cur,fee,name,rate,risk,code,date,miss,mdj}));
let S={bank:D.banks[0][0],fee:'後收',asset:'全部',cur:'全部',sort:false,pick:{}};const OPEN=new Set();let plain=false;
const key=r=>r.bank+r.code;
try{const o=JSON.parse(localStorage.getItem(KEY));if(o&&D.banks.some(b=>b[0]===o.bank))S={...S,...o}}catch(e){}
const save=()=>{try{localStorage.setItem(KEY,JSON.stringify(S))}catch(e){}};
const toggle=(m,v)=>{const a=m[S.bank]||[];m[S.bank]=a.includes(v)?a.filter(x=>x!==v):[...a,v]};
const btns=(id,vals,key)=>{$(id).querySelectorAll('button').forEach(b=>b.remove());for(const [v,l] of vals){const b=document.createElement('button');b.textContent=l;b.setAttribute('aria-pressed',S[key]===v);b.onclick=()=>{if(key==='bank')track('bank:'+v);S[key]=v;draw()};$(id).append(b)}};
const base=()=>byFund(R.filter(r=>r.bank===S.bank&&(S.fee==='全部'||r.fee===S.fee)&&(S.asset==='全部'||r.asset===S.asset)&&(S.cur==='全部'||r.cur===S.cur)));
// 收費選「全部」：同標的排一起，標的內後收在前，其餘維持風險低→高、級別小→大（sort 為穩定排序）
const byFund=rows=>{if(S.fee!=='全部')return rows;const o=D.order[S.bank],t=Object.keys(D.theme[S.bank]),f=r=>r.fee==='後收'?0:1;return rows.sort((a,b)=>t.indexOf(a.asset)-t.indexOf(b.asset)||o.indexOf(a.fund)-o.indexOf(b.fund)||f(a)-f(b))};
const norm=s=>s.normalize('NFKC').toLowerCase();
// 搜尋：空白分隔的每個詞都要出現在名稱、級別、幣別、下單代碼或 MoneyDJ 代號
const hit=()=>{const w=norm($('q').value).split(/\s+/).filter(Boolean);return r=>{const h=norm([r.name,r.fund,r.cls,r.code,r.mdj].join(' '));return w.every(x=>h.includes(x))}};
function funds(){const rows=base().filter(hit()),pick=S.pick[S.bank]||[],m=new Map();
 for(const r of rows){const k=r.asset;if(!m.has(k))m.set(k,new Map());m.get(k).set(r.fund,(m.get(k).get(r.fund)||0)+1)}
 $('funds').innerHTML=[...m].map(([a,f])=>`<h3>${esc(a)}</h3>`+[...f].map(([n,c])=>`<label><input type="checkbox" value="${esc(n)}"${pick.includes(n)?' checked':''}>${esc(n)}<i>${c}</i></label>`).join('')).join('')||'<p>沒有符合的標的</p>';
 $('pn').textContent=pick.length?`（已選 ${pick.length}）`:'（未選＝全部）'}
function detail(r){const d=D.div[r.mdj],u=D.divurl[+/^AC/i.test(r.mdj)]+encodeURIComponent(r.mdj),a=`<a href="${u}" target="_blank" rel="noopener">MoneyDJ 配息頁</a>`;
 if(!d||!d.length)return `<p>${r.rate==null&&!r.miss?'MoneyDJ 沒有這檔的配息紀錄（多為累積型）。':'目前沒有這檔的配息明細。'}${a}</p>`;
 return `<p>資料抓取日 ${esc((D.meta.got_old||{})[r.mdj]||D.meta.got)}。最近 ${d.length} 筆配息（${esc(d.at(-1)[0])} 至 ${esc(d[0][0])}），${esc(r.cur)}計價。來源：${a}</p><div class="dv" tabindex="0"><table><thead><tr>${['配息基準日','除息日','發放日','每單位配息','年化配息率'].map(x=>`<th scope="col">${x}</th>`).join('')}</tr></thead><tbody>${d.map(x=>`<tr>${x.map((v,i)=>`<td>${esc(v||'-')}${i===4&&v?'%':''}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`}
function table(){const pick=S.pick[S.bank]||[];let rows=base().filter(pick.length?r=>pick.includes(r.fund):hit());
 const th=D.theme[S.bank],order=Object.keys(th);if(S.sort)rows=[...rows].sort((a,b)=>order.indexOf(a.asset)-order.indexOf(b.asset)||(b.rate??-1)-(a.rate??-1));
 const bn=D.banks.find(b=>b[0]===S.bank)[1],sr=D.src.find(x=>x[0]===bn),mj=D.src.at(-1);
 $('src').innerHTML=`上架清單、風險等級抓取日 <b>${esc(sr[1])}</b>${sr[3]?` <span class="old">${esc(sr[3])}</span>`:''}　配息率抓取日 <b>${esc(mj[1])}</b>`;$('ttl').textContent=`${bn}　${rows.length} 檔`;
 if(!rows.length){$('out').innerHTML='<p class="empty">目前條件下沒有基金。請改搜尋文字、收費、資產類別或幣別，或按「清除選取」。</p>';return}
 const c='border:1px solid #333;padding:5px 8px;font-weight:bold;font-size:15px;',h=c+'background:#000000;color:#ffffff;text-align:center;white-space:nowrap;';
 const sub={後收:' (皆為後收級別)',前收:' (皆為前收級別)'}[S.fee]||'',rl=['國泰','中信'].includes(S.bank)?'風險屬性':'風險等級';
 let s=`<table id="t"><thead><tr>${['資產類別','基金名稱'+sub,'年化配息率',rl,'下單代碼'].map(x=>`<th scope="col" style="${h}">${x}</th>`).join('')}</tr></thead><tbody>`,prev='';
 for(const r of rows){const o=!plain&&OPEN.has(key(r)),y='background:#ffffff;',k=c+'color:#111111;text-align:center;white-space:nowrap;';
  s+=`<tr data-c="${esc(r.code)}">`;if(r.asset!==prev){s+=`<td rowspan="${rows.filter(x=>x.asset===r.asset).reduce((n,x)=>n+1+(!plain&&OPEN.has(key(x))),0)}" style="${c}background:#${th[r.asset][0]};color:#${th[r.asset][1]};text-align:center;white-space:nowrap${plain?'':';vertical-align:top'}">${plain?esc(r.asset):`<span class="cat">${esc(r.asset)}</span>`}</td>`;prev=r.asset}
  s+=`<td style="${c}color:#111111;${y}">${plain?esc(r.name):`<button class="x" aria-expanded="${o}">${esc(r.name)}</button>`}</td><td style="${k}${y}">${r.miss?'未抓到':r.rate==null?'-':r.rate.toFixed(2)+'%'}</td><td style="${k}background:#${D.fill[D.level[r.risk]]||'ffffff'}">${esc(r.risk)}</td><td style="${k}background:#ffffff">${esc(r.code)}</td></tr>`;if(o)s+=`<tr class="d"><td colspan="4">${detail(r)}</td></tr>`}
 $('out').innerHTML=s+'</tbody></table>';
 const ds=[...new Set(rows.filter(r=>r.date).map(r=>r.date))].sort();
 $('note').textContent=`資料來源：MoneyDJ、${bn}網站。`+(ds.length?`配息基準日 ${ds.length>1?ds[0]+' 至 '+ds.at(-1):ds[0]}。`:'')}
function draw(){if(S.asset!=='全部'&&!R.some(r=>r.bank===S.bank&&r.asset===S.asset))S.asset='全部';btns('banks',D.banks,'bank');btns('fee',[['後收','後收 (B)'],['前收','前收 (A)'],['全部','全部']],'fee');btns('asset',[['全部','全部'],...Object.keys(D.theme[S.bank]).filter(a=>R.some(r=>r.bank===S.bank&&r.asset===a)).map(a=>[a,a])],'asset');$('cur').value=S.cur;$('sort').setAttribute('aria-pressed',S.sort);funds();table();save()}
$('cur').innerHTML=['全部',...D.curs].map(c=>`<option>${c}</option>`).join('');
$('cur').onchange=e=>{S.cur=e.target.value;draw()};$('q').oninput=()=>{funds();table()};$('sort').onclick=()=>{S.sort=!S.sort;draw()};
$('clear').onclick=()=>{S.pick[S.bank]=[];$('q').value='';draw()};
$('funds').onchange=e=>{toggle(S.pick,e.target.value);const n=(S.pick[S.bank]||[]).length;$('pn').textContent=n?`（已選 ${n}）`:'（未選＝全部）';table();save()};
$('out').onclick=e=>{const t=e.target.closest('tr[data-c]');if(t&&!String(getSelection())){const k=S.bank+t.dataset.c;if(OPEN.has(k))OPEN.delete(k);else{OPEN.add(k);const r=R.find(x=>key(x)===k);if(r&&r.mdj)track('fund:'+r.mdj.toUpperCase())}table();if(e.target.closest('.x'))$('out').querySelector(`tr[data-c="${CSS.escape(t.dataset.c)}"] .x`)?.focus({preventScroll:true})}};
$('copy').onclick=()=>{if(!$('t'))return;plain=true;table();const t=$('t');const s=getSelection(),r=document.createRange();r.selectNode(t);s.removeAllRanges();s.addRange(r);let ok=false;try{ok=document.execCommand('copy')}catch(e){}s.removeAllRanges();plain=false;table();if(ok)track('act:copy');$('copy').textContent=ok?'已複製':'請改用選取後複製';setTimeout(()=>$('copy').textContent='複製表格',1800)};
$('xlsx').onclick=()=>track('act:xlsx');
$('dl').innerHTML=D.src.map(([n,d,c,m])=>`<tr><th scope="row">${esc(n)}</th><td>${esc(d)}</td><td>${esc(c)}</td><td>${m?`<span class="old">${esc(m)}</span>`:'每個工作日自動抓取'}</td></tr>`).join('');
// 狀態徽章：太久沒更新（紅）＞部分沿用舊資料（黃）＞正常（綠）；天數由瀏覽器計算，排程停掉也看得出來
const age=Math.floor((Date.now()-new Date(D.meta.run.replace(' ','T')+':00+08:00'))/864e5),st=D.meta.status||[],bg=$('badge');
[bg.className,bg.textContent]=age>=D.maxage?['bad',`資料已 ${age} 天未更新`]:st.length?['warn',`部分沿用舊資料：${st.length>3?st.slice(0,3).join('、')+` 等 ${st.length} 項`:st.join('、')}`]:['','資料正常'];
$('asof').textContent=`資料更新 ${D.meta.run}，最新配息基準日 ${D.meta.div}`;
if(innerWidth<861)$('pick').open=false;
// 選單：點外面或按 Esc 收起
document.addEventListener('click',e=>{if(!$('menu').contains(e.target))$('menu').open=false});
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&$('menu').open){$('menu').open=false;$('menu').querySelector('summary').focus()}});
// 人數與用量回報：只送隨機編號、是否手機、各項目的點擊次數；兩個網站各有一份相同的，要改請一起改
const usage=(url,site,show)=>{let id='',ev={},t0=0;if(!url)return()=>{};
 try{id=localStorage.getItem('brfund-id');if(!/^[0-9a-f]{32}$/.test(id||'')){id=[...crypto.getRandomValues(new Uint8Array(16))].map(b=>b.toString(16).padStart(2,'0')).join('');localStorage.setItem('brfund-id',id)}}catch(e){id=''}
 if(!id)return()=>{};
 const body=()=>{const b=JSON.stringify({id,site,m:+matchMedia('(pointer:coarse)').matches,ev});ev={};return b};
 const beat=async()=>{if(document.hidden||Date.now()-t0<55000)return;t0=Date.now();const sent={...ev};try{const r=await fetch(url,{method:'POST',body:body()});if(!r.ok)throw 0;show(await r.json())}catch(e){for(const k in sent)ev[k]=(ev[k]||0)+sent[k];show(null)}};
 beat();setInterval(beat,60000);
 document.addEventListener('visibilitychange',()=>{if(document.hidden){if(Object.keys(ev).length)navigator.sendBeacon(url,body())}else beat()});
 return k=>{ev[k]=(ev[k]||0)+1}};
const track=usage(D.counter,'query',j=>{if(j)$('cnt').textContent=`目前線上 ${j.online} 人・累計 ${j.total} 人・${j.visits} 人次`;$('cnt').hidden=$('cntn').hidden=!j});
draw()}
</script></body></html>'''


def main(argv: list[str] | None = None) -> None:
    ap = argparse.ArgumentParser(description="貝萊德境外基金 × 12 家通路（7 家銀行＋凱基、永豐金、群益、元大、富邦證券）代碼整合")
    ap.add_argument("--out", default="output", help="輸出資料夾（預設 ./output）")
    ap.add_argument("--banks", default=",".join(BANK_KEYS),
                    help="只跑部分銀行，逗號分隔：" + ",".join(BANK_KEYS))
    ap.add_argument("--cache-dir", default=".cache_blackrock", help="網頁快取資料夾")
    ap.add_argument("--cache-hours", type=float, default=20,
                    help="明細頁快取有效小時數（預設 20；0 = 不用快取，全部重抓）")
    ap.add_argument("--ctbc-json", help="中信清單 JSON（依 SOP 由瀏覽器擷取）；不給則用內建快照")
    ap.add_argument("--ctbc-state", help="中信自動偵測的紀錄檔（JSON，會更新）；預設放在快取資料夾")
    ap.add_argument("--ctbc-live", action="store_true", help="先嘗試用 Playwright 抓中信清單（目前會被網站擋）")
    ap.add_argument("--known", help="元大證券已核對代號的紀錄檔（JSON，會更新）；預設放在快取資料夾")
    ap.add_argument("--code-map", help="國泰、北富、玉山已核對的 MoneyDJ 代號（JSON，會更新）；預設放在快取資料夾")
    ap.add_argument("--last", help="上次的整合 Excel；主檔抓不到時用它補")
    ap.add_argument("--no-dividend", action="store_true", help="不抓 MoneyDJ 配息（配息基準日、年化配息率%%）")
    ap.add_argument("--no-auto-install", action="store_true", help="缺套件時不要自動 pip install")
    if argv is None and IN_NOTEBOOK:  # 貼進 Colab/Jupyter 儲存格：不讀 kernel 的命令列參數
        argv = []
    args = ap.parse_args(argv)

    auto = not args.no_auto_install
    ensure_packages(auto)
    banks = [b.strip() for b in args.banks.split(",") if b.strip()]
    bad = set(banks) - set(BANK_KEYS)
    if bad:
        sys.exit(f"--banks 不認得：{bad}，可用：{BANK_KEYS}")

    started = datetime.now()
    out = Path(args.out)
    http = Http(Path(args.cache_dir), args.cache_hours)
    log("start", f"v{VERSION}，銀行：{','.join(banks)}，快取 {args.cache_hours} 小時")

    ctbc_path = Path(args.ctbc_state) if args.ctbc_state else Path(args.cache_dir) / "ctbc_state.json"
    ctbc_state = json.loads(ctbc_path.read_text("utf-8")) if ctbc_path.exists() else {}
    map_path = Path(args.code_map) if args.code_map else Path(args.cache_dir) / "moneydj_map.json"
    code_map = json.loads(map_path.read_text("utf-8")) if map_path.exists() else {}
    tasks = {
        "cathay": lambda: run_cathay(http, code_map.setdefault("國泰", {})),
        "taishin": lambda: run_taishin(http),
        "fubon": lambda: run_fubon(http, auto, code_map.setdefault("北富", {})),
        "yuanta": lambda: run_yuanta(http),
        "esun": lambda: run_esun(http, code_map.setdefault("玉山", {})),
        "ctbc": lambda: run_ctbc(http, args.ctbc_json, args.ctbc_live, auto, ctbc_state),
        "kgi": lambda: run_kgi(http),
        "sino": lambda: run_sino(http),
        "capital": lambda: run_capital(http),
        "yuantasec": lambda: run_yuantasec(auto),
        "fbs": lambda: run_fbs(http),
    }
    names = {b[0]: b[1] for b in BANKS}
    bank_rows: dict[str, list[dict]] = {}
    errors: dict[str, str] = {}
    # 各銀行是不同網站 → 平行跑；同一網站內仍依序、間隔 0.35 秒
    with ThreadPoolExecutor(max_workers=len(tasks) + 1) as ex:
        fut_master = ex.submit(run_master_and_chb, http)
        futs = {k: ex.submit(fn) for k, fn in tasks.items() if k in banks}

        old_master = load_master(Path(args.last)) if args.last else {}
        try:
            master_list, chb_rows = fut_master.result()
            log("主檔", f"完成 {len(master_list)} 檔；彰銀上架 {len(chb_rows)} 檔")
            if "chb" in banks:
                bank_rows["chb"] = chb_rows
        except Exception as e:  # noqa: BLE001
            if not old_master:
                raise
            master_list, errors["chb"] = [], str(e)
            log("主檔", f"失敗，改用上次的主檔：{e}")
        master, master_note = repair_master(master_list, old_master)
        for k, f in futs.items():
            try:
                bank_rows[k] = f.result()
                log(names[k], f"完成 {len(bank_rows[k])} 檔")
            except Exception as e:  # noqa: BLE001
                errors[k] = str(e)
                log(names[k], f"失敗：{e}")

    if "ctbc" in bank_rows:
        ctbc_path.write_text(json.dumps(ctbc_state, ensure_ascii=False, indent=1, sort_keys=True) + "\n", "utf-8")
    map_path.parent.mkdir(parents=True, exist_ok=True)
    map_path.write_text(json.dumps(code_map, ensure_ascii=False, indent=0, sort_keys=True) + "\n", "utf-8")
    if "yuantasec" in bank_rows:
        known_path = Path(args.known) if args.known else Path(args.cache_dir) / "yuantasec_known.json"
        state = json.loads(known_path.read_text("utf-8")) if known_path.exists() else {}
        match_by_name(master, bank_rows["yuantasec"], state)
        known_path.write_text(json.dumps(state, ensure_ascii=False, indent=1, sort_keys=True) + "\n", "utf-8")
    extend_master(http, master, {(r.get("MoneyDJ代號") or "").upper() for k, rows in bank_rows.items() for r in rows
                                 if k in DOMESTIC_BANKS or not (r.get("MoneyDJ代號") or "").upper().startswith("AC")})

    cols, table, review, stats = merge(master, bank_rows)
    divs = {}
    if not args.no_dividend:
        # MoneyDJ 配息頁：只抓「整合」內的基金，www.moneydj.com 間隔 3 秒（約 277 檔 ≈ 14 分；20 小時內重跑走快取）
        log("配息", f"抓 MoneyDJ 配息頁 {len(table)} 檔（間隔 {HOST_INTERVALS['www.moneydj.com']} 秒）")
        divs = run_dividends(http, [r["MoneyDJ代號"] for r in table])
        cols += ["配息基準日", "年化配息率%"]
        for r in table:
            d = divs.get(r["MoneyDJ代號"], {})
            r["配息基準日"] = "（未抓到）" if d.get("未抓到") else d.get("配息基準日", "")
            r["年化配息率%"] = rate_value(d.get("年化配息率%", ""))
        n_miss = sum(1 for d in divs.values() if d.get("未抓到"))
        log("配息", f"完成：有配息紀錄 {sum(1 for d in divs.values() if d.get('配息基準日'))} 檔，"
                   f"無配息紀錄 {sum(1 for d in divs.values() if not d.get('配息基準日') and not d.get('未抓到'))} 檔，"
                   f"未抓到 {n_miss} 檔")
        if n_miss:
            review.append({"銀行": "MoneyDJ配息", "代號": "", "名稱": f"{n_miss} 檔未抓到配息資料", "候選MoneyDJ代號": "",
                           "原因": "MoneyDJ 限流或連線失敗；稍後重跑即可補齊（已抓到的會用快取）。"
                                   "「整合」中這些基金的配息基準日顯示（未抓到）"})
    for k in errors:
        review.append({"銀行": names[k], "代號": "", "名稱": "", "候選MoneyDJ代號": "",
                       "原因": f"整家抓取失敗，該欄留空：{errors[k][:200]}"})
    ctbc_src = bank_rows.get("ctbc", [{}])[0].get("清單來源", "") if bank_rows.get("ctbc") else ""
    notes = [{"項目": "產生時間", "內容": f"{started:%Y-%m-%d %H:%M}（耗時 {(datetime.now() - started).seconds // 60} 分）"},
             {"項目": "程式版本", "內容": VERSION},
             {"項目": "主鍵", "內容": "MoneyDJ 代號；中文/英文名稱取自 MoneyDJ 主檔（彰銀 wb01）"},
             {"項目": "整合範圍", "內容": "境外基金（非 AC 開頭）且至少一家通路有賣；凱基、永豐另含境內基金（AC 開頭）；各家原始資料表保留全部"}]
    notes += [{"項目": f"{short}範圍", "內容": scope} for _k, short, _s, _c, _r, _ro, scope in BANKS]
    notes += [{"項目": "配息資料", "內容": ("未抓取（--no-dividend）" if args.no_dividend else
               f"MoneyDJ 配息頁 {div_url('<MoneyDJ代號>')} 中「配息基準日」最新的一筆之配息基準日與年化配息率%；"
               f"抓取於 {started:%Y-%m-%d %H:%M}，無配息紀錄者留空")},
              {"項目": "中信清單來源", "內容": ctbc_src or "未執行"},
              {"項目": "中信可能下架", "內容": "、".join(r["中信代號"] for r in bank_rows.get("ctbc", []) if r.get("狀態"))},
              {"項目": "特殊通路", "內容": f"同一銀行對到同代號時，名稱含 {CHANNEL_MARKERS} 者不列入，改用一般版"},
              {"項目": "主檔異常", "內容": master_note},
              {"項目": "失敗的銀行", "內容": "、".join(names[k] for k in errors) or "無"}]

    stamp = f"{started:%Y%m%d}"
    xlsx = out / f"貝萊德境外基金_整合_{stamp}.xlsx"
    write_excel(xlsx, cols, table, review, stats, bank_rows, master, notes, divs)
    page = out / "基金查詢網頁.html"
    try:
        q_rows, q_meta = load_query(xlsx)
        write_query_html(q_rows, q_meta, page, load_history(xlsx))
        add_query_sheets(q_rows, q_meta, xlsx)
    except Exception as e:  # noqa: BLE001  查詢頁失敗不影響整合表
        log("查詢", f"查詢頁產生失敗（整合表不受影響）：{e!r}")
    if divs:
        write_csv(out / "raw" / "moneydj_dividend.csv", [{k: v for k, v in d.items() if k != "紀錄"} for d in divs.values()])
    for k, rows in bank_rows.items():
        write_csv(out / "raw" / f"{k}.csv", rows)
    write_csv(out / "raw" / "moneydj_master.csv", list(master.values()))

    print()
    log("done", f"輸出 {xlsx.resolve()}")
    log("done", f"整合 {len(table)} 列，待人工確認 {len(review)} 筆")
    for s in stats:
        log("done", f"  {s['銀行']}: 抓到 {s['抓到檔數']}，境內 {s['境內(不列入整合)']}，"
                    f"配對成功 {s['配對成功(整合)']}，待確認 {s['對不上/待確認']}")
    for r in review:
        log("done", f"  待確認 {r['銀行']} {r['代號']} {r['名稱']} → {r['候選MoneyDJ代號'] or '無候選'}")
    if IN_COLAB:
        try:  # Colab：自動下載 Excel 到本機
            from google.colab import files
            files.download(str(xlsx))
            if page.exists():
                files.download(str(page))
        except Exception as e:  # noqa: BLE001
            log("done", f"無法自動下載（{e}），請從左側「檔案」面板下載 {xlsx}")
    elif IN_NOTEBOOK:
        try:  # Jupyter：顯示可點的下載連結
            from IPython.display import FileLink, display
            for f in (xlsx, page):
                if f.exists():
                    display(FileLink(os.path.relpath(f)))
        except Exception:  # noqa: BLE001
            pass
    if errors and not IN_NOTEBOOK:
        sys.exit(1)


# ====================================================================== 中信內建快照
# 中信網站擋自動化瀏覽器，清單改用一般瀏覽器擷取（方法見 SOP.md）。
# 欄位順序：prodNo, prodName, prodRiskAttrName, valueCurName, dvdCycle
CTBC_SNAPSHOT_DATE = "2026-12-23"
CTBC_SNAPSHOT = r"""[
["00300053", "貝萊德印度基金（累積）（美元）", "積極型", "美元", ""],
["00300052", "貝萊德世界健康科學基金（累積）（美元）", "成長型", "美元", ""],
["00380052", "貝萊德世界健康科學基金（累積）（美元）（樂退ＧＯ）", "成長型", "美元", ""],
["00300150", "貝萊德世界健康科學基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300176", "貝萊德世界健康科學基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300203", "貝萊德世界健康科學基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300123", "貝萊德歐元優質債券基金（累積）（美元避險）", "成長型", "美元", ""],
["00300020", "貝萊德環球政府債券基金（累積）（美元）", "穩健型", "美元", ""],
["00300023", "貝萊德美元儲備基金（累積）（美元）", "保守型", "美元", ""],
["00300009", "貝萊德美國中型企業價值基金（累積）（美元）", "成長型", "美元", ""],
["00300121", "貝萊德歐洲價值型基金（累積）（美元避險）", "成長型", "美元", ""],
["00300019", "貝萊德美元優質債券基金（累積）（美元）", "成長型", "美元", ""],
["00300029", "貝萊德世界能源基金（累積）（美元）", "積極型", "美元", ""],
["00300149", "貝萊德世界能源基金（總報酬）（穩定月配現）（美元）", "積極型", "美元", "1"],
["00300235", "貝萊德環球債券機會基金（強化穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300160", "貝萊德環球企業債券基金（總報酬）（穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300113", "貝萊德環球債券機會基金（累積）（美元）", "穩健型", "美元", ""],
["00300175", "貝萊德世界能源基金Ｂ（累積）（美元）（後收）", "積極型", "美元", ""],
["00300233", "貝萊德環球債券機會基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300063", "貝萊德環球企業債券基金（累積）（美元）", "穩健型", "美元", ""],
["00300092", "貝萊德環球企業債券基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300010", "貝萊德新興歐洲基金（累積）（歐元）", "非常積極型", "歐元", ""],
["00300232", "貝萊德環球債券機會基金Ｂ（累積）（美元）（後收）", "穩健型", "美元", ""],
["00300177", "貝萊德環球企業債券基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300236", "貝萊德環球債券機會基金Ｂ（強化穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300234", "貝萊德環球債券機會基金Ｂ（穩定配息）（月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300124", "貝萊德歐洲多元增長股票基金（累積）（美元避險）（原名：貝萊德歐洲特別時機基金）", "成長型", "美元", ""],
["00300014", "貝萊德美國價值型基金（累積）（美元）", "成長型", "美元", ""],
["00300084", "貝萊德美元非投資等級債券基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300080", "貝萊德美元非投資等級債券基金（月配現）（美元）", "穩健型", "美元", "1"],
["00300060", "貝萊德美元非投資等級債券基金（累積）（美元）", "穩健型", "美元", ""],
["00300161", "貝萊德美元非投資等級債券基金（總報酬）（穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300027", "貝萊德新興歐洲基金（累積）（美元）", "非常積極型", "美元", ""],
["00300082", "貝萊德亞洲老虎債券基金（月配現）（美元）", "成長型", "美元", "1"],
["00300036", "貝萊德亞洲老虎債券基金（累積）（美元）", "成長型", "美元", ""],
["00300172", "貝萊德美元非投資等級債券基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300090", "貝萊德亞洲老虎債券基金（穩定配息）（月配現）（美元）", "成長型", "美元", "1"],
["00300056", "貝萊德ＥＳＧ社會責任多元資產基金（累積）（美元避險）", "穩健型", "美元", ""],
["00300146", "貝萊德ＥＳＧ社會責任多元資產基金（總報酬）（穩定月配現）（美元避險）", "穩健型", "美元", "1"],
["00300141", "貝萊德ＥＳＧ社會責任多元資產基金（穩定配息）（月配現）（美元避險）", "穩健型", "美元", "1"],
["00300089", "貝萊德環球非投資等級債券基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300165", "貝萊德ＥＳＧ社會責任多元資產基金Ｂ（總報酬）（穩定月配現）（美元避險）（後收）", "穩健型", "美元", "1"],
["00300062", "貝萊德環球非投資等級債券基金（累積）（美元）", "穩健型", "美元", ""],
["00300217", "貝萊德智慧數據收益成長基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300215", "貝萊德智慧數據收益成長基金（累積）（美元）", "穩健型", "美元", ""],
["00300219", "貝萊德智慧數據收益成長基金（強化穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300218", "貝萊德智慧數據收益成長基金Ｂ（穩定配息）（月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300220", "貝萊德智慧數據收益成長基金Ｂ（強化穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300216", "貝萊德智慧數據收益成長基金Ｂ（累積）（美元）（後收）", "穩健型", "美元", ""],
["00300122", "貝萊德歐洲基金（累積）（美元避險）", "成長型", "美元", ""],
["00390001", "貝萊德新興市場債券基金Ｄ２（累積）（美元）（限機構法人投資）", "成長型", "美元", ""],
["00300091", "貝萊德新興市場債券基金（穩定配息）（月配現）（美元）", "成長型", "美元", "1"],
["00300083", "貝萊德新興市場債券基金（月配現）（美元）", "成長型", "美元", "1"],
["00300159", "貝萊德環球企業債券基金（穩定配息）（月配現）（日圓避險）", "穩健型", "日圓", "1"],
["00300055", "貝萊德新興市場債券基金（累積）（美元）", "成長型", "美元", ""],
["00300127", "貝萊德全球智慧數據股票入息基金（累積）（美元）", "穩健型", "美元", ""],
["00300125", "貝萊德全球智慧數據股票入息基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300204", "貝萊德全球智慧數據股票入息基金（強化穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300131", "貝萊德世界健康科學基金（累積）（澳幣避險）", "成長型", "澳幣", ""],
["00300197", "貝萊德全球智慧數據股票入息基金Ｂ（累積）（美元）（後收）", "穩健型", "美元", ""],
["00300169", "貝萊德全球智慧數據股票入息基金Ｂ（穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300205", "貝萊德全球智慧數據股票入息基金Ｂ（強化穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300158", "貝萊德美元非投資等級債券基金（穩定配息）（月配現）（日圓避險）", "穩健型", "日圓", "1"],
["00300178", "貝萊德多元收益成長基金（累積）（美元）", "穩健型", "美元", ""],
["00300180", "貝萊德多元收益成長基金（穩定配息）（月配現）（美元）", "穩健型", "美元", "1"],
["00300173", "貝萊德美元非投資等級債券基金Ｂ（穩定月配現）（日圓避險）（後收）", "穩健型", "日圓", "1"],
["00300183", "貝萊德多元收益成長基金Ｂ（強化穩定月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300181", "貝萊德多元收益成長基金Ｂ（穩定配息）（月配現）（美元）（後收）", "穩健型", "美元", "1"],
["00300179", "貝萊德多元收益成長基金Ｂ（累積）（美元）（後收）", "穩健型", "美元", ""],
["00300094", "貝萊德新興市場當地債券基金（月配現）（美元）", "成長型", "美元", "1"],
["00300049", "貝萊德新興市場當地債券基金（累積）（美元）", "成長型", "美元", ""],
["00300104", "貝萊德日本靈活股票基金（累積）（美元避險）", "穩健型", "美元", ""],
["00300206", "貝萊德環球資產配置基金（強化穩定月配現）（美元）", "成長型", "美元", "1"],
["00300182", "貝萊德多元收益成長基金（強化穩定月配現）（美元）", "穩健型", "美元", "1"],
["00300042", "貝萊德環球資產配置基金（累積）（歐元）", "成長型", "歐元", ""],
["00300028", "貝萊德環球資產配置基金（累積）（美元）", "成長型", "美元", ""],
["00300163", "貝萊德環球資產配置基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300102", "貝萊德智慧數據環球小型企業基金（累積）（美元）", "成長型", "美元", ""],
["00300021", "貝萊德歐元優質債券基金（累積）（歐元）", "成長型", "歐元", ""],
["00300024", "貝萊德歐元優質債券基金（累積）（美元）", "成長型", "美元", ""],
["00300207", "貝萊德環球資產配置基金Ｂ（強化穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300229", "貝萊德美國靈活股票基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300033", "貝萊德美國靈活股票基金（累積）（美元）", "成長型", "美元", ""],
["00300237", "貝萊德環球資產配置基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300164", "貝萊德環球資產配置基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300221", "貝萊德智慧數據收益成長基金（累積）（日圓避險）", "穩健型", "日圓", ""],
["00300223", "貝萊德智慧數據收益成長基金（穩定配息）（月配現）（日圓避險）", "穩健型", "日圓", "1"],
["00300228", "貝萊德美國靈活股票基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300230", "貝萊德美國靈活股票基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300224", "貝萊德智慧數據收益成長基金Ｂ（穩定配息）（月配現）（日圓避險）（後收）", "穩健型", "日圓", "1"],
["00300222", "貝萊德智慧數據收益成長基金Ｂ（累積）（日圓避險）（後收）", "穩健型", "日圓", ""],
["00300004", "貝萊德日本特別時機基金（累積）（美元避險）", "穩健型", "美元", ""],
["00300015", "貝萊德歐洲價值型基金（累積）（歐元）", "成長型", "歐元", ""],
["00300026", "貝萊德歐洲價值型基金（累積）（美元）", "成長型", "美元", ""],
["00300155", "貝萊德全球智慧數據股票入息基金（穩定配息）（月配現）（日圓避險）", "穩健型", "日圓", "1"],
["00300198", "貝萊德全球智慧數據股票入息基金（累積）（日圓避險）", "穩健型", "日圓", ""],
["00300170", "貝萊德全球智慧數據股票入息基金Ｂ（穩定月配現）（日圓避險）（後收）", "穩健型", "日圓", "1"],
["00300111", "貝萊德歐洲多元增長股票基金（累積）（歐元）（原名：貝萊德歐洲特別時機基金）", "成長型", "歐元", ""],
["00300112", "貝萊德歐洲多元增長股票基金（累積）（美元）（原名：貝萊德歐洲特別時機基金）", "成長型", "美元", ""],
["00300199", "貝萊德全球智慧數據股票入息基金Ｂ（累積）（日圓避險）（後收）", "穩健型", "日圓", ""],
["00300047", "貝萊德環球動力股票基金（累積）（美元）", "成長型", "美元", ""],
["00300184", "貝萊德多元收益成長基金（累積）（日圓避險）", "穩健型", "日圓", ""],
["00300186", "貝萊德多元收益成長基金（穩定配息）（月配現）（日圓避險）", "穩健型", "日圓", "1"],
["00300013", "貝萊德ＥＳＧ社會責任多元資產基金（累積）（歐元）", "穩健型", "歐元", ""],
["00300187", "貝萊德多元收益成長基金Ｂ（穩定配息）（月配現）（日圓避險）（後收）", "穩健型", "日圓", "1"],
["00300185", "貝萊德多元收益成長基金Ｂ（累積）（日圓避險）（後收）", "穩健型", "日圓", ""],
["00300103", "貝萊德日本靈活股票基金（累積）（日圓）", "穩健型", "日圓", ""],
["00300081", "貝萊德環球非投資等級債券基金（月配現）（歐元避險）", "穩健型", "歐元", "1"],
["00300130", "貝萊德世界能源基金（累積）（澳幣避險）", "積極型", "澳幣", ""],
["00300100", "貝萊德環球企業債券基金（穩定配息）（月配現）（澳幣避險）", "穩健型", "澳幣", "1"],
["00300208", "貝萊德環球資產配置基金（強化穩定月配現）（日圓避險）", "成長型", "日圓", "1"],
["00300162", "貝萊德環球企業債券基金（總報酬）（穩定月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300238", "貝萊德環球資產配置基金（累積）（日圓避險）", "成長型", "日圓", ""],
["00300007", "貝萊德環球前瞻股票基金（累積）（美元）", "成長型", "美元", ""],
["00300239", "貝萊德環球資產配置基金Ｂ（累積）（日圓避險）（後收）", "成長型", "日圓", ""],
["00300209", "貝萊德環球資產配置基金Ｂ（強化穩定月配現）（日圓避險）（後收）", "成長型", "日圓", "1"],
["00390002", "貝萊德日本靈活股票基金Ｄ２（累積）（美元）（限機構法人投資）", "成長型", "美元", ""],
["00300196", "貝萊德日本特別時機基金（累積）（日圓）", "穩健型", "日圓", ""],
["00300110", "貝萊德日本靈活股票基金（累積）（美元）", "成長型", "美元", ""],
["00300119", "貝萊德美元非投資等級債券基金（穩定配息）（月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300030", "貝萊德永續能源基金（累積）（美元）", "成長型", "美元", ""],
["00300044", "貝萊德永續能源基金（累積）（歐元）", "成長型", "歐元", ""],
["00300135", "貝萊德美元非投資等級債券基金（累積）（澳幣避險）", "穩健型", "澳幣", ""],
["00300097", "貝萊德美元非投資等級債券基金（穩定配息）（月配現）（澳幣避險）", "穩健型", "澳幣", "1"],
["00300061", "貝萊德全球股票收益基金（累積）（美元）", "成長型", "美元", ""],
["00300088", "貝萊德全球股票收益基金（穩定配息）（月配現）（美元）", "成長型", "美元", "1"],
["00300095", "貝萊德亞洲老虎債券基金（穩定配息）（月配現）（澳幣避險）", "成長型", "澳幣", "1"],
["00300117", "貝萊德亞洲老虎債券基金（穩定配息）（月配現）（南非幣避險）", "成長型", "南非幣", "1"],
["00300142", "貝萊德ＥＳＧ社會責任多元資產基金（累積）（澳幣避險）", "穩健型", "澳幣", ""],
["00300143", "貝萊德ＥＳＧ社會責任多元資產基金（累積）（南非幣避險）", "穩健型", "南非幣", ""],
["00300174", "貝萊德美元非投資等級債券基金Ｂ（穩定月配現）（南非幣避險）（後收）", "穩健型", "南非幣", "1"],
["00300118", "貝萊德環球非投資等級債券基金（穩定配息）（月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300096", "貝萊德環球非投資等級債券基金（穩定配息）（月配現）（澳幣避險）", "穩健型", "澳幣", "1"],
["00300129", "貝萊德全球智慧數據股票入息基金（穩定配息）（月配現）（紐幣避險）", "穩健型", "紐西蘭幣", "1"],
["00300001", "貝萊德歐洲基金（累積）（歐元）", "成長型", "歐元", ""],
["00300008", "貝萊德日本特別時機基金（累積）（美元）", "成長型", "美元", ""],
["00300128", "貝萊德全球智慧數據股票入息基金（累積）（歐元避險）", "穩健型", "歐元", ""],
["00300152", "貝萊德新世代運輸基金（累積）（美元）", "成長型", "美元", ""],
["00300154", "貝萊德新世代運輸基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300105", "貝萊德歐元市場基金（累積）（歐元）", "成長型", "歐元", ""],
["00300106", "貝萊德歐元市場基金（累積）（美元）", "成長型", "美元", ""],
["00300098", "貝萊德新興市場債券基金（穩定配息）（月配現）（澳幣避險）", "成長型", "澳幣", "1"],
["00300126", "貝萊德全球智慧數據股票入息基金（穩定配息）（月配現）（澳幣避險）", "穩健型", "澳幣", "1"],
["00300213", "貝萊德全球智慧數據股票入息基金（強化穩定月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300145", "貝萊德全球智慧數據股票入息基金  （穩定配息）（月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300147", "貝萊德中國基金（總報酬）（穩定月配現）（美元）", "積極型", "美元", "1"],
["00300057", "貝萊德中國基金（累積）（美元）", "積極型", "美元", ""],
["00300214", "貝萊德全球智慧數據股票入息基金Ｂ（強化穩定月配現）（南非幣避險）（後收）", "穩健型", "南非幣", "1"],
["00300171", "貝萊德全球智慧數據股票入息基金Ｂ（穩定月配現）（南非幣避險）（後收）", "穩健型", "南非幣", "1"],
["00300188", "貝萊德多元收益成長基金（穩定配息）（月配現）（澳幣避險）", "穩健型", "澳幣", "1"],
["00300190", "貝萊德多元收益成長基金（穩定配息）（月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300192", "貝萊德多元收益成長基金（強化穩定月配現）（南非幣避險）", "穩健型", "南非幣", "1"],
["00300189", "貝萊德多元收益成長基金Ｂ（穩定配息）（月配現）（澳幣避險）（後收）", "穩健型", "澳幣", "1"],
["00300193", "貝萊德多元收益成長基金Ｂ（強化穩定月配現）（南非幣避險）（後收）", "穩健型", "南非幣", "1"],
["00300191", "貝萊德多元收益成長基金Ｂ（穩定配息）（月配現）（南非幣避險）（後收）", "穩健型", "南非幣", "1"],
["00300115", "貝萊德美國增長型基金（累積）（歐元）", "成長型", "歐元", ""],
["00300116", "貝萊德美國增長型基金（累積）（美元）", "成長型", "美元", ""],
["00300059", "貝萊德環球資產配置基金（累積）（澳幣避險）", "成長型", "澳幣", ""],
["00300210", "貝萊德環球資產配置基金（強化穩定月配現）（南非幣避險）", "成長型", "南非幣", "1"],
["00300211", "貝萊德環球資產配置基金Ｂ（強化穩定月配現）（南非幣避險）（後收）", "成長型", "南非幣", "1"],
["00300138", "貝萊德智慧數據環球小型企業基金（累積）（澳幣避險）", "成長型", "澳幣", ""],
["00300195", "貝萊德世界金融基金（累積）（歐元）", "成長型", "歐元", ""],
["00300031", "貝萊德世界金融基金（累積）（美元）", "成長型", "美元", ""],
["00300226", "貝萊德世界金融基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300225", "貝萊德世界金融基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300227", "貝萊德世界金融基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300045", "貝萊德拉丁美洲基金（累積）（歐元）", "積極型", "歐元", ""],
["00300032", "貝萊德拉丁美洲基金（累積）（美元）", "積極型", "美元", ""],
["00300194", "貝萊德世界科技基金（累積）（歐元）", "成長型", "歐元", ""],
["00300016", "貝萊德世界科技基金（累積）（美元）", "成長型", "美元", ""],
["00380016", "貝萊德世界科技基金（累積）（美元）（樂退ＧＯ）", "成長型", "美元", ""],
["00300148", "貝萊德世界科技基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300202", "貝萊德世界科技基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300168", "貝萊德世界科技基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300101", "貝萊德全球股票收益基金（穩定配息）（月配現）（澳幣避險）", "成長型", "澳幣", "1"],
["00300153", "貝萊德新世代運輸基金（累積）（歐元避險）", "成長型", "歐元", ""],
["00300043", "貝萊德世界黃金基金（累積）（歐元）", "成長型", "歐元", ""],
["00300005", "貝萊德世界黃金基金（累積）（美元）", "積極型", "美元", ""],
["00300200", "貝萊德世界黃金基金（總報酬）（穩定月配現）（美元）", "積極型", "美元", "1"],
["00300201", "貝萊德世界黃金基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "積極型", "美元", "1"],
["00300166", "貝萊德世界黃金基金Ｂ（累積）（美元）（後收）", "積極型", "美元", ""],
["00300054", "貝萊德亞洲巨龍基金（累積）（美元）", "積極型", "美元", ""],
["00300058", "貝萊德中國基金（累積）（歐元避險）", "積極型", "歐元", ""],
["00300134", "貝萊德中國基金（累積）（澳幣避險）", "積極型", "澳幣", ""],
["00300157", "貝萊德新興市場中國除外基金（累積）（美元）", "積極型", "美元", ""],
["00300035", "貝萊德新興市場基金（累積）（美元）", "積極型", "美元", ""],
["00300041", "貝萊德世界礦業基金（累積）（歐元）", "成長型", "歐元", ""],
["00300011", "貝萊德世界礦業基金（累積）（美元）", "成長型", "美元", ""],
["00300151", "貝萊德世界礦業基金（總報酬）（穩定月配現）（美元）", "成長型", "美元", "1"],
["00300212", "貝萊德世界礦業基金Ｂ（總報酬）（穩定月配現）（美元）（後收）", "成長型", "美元", "1"],
["00300139", "貝萊德新興市場股票收益基金（累積）（美元）", "積極型", "美元", ""],
["00300140", "貝萊德新興市場股票收益基金（穩定配息）（月配現）（美元）", "積極型", "美元", "1"],
["00300167", "貝萊德世界礦業基金Ｂ（累積）（美元）（後收）", "成長型", "美元", ""],
["00300136", "貝萊德拉丁美洲基金（累積）（澳幣避險）", "積極型", "澳幣", ""],
["00300144", "貝萊德世界科技基金（累積）（澳幣避險）", "成長型", "澳幣", ""],
["00300137", "貝萊德亞洲巨龍基金（累積）（澳幣避險）", "積極型", "澳幣", ""],
["00300156", "貝萊德新興市場中國除外基金（累積）（歐元避險）", "積極型", "歐元", ""],
["00300132", "貝萊德世界黃金基金（累積）（澳幣避險）", "積極型", "澳幣", ""],
["00300133", "貝萊德世界礦業基金（累積）（澳幣避險）", "成長型", "澳幣", ""],
["00300051", "貝萊德歐元儲備基金（在台未提供銷售）", "保守型", "歐元", ""],
["00300114", "貝萊德環球債券機會基金（月配現）（美元）（在台未提供銷售）", "保守型", "美元", "1"]
]"""

if __name__ == "__main__":
    main()
