"""
茨城県 就労継続支援A型事業所リスト作成（市町村単位で収集し、各詳細ページまで取得）

（広島県版 scraper_hiroshima_a_type.py と同じ手順。茨城県では snabi.jp は使わない）

データソース:
  Phase 0 - WAM NET 障害福祉サービス等情報公表システムのオープンデータ（事業所一覧CSV、最新の公表時点）。
            就労継続支援Ａ型の県内事業所の 名称・所在地・電話番号・URL を取得し、名寄せでは最優先とする。
            B型・就労移行支援の事業所は、Googleマップのみの施設がA型以外と判明する場合の除外に使う
  Phase 1 - 障がい者就労ナビ（shogaisha-shuro.com）茨城県 A型一覧を、検索フォームの市町村条件
            （m0〜m42）×「就労継続支援Ａ型」（t1）で市町村ごとに取得し、県全体の一覧（/?t1=1&k=）と
            件数を照合。各事業所の詳細ページから 名称・所在地・電話番号・Eメール（Cloudflare難読化を
            復号）・URL を取得
  Phase 2b - Google マップ「就労継続支援A型事業所 茨城県{市町村}」（44市町村 + 県全体）の
            検索結果 → 各スポットの詳細（名称・住所・電話・Webサイト・カテゴリ）
  Phase 3 - 名寄せ: 電話番号（住所か名称も一致）→ 住所（番地まで）→ 名称のコア（法人格・
            「就労継続支援A型」等を除去）＋市町村。名称・所在地・電話番号は 障がい者就労ナビ を優先。
            Googleマップのみの施設は、名称・カテゴリか公式サイトの見出しにA型の記載がある場合のみ追加
  Phase 4 - 公式サイトから メールアドレス・インスタURL・問い合わせフォームURL を取得
            公式サイト未判明で電話番号がある事業所は検索（ddgs）し、電話番号一致で検証して採用
  Phase 4b - 法人サイトを複数事業所で共有している場合、またはトップページに事業所の電話番号が無い場合は、
            サイト内から事業所ごとのページ（名称の固有部分・電話番号・町名で判定）を探し、
            公式サイトURL・問い合わせフォームURLを事業所単位にする（見つからなければ法人サイトのまま）

途中結果は data/ibaraki_a_type/ にキャッシュし、再実行時は未取得分のみ取得する。
環境変数 SITE_REFRESH=1 で公式サイト情報を取り直す。

出力列: 名称, メールアドレス, 公式サイトURL, 所在地, 電話番号, インスタURL, 問い合わせフォームURL
出力ファイル: 茨城県_就労継続支援A型事業所リスト.xlsx（市町村順 → 所在地順）
"""

import asyncio
import html as htmllib
import io
import json
import logging
import os
import random
import re
import sys
import time
import unicodedata
import warnings
from datetime import datetime
from urllib.parse import unquote, urljoin, urlparse
from urllib.robotparser import RobotFileParser

import pandas as pd
import phonenumbers
import requests
from bs4 import BeautifulSoup, XMLParsedAsHTMLWarning
from ddgs import DDGS
from phonenumbers import PhoneNumberFormat

# ── ロギング ──────────────────────────────────────────────
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

LOG_FILE = "scraper_ibaraki_a_type.log"
_sh = logging.StreamHandler(
    io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    if hasattr(sys.stdout, "buffer") else sys.stdout
)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[_sh, logging.FileHandler(LOG_FILE, encoding="utf-8")],
)
logger = logging.getLogger(__name__)
warnings.filterwarnings("ignore", category=XMLParsedAsHTMLWarning)
for _name in ("httpx", "primp", "ddgs", "urllib3"):
    logging.getLogger(_name).setLevel(logging.WARNING)

# ── 定数 ─────────────────────────────────────────────────
OUTPUT_FILE = "茨城県_就労継続支援A型事業所リスト.xlsx"
CACHE_DIR = os.path.join("data", "ibaraki_a_type")
PREF = "茨城県"
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
HEADERS = {"User-Agent": UA}

SHURO_BASE = "https://shogaisha-shuro.com"
SHURO_LIST_URL = f"{SHURO_BASE}/category/shuro/ibaraki/?t1=1&k="
SNABI_BASE = "https://snabi.jp"
SNABI_LIST_URL = f"{SNABI_BASE}/keizoku/type_a/34"  # 34 = 広島県
DELAY = 1.0

CITIES = (
    "水戸市", "日立市", "土浦市", "古河市", "石岡市", "結城市", "龍ケ崎市", "下妻市", "常総市", "常陸太田市",
    "高萩市", "北茨城市", "笠間市", "取手市", "牛久市", "つくば市", "ひたちなか市", "鹿嶋市", "潮来市", "守谷市",
    "常陸大宮市", "那珂市", "筑西市", "坂東市", "稲敷市", "かすみがうら市", "桜川市", "神栖市", "行方市", "鉾田市",
    "つくばみらい市", "小美玉市", "茨城町", "大洗町", "城里町", "東海村", "大子町", "美浦村", "阿見町", "河内町",
    "八千代町", "五霞町", "境町", "利根町",
)
GUN = ("東茨城郡", "那珂郡", "久慈郡", "稲敷郡", "結城郡", "猿島郡", "北相馬郡")
GMAPS_QUERIES = [f"就労継続支援A型事業所 {PREF}"] + [f"就労継続支援A型事業所 {PREF}{c}" for c in CITIES]
GMAPS_TABS = 4

OUTPUT_COLS = [
    "名称", "メールアドレス", "公式サイトURL",
    "所在地", "電話番号", "インスタURL", "問い合わせフォームURL",
]

SKIP_DOMAINS = [
    "shogaisha-shuro.com", "snabi.jp", "litalico", "knowbe.jp", "wam.go.jp", "kaigokensaku",
    "minnanokaigo.com", "fukushi.info", "ecat.jp", "j-fukushi.net", "agata-navi.com", "kokotomo.com", "shuro-navi.jp", "shuroiko", "workit", "fukushi-navi", "carekuru", "kaigo-hikaku",
    "navitime.co.jp", "itp.ne.jp", "mapion.co.jp", "mapfan.com", "goo.ne.jp", "wikipedia.org",
    "google.com", "google.co.jp", "bing.com", "yahoo.co.jp", "yahoo.com",
    "jp.indeed.com", "indeed.com", "stanby.com", "job-medley.com", "hellowork", "houjin",
    "baseconnect.in", "townpage", "jpnumber.com", "telnavi.jp", "ekiten.jp", "jmty.jp",
    "en-gage.net", "engage", "airwork", "mynavi.jp", "townwork", "baitoru", "hatarako",
    "ameblo.jp", "seesaa.net", "livedoor.jp", "hatenablog.com", "blogspot.com", "exblog.jp",
    "note.com", "instagram.com", "facebook.com", "twitter.com", "x.com", "youtube.com",
    "tiktok.com", "line.me", "lin.ee", ".lg.jp", ".go.jp", "pref.ibaraki",
]

PORTAL_TITLE_KWS = [
    "求人", "アルバイト", "転職", "口コミ", "クチコミ", "ランキング", "一覧｜", "一覧 |", "一覧】",
    "検索｜", "検索 |", "を探す", "まとめ", "電話番号", "企業情報", "法人番号", "の詳細",
    "事業所検索", "比較", "おすすめ", "選び方", "件】",
]


NAME_FIX: dict[str, str] = {}
MANUAL_PATCH: dict[str, dict] = {}


# ── 共通ユーティリティ ────────────────────────────────────

def _cache(name: str):
    path = os.path.join(CACHE_DIR, name)
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return None


def _save_cache(name: str, data) -> None:
    os.makedirs(CACHE_DIR, exist_ok=True)
    tmp = os.path.join(CACHE_DIR, name + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    # OneDrive の同期中はファイルがロックされて置き換えに失敗することがあるため再試行する
    for i in range(10):
        try:
            os.replace(tmp, os.path.join(CACHE_DIR, name))
            return
        except PermissionError:
            time.sleep(0.5 * (i + 1))
    logger.warning(f"  キャッシュ保存失敗（ロック中）: {name}")


def _nfkc(s) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip()


def _digits(s) -> str:
    return re.sub(r"\D", "", str(s or ""))


def format_phone(s: str) -> str:
    """日本の市外局番の境界に従ってハイフンを入れる。"""
    s = _nfkc(s)
    m = re.search(r"0\d[\d\-‐ー−–()（） ]{7,14}\d", s)
    if not m:
        return ""
    d = _digits(m.group(0))
    if len(d) not in (10, 11) or len(set(d)) == 1:
        return ""
    try:
        return phonenumbers.format_number(phonenumbers.parse(d, "JP"), PhoneNumberFormat.NATIONAL)
    except phonenumbers.NumberParseException:
        return m.group(0)


_MUNI_RE = re.compile(r"^(?:" + "|".join(GUN) + r")?(" + "|".join(CITIES) + r")")


def norm_addr(s: str) -> str:
    a = _nfkc(s)
    a = re.sub(r"〒?\s*\d{3}-?\d{4}\s*", "", a).strip()
    a = a.replace("龍ヶ崎", "龍ケ崎").replace("竜ケ崎", "龍ケ崎")
    i = a.find(PREF)
    if i > 0:
        a = a[i:]
    if not a.startswith(PREF) and _MUNI_RE.match(a):
        a = PREF + a
    a = re.sub(r"(?<=\d)[−‐ー–―](?=\d)", "-", a)
    return re.sub(r"\s+", " ", a)


def city_of(addr: str) -> str:
    a = norm_addr(addr)
    if not a.startswith(PREF):
        return ""
    m = _MUNI_RE.match(a[len(PREF):].replace(" ", ""))
    return m.group(1) if m else ""


def _kanji_num(k: str) -> str:
    d = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
    if "十" in k:
        hi, _, lo = k.partition("十")
        return str((d.get(hi, 1) if hi else 1) * 10 + (d.get(lo, 0) if lo else 0))
    return str(d.get(k, k))


def _street(ak: str) -> str:
    """住所キーから市区町村名を除いた町名・番地の部分"""
    m = re.match(r"^_?(?:" + "|".join(CITIES) + r")(.+)$", ak)
    return m.group(1) if m else ""


def addr_key(s: str) -> str:
    """名寄せ用の住所キー（市区町以降・番地まで）"""
    # 空白は区切りとして残す（「13-20 2F」の 20 と 2F が「202」とつながらないように）
    a = norm_addr(s).replace(PREF, "").strip().replace(" ", "_")
    a = re.sub(r"^(?:" + "|".join(GUN) + ")", "", a)
    # 表記ゆれ: 「ヶ/ケ」、漢数字の丁目（「二丁目」→「2丁目」）
    a = a.replace("ヶ", "ケ").replace("ヵ", "ケ")
    a = re.sub(r"([一二三四五六七八九十]+)丁目", lambda m: _kanji_num(m.group(1)) + "丁目", a)
    a = re.sub(r"(\d+)丁目", r"\1-", a)
    a = re.sub(r"(\d+)番地?の?", r"\1-", a)
    a = re.sub(r"(\d+)号", r"\1", a)
    a = a.replace("大字", "").replace("字", "")
    m = re.match(r"(.+?\d+(?:-\d+)*)", a)
    return (m.group(1) if m else "").rstrip("-")


def name_core(name: str) -> str:
    s = _nfkc(name)
    s = re.sub(r"[【\[(（][^】\])）]*[】\])）]", "", s)
    s = re.sub(r"障[が害]い?福祉サービス事業所|障害者多機能型事業所|多機能型事業所|特定非営利活動法人|NPO法人|社会福祉法人|一般社団法人|一般財団法人|合同会社|株式会社|有限会社|"
               r"就労継続支援\s*[AaＡ]\s*型(?:事業所)?|就労支援(?:事業所)?|A型(?:事業所)?|事業所", "", s)
    s = re.sub(r"[\s・･\-‐ー−–「」『』!！]", "", s)
    # ひらがな→カタカナ（「ありがとう」と「アリガトウ」）
    s = "".join(chr(ord(c) + 0x60) if "ぁ" <= c <= "ゖ" else c for c in s)
    return s.lower()


_robots_cache: dict[str, RobotFileParser] = {}


def _is_allowed(url: str) -> bool:
    parsed = urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    if origin not in _robots_cache:
        rp = RobotFileParser()
        try:
            r = requests.get(f"{origin}/robots.txt", headers=HEADERS, timeout=10)
            body = r.text if r.status_code == 200 else ""
            if "<html" in body[:500].lower():
                body = ""
            rp.parse(body.splitlines())
        except Exception:
            rp.parse([])
        _robots_cache[origin] = rp
    try:
        return _robots_cache[origin].can_fetch(UA, url)
    except Exception:
        return True


def _is_skip(url: str) -> bool:
    # 事業所検索サイトの一覧・検索結果ページ（/search/）も公式サイトとしない
    return any(d in url for d in SKIP_DOMAINS) or "/search/" in urlparse(url).path


def clean_url(url: str) -> str:
    url = url.strip()
    p = urlparse(url)
    q = "&".join(kv for kv in p.query.split("&")
                 if kv and not re.match(r"(utm_\w+|fbclid|gclid|yclid)=", kv))
    return p._replace(query=q).geturl()


def _fetch_text(url: str, timeout: int = 25) -> str | None:
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout)
        if r.status_code >= 400:
            return None
        r.encoding = "utf-8"
        return r.text
    except Exception as e:
        logger.debug(f"取得失敗: {url} / {e}")
        return None


def _decode_cfemail(encoded: str) -> str:
    try:
        key = int(encoded[:2], 16)
        return bytes(int(encoded[i:i + 2], 16) ^ key for i in range(2, len(encoded), 2)).decode("utf-8")
    except Exception:
        return ""


# ── Phase 0: WAM NET 障害福祉サービス等情報公表システム オープンデータ ──

WAM_OPENDATA_PAGE = "https://www.wam.go.jp/content/wamnet/pcpub/top/sfkopendata/"
# Googleマップのみの施設の判定用: WAM で A型以外（B型・就労移行支援）として届け出られている事業所の電話番号・住所
WAM_NON_A: dict[str, set] = {"tel": set(), "addr": set()}


def _wam_rows(service_re: str) -> tuple[list[dict], str]:
    """WAM NET のオープンデータ（事業所一覧CSV）のうち、サービス名が service_re に合う最新ファイルの
    県内の行を返す（data/wam/ にキャッシュ）。"""
    try:
        r = requests.get(WAM_OPENDATA_PAGE, headers=HEADERS, timeout=30)
        r.encoding = r.apparent_encoding
        soup = BeautifulSoup(r.text, "lxml")
        links = [a["href"] for a in soup.find_all("a", href=True)
                 if re.fullmatch(service_re, _nfkc(a.get_text(" ", strip=True))) and a["href"].endswith(".zip")]
    except Exception as e:
        logger.warning(f"WAM オープンデータのページ取得失敗: {e}")
        links = []
    if not links:
        logger.warning(f"WAM オープンデータ: {service_re} のファイルが見つからない")
        return [], ""
    url = urljoin(WAM_OPENDATA_PAGE, sorted(links)[-1])  # sfkopendata_YYYYMM_NN.zip の最新
    period = re.search(r"sfkopendata_(\d{6})_", url)
    path = os.path.join("data", "wam", os.path.basename(url))
    if not os.path.exists(path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        resp = requests.get(url, headers=HEADERS, timeout=60)
        resp.raise_for_status()
        with open(path, "wb") as f:
            f.write(resp.content)
    import csv
    import zipfile
    with zipfile.ZipFile(path) as z:
        text = z.read(z.namelist()[0]).decode("utf-8-sig")
    rows = []
    for row in csv.DictReader(io.StringIO(text)):
        addr = norm_addr((row.get("事業所住所（市区町村）") or "") + (row.get("事業所住所（番地以降）") or ""))
        if addr.startswith(PREF):
            row["_addr"] = addr
            rows.append(row)
    return rows, period.group(1) if period else "?"


def fetch_wam() -> list[dict]:
    """WAM NET のオープンデータ（就労継続支援Ａ型）から県内の事業所を取得する。
    あわせて B型・就労移行支援の事業所の電話番号・住所を WAM_NON_A に読み込む。"""
    rows, period = _wam_rows(r"就労継続支援\s*A型")
    out = []
    for row in rows:
        web = (row.get("事業所URL") or "").strip() or (row.get("法人URL") or "").strip()
        web = clean_url(web) if web.startswith("http") and not _is_skip(web) else ""
        out.append({"src": "WAM", "name": re.sub(r"\s+", " ", _nfkc(row.get("事業所の名称", ""))),
                    "addr": row["_addr"], "tel": format_phone(row.get("事業所電話番号", "")),
                    "email": "", "web": web, "detail": "WAM"})
    logger.info(f"Phase 0: WAM NET オープンデータ（{period}時点）{PREF} A型 {len(out)} 件"
                f"（電話 {sum(1 for r in out if r['tel'])} / URL {sum(1 for r in out if r['web'])}）")
    a_tels = {_digits(r["tel"]) for r in out}
    n = 0
    for label in (r"就労継続支援\s*B型", r"就労移行支援"):
        others, _ = _wam_rows(label)
        for row in others:
            t = _digits(format_phone(row.get("事業所電話番号", "")))
            if t and t not in a_tels:
                WAM_NON_A["tel"].add(t)
            ak = addr_key(row["_addr"])
            if ak:
                WAM_NON_A["addr"].add(ak)
            n += 1
    WAM_NON_A["addr"] -= {addr_key(r["addr"]) for r in out}  # A型と同じ住所（多機能型）は除外対象にしない
    logger.info(f"Phase 0: WAM NET B型・就労移行支援 {n} 件（Googleマップのみの施設の判定に使用）")
    return out


# ── Phase 1: 障がい者就労ナビ ─────────────────────────────

def _parse_shuro_detail(url: str, name_hint: str) -> dict | None:
    text = _fetch_text(url)
    if text is None:
        return None
    soup = BeautifulSoup(text, "lxml")
    h = soup.find("h1")
    rec = {"src": "障がい者就労ナビ", "name": _nfkc(h.get_text(strip=True) if h else name_hint) or name_hint,
           "addr": "", "tel": "", "email": "", "web": "", "detail": url, "types": ""}
    for tr in soup.select("table tr"):
        th, td = tr.find("th"), tr.find("td")
        if not th or not td:
            continue
        key = th.get_text(strip=True)
        if key == "所在地":
            rec["addr"] = norm_addr(td.get_text(" ", strip=True))
        elif key == "電話番号":
            rec["tel"] = format_phone(td.get_text(" ", strip=True))
        elif key == "Eメール":
            cf = td.find(attrs={"data-cfemail": True})
            if cf:
                rec["email"] = _decode_cfemail(cf["data-cfemail"])
            else:
                a = td.find("a", href=re.compile(r"email-protection#"))
                if a:
                    rec["email"] = _decode_cfemail(a["href"].split("#", 1)[1])
        elif key == "URL":
            a = td.find("a", href=True)
            href = a["href"].strip() if a else ""
            if href.startswith("http") and not _is_skip(href):
                rec["web"] = clean_url(href)
        elif key == "事業所種別":
            rec["types"] = _nfkc(td.get_text(" ", strip=True))
    return rec


def _shuro_list(url: str) -> tuple[list[tuple[str, str]], int, BeautifulSoup | None]:
    text = _fetch_text(url)
    if text is None:
        return [], -1, None
    soup = BeautifulSoup(text, "lxml")
    m = re.search(r"(\d+)\s*件", soup.get_text())
    items = []
    for li in soup.select("ul.facility_list li.clearfix"):
        if not li.find("div", class_="type-a-icon"):
            continue
        nd = li.find("div", class_="institution-name")
        a = nd.find("a", href=True) if nd else None
        if a:
            items.append((nd.get_text(strip=True), urljoin(SHURO_BASE, a["href"])))
    return items, int(m.group(1)) if m else len(items), soup


def fetch_shuro() -> list[dict]:
    pref_items, pref_total, soup = _shuro_list(SHURO_LIST_URL)
    if soup is None:
        logger.warning("障がい者就労ナビ 一覧の取得に失敗")
        return []
    logger.info(f"Phase 1: 障がい者就労ナビ 県全体の一覧 {len(pref_items)} 件（表示件数 {pref_total}）")
    # 検索フォームの市町村チェックボックス（m0, m1, ...）で市町村ごとに一覧を取得する
    munis = []
    for inp in soup.select('input[type="checkbox"]'):
        name = inp.get("name", "")
        if re.fullmatch(r"m\d+", name):
            label = (inp.find_next(string=True) or "").strip()
            munis.append((name, label))
    base = SHURO_LIST_URL.split("?")[0]
    by_url: dict[str, str] = {}
    for key, label in munis:
        items, total, _ = _shuro_list(f"{base}?{key}=1&t1=1&k=")
        time.sleep(DELAY)
        for n, u in items:
            by_url.setdefault(u, n)
        logger.info(f"  {label}: {len(items)} 件 (表示件数 {total} / 累計 {len(by_url)} 件)")
    missing = [(n, u) for n, u in pref_items if u not in by_url]
    for n, u in missing:
        by_url[u] = n
    logger.info(f"  市町村検索 {len(by_url) - len(missing)} 件 / 県全体の一覧 {len(pref_items)} 件 /"
                f" 市町村検索で漏れていた事業所 {len(missing)} 件" + (f" {[n for n, _ in missing]}" if missing else ""))
    items = [(n, u) for u, n in by_url.items()]

    details: dict[str, dict] = _cache("shuro_details.json") or {}
    todo = [(n, u) for n, u in items if u not in details]
    for i, (n, u) in enumerate(todo, 1):
        rec = _parse_shuro_detail(u, n)
        time.sleep(DELAY)
        if rec:
            details[u] = rec
        if i % 20 == 0 or i == len(todo):
            _save_cache("shuro_details.json", details)
            logger.info(f"  詳細 {i}/{len(todo)}")
    out = []
    for n, u in items:
        if u in details:
            # 詳細ページの見出しはキャッチコピーのことがある（「つなげよう。農ある暮らしとICT。」等）ため、
            # 名称は一覧ページの事業所名を使う
            rec = dict(details[u])
            rec["name"] = _nfkc(n) or rec["name"]
            rec["name"] = NAME_FIX.get(rec["name"], rec["name"])
            out.append(rec)
    no_a = [r["name"] for r in out if r["types"] and not re.search(r"A型|Ａ型", r["types"])]
    if no_a:
        logger.warning(f"  事業所種別にA型の無い事業所: {no_a}")
    logger.info(f"Phase 1 完了: {len(out)} 件"
                f"（電話 {sum(1 for r in out if r['tel'])} / メール {sum(1 for r in out if r['email'])} /"
                f" URL {sum(1 for r in out if r['web'])}）")
    return out


# ── Phase 2: LITALICO仕事ナビ（snabi.jp） ─────────────────

_SNABI_ITEM_RE = re.compile(r'&quot;id&quot;:(\d+),&quot;name&quot;:&quot;([^&]*)&quot;,&quot;hurigana&quot;:')


def fetch_snabi() -> list[dict]:
    found: dict[str, str] = {}
    city_names: dict[str, str] = {}  # snabi の市区町村ID → 名称（一覧ページの市区町村リンクから）
    total = None
    page = 1
    while True:
        text = _fetch_text(SNABI_LIST_URL + (f"?page={page}" if page > 1 else ""))
        time.sleep(DELAY)
        if text is None:
            logger.warning(f"  snabi 一覧 page {page} 取得失敗")
            break
        if total is None:
            m = re.search(r'&quot;total_count&quot;:(\d+)', text)
            total = int(m.group(1)) if m else 0
        for cid, cname in re.findall(r'href="/keizoku/type_a/34/(\d+)"[^>]*>\s*(?:<[^>]+>\s*)*([^<]+)', text):
            city_names.setdefault(cid, cname.strip())
        items = _SNABI_ITEM_RE.findall(text)
        new = [(fid, n) for fid, n in items if fid not in found]
        for fid, n in new:
            found[fid] = htmllib.unescape(n)
        logger.info(f"  snabi 一覧 page {page}: {len(items)} 件（累計 {len(found)} / 総数 {total}）")
        if not new or len(found) >= total:
            break
        page += 1
    if len(found) < (total or 0):
        logger.warning(f"  snabi: 総数 {total} に対し {len(found)} 件しか取得できず")

    details: dict[str, dict] = _cache("snabi_details.json") or {}
    todo = [fid for fid in found if fid not in details or "city_id" not in details[fid]]
    logger.info(f"Phase 2: snabi 詳細ページ {len(todo)} 件を取得（取得済 {len(details)}）")
    for i, fid in enumerate(todo, 1):
        text = _fetch_text(f"{SNABI_BASE}/facility/{fid}")
        time.sleep(DELAY)
        if text:
            u = htmllib.unescape(text)
            addr = re.search(r'"full_address"\s*:\s*"([^"]*)"', u)
            hp = re.search(r'"homepage_url"\s*:\s*"([^"]*)"', u)
            tel = re.search(r'"telephone"\s*:\s*"([^"]*)"', u)
            city = re.search(r'/keizoku/type_a/34/(\d+)', u)
            details[fid] = {"addr": addr.group(1) if addr else "", "web": hp.group(1) if hp else "",
                            "tel_raw": tel.group(1) if tel else "", "city_id": city.group(1) if city else ""}
        if i % 20 == 0 or i == len(todo):
            _save_cache("snabi_details.json", details)
            logger.info(f"  snabi 詳細 {i}/{len(todo)}")
    out = []
    for fid, name in found.items():
        d = details.get(fid, {})
        web = d.get("web", "")
        web = clean_url(web) if web.startswith("http") and not _is_skip(web) else ""
        tel = format_phone(d.get("tel_raw", ""))
        # snabi の 050 番号は LITALICO の問い合わせ転送番号なので事業所の電話番号としては使わない
        if _digits(tel).startswith("050"):
            tel = ""
        addr = norm_addr(d.get("addr", ""))
        city = city_names.get(d.get("city_id", ""), "")
        if not addr and city:
            # 掲載プランの都合で住所が非公開の事業所は、パンくずの市区町村まで記載する
            addr = f"{PREF}{city}（詳細住所非公開）"
        rec = {"src": "snabi", "name": _nfkc(name), "addr": addr, "tel": tel,
               "email": "", "web": web, "detail": f"{SNABI_BASE}/facility/{fid}"}
        for k, v in MANUAL_PATCH.get(rec["name"], {}).items():
            rec[k] = v
        out.append(rec)
    logger.info(f"Phase 2 完了: {len(out)} 件（住所 {sum(1 for r in out if r['addr'])} /"
                f" URL {sum(1 for r in out if r['web'])}）")
    return out


# ── Phase 3: 名寄せ ──────────────────────────────────────

# ── Phase 2b: Google マップ ───────────────────────────────

async def fetch_gmaps() -> list[dict]:
    from playwright.async_api import async_playwright

    links: dict[str, str] = _cache("gmaps_links.json") or {}
    done_q: list[str] = _cache("gmaps_done_queries.json") or []
    details: dict[str, dict] = _cache("gmaps_details.json") or {}
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        ctx = await browser.new_context(locale="ja-JP", user_agent=UA)
        ssem = asyncio.Semaphore(GMAPS_TABS)

        async def _search(q: str) -> None:
            if q in done_q:
                return
            async with ssem:
                pg = await ctx.new_page()
                try:
                    await pg.goto("https://www.google.com/maps/search/" + q.replace(" ", "+") + "?hl=ja",
                                  wait_until="domcontentloaded", timeout=60000)
                    await pg.wait_for_timeout(5000)
                    feed = pg.locator('div[role="feed"]')
                    if await feed.count():
                        last, same = 0, 0
                        for _ in range(80):
                            await feed.evaluate("e => e.scrollBy(0, 5000)")
                            await pg.wait_for_timeout(1500)
                            if await pg.locator("text=リストの最後に到達しました").count():
                                break
                            n = await pg.locator("a.hfpxzc").count()
                            same = same + 1 if n == last else 0
                            last = n
                            if same >= 6:
                                break
                        items = await pg.eval_on_selector_all(
                            "a.hfpxzc", "as => as.map(a => [a.getAttribute('aria-label'), a.href])")
                    else:
                        # 1件だけヒットした場合は詳細ページが直接開く
                        items = [[await pg.locator("h1").first.inner_text(), pg.url]] if "/place/" in pg.url else []
                    new = 0
                    for label, href in items:
                        key = href.split("?")[0]
                        if key not in links:
                            links[key] = label or ""
                            new += 1
                    done_q.append(q)
                    logger.info(f"  Gマップ検索「{q}」{len(items)} 件（新規 {new} / 累計 {len(links)}）")
                except Exception as e:
                    logger.warning(f"  Gマップ検索失敗「{q}」: {e}")
                finally:
                    await pg.close()
                    _save_cache("gmaps_links.json", links)
                    _save_cache("gmaps_done_queries.json", done_q)

        logger.info(f"Phase 2b: Google マップ 検索 {len(GMAPS_QUERIES)} クエリ（済 {len(done_q)}）")
        await asyncio.gather(*[_search(q) for q in GMAPS_QUERIES])

        todo = [h for h in links if h not in details]
        logger.info(f"Phase 2b: Google マップ {len(todo)} 件の詳細を取得（取得済 {len(details)}）")
        sem = asyncio.Semaphore(GMAPS_TABS)
        cnt = {"n": 0}

        async def _detail(href: str, name: str) -> None:
            async with sem:
                tab = await ctx.new_page()
                rec = {"name": _nfkc(name), "addr": "", "tel": "", "web": "", "category": ""}
                try:
                    await tab.goto(href + "?hl=ja", wait_until="domcontentloaded", timeout=60000)
                    try:
                        await tab.wait_for_selector(
                            'button[data-item-id="address"], button[data-item-id^="phone:tel:"]', timeout=20000)
                    except Exception:
                        pass
                    await tab.wait_for_timeout(1200)
                    if await (h1 := tab.locator("h1").first).count():
                        rec["name"] = _nfkc(await h1.inner_text()) or rec["name"]
                    if await (a := tab.locator('button[data-item-id="address"]').first).count():
                        rec["addr"] = await a.get_attribute("aria-label") or ""
                    if await (t := tab.locator('button[data-item-id^="phone:tel:"]').first).count():
                        rec["tel"] = await t.get_attribute("aria-label") or ""
                    if await (w := tab.locator('a[data-item-id="authority"]').first).count():
                        rec["web"] = await w.get_attribute("href") or ""
                    if await (c := tab.locator("button.DkEaL").first).count():
                        rec["category"] = (await c.inner_text()).strip()
                    if await tab.locator("text=閉業").count():
                        rec["closed"] = True
                    if rec["addr"] or rec["tel"] or rec.get("closed"):
                        details[href] = rec  # 読み込めなかったものは保存せず次回再取得
                except Exception as e:
                    logger.debug(f"詳細失敗 {name}: {e}")
                finally:
                    await tab.close()
                cnt["n"] += 1
                if cnt["n"] % 25 == 0:
                    logger.info(f"  Gマップ詳細 {cnt['n']}/{len(todo)}")
                    _save_cache("gmaps_details.json", details)

        await asyncio.gather(*[_detail(h, links[h]) for h in todo])
        _save_cache("gmaps_details.json", details)
        await browser.close()

    out = []
    for d in details.values():
        if d.get("closed"):
            continue
        web = d.get("web", "")
        r = {"src": "Googleマップ", "name": _nfkc(d["name"]), "addr": norm_addr(d["addr"]),
             "tel": format_phone(d["tel"]), "email": "",
             "web": clean_url(web) if web.startswith("http") and not _is_skip(web) else ""}
        r["category"] = d.get("category", "")
        r["raw_web"] = d.get("web", "")
        out.append(r)
    logger.info(f"Phase 2b 完了: {len(out)} 件（閉業除く、未取得 {len([h for h in links if h not in details])}）")
    return out


_DERM_TEXT_RE = re.compile(r"皮膚科|皮フ科|ひふ科")
# 「皮膚科の診療はなくなりました」等、皮膚科の廃止・休止の告知
_DERM_ENDED_RE = re.compile(r"(?:皮膚科|皮フ科|ひふ科)[^。]{0,20}(?:なくな|廃止|閉鎖|終了(?:いた)?しま|休止(?:いた)?しま)")


def _region_ok(g_addr: str, r_addr: str) -> bool:
    """市区町（または郡）が矛盾しないか。住所非公開の snabi は「広島県安芸郡」等の地域までで比較する。"""
    if not r_addr or not g_addr:
        return True
    for a, b in ((r_addr, g_addr), (g_addr, r_addr)):
        if "詳細住所非公開" in a:
            region = a.split("（")[0]
            return b.startswith(region) or b.split("（")[0].startswith(region) or region.startswith(b.split("（")[0])
    return city_of(g_addr) == city_of(r_addr)


ATYPE_RE = re.compile(r"[AＡ]\s*型|雇用型")


def _atype_in_head(html: str) -> bool:
    soup = BeautifulSoup(html, "lxml")
    # <title> は法人全体のSEO用キーワード（「就労継続支援A型・B型」等）のことが多いため見出しのみで判定する
    head = " ".join(h.get_text(" ") for h in soup.find_all(["h1", "h2", "h3"])[:15])
    return bool(ATYPE_RE.search(_nfkc(head)))


def site_mentions_atype(url: str) -> bool:
    """公式サイト（トップと事業案内系ページ）のタイトル・見出しに就労継続支援A型の記載があるか。
    本文だけの記載は「A型とB型の違い」等の制度説明のことが多いため根拠にしない。"""
    if not url or _is_skip(url):
        return False
    final, html = _get(url)
    if not html:
        return False
    if _atype_in_head(html):
        return True
    soup = BeautifulSoup(html, "lxml")
    host = urlparse(final).netloc
    links = list(dict.fromkeys(
        urljoin(final, a["href"]) for a in soup.find_all("a", href=True)
        if urlparse(urljoin(final, a["href"])).netloc == host and ATYPE_RE.search(_nfkc(a.get_text(" ")))))
    for href in links[:4]:
        _, h = _get(href)
        if h and _atype_in_head(h):
            return True
        time.sleep(0.3)
    return False


def merge(shuro: list[dict], snabi: list[dict], gmaps: list[dict]) -> list[dict]:
    groups: list[dict] = []
    by_tel: dict[str, list[dict]] = {}
    by_addr: dict[str, list[dict]] = {}
    by_name: dict[str, list[dict]] = {}

    def _find(r: dict) -> dict | None:
        nk = name_core(r["name"])
        ak = addr_key(r["addr"])
        tel = _digits(r["tel"])
        # 法人の代表番号を複数拠点で共有していることがあるため（清風会の各工場等）、
        # 電話番号一致は住所が同じか名称が包含関係の場合のみ同一とみなす
        for g in by_tel.get(tel, []) if tel else []:
            gak = addr_key(g["所在地"])
            # 番地まで判明していて異なる住所は別拠点（「境総合サービス」と「境総合サービス 石岡事業所」等）。
            # ただし枝番の有無だけの違い（「姥賀町579」と「姥賀町579-5」）は同一とみなす
            if ak and gak and ak != gak and not (ak.startswith(gak + "-") or gak.startswith(ak + "-")):
                # 市区町村名だけが異なる（届出の市区町村の誤り等）場合は、町名以降が一致すれば同一とみなす
                if _street(ak) and _street(ak) == _street(gak):
                    return g
                # Googleマップの施設は電話番号＋市区町村の一致で既存の事業所の補完に使う（新規追加はしない）
                if r["src"] == "Googleマップ" and city_of(r["addr"]) and city_of(r["addr"]) == city_of(g["所在地"]):
                    return g
                continue
            return g
        cands = by_addr.get(ak, []) if ak else []
        for g in cands:  # 同一住所で名称が包含関係
            gk = name_core(g["名称"])
            if nk and gk and (nk in gk or gk in nk):
                return g
        if len(cands) == 1 and r["src"] == "snabi":
            # snabi は事業所名のみ（法人名や「A型」の有無が異なる）ことが多いため、
            # 同一住所の事業所が1つだけなら同一とみなす
            return cands[0]
        for g in by_name.get(nk, []) if nk else []:
            # 同名の別事業所（チェーン）を誤って統合しないよう市区町の一致も要求
            if _region_ok(g["所在地"], r["addr"]):
                return g
        if r["src"] != "WAM" and len(nk) >= 3:
            # snabi・Googleマップの事業所名は表記が短い・異なる（「self-A・広島海五日市」と
            # 「self-A・広島海 五日市 A」、「障がい」と「障害」等）ため、名称の包含関係で照合する。
            # 住所が分かる場合は市区町（郡）の一致も要求し、住所の番地が両方判明して異なるものは別拠点とする
            for g in groups:
                gk = name_core(g["名称"])
                gak = addr_key(g["所在地"])
                if gk and (nk in gk or gk in nk) and _region_ok(g["所在地"], r["addr"]) \
                        and not (ak and gak and ak != gak):
                    return g
        return None

    def _index(g: dict, r: dict) -> None:
        if _digits(r["tel"]):
            if g not in by_tel.setdefault(_digits(r["tel"]), []):
                by_tel[_digits(r["tel"])].append(g)
        ak = addr_key(g["所在地"])
        if ak and g not in by_addr.setdefault(ak, []):
            by_addr[ak].append(g)
        for nk in {name_core(r["name"]), name_core(g["名称"])}:
            if nk and g not in by_name.setdefault(nk, []):
                by_name[nk].append(g)

    def _add(r: dict, create: bool = True) -> dict | None:
        g = _find(r)
        if g is None:
            if not create:
                return None
            g = {"名称": r["name"], "所在地": r["addr"], "電話番号": r["tel"], "公式サイトURL": "",
                 "メールアドレス": r["email"], "インスタURL": "", "問い合わせフォームURL": "",
                 "_src": set(), "_src_email": r["email"]}
            groups.append(g)
        else:
            if not g["電話番号"] and r["tel"]:
                g["電話番号"] = r["tel"]
            # 住所非公開の事業所は Googleマップ等で判明した住所に置き換える
            if r["addr"] and (not g["所在地"] or ("詳細住所非公開" in g["所在地"] and "詳細住所非公開" not in r["addr"])):
                g["所在地"] = r["addr"]
        # 障がい者就労ナビの掲載メールアドレスは、WAM の事業所と統合された場合も引き継ぐ
        if r.get("email") and not g["_src_email"]:
            g["_src_email"] = r["email"]
            g["メールアドレス"] = g["メールアドレス"] or r["email"]
        raw = r.get("raw_web", "")
        if "instagram.com" in raw and not g["インスタURL"]:
            g["インスタURL"] = raw.split("?")[0].rstrip("/")
        if r["web"] and not _is_skip(r["web"]) and not g["公式サイトURL"]:
            g["公式サイトURL"] = r["web"]
        g["_src"].add(r["src"])
        _index(g, r)
        return g

    # WAM（都道府県へ届け出られた公表情報）→ 障がい者就労ナビ の順に入れて名称・所在地・電話番号を優先
    n_wam = sum(1 for r in shuro if r["src"] == "WAM")
    shuro_added = []
    for r in shuro:
        before = len(groups)
        _add(r)
        if r["src"] != "WAM" and len(groups) > before:
            shuro_added.append(r["name"])
    if n_wam:
        logger.info(f"Phase 3: WAM {n_wam} 件 / 障がい者就労ナビのみ（WAM未掲載）{len(shuro_added)} 件 {shuro_added}")
        wam_only = [g["名称"] for g in groups if g["_src"] == {"WAM"}]
        logger.info(f"  WAMのみ（障がい者就労ナビ未掲載）{len(wam_only)} 件 {wam_only}")
    n_shuro = len(groups)
    sn_added = []
    for r in snabi:
        before = len(groups)
        _add(r)
        if len(groups) > before:
            sn_added.append(f"{r['name']}（{r['addr'] or '住所非公開'}）")
    logger.info(f"Phase 3: snabi 既存と一致 {len(snabi) - len(sn_added)} / snabi のみで追加 {len(sn_added)}")
    logger.info(f"  snabi のみ: {sn_added}")

    # Googleマップ: 既存と一致すれば電話番号・住所・URLの補完のみ。一致しない施設は
    # 施設名・カテゴリにA型の記載があるか、公式サイトにA型の記載がある場合のみ追加する
    in_pref = [r for r in gmaps if r["addr"].startswith(PREF)]
    gm_matched, gm_added, gm_rej = 0, [], []
    for r in in_pref:
        if _add(r, create=False) is not None:
            gm_matched += 1
            continue
        # WAM で B型・就労移行支援として届け出られている事業所（電話番号・住所が一致）は A型ではない
        if _digits(r["tel"]) in WAM_NON_A["tel"] or (addr_key(r["addr"]) and addr_key(r["addr"]) in WAM_NON_A["addr"]):
            gm_rej.append(f"{r['name']}（WAM でB型・就労移行支援）")
            continue
        text = r["name"] + " " + r.get("category", "")
        if re.search(r"[BＢ]\s*型|移行|放課後|デイサービス|グループホーム|相談支援|生活介護", r["name"]) \
                and not ATYPE_RE.search(r["name"]):
            gm_rej.append(r["name"])
            continue
        if ATYPE_RE.search(_nfkc(text)):
            reason = "名称"
        elif site_mentions_atype(r["web"]):
            reason = "公式サイト記載"
        else:
            gm_rej.append(r["name"])
            continue
        _add(r)
        gm_added.append(f"{r['name']}（{reason}）")
    logger.info(f"  Googleマップ 県内 {len(in_pref)} 件: 既存と一致 {gm_matched} / A型として追加 {len(gm_added)} /"
                f" A型を確認できず除外 {len(gm_rej)}")
    logger.info(f"  Googleマップのみで追加: {gm_added}")
    logger.info(f"  Googleマップ 除外: {gm_rej}")
    logger.info(f"Phase 3: 名寄せ後 {len(groups)} 件（障がい者就労ナビ {n_shuro} / snabi追加 {len(sn_added)} /"
                f" Gマップ追加 {len(gm_added)}）")
    return groups


# ── Phase 4: 公式サイトから追加情報 ──────────────────────

def _get(url: str) -> tuple[str, str]:
    if _is_skip(url) or not _is_allowed(url):
        return "", ""
    try:
        r = requests.get(url, headers=HEADERS, timeout=12, allow_redirects=True)
        if r.status_code >= 400 or "html" not in r.headers.get("Content-Type", "html"):
            return "", ""
        r.encoding = r.apparent_encoding if r.encoding in (None, "ISO-8859-1") else r.encoding
        return r.url, r.text
    except Exception:
        return "", ""


EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")
_CONTACT_HREF_RE = re.compile(r"contact|inquiry|toiawase|otoiawase|/form(?!ation)|mailform", re.I)
_CONTACT_TEXT_RE = re.compile(r"お問い?合わ?せ|問い?合わ?せ|メールフォーム|ご相談フォーム")


def _parse_site(url: str, html: str, result: dict) -> list[str]:
    soup = BeautifulSoup(html, "lxml")
    host = urlparse(url).netloc
    if not result.get("メールアドレス"):
        cf = soup.find(attrs={"data-cfemail": True})
        mail = _decode_cfemail(cf["data-cfemail"]) if cf else ""
        if not mail:
            for a in soup.find_all("a", href=True):
                if a["href"].lower().startswith("mailto:"):
                    mail = a["href"][7:].split("?")[0].strip()
                    break
        if not mail:
            ms = [e for e in EMAIL_RE.findall(soup.get_text(" "))
                  if not re.search(r"\.(png|jpe?g|gif|svg|webp)$|example|sentry|wixpress|@2x", e, re.I)]
            mail = ms[0] if ms else ""
        if mail and EMAIL_RE.fullmatch(mail) and not re.search(r"no-?reply", mail, re.I):
            result["メールアドレス"] = mail
    if not result.get("インスタURL"):
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if re.match(r"(?:https?:)?//(?:www\.)?instagram\.com/[^/?#]+", href) \
                    and not re.search(r"/(p|reel|explore|stories)/", href):
                href = ("https:" + href) if href.startswith("//") else href
                result["インスタURL"] = href.split("?")[0].rstrip("/")
                break
    if not result.get("_tel"):
        tels = [a["href"][4:] for a in soup.find_all("a", href=True) if a["href"].lower().startswith("tel:")]
        tels += re.findall(r"0\d{1,4}[-‐ー−(（]\d{1,4}[-‐ー−)）]\d{3,4}", _nfkc(soup.get_text(" ")))
        for t in tels:
            f = format_phone(t)
            if f and not _digits(f).startswith(("0120", "0800", "050")):
                result["_tel"] = f
                break
    follow: list[str] = []
    for a in soup.find_all("a", href=True):
        href, text = a["href"].strip(), a.get_text(strip=True)
        if href.startswith(("#", "mailto:", "tel:", "javascript:")):
            continue
        full = urljoin(url, href)
        if urlparse(full).netloc != host:
            if not result.get("問い合わせフォームURL") and re.search(
                    r"docs\.google\.com/forms|forms\.gle|formrun|form\.run|tayori\.com", full):
                result["問い合わせフォームURL"] = full
            continue
        if (_CONTACT_HREF_RE.search(href) or _CONTACT_TEXT_RE.search(text)) \
                and not re.search(r"recruit|saiyo", href, re.I):
            if not result.get("問い合わせフォームURL") and urlparse(full).path.strip("/") not in ("", "index.html", "index.php"):
                result["問い合わせフォームURL"] = full
            follow.append(full)
        elif re.search(r"access|about|company|office|info|概要|アクセス|事業所", href.lower() + text):
            follow.append(full)
    return list(dict.fromkeys(follow))[:3]


def enrich_site(url: str) -> dict:
    result: dict = {}
    final, html = _get(url)
    if not html:
        return result
    for sub in _parse_site(final, html, result):
        if result.get("メールアドレス") and result.get("インスタURL") and result.get("問い合わせフォームURL"):
            break
        f2, h2 = _get(sub)
        if h2:
            _parse_site(f2, h2, result)
    return result


def _title(html: str) -> str:
    m = re.search(r"<title[^>]*>(.*?)</title>", html, re.I | re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def _verify(html: str, tel: str) -> bool:
    d = _digits(tel)
    return bool(d) and len(d) >= 10 and d in _digits(html)


def search_official(name: str, addr: str, tel: str) -> str:
    query = f"{name} {city_of(addr) or PREF} 就労継続支援A型"
    results = []
    for backend in ("google", "brave", "duckduckgo", "yahoo"):
        try:
            with DDGS(timeout=8) as ddgs:
                results = list(ddgs.text(query, region="jp-jp", max_results=8, backend=backend))
            if results:
                break
        except Exception:
            continue
    for res in results:
        url = res.get("href") or res.get("url") or ""
        if not url.startswith("http") or _is_skip(url):
            continue
        final, html = _get(url)
        if not html or _is_skip(final) or any(k in _title(html) for k in PORTAL_TITLE_KWS):
            continue
        if _verify(html, tel):
            return final
    return ""


async def enrich_all(groups: list[dict]) -> None:
    sem = asyncio.Semaphore(4)
    cnt = {"n": 0, "found": 0}
    cache: dict[str, dict] = {} if os.environ.get("SITE_REFRESH") == "1" else (_cache("site_cache.json") or {})

    async def _one(g: dict) -> None:
        async with sem:
            key = g["名称"] + "|" + g["電話番号"] + "|" + g["公式サイトURL"]
            if key in cache and not _is_skip(cache[key].get("公式サイトURL", "")):
                c = cache[key]
            else:
                c = {}
                url = g["公式サイトURL"]
                if not url and g["電話番号"]:
                    try:
                        url = await asyncio.wait_for(
                            asyncio.to_thread(search_official, g["名称"], g["所在地"], g["電話番号"]), timeout=60)
                    except asyncio.TimeoutError:
                        url = ""
                    await asyncio.sleep(random.uniform(1.0, 2.0))
                    if url:
                        c["公式サイトURL"] = clean_url(url)
                if url:
                    c.update(await asyncio.to_thread(enrich_site, url))
                cache[key] = c
            if c.get("公式サイトURL") and not g["公式サイトURL"]:
                cnt["found"] += 1
            for k, v in c.items():
                if v and not g.get(k):
                    g[k] = v
            cnt["n"] += 1
            if cnt["n"] % 20 == 0 or cnt["n"] == len(groups):
                logger.info(f"  公式サイト処理 {cnt['n']}/{len(groups)}（検索で発見 {cnt['found']}）")
                _save_cache("site_cache.json", cache)

    await asyncio.gather(*[_one(g) for g in groups])
    _save_cache("site_cache.json", cache)


# ── Phase 4b: 事業所ごとの公式ページ・問い合わせフォーム ──────

_FAC_LINK_RE = re.compile(r"事業所|拠点|施設|店舗|センター|アクセス|所在地|一覧|access|office|base|shop|facility|"
                          r"location|place|center|branch|service|about|company|group", re.I)
_GENERIC_TOKENS = {"就労継続支援", "a型", "b型", "事業所", "就労支援", "センター", "株式会社", "合同会社",
                   "社会福祉法人", "特定非営利活動法人", "一般社団法人", "多機能型", "本社", "本店"}


def _distinct_tokens(name: str, siblings: list[str]) -> list[str]:
    """同じ法人サイトを共有する他事業所と区別できる名称の部分（「清風会海田工場」→「海田」「海田工場」等）。"""
    def toks(n: str) -> list[str]:
        n = _nfkc(n)
        n = re.sub(r"[【\[(（][^】\])）]*[】\])）]", " ", n)
        parts = [p for p in re.split(r"[\s・･/／~〜\-‐ー「」『』,、]+", n) if p]
        return parts
    mine = toks(name)
    others = [_nfkc(s).lower() for s in siblings]
    out = []
    for t in mine:
        tl = t.lower()
        if len(tl) < 2 or tl in _GENERIC_TOKENS:
            continue
        if not any(tl in o for o in others):
            out.append(t)
    # 区切りが無い名称（「清風会海田工場」と「清風会吉田工場」）は共通の先頭を除いた残りを使う
    core = name_core(name)
    for s in siblings:
        sc = name_core(s)
        i = 0
        while i < min(len(core), len(sc)) and core[i] == sc[i]:
            i += 1
        rest = core[i:]
        if len(rest) >= 2 and i >= 2:
            out.append(rest)
            out.append(rest[:2])
    return list(dict.fromkeys(out))


def _town_of(addr: str) -> str:
    """所在地の市区町村より後ろの町名（「広島市西区井口5丁目」→「井口」）。"""
    a = norm_addr(addr).replace(" ", "")
    c = city_of(a)
    if not c:
        return ""
    rest = a.split(c, 1)[1] if c in a else ""
    m = re.match(r"(?:大字)?([^\d０-９]{2,6}?)(?:\d|[一二三四五六七八九十]+丁目|字|$)", rest)
    return m.group(1) if m else ""


def find_facility_page(url: str, name: str, addr: str, tel: str, siblings: list[str]) -> tuple[str, str]:
    """法人サイトの中から、その事業所専用のページ（名称の固有部分＋電話番号/町名が載るページ）を探す。"""
    top_final, top_html = _get(url)
    if not top_html:
        return "", ""
    host = urlparse(top_final).netloc
    tokens = _distinct_tokens(name, siblings)
    town = _town_of(addr)
    tel_d = _digits(tel)
    sib_tokens = [t for s in siblings for t in _distinct_tokens(s, [name] + [x for x in siblings if x != s])]

    def links_of(base: str, html: str) -> list[tuple[str, str]]:
        soup = BeautifulSoup(html, "lxml")
        out = []
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if href.startswith(("#", "mailto:", "tel:", "javascript:")):
                continue
            full = urljoin(base, href).split("#")[0]
            if urlparse(full).netloc != host or re.search(r"\.(pdf|jpe?g|png|gif|zip|docx?|xlsx?)$", full, re.I):
                continue
            out.append((full, _nfkc(a.get_text(" ", strip=True)) + " " + (a.get("title") or "")))
        return out

    def score(page_url: str, html: str) -> int:
        soup = BeautifulSoup(html, "lxml")
        text = _nfkc(soup.get_text(" "))
        head = _nfkc(_title(html) + " " + " ".join(h.get_text(" ") for h in soup.find_all(["h1", "h2"])[:3]))
        s = 0
        if tel_d and len(tel_d) >= 10 and tel_d in _digits(text):
            s += 3
        head_hit = any(t in head for t in tokens)
        if head_hit:
            s += 3
        elif any(t in text for t in tokens):
            s += 1
        if town and town in text:
            s += 1
        # 全事業所を並べた一覧ページは事業所ページとしない
        if sum(1 for t in set(sib_tokens) if t in text) >= 2 and not head_hit:
            s -= 3
        # 事業所ページはタイトル・見出しに事業所名の固有部分があるものに限る
        if not head_hit:
            s = min(s, 3)
        # 問い合わせ・キャンペーン・お知らせ・会社概要等のページは事業所ページとしない
        if re.search(r"contact|inquiry|form|campaign|news|blog|topics|entry|archives|/post|press|release|recruit|saiyo|company|about|gaiyou|profile|"
                     r"概要|会社|お問い合わせ|お知らせ|採用|令和|平成|年度|スコア|評価|公表|決算", unquote(urlparse(page_url).path + "?" + urlparse(page_url).query), re.I):
            s = 0
        return s

    # 1階層目: 名称の固有部分・町名をリンク文字に含むもの、事業所案内系のリンク
    first = links_of(top_final, top_html)
    pri = [u for u, t in first if any(tok in t or tok in u for tok in tokens) or (town and town in t)]
    hub = [u for u, t in first if _FAC_LINK_RE.search(t + " " + u)]
    cand = list(dict.fromkeys(pri + hub))[:20]
    seen = {top_final}
    best, best_s, best_html = "", 0, ""
    second: list[str] = []
    for u in cand:
        if u in seen:
            continue
        seen.add(u)
        f, h = _get(u)
        if not h:
            continue
        s = score(f, h)
        if s > best_s:
            best, best_s, best_html = f, s, h
        # 2階層目: 事業所一覧ページから名称の固有部分・町名を含むリンク
        for u2, t2 in links_of(f, h):
            if any(tok in t2 or tok in u2 for tok in tokens) or (town and town in t2):
                second.append(u2)
    for u in list(dict.fromkeys(second))[:10]:
        if u in seen:
            continue
        seen.add(u)
        f, h = _get(u)
        if h:
            s = score(f, h)
            if s > best_s:
                best, best_s, best_html = f, s, h
    # 電話番号一致＋名称の固有部分（見出し）、または固有部分＋町名・電話番号のいずれかが揃うページのみ採用
    if best_s >= 4 and best.rstrip("/") != top_final.rstrip("/"):
        return best, best_html
    return "", ""


async def enrich_facility_pages(groups: list[dict]) -> None:
    """同じ法人サイトを共有する事業所、またはトップページに事業所の電話番号が無い事業所について、
    事業所ごとのページを探し、公式サイトURL・問い合わせフォームURLを事業所単位にする。"""
    dom: dict[str, list[dict]] = {}
    for g in groups:
        if g["公式サイトURL"]:
            dom.setdefault(urlparse(g["公式サイトURL"]).netloc, []).append(g)
    cache: dict[str, list] = {} if os.environ.get("SITE_REFRESH") == "1" else (_cache("facility_pages_v5.json") or {})
    sem = asyncio.Semaphore(6)
    stats = {"target": 0, "found": 0, "form": 0}
    found_log: list[str] = []

    async def _one(g: dict, siblings: list[str], shared_tel: bool) -> None:
        async with sem:
            url = g["公式サイトURL"]
            key = "|".join([g["名称"], url])
            if key not in cache:
                if not siblings:
                    # 単独の法人サイト: トップページに事業所の電話番号があれば事業所のサイトとみなして探さない
                    _, top = await asyncio.to_thread(_get, url)
                    d = _digits(g["電話番号"])
                    if not top or (d and d in _digits(top)):
                        cache[key] = ["", ""]
                        return
                # 法人の代表番号を複数事業所で共有している場合は電話番号を判定に使わない
                page, html = await asyncio.to_thread(find_facility_page, url, g["名称"], g["所在地"],
                                                     "" if shared_tel else g["電話番号"], siblings)
                # 単独掲載の事業所で会社概要・アクセス等の汎用ページしか見つからない場合はトップページのままとする
                if page and not siblings and re.search(r"about|access|company|profile|outline|gaiyou|corporate|info",
                                                        urlparse(page).path, re.I):
                    page, html = "", ""
                form = ""
                if page:
                    r: dict = {}
                    _parse_site(page, html, r)
                    form = r.get("問い合わせフォームURL", "")
                cache[key] = [page, form]
            stats["target"] += 1
            assigned.append((g, cache[key][0], cache[key][1]))

    assigned: list[tuple[dict, str, str]] = []
    tasks = []
    for d, gs in dom.items():
        names = [g["名称"] for g in gs]
        tels = [_digits(g["電話番号"]) for g in gs]
        for g in gs:
            u = urlparse(g["公式サイトURL"])
            # 既に事業所ごとの下層ページになっているURLはそのまま
            if len(gs) == 1 and u.path.strip("/") not in ("", "index.html", "index.php", "index.htm"):
                continue
            tasks.append(_one(g, [n for n in names if n != g["名称"]],
                              bool(_digits(g["電話番号"])) and tels.count(_digits(g["電話番号"])) > 1))
    await asyncio.gather(*tasks)
    # 同じページが複数事業所に割り当てられた場合は事業所ページではない（法人共通ページ）ため採用しない
    page_count: dict[str, int] = {}
    for _, page, _ in assigned:
        if page:
            page_count[page] = page_count.get(page, 0) + 1
    for g, page, form in assigned:
        if not page or page_count[page] > 1:
            continue
        g["公式サイトURL"] = page
        stats["found"] += 1
        found_log.append(f"{g['名称']} → {page}")
        if form:
            g["問い合わせフォームURL"] = form
            stats["form"] += 1
    _save_cache("facility_pages_v5.json", cache)
    # 事業所ページに問い合わせフォームが無い場合は、同じ法人サイトの問い合わせフォームを使う
    dom_form: dict[str, str] = {}
    for g in groups:
        f = g.get("問い合わせフォームURL", "")
        if g["公式サイトURL"] and f and urlparse(f).netloc == urlparse(g["公式サイトURL"]).netloc:
            dom_form.setdefault(urlparse(g["公式サイトURL"]).netloc, f)
    filled = 0
    for g in groups:
        if g["公式サイトURL"] and not g.get("問い合わせフォームURL"):
            f = dom_form.get(urlparse(g["公式サイトURL"]).netloc, "")
            if f:
                g["問い合わせフォームURL"] = f
                filled += 1
    logger.info(f"Phase 4b: 同じ法人サイトの問い合わせフォームで補完 {filled} 件")
    logger.info(f"Phase 4b: 事業所ページ探索 {stats['target']} 件 → 事業所ページ判明 {stats['found']} 件"
                f"（うち事業所ページの問い合わせフォーム {stats['form']} 件）")
    for line in found_log:
        logger.info(f"    {line}")


# ── メイン ────────────────────────────────────────────────

async def main() -> None:
    logger.info("=" * 65)
    logger.info(f"{PREF} 就労継続支援A型事業所 収集開始")
    logger.info("=" * 65)
    start = datetime.now()

    # 障がい者就労ナビ（逐次・待機あり）と Googleマップ（ブラウザ）を並行して取得
    wam, shuro, gmaps = await asyncio.gather(
        asyncio.to_thread(fetch_wam), asyncio.to_thread(fetch_shuro), fetch_gmaps())
    snabi: list[dict] = []
    groups = merge(wam + shuro, snabi, gmaps)

    logger.info("Phase 4: 公式サイトからメール・インスタ・問い合わせフォームを取得")
    await enrich_all(groups)

    logger.info("Phase 4b: 法人サイトを共有する事業所の事業所ページ・問い合わせフォームを取得")
    await enrich_facility_pages(groups)

    filled_tel = []
    for g in groups:
        # 電話番号が無い事業所（snabi のみ掲載）は公式サイトの電話番号を採用
        if not g["電話番号"] and g.get("_tel"):
            g["電話番号"] = g["_tel"]
            filled_tel.append(g["名称"])
        # メールアドレスは障がい者就労ナビの掲載アドレスを優先
        if g["_src_email"]:
            g["メールアドレス"] = g["_src_email"]
    if filled_tel:
        logger.info(f"  公式サイトの電話番号で補完: {len(filled_tel)} 件 {filled_tel}")

    outside = [g["名称"] for g in groups if g["所在地"] and not g["所在地"].startswith(PREF)]
    if outside:
        logger.warning(f"  県外の住所: {outside}")

    city_order = {c: i for i, c in enumerate(CITIES)}
    groups.sort(key=lambda g: (city_order.get(city_of(g["所在地"]), 99), g["所在地"]))
    df = pd.DataFrame([{c: g.get(c, "") for c in OUTPUT_COLS} for g in groups], columns=OUTPUT_COLS)
    df.to_excel(OUTPUT_FILE, index=False)

    by_city: dict[str, int] = {}
    for g in groups:
        c = city_of(g["所在地"]) or "不明"
        by_city[c] = by_city.get(c, 0) + 1
    elapsed = int((datetime.now() - start).total_seconds())
    logger.info("=" * 65)
    logger.info(f"完了: {OUTPUT_FILE} に {len(df)} 件を出力")
    logger.info(f"  市区町別: {by_city}")
    logger.info(f"  電話番号 {(df['電話番号'] != '').sum()} / 公式サイト {(df['公式サイトURL'] != '').sum()} /"
                f" メール {(df['メールアドレス'] != '').sum()} / インスタ {(df['インスタURL'] != '').sum()} /"
                f" 問い合わせフォーム {(df['問い合わせフォームURL'] != '').sum()}")
    logger.info(f"所要時間: {elapsed // 60}分{elapsed % 60}秒")
    logger.info("=" * 65)


if __name__ == "__main__":
    asyncio.run(main())
