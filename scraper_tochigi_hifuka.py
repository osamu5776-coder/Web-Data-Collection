"""
栃木県 皮膚科リスト作成（市町村単位で収集し、各詳細ページまで取得）

データソース:
  Phase 1 - 医療情報ネット（ナビイ／厚生労働省）で栃木県の25市町ごとに
            「皮膚科・美容皮膚科・皮膚泌尿器科・その他（皮膚科系）のいずれかに該当する」
            病院・診療所を検索（県単位の検索結果と件数を照合）し、名称・所在地・電話番号・URLを収集。
            各施設の詳細ページから「案内用電子メールアドレス」を取得する。
            （小児皮膚科のみを掲げる施設は小児科のため対象外）
  Phase 2 - GMOクリニック・マップ 栃木県 皮膚科（/clinics/pref9_treat18）の全ページ →
            各施設の詳細ページ（/hospital/ref/{id}）から電話番号・公式サイトURLを取得。
            robots.txt の Crawl-delay: 10 に従い 10 秒間隔で逐次取得する。
  Phase 3 - Google マップ「皮膚科 栃木県{市町}」（25市町 + 県全体）の検索結果 →
            各スポットの詳細（名称・住所・電話・Webサイト・カテゴリ）
            住所が栃木県で閉業していないもの。他ソースと一致しない施設は、カテゴリ・名称が
            皮膚科のものに限る。
  Phase 4 - 名寄せ: 電話番号 → 法人格を除いた名称＋市町 → 住所＋名称の包含 で統合
            名称・所在地は 医療情報ネット → GMO → Googleマップ の順に優先
  Phase 5 - 公式サイトからメールアドレス・インスタURL・問い合わせフォームURL を取得
            公式サイト未判明の施設は検索（ddgs）し、電話番号一致で検証して採用
            メールアドレスは医療情報ネットの届出アドレスを優先

途中結果は data/tochigi_hifuka/ にキャッシュし、再実行時は未取得分のみ取得する。
環境変数 SITE_REFRESH=1 で公式サイト情報を取り直す。

出力列: 名称, メールアドレス, 公式サイトURL, 所在地, 電話番号, インスタURL, 問い合わせフォームURL
出力ファイル: 栃木県_皮膚科リスト.xlsx（市町順 → 所在地順）
"""

import asyncio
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
from urllib.parse import urlencode, urljoin, urlparse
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

LOG_FILE = "scraper_tochigi_hifuka.log"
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
OUTPUT_FILE = "栃木県_皮膚科リスト.xlsx"
CACHE_DIR = os.path.join("data", "tochigi_hifuka")
PREF = "栃木県"
PREF_CD = "09"
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
HEADERS = {"User-Agent": UA}

MHLW_BASE = "https://www.iryou.teikyouseido.mhlw.go.jp"
MHLW_SEARCH = f"{MHLW_BASE}/znk-web/juminkanja/S2400/initialize"
# 皮膚科 / 美容皮膚科 / 皮膚泌尿器科 / その他（皮膚科系）
MHLW_DEPT_CODES = ["01-03-6-06001", "01-03-6-06002", "01-03-6-06003", "01-03-6-06991"]
MHLW_DELAY = 2.0

# 栃木県の市町（全国地方公共団体コード）
MUNICIPALITIES = {
    "09201": "宇都宮市", "09202": "足利市", "09203": "栃木市", "09204": "佐野市",
    "09205": "鹿沼市", "09206": "日光市", "09208": "小山市", "09209": "真岡市",
    "09210": "大田原市", "09211": "矢板市", "09213": "那須塩原市", "09214": "さくら市",
    "09215": "那須烏山市", "09216": "下野市",
    "09301": "上三川町", "09342": "益子町", "09343": "茂木町", "09344": "市貝町",
    "09345": "芳賀町", "09361": "壬生町", "09364": "野木町", "09384": "塩谷町",
    "09386": "高根沢町", "09407": "那須町", "09411": "那珂川町",
}
CITIES = tuple(MUNICIPALITIES.values())
GUN = ("河内郡", "芳賀郡", "下都賀郡", "塩谷郡", "那須郡")

GMO_BASE = "https://gmo-clinic-map.com"
GMO_LIST = f"{GMO_BASE}/clinics/pref9_treat18"  # 栃木県 皮膚科
GMO_DELAY = 10  # robots.txt の Crawl-delay

GMAPS_QUERIES = [f"皮膚科 {PREF}"] + [f"皮膚科 {PREF}{c}" for c in CITIES]
GMAPS_TABS = 2

OUTPUT_COLS = [
    "名称", "メールアドレス", "公式サイトURL",
    "所在地", "電話番号", "インスタURL", "問い合わせフォームURL",
]

DERM_NAME_RE = re.compile(r"皮膚|皮フ|ひふ|ヒフ|スキン|skin|derma|デルマ", re.I)
DERM_DEPT_RE = re.compile(r"皮膚")
# Google マップで皮膚科以外と判断するカテゴリ
NON_CLINIC_CAT_RE = re.compile(r"薬局|ドラッグストア|エステ|美容院|ヘアサロン|ネイル|整体|整骨|接骨|鍼|"
                               r"マッサージ|脱毛サロン|化粧品|動物病院|歯科|眼科|薬店|社会福祉|介護|駐車場")

SKIP_DOMAINS = [
    # データソース自身・同系列サイト
    "doctorsfile.jp", "gmo-clinic-map.com", "teikyouseido.mhlw.go.jp",
    # 口コミ・紹介・検索ディレクトリ
    "caloo.jp", "ekiten.jp", "qlife.jp", "medley.life", "byoinnavi.jp", "e-doctor.co.jp",
    "10man-doc.jp", "10man-doc.co.jp", "clinic-navi.net", "hospita.jp", "epark.jp",
    "mfs.jp", "oishasan.jp", "postmap.org", "opendata-japan.com", "doctor-concierge.jp",
    "fastdoctor.jp", "hospital.or.jp", "my-best.com", "hospia.jp", "medicaldoc.jp",
    "mamamap.jp", "medicalnote.jp", "scuel.me", "byoin.ne.jp", "iryou-navi.com",
    "jimoken.jp", "byoin-machi.net", "kireireport.com", "biyou-hikaku", "shinbiz.jp",
    "hifuka-navi", "hifuka.info", "beauty.hotpepper.jp", "hotpepper.jp", "tabelog.com",
    "kenkobox", "comfy-life.net", "localplace.jp", "hotfrog.jp", "tellogs.com",
    "jpnumber.com", "telnavi.jp", "baseconnect.in", "townpage", "jmty.jp", "matomame.jp",
    "dermatol.or.jp", "medicalclinic.jp", "clinicfor.life", "ishachoku.com", "mdpi.com",
    "reserve.", "atlink.jp", "peeling.co.jp", "nihon-byouin.jp", "tochinavi.net", "sugucli.com",
    "kyou-doko-iku.jp", "medical-trend.com", "tonarino.clinic", "dr-photo.jp", "itsuaki.com", "tochigi-iryou", "pref.tochigi",
    # ブログプラットフォーム
    "ameblo.jp", "seesaa.net", "ldblog.jp", "livedoor.jp", "hatenablog.com",
    "blogspot.com", "exblog.jp", "note.com",
    # 求人・転職
    "jp.indeed.com", "indeed.com", "stanby.com", "job-medley.com", "guppy.jp", "mynavi.jp",
    "hellowork", "houjin", "nikkeibp.co.jp",
    # 官公庁・地図・検索
    ".lg.jp", ".go.jp", "wam.go.jp", "itp.ne.jp", "mapion.co.jp", "navitime.co.jp",
    "mapfan.com", "goo.ne.jp", "wikipedia.org", "google.com", "google.co.jp", "bing.com",
    "yahoo.co.jp", "yahoo.com",
    # SNS
    "instagram.com", "facebook.com", "twitter.com", "x.com", "youtube.com", "tiktok.com",
    "line.me", "lin.ee",
]
SKIP_URL_PATTERNS = [r"[.\-]med\.or\.jp", r"renkei", r"kuchikomi"]

PORTAL_TITLE_KWS = [
    "求人", "アルバイト", "転職", "口コミ", "クチコミ", "ランキング", "一覧｜", "一覧 |", "一覧】",
    "検索｜", "検索 |", "を探す", "まとめ", "電話番号", "企業情報", "法人番号", "の詳細",
    "病院検索", "クリニック検索", "医師会", "予約サイト", "比較", "おすすめ", "選び方", "件】",
]

CORP_PREFIX_RE = re.compile(
    r"^(?:(?:地方)?独立行政法人|社会医療法人(?:財団|社団)?|医療法人(?:財団|社団)?|"
    r"特定医療法人|公益財団法人|一般財団法人|公益社団法人|一般社団法人|"
    r"社会福祉法人|医療生活協同組合|株式会社|有限会社)"
    r"[\s　]*(?:[^\s　]+?(?:会|団|機構)[\s　]+)?"
)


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
    """所在地を「栃木県…」形式に整える（郵便番号・「日本、」を除去）。"""
    a = _nfkc(s)
    a = re.sub(r"^(?:住所|所在地)[:：]?\s*", "", a)
    a = re.sub(r"^日本、\s*", "", a)
    a = re.sub(r"〒?\s*\d{3}-?\d{4}\s*", "", a).strip()
    a = a.replace("Googleマップで見る", "").strip()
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


def name_core(name: str) -> str:
    """名寄せ用: 法人格・括弧書き・空白を除いた名称"""
    s = _nfkc(name)
    s = re.sub(r"[【\[(（][^】\])）]*[】\])）]", "", s)
    prev = None
    while prev != s:
        prev, s = s, CORP_PREFIX_RE.sub("", s)
    s = re.sub(r"医療法人(?:社団|財団)?|社会医療法人|株式会社|有限会社", "", s)
    s = re.sub(r"[\s・･\-‐ー]", "", s)
    return s.lower()


def addr_key(s: str) -> str:
    """名寄せ用の住所キー（市町以降・番地まで、表記ゆれを吸収）"""
    a = norm_addr(s).replace(" ", "").replace(PREF, "")
    a = re.sub(r"^(?:" + "|".join(GUN) + ")", "", a)
    a = re.sub(r"(\d+)丁目", r"\1-", a)
    a = re.sub(r"(\d+)番地?の?", r"\1-", a)
    a = re.sub(r"(\d+)号", r"\1", a)
    a = a.replace("大字", "").replace("字", "")
    m = re.match(r"(.+?\d+(?:-\d+)*)", a)
    return (m.group(1) if m else a).rstrip("-")


_robots_cache: dict[str, RobotFileParser] = {}


def _is_allowed(url: str) -> bool:
    parsed = urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    if origin not in _robots_cache:
        # 通常の UA で取得し、4xx・取得失敗・ボット対策ページは制限なしとして扱う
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
    if any(d in url for d in SKIP_DOMAINS):
        return True
    return any(re.search(p, url, re.I) for p in SKIP_URL_PATTERNS)


def clean_url(url: str) -> str:
    """トラッキング用パラメータ（utm_*, fbclid 等）を除く。"""
    url = re.sub(r"^(https?://)www/", r"\1www.", url.strip())
    p = urlparse(url)
    q = "&".join(kv for kv in p.query.split("&")
                 if kv and not re.match(r"(utm_\w+|fbclid|gclid|yclid)=", kv))
    return p._replace(query=q).geturl()


def _fetch_text(url: str, timeout: int = 20) -> str | None:
    try:
        r = requests.get(url, headers=HEADERS, timeout=timeout)
        if r.status_code >= 400:
            return None
        r.encoding = "utf-8" if "utf-8" in r.headers.get("Content-Type", "").lower() else (r.apparent_encoding or "utf-8")
        return r.text
    except Exception as e:
        logger.debug(f"取得失敗: {url} / {e}")
        return None


def _rec(src: str, name: str, addr: str, tel: str, web: str = "") -> dict:
    web = clean_url(web) if web and web.startswith("http") else ""
    return {"src": src, "name": re.sub(r"\s+", " ", _nfkc(name)), "addr": norm_addr(addr),
            "tel": format_phone(tel), "web": web}


# ── Phase 1: 医療情報ネット（ナビイ） ────────────────────

def _mhlw_url(page: int, lo: str = "", pref: str = "") -> str:
    params = {
        "sc": ",".join(MHLW_DEPT_CODES),
        "st": "01-2",       # 診療科目「いずれかに該当する」
        "sjk": "3",
        "jc": "MC-01",
        "kkn": "1,2",       # 病院・診療所
        "page": str(page),  # 0 始まり
        "size": "20",
        "sortNo": "2",
    }
    if lo:
        params["lo"] = "1" + lo  # 先頭1桁「選択地点の市区町村内で検索する」+ 市区町村コード
    if pref:
        params["pref"] = pref
    return f"{MHLW_SEARCH}?{urlencode(params, safe=',')}"


def _parse_mhlw_item(item) -> dict | None:
    name_a = item.select_one("h2.name a")
    if not name_a:
        return None
    fields: dict[str, object] = {}
    for row in item.select("div.dl-row"):
        img = row.select_one("dt img")
        dd = row.find("dd")
        if not img or dd is None:
            continue
        label = img.get("alt", "")
        if label == "住所":
            p = dd.find("p")
            fields["住所"] = (p or dd).get_text(" ", strip=True)
        elif label == "電話番号":
            tel_a = dd.find("a", href=re.compile(r"^tel:"))
            fields["電話番号"] = tel_a.get_text(strip=True) if tel_a else dd.get_text(" ", strip=True)
        elif label == "URL":
            a = dd.find("a", href=True)
            fields["URL"] = a["href"].strip() if a else ""
        elif label == "診療科目":
            fields["診療科目"] = [td.get_text(strip=True) for td in dd.find_all("td") if td.get_text(strip=True)]
    url = clean_url(str(fields.get("URL", "")))
    if url and (not url.startswith("http") or _is_skip(url)):
        url = ""
    rec = _rec("医療情報ネット", name_a.get_text(" ", strip=True), str(fields.get("住所", "")),
               str(fields.get("電話番号", "")), url)
    rec["depts"] = [d for d in (fields.get("診療科目") or []) if DERM_DEPT_RE.search(d)]
    href = name_a.get("href", "")
    m = re.search(r"kikanCd=(\d+)", href)
    rec["kikan"] = m.group(1) if m else ""
    rec["detail"] = urljoin(MHLW_BASE, href) if m else ""
    return rec


def _scrape_mhlw_query(label: str, **kw) -> tuple[list[dict], int]:
    # 2ページ目以降はセッション（1ページ目で発行される SESSION クッキー）が無いと
    # 1ページ目と同じ結果が返るため、検索ごとにセッションを張って順にページを辿る
    records: list[dict] = []
    seen: set[str] = set()
    total = None
    page = 0
    sess = requests.Session()
    sess.headers.update(HEADERS)
    while True:
        try:
            resp = sess.get(_mhlw_url(page, **kw), timeout=30)
            resp.encoding = "utf-8"
            text = resp.text if resp.status_code < 400 else None
        except Exception:
            text = None
        time.sleep(MHLW_DELAY)
        if text is None:
            logger.warning(f"  {label} page {page} 取得失敗")
            break
        soup = BeautifulSoup(text, "lxml")
        if total is None:
            m = re.search(r"([\d,]+)\s*件中", soup.get_text())
            total = int(m.group(1).replace(",", "")) if m else 0
        items = [r for r in (_parse_mhlw_item(it) for it in soup.select("div.resultItems div.item")) if r]
        new = [r for r in items if (r["kikan"] or r["name"]) not in seen]
        seen.update(r["kikan"] or r["name"] for r in new)
        records.extend(new)
        if not new or len(records) >= total:
            if len(records) < total:
                logger.warning(f"  {label}: 検索件数 {total} に対し {len(records)} 件しか取得できず")
            break
        page += 1
    return records, total or 0


EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")


def fetch_mhlw_email(detail_url: str) -> str:
    """医療情報ネットの詳細ページから「案内用電子メールアドレス」を取得する。"""
    text = _fetch_text(detail_url, timeout=30)
    if not text:
        return ""
    page = BeautifulSoup(text, "lxml").get_text("\n", strip=True)
    m = re.search(r"案内用電子メールアドレス\n(?:案内用電子メールアドレス\n)?([^\n]+)", page)
    if not m:
        return ""
    email = EMAIL_RE.search(_nfkc(m.group(1)).replace("＠", "@"))
    return email.group(0) if email else ""


def fetch_mhlw() -> list[dict]:
    cached = _cache("mhlw.json")
    if cached is not None:
        logger.info(f"Phase 1: 医療情報ネット 取得済み {len(cached)} 件を使用")
    else:
        logger.info("Phase 1: 医療情報ネット（ナビイ）から市町ごとに収集")
        by_kikan: dict[str, dict] = {}
        for code, city in MUNICIPALITIES.items():
            recs, total = _scrape_mhlw_query(city, lo=code)
            for r in recs:
                by_kikan.setdefault(r["kikan"] or r["name"], r)
            logger.info(f"  {city}: {len(recs)} 件 (検索件数 {total} / 累計 {len(by_kikan)} 件)")
        pref_recs, pref_total = _scrape_mhlw_query(PREF, pref=PREF_CD)
        missing = [r for r in pref_recs if (r["kikan"] or r["name"]) not in by_kikan]
        for r in missing:
            by_kikan[r["kikan"] or r["name"]] = r
        logger.info(f"  県単位検索: {pref_total} 件 / 市町検索で漏れていた施設 {len(missing)} 件"
                    + (f" ({', '.join(r['name'] for r in missing)})" if missing else ""))
        cached = list(by_kikan.values())
        _save_cache("mhlw.json", cached)

    # 詳細ページ（案内用電子メールアドレス）
    emails: dict[str, str] = _cache("mhlw_emails.json") or {}
    todo = [r for r in cached if r.get("detail") and r["kikan"] not in emails]
    logger.info(f"Phase 1: 医療情報ネット 詳細ページ {len(todo)} 件を取得（取得済 {len(emails)}）")
    for i, r in enumerate(todo, 1):
        emails[r["kikan"]] = fetch_mhlw_email(r["detail"])
        time.sleep(MHLW_DELAY)
        if i % 20 == 0 or i == len(todo):
            _save_cache("mhlw_emails.json", emails)
            logger.info(f"  医療情報ネット詳細: {i}/{len(todo)}"
                        f" (メールアドレス {sum(1 for v in emails.values() if v)} 件)")
    for r in cached:
        r["mhlw_email"] = emails.get(r.get("kikan", ""), "")
    outside = [r["name"] for r in cached if not r["addr"].startswith(PREF)]
    if outside:
        logger.warning(f"  県外の住所: {outside}")
    logger.info(f"Phase 1 完了: {len(cached)} 件")
    return cached


# ── Phase 2: GMOクリニック・マップ ───────────────────────

def _gmo_next_data(url: str) -> dict | None:
    text = _fetch_text(url)
    if text is None:
        return None
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', text, re.S)
    if not m:
        return None
    try:
        return json.loads(m.group(1))["props"]["pageProps"]
    except Exception:
        return None


def fetch_gmo() -> list[dict]:
    hospitals: dict[str, dict] = _cache("gmo_list.json") or {}
    if not hospitals:
        logger.info("Phase 2: GMOクリニック・マップ 栃木県 皮膚科 一覧を取得")
        page, total = 1, None
        while True:
            pp = _gmo_next_data(GMO_LIST + (f"?page={page}" if page > 1 else ""))
            time.sleep(GMO_DELAY)
            sr = (pp or {}).get("searchResult", {})
            total = total or sr.get("total")
            hs = sr.get("hospitals", [])
            for h in hs:
                if h.get("scuelId"):
                    hospitals.setdefault(h["scuelId"], {
                        "name": h.get("name", ""),
                        "addr": (h.get("address1") or "") + (h.get("address2") or ""),
                        "homepage": (h.get("homepage") or "").strip(),
                        "cats": sorted({c["name"] for c in h.get("treatmentCategories", [])}),
                    })
            logger.info(f"  page {page}: {len(hs)} 件 (累計 {len(hospitals)} / 総数 {total})")
            if not hs or len(hs) < 20:
                break
            page += 1
        _save_cache("gmo_list.json", hospitals)

    details: dict[str, dict] = _cache("gmo_details.json") or {}
    todo = [sid for sid in hospitals if sid not in details]
    logger.info(f"Phase 2: GMO 詳細ページ {len(todo)} 件を取得（取得済 {len(details)}、{GMO_DELAY}秒間隔）")
    for i, sid in enumerate(todo, 1):
        url = f"{GMO_BASE}/hospital/ref/{sid}"
        text = _fetch_text(url) if _is_allowed(url) else None
        time.sleep(GMO_DELAY)
        if text:
            tel = re.search(r'"telephoneNumber"\s*:\s*"([^"]+)"', text)
            hp = re.findall(r'"homepage"\s*:\s*"([^"]*)"', text)
            details[sid] = {"tel": tel.group(1) if tel else "", "homepage": next((h for h in hp if h), "")}
        if i % 20 == 0 or i == len(todo):
            _save_cache("gmo_details.json", details)
            logger.info(f"  GMO詳細: {i}/{len(todo)}")
    out = []
    for sid, h in hospitals.items():
        d = details.get(sid, {})
        web = h["homepage"] or d.get("homepage", "")
        if web and _is_skip(web):
            web = ""
        r = _rec("GMO", h["name"], h["addr"], d.get("tel", ""), web)
        r["cats"] = h["cats"]
        out.append(r)
    logger.info(f"Phase 2 完了: {len(out)} 件")
    return out


# ── Phase 3: Google マップ ───────────────────────────────

async def fetch_gmaps() -> list[dict]:
    from playwright.async_api import async_playwright

    links: dict[str, str] = _cache("gmaps_links.json") or {}
    done_q: list[str] = _cache("gmaps_done_queries.json") or []
    details: dict[str, dict] = _cache("gmaps_details.json") or {}
    async with async_playwright() as p:
        browser = await p.chromium.launch(headless=True)
        ctx = await browser.new_context(locale="ja-JP", user_agent=UA)
        ssem = asyncio.Semaphore(2)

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

        logger.info(f"Phase 3: Google マップ 検索 {len(GMAPS_QUERIES)} クエリ（済 {len(done_q)}）")
        await asyncio.gather(*[_search(q) for q in GMAPS_QUERIES])

        todo = [h for h in links if h not in details]
        logger.info(f"Phase 3: Google マップ {len(todo)} 件の詳細を取得（取得済 {len(details)}）")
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
        r = _rec("Googleマップ", d["name"], d["addr"], d["tel"], d.get("web", ""))
        r["category"] = d.get("category", "")
        r["raw_web"] = d.get("web", "")
        out.append(r)
    logger.info(f"Phase 3 完了: {len(out)} 件（閉業除く、未取得 {len([h for h in links if h not in details])}）")
    return out


_DERM_TEXT_RE = re.compile(r"皮膚科|皮フ科|ひふ科")
# 「皮膚科の診療はなくなりました」等、皮膚科の廃止・休止の告知
_DERM_ENDED_RE = re.compile(r"(?:皮膚科|皮フ科|ひふ科)[^。]{0,20}(?:なくな|廃止|閉鎖|終了(?:いた)?しま|休止(?:いた)?しま)")


def site_mentions_derm(url: str) -> bool:
    """公式サイト（トップと診療案内系ページ）に皮膚科の記載があるか（廃止・休止の告知があれば False）。"""
    if not url:
        return False
    final, html = _get(url)
    if not html:
        return False
    soup = BeautifulSoup(html, "lxml")
    top_text = soup.get_text()
    if _DERM_ENDED_RE.search(top_text):
        return False
    if _DERM_TEXT_RE.search(top_text):
        return True
    host = urlparse(final).netloc
    kw = re.compile(r"診療科|診療案内|診療内容|外来|department|shinryo|medical|guide")
    links = list(dict.fromkeys(
        urljoin(final, a["href"]) for a in soup.find_all("a", href=True)
        if urlparse(urljoin(final, a["href"])).netloc == host and (kw.search(a["href"]) or kw.search(a.get_text()))))
    for href in links[:8]:
        _, h = _get(href)
        text = BeautifulSoup(h, "lxml").get_text() if h else ""
        if _DERM_ENDED_RE.search(text):
            return False
        if _DERM_TEXT_RE.search(text):
            return True
        time.sleep(0.5)
    return False


def is_derm_gmaps(r: dict) -> bool:
    cat, name = r.get("category", ""), r["name"]
    # 自治体名だけのスポット等、施設名として成り立たないものは除く
    if NON_CLINIC_CAT_RE.search(cat) or name in CITIES or name == PREF or re.search(r"駐車場|駐輪場", name):
        return False
    return "皮膚" in cat or bool(DERM_NAME_RE.search(name))


# ── Phase 4: 名寄せ ──────────────────────────────────────

class Merger:
    def __init__(self) -> None:
        self.groups: list[dict] = []
        self.by_tel: dict[str, dict] = {}
        self.by_name: dict[tuple[str, str], dict] = {}
        self.by_addr: dict[str, list[dict]] = {}

    def find(self, r: dict) -> dict | None:
        tel = _digits(r["tel"])
        if tel and tel in self.by_tel:
            return self.by_tel[tel]
        nk = name_core(r["name"])
        g = self.by_name.get((nk, city_of(r["addr"])))
        if g:
            return g
        ak = addr_key(r["addr"])
        for other in self.by_addr.get(ak, []) if ak else []:
            # 同一住所の別施設（医療ビル等）を誤って統合しないよう名称の包含も要求
            on = name_core(other["名称"])
            if nk and on and (nk in on or on in nk):
                return other
            # 電話番号の無い側（Googleマップ等）は、同一住所で名称の先頭が一致すれば同一施設とみなす
            # （「谷口皮膚科」と「谷口産婦人科・小児科・皮フ科医院」、TCB の表記違い等）
            # 医療情報ネットで別々に届け出られた施設（足利第一病院と足利第一クリニック等）は統合しない
            if r["src"] != "医療情報ネット" and (not _digits(r["tel"]) or not _digits(other["電話番号"])) \
                    and len(nk) >= 2 and nk[:2] == on[:2]:
                return other
        return None

    def add(self, r: dict, create: bool = True) -> dict | None:
        g = self.find(r)
        if g is None:
            if not create:
                return None
            g = {"名称": r["name"], "所在地": r["addr"], "電話番号": r["tel"], "公式サイトURL": "",
                 "メールアドレス": "", "インスタURL": "", "問い合わせフォームURL": "", "_src": set(),
                 "_mhlw_email": ""}
            self.groups.append(g)
        else:
            if not g["電話番号"] and r["tel"]:
                g["電話番号"] = r["tel"]
            if not g["所在地"].startswith(PREF) and r["addr"].startswith(PREF):
                g["所在地"] = r["addr"]
        web = r.get("web", "")
        raw = r.get("raw_web", "")
        if "instagram.com" in raw and not g["インスタURL"]:
            g["インスタURL"] = raw.split("?")[0].rstrip("/")
        if web and not g["公式サイトURL"] and not _is_skip(web):
            g["公式サイトURL"] = web
        if r.get("mhlw_email"):
            g["_mhlw_email"] = r["mhlw_email"]
        g["_src"].add(r["src"])
        if _digits(r["tel"]):
            self.by_tel.setdefault(_digits(r["tel"]), g)
        if _digits(g["電話番号"]):
            self.by_tel.setdefault(_digits(g["電話番号"]), g)
        for nm, ad in ((r["name"], r["addr"]), (g["名称"], g["所在地"])):
            self.by_name.setdefault((name_core(nm), city_of(ad)), g)
        ak = addr_key(g["所在地"])
        if ak and g not in self.by_addr.setdefault(ak, []):
            self.by_addr[ak].append(g)
        return g


def merge(mhlw: list[dict], gmo: list[dict], gmaps: list[dict]) -> list[dict]:
    m = Merger()
    for r in mhlw:
        m.add(r)
    n_mhlw = len(m.groups)

    # GMOの「皮膚科」分類は皮膚科を副次的に掲げる内科・外科医院や総合病院にも付与されており、
    # 医療情報ネット（都道府県への届出）に皮膚科として載らない施設が多い。GMOのみ掲載の施設は、
    # 施設名が皮膚科系であるか、公式サイトに皮膚科の記載がある場合のみ追加する
    gmo_new, gmo_rej = [], []
    for r in gmo:
        if not r["addr"].startswith(PREF):
            continue
        if m.add(r, create=False) is not None:
            continue
        if DERM_NAME_RE.search(r["name"]):
            reason = "施設名"
        elif site_mentions_derm(r["web"]):
            reason = "公式サイト記載"
        else:
            gmo_rej.append(r["name"])
            continue
        m.add(r)
        gmo_new.append(f"{r['name']}（{reason}）")
    logger.info(f"  GMOのみ掲載で追加: {len(gmo_new)} 件 {gmo_new}")
    logger.info(f"  GMOのみ掲載で除外（皮膚科を確認できず）: {len(gmo_rej)} 件 {gmo_rej}")

    in_pref = [r for r in gmaps if r["addr"].startswith(PREF)]
    matched, added, rejected = 0, [], 0
    for r in in_pref:
        if m.add(r, create=False) is not None:
            matched += 1
        elif is_derm_gmaps(r):
            m.add(r)
            added.append(f"{r['name']}（{r.get('category', '')}）")
        else:
            rejected += 1
    logger.info(f"  Googleマップ 県内 {len(in_pref)} 件: 既存と一致 {matched} / 皮膚科として追加 {len(added)} /"
                f" 皮膚科以外として除外 {rejected}")
    logger.info(f"  Googleマップのみで追加: {added}")
    groups = m.groups
    logger.info(f"Phase 4: 名寄せ後 {len(groups)} 件（医療情報ネット {n_mhlw} / GMO追加 {len(gmo_new)} /"
                f" Gマップ追加 {len(added)}）"
                f" 3ソース {sum(1 for g in groups if len(g['_src']) == 3)} /"
                f" 2ソース {sum(1 for g in groups if len(g['_src']) == 2)}")
    return groups


# ── Phase 5: 公式サイトから追加情報 ──────────────────────

def _decode_cfemail(encoded: str) -> str:
    try:
        key = int(encoded[:2], 16)
        return bytes(int(encoded[i:i + 2], 16) ^ key for i in range(2, len(encoded), 2)).decode("utf-8")
    except Exception:
        return ""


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


_CONTACT_HREF_RE = re.compile(r"contact|inquiry|toiawase|otoiawase|/form(?!ation)|mailform", re.I)
_CONTACT_TEXT_RE = re.compile(r"お問い?合わ?せ|問い?合わ?せ|メールフォーム|ご相談フォーム")


def _parse_site(url: str, html: str, result: dict) -> list[str]:
    """メール・インスタ・問い合わせフォームを result に入れ、追加で見るべき同一サイト内リンクを返す。"""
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
        elif re.search(r"access|about|clinic|info|概要|アクセス|医院案内|クリニック案内", href.lower() + text):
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


def _verify(html: str, name: str, tel: str) -> bool:
    """電話番号（全桁）一致を必須とし、名称の一部がページ内にあることも確認する。"""
    d = _digits(tel)
    if not d or len(d) < 10 or d not in _digits(html):
        return False
    core = re.sub(r"(皮膚科|皮フ科|ひふ科|クリニック|医院|病院|診療所)+$", "", name_core(name))
    page = name_core(BeautifulSoup(html, "lxml").get_text(""))
    return len(core) < 2 or core[:4] in page


def search_official(name: str, addr: str, tel: str) -> str:
    query = f"{name} {city_of(addr) or PREF}"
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
        if _verify(html, name, tel):
            p = urlparse(final)
            if p.path not in ("", "/"):  # サブページが当たった場合はトップでも検証できればトップを採用
                top = f"{p.scheme}://{p.netloc}/"
                f2, h2 = _get(top)
                if h2 and _verify(h2, name, tel):
                    return f2
            return final
    return ""


async def enrich_all(groups: list[dict]) -> None:
    sem = asyncio.Semaphore(4)
    cnt = {"n": 0, "found": 0}
    cache: dict[str, dict] = {} if os.environ.get("SITE_REFRESH") == "1" else (_cache("site_cache.json") or {})

    async def _one(g: dict) -> None:
        async with sem:
            key = g["名称"] + "|" + g["電話番号"] + "|" + g["公式サイトURL"]
            # 除外ドメインに後から追加したサイトがキャッシュに残っている場合は取り直す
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


# ── メイン ────────────────────────────────────────────────

async def main() -> None:
    logger.info("=" * 65)
    logger.info(f"{PREF} 皮膚科 収集開始")
    logger.info("=" * 65)
    start = datetime.now()

    # 医療情報ネット・GMO（逐次・待機あり）と Google マップ（ブラウザ）を並行して取得
    mhlw_t = asyncio.create_task(asyncio.to_thread(fetch_mhlw))
    gmo_t = asyncio.create_task(asyncio.to_thread(fetch_gmo))
    gmaps = await fetch_gmaps()
    mhlw, gmo = await mhlw_t, await gmo_t

    groups = merge(mhlw, gmo, gmaps)

    logger.info("Phase 5: 公式サイトからメール・インスタ・問い合わせフォームを取得")
    await enrich_all(groups)

    # 同一ドメインが名称の異なる3院以上に付いた場合はポータル等の誤採用として除去
    dom: dict[str, list[dict]] = {}
    for g in groups:
        if g["公式サイトURL"]:
            dom.setdefault(urlparse(g["公式サイトURL"]).netloc, []).append(g)
    for d, gs in dom.items():
        if len(gs) > 2 and len({name_core(g["名称"])[:3] for g in gs}) > 1:
            logger.info(f"  ポータル判定で除去: {d}（{len(gs)} 件: {[g['名称'] for g in gs]}）")
            for g in gs:
                for col in ("公式サイトURL", "メールアドレス", "問い合わせフォームURL"):
                    g[col] = ""

    # 都道府県へ届け出られた案内用メールアドレスを公式サイトから拾ったものより優先
    for g in groups:
        if re.search(r"no-?reply", g["メールアドレス"], re.I):
            g["メールアドレス"] = ""
        if g["_mhlw_email"]:
            g["メールアドレス"] = g["_mhlw_email"]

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
    logger.info(f"  市町別: {by_city}")
    logger.info(f"  電話番号 {(df['電話番号'] != '').sum()} / 公式サイト {(df['公式サイトURL'] != '').sum()} /"
                f" メール {(df['メールアドレス'] != '').sum()} / インスタ {(df['インスタURL'] != '').sum()} /"
                f" 問い合わせフォーム {(df['問い合わせフォームURL'] != '').sum()}")
    logger.info(f"所要時間: {elapsed // 60}分{elapsed % 60}秒")
    logger.info("=" * 65)


if __name__ == "__main__":
    asyncio.run(main())
