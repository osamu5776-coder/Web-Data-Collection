"""
埼玉県 整体・接骨院リスト作成（各サイトの詳細ページまで取得、Google マップは市町村単位）

データソース:
  Phase 0 - トレセイ（toresei.com/prefecture/11/）
              県ページの一覧 → 各院の詳細ページ /school/{id}（整体院名・住所・電話・ホームページ）
  Phase 1 - 埼玉県柔道整復師会（saisetsu.or.jp/bone_setting/）
              市町村別ページ（?ptype=市町村コード）と五十音別ページ（?ptype=Aさ 等）をすべて巡回
              一覧の表（施術所名・郵便番号・住所・TEL）。院ごとの詳細ページは無い
  Phase 2 - 整骨院振興協同組合（seishinkyo.or.jp/find-member/）
              会員一覧の「埼玉県」の表（名称・住所・電話）と名称に付いた各院サイトへのリンク
  Phase 3 - 接骨ネット（judo-ch.jp/sekkotsuinsrch/11/list/）
              一覧の全ページ → 各院の詳細ページ（施設名・所在地・公式サイト・問合せリンク）
              ※電話番号は閲覧時に発行される転送番号のため HTML に無く、取得しない
  Phase 4 - Google マップ「整体・接骨院 埼玉県{市町村}」（さいたま市は区ごと、計72エリア）
              複合語では取りこぼすため、全エリアで「整体」「接骨院」「整骨院」に分けても検索
              各スポットの詳細（名称・住所・電話・Webサイト・カテゴリ）。整体・接骨・整骨等のもの、
              住所が埼玉県のもの、閉業していないものに限る
  Phase 5 - 名寄せ: 電話番号 → 名称のコア + 市町村 → 同一住所で名称が包含関係 の順で統合
  Phase 6 - 公式サイトからメールアドレス・インスタURL・問い合わせフォームURL を取得
              公式サイト未判明の院は検索（ddgs）し、電話番号一致・院名一致で検証して採用

途中経過は data/saitama_seitai/ にキャッシュし、再実行時は未取得分だけ取り直す。
環境変数 GMAPS_NO_RETRY=1 で Google マップを再取得せず、SITE_REFRESH=1 で公式サイト情報を取り直す。
SITE_WORKERS で公式サイト処理の並列数を変更できる（既定 16）。

出力列: 名称, メールアドレス, 公式サイトURL, 所在地, 電話番号, インスタURL, 問い合わせフォームURL
出力ファイル: 埼玉県_整体・接骨院リスト.xlsx（市町村順 → 所在地順）
"""

import asyncio
import io
import json
import logging
import os
import random
import re
import sys
import threading
import time
import unicodedata
import warnings
from datetime import datetime
from urllib.parse import quote, urljoin, urlparse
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

LOG_FILE = "scraper_saitama_seitai.log"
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
OUTPUT_FILE = "埼玉県_整体・接骨院リスト.xlsx"
CACHE_DIR = os.path.join("data", "saitama_seitai")
PREF = "埼玉県"
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
HEADERS = {"User-Agent": UA, "Accept-Language": "ja,en;q=0.8"}

TORESEI_URL = "https://toresei.com/prefecture/11/"
SAISETSU_BASE = "https://saisetsu.or.jp/bone_setting/"
SAISETSU_SEARCH = "https://saisetsu.or.jp/bone_search/"
SEISHINKYO_URL = "https://www.seishinkyo.or.jp/find-member/"
JUDO_BASE = "https://www.judo-ch.jp"
JUDO_LIST = "/sekkotsuinsrch/11/list/"

CITIES = (
    "さいたま市", "川越市", "熊谷市", "川口市", "行田市", "秩父市", "所沢市", "飯能市", "加須市",
    "本庄市", "東松山市", "春日部市", "狭山市", "羽生市", "鴻巣市", "深谷市", "上尾市", "草加市",
    "越谷市", "蕨市", "戸田市", "入間市", "朝霞市", "志木市", "和光市", "新座市", "桶川市", "久喜市",
    "北本市", "八潮市", "富士見市", "三郷市", "蓮田市", "坂戸市", "幸手市", "鶴ヶ島市", "日高市",
    "吉川市", "ふじみ野市", "白岡市",
    "伊奈町", "三芳町", "毛呂山町", "越生町", "滑川町", "嵐山町", "小川町", "川島町", "吉見町",
    "鳩山町", "ときがわ町", "横瀬町", "皆野町", "長瀞町", "小鹿野町", "東秩父村", "美里町", "神川町",
    "上里町", "寄居町", "宮代町", "杉戸町", "松伏町",
)
SAITAMA_WARDS = ("西区", "北区", "大宮区", "見沼区", "中央区", "桜区", "浦和区", "南区", "緑区", "岩槻区")
# 「比企郡滑川町」のように郡名が入る住所も市町村を判定できるよう郡名も列挙
GUN = ("北足立郡", "入間郡", "比企郡", "秩父郡", "児玉郡", "大里郡", "南埼玉郡", "北葛飾郡")
GMAPS_AREAS = [f"さいたま市{w}" for w in SAITAMA_WARDS] + [c for c in CITIES if c != "さいたま市"]
GMAPS_BASE_KW = "整体・接骨院"
GMAPS_SPLIT_KWS = ("整体", "接骨院", "整骨院")
# 「整体・接骨院」の複合語検索は 1 エリア 50〜70 件程度しか返らず取りこぼすため、全エリアで業種別にも検索する
GMAPS_SPLIT_THRESHOLD = 0
GMAPS_TABS = 3

OUTPUT_COLS = [
    "名称", "メールアドレス", "公式サイトURL",
    "所在地", "電話番号", "インスタURL", "問い合わせフォームURL",
]

# 整体・接骨院として扱う名称/カテゴリ
_TARGET_RE = re.compile(r"整体|接骨|整骨|ほねつぎ|骨つぎ|柔道整復|カイロ|骨盤|Chiropract|SEITAI|SEIKOTSU", re.I)
# 整体・接骨院ではない施設（名称・カテゴリ）
_NON_TARGET_NAME_RE = re.compile(r"専門学校|学院|大学|協会|組合|整形外科|ジム(?!.*整体)|スクール|研究会|教室$")
_NON_TARGET_CAT_RE = re.compile(r"整形外科|病院|医院|内科|歯科|学校|協会|組合|美容院|ヘアサロン|ネイル|エステ(?!.*整体)|"
                                r"スポーツジム|フィットネス|薬局|ドラッグストア")

SKIP_DOMAINS = [
    # データソース自身
    "judo-ch.jp", "toresei.com", "saisetsu.or.jp", "seishinkyo.or.jp", "token.co.jp",
    # 地図・情報・ディレクトリ
    "navitime.co.jp", "itp.ne.jp", "mapion.co.jp", "mapfan.com", "goo.ne.jp", "wikipedia.org",
    "google.com", "google.co.jp", "goo.gl", "bing.com", "yahoo.co.jp", "yahoo.com",
    "homemate-research", "body-care.expert", "chikuchikuryoho.com", "seikotsuin.info", "wellyou.net",
    "judi-channel.jp", "medley.life", "seitai-rct.jp", "enma.jp", "seikotsuguide.jp", "health-more.jp",
    "bonbonesquare.com", "minnanochiryoin.jp", "karadarefre.jp", "jiko24.jp", "seikotsuin-navi.com",
    "seitai-osusume-select.com", "treasuredtime.org", "findglocal.com", "mypl.net", "jusei.gr.jp",
    "ozmall.co.jp", "biglobe.ne.jp", "town.or.jp", "koutsujiko-chiryo-biz.jp", "self-whitening.jp",
    "tsunagu-good.com", "jiko-navi.jp", "passpon.jp", "everytown.info", "jpaweb.jp", "learning-with.us",
    "seikotsu-navi.net", "salonnavigation.com", "localplace.jp", "hotfrog.jp", "tellogs.com",
    "postmap.org", "baseconnect.in", "townpage", "jpnumber.com", "telnavi.jp", "matomame.jp",
    "shisetsu-zukan.com", "seitai-navi", "seikotsu-search", "kotsujiko", "jiko-", "caloo.jp", "qlife.jp",
    "byoinnavi.jp", "doctorsfile.jp", "mynavi.jp", "indeed.com", "stanby.com", "job-medley.com",
    "hellowork", "houjin", "en-gage.net", "airwork.net", "jobtalk", "townwork.net", "baitoru.com",
    # 予約・クーポン・口コミ
    "hotpepper.jp", "epark.jp", "curama.jp", "reserva.be", "coubic.com", "salonboard.com",
    "minimo.jp", "rakuten.co.jp", "ekiten.jp", "tabelog.com", "retty.me", "minkabu.jp",
    "reserven.jp", "airrsv.net", "atsumaru.jp", "select-type.com", "peatix.com", "jmty.jp",
    # ブログ・SNS
    "ameblo.jp", "seesaa.net", "livedoor.jp", "hatenablog.com", "blogspot.com", "exblog.jp", "note.com",
    "instagram.com", "facebook.com", "twitter.com", "x.com/", "youtube.com", "tiktok.com",
    "line.me", "lin.ee",
    # 官公庁
    ".lg.jp", ".go.jp",
    # 検索で誤って公式サイトとされた紹介・予約・地域ポータル
    "hpr.jp", "town-guide", "citydo.com", "peakmanager.com", "shinq-compass.jp", "rairai.net",
    "kenkounihari", "navisai.com", "ekitan.com", "medicaldoc.jp", "cocohospital.com", "robotsvisible.com",
    "just-portal.com", "amatias.com", "machi-biz.com", "otokoro.com", "ageocci.or.jp", "jamma.org",
    "ks-product.com", "saisetsu-hm.jp",
]

PORTAL_TITLE_KWS = [
    "求人", "アルバイト", "転職", "口コミ", "クチコミ", "ランキング", "一覧｜", "一覧 |", "一覧】",
    "検索｜", "検索 |", "を探す", "まとめ", "電話番号", "企業情報", "法人番号", "の詳細",
    "整骨院検索", "接骨院検索", "整体院検索", "予約サイト", "比較", "おすすめ", "選び方", "件】",
]


# ── 共通ユーティリティ ────────────────────────────────────

def _cache(name: str):
    path = os.path.join(CACHE_DIR, name)
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return None


_cache_lock = threading.Lock()


def _save_cache(name: str, data) -> None:
    os.makedirs(CACHE_DIR, exist_ok=True)
    with _cache_lock:
        tmp = os.path.join(CACHE_DIR, name + ".tmp")
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
        # OneDrive の同期中はファイルがロックされて置き換えに失敗することがあるため、待って再試行する
        for i in range(10):
            try:
                os.replace(tmp, os.path.join(CACHE_DIR, name))
                return
            except PermissionError:
                time.sleep(0.5 * (i + 1))
        logger.warning(f"  キャッシュ保存に失敗（次回の保存で再試行）: {name}")


def _nfkc(s: str) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).strip()


def _digits(s: str) -> str:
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
        num = phonenumbers.parse(d, "JP")
        return phonenumbers.format_number(num, PhoneNumberFormat.NATIONAL)
    except phonenumbers.NumberParseException:
        return m.group(0)


_MUNI_RE = re.compile(r"^(?:" + "|".join(GUN) + r")?(" + "|".join(CITIES) + r")")


def norm_addr(s: str) -> str:
    """所在地を「埼玉県…」形式に整える（郵便番号・「日本、」を除去）。"""
    a = _nfkc(s)
    a = re.sub(r"^(?:住所|所在地)[:：]?\s*", "", a)
    a = re.sub(r"^日本、\s*", "", a)
    a = re.sub(r"〒?\s*\d{3}-?\d{4}\s*", "", a).strip()
    a = a.replace("鶴ケ島", "鶴ヶ島").replace("鶴が島", "鶴ヶ島")
    i = a.find(PREF)
    if i > 0:
        a = a[i:]
    a = re.sub(r"^" + PREF + r"\s+", PREF, a)
    if not a.startswith(PREF) and _MUNI_RE.match(a):
        a = PREF + a
    # 「入間郡 三芳町」「入間郡入間郡毛呂山町」のような郡名の空白・重複を整える
    for gun in GUN:
        a = re.sub(rf"(?:{gun}\s*)+", gun, a)
    # Google マップの「5−16」（U+2212）等を半角ハイフンに統一
    a = re.sub(r"(?<=\d)[−‐ー–―](?=\d)", "-", a)
    return re.sub(r"\s+", " ", a).strip()


def city_of(addr: str) -> str:
    a = norm_addr(addr)
    if not a.startswith(PREF):
        return ""
    m = _MUNI_RE.match(a[len(PREF):])
    return m.group(1) if m else ""


_KANJI_NUM = {"一": "1", "二": "2", "三": "3", "四": "4", "五": "5", "六": "6", "七": "7", "八": "8", "九": "9"}


def addr_key(addr: str) -> str:
    """同一住所の判定用キー（「1丁目10番16号」→「1-10-16」、建物名以降は除く）。"""
    a = norm_addr(addr)
    a = re.sub(r"([一二三四五六七八九])丁目", lambda m: _KANJI_NUM[m.group(1)] + "-", a)
    a = re.sub(r"(\d+)丁目", r"\1-", a)
    a = re.sub(r"(\d+)番地?", r"\1-", a)
    a = re.sub(r"(\d+)号", r"\1", a)
    a = re.sub(r"大字|字", "", a)
    m = re.match(r"^(.*?\d+(?:-\d+)*)", a.replace(" ", ""))
    return m.group(1).rstrip("-") if m else ""


def name_core(name: str) -> str:
    s = _nfkc(name)
    s = re.sub(r"[【\[(（][^】\])）]*[】\])）]", "", s)
    s = re.sub(r"医療法人(?:社団|財団)?|株式会社|有限会社|合同会社|一般社団法人|\((?:株|有)\)", "", s)
    s = re.sub(r"[\s・･\-‐ー〜~|｜/／,、。.]", "", s)
    return s.lower()


_robots_cache: dict[str, RobotFileParser] = {}
_robots_lock = threading.Lock()


def _is_allowed(url: str) -> bool:
    parsed = urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    with _robots_lock:
        rp = _robots_cache.get(origin)
    if rp is None:
        rp = RobotFileParser()
        try:
            resp = requests.get(f"{origin}/robots.txt", headers=HEADERS, timeout=10)
            if resp.status_code < 400:
                rp.parse(resp.text.splitlines())
            else:
                rp.allow_all = True
        except Exception:
            rp.allow_all = True
        with _robots_lock:
            _robots_cache[origin] = rp
    try:
        return rp.can_fetch(UA, url)
    except Exception:
        return True


def _is_skip(url: str) -> bool:
    return any(d in url for d in SKIP_DOMAINS)


def clean_url(url: str) -> str:
    """トラッキング用パラメータ（utm_*, fbclid 等）を除く。"""
    url = url.strip()
    if url and not url.startswith("http"):
        url = "https://" + url.lstrip("/")
    p = urlparse(url)
    q = "&".join(kv for kv in p.query.split("&")
                 if kv and not re.match(r"(utm_\w+|fbclid|gclid|yclid)=", kv))
    return p._replace(query=q).geturl()


_session = requests.Session()
_session.headers.update(HEADERS)


def _get_html(url: str, delay: float = 1.0, encoding: str | None = None) -> str:
    for i in range(3):
        try:
            r = _session.get(url, timeout=30)
            if r.status_code == 404:
                return ""
            if r.status_code == 200:
                if encoding:
                    r.encoding = encoding
                elif r.encoding in (None, "ISO-8859-1"):
                    r.encoding = r.apparent_encoding
                time.sleep(delay)
                return r.text
        except requests.RequestException as e:
            logger.debug(f"取得失敗 {url}: {e}")
        time.sleep(3 * (i + 1))
    logger.warning(f"  取得失敗: {url}")
    return ""


def _rec(src: str, name: str, addr: str, tel: str = "", web: str = "", contact: str = "",
         category: str = "") -> dict:
    return {"src": src, "name": re.sub(r"\s+", " ", _nfkc(name)).strip(), "addr": norm_addr(addr),
            "tel": format_phone(tel), "web": (web or "").strip(), "contact": contact, "category": category}


# ── Phase 0: トレセイ ─────────────────────────────────────

def fetch_toresei() -> list[dict]:
    cached = _cache("toresei.json")
    if cached is not None:
        logger.info(f"Phase 0: トレセイ キャッシュ {len(cached)} 件を使用")
        return cached
    if not _is_allowed(TORESEI_URL):
        logger.warning("Phase 0: robots.txt によりトレセイの取得不可")
        return []
    soup = BeautifulSoup(_get_html(TORESEI_URL), "lxml")
    ids = list(dict.fromkeys(a["href"] for a in soup.find_all("a", href=re.compile(r"^/school/\d+$"))))
    logger.info(f"Phase 0: トレセイ 一覧 {len(ids)} 件 → 詳細ページを取得")
    out = []
    for path in ids:
        url = urljoin(TORESEI_URL, path)
        html = _get_html(url, delay=1.0)
        if not html:
            continue
        d = BeautifulSoup(html, "lxml")
        row: dict[str, str] = {}
        link = ""
        for tr in d.find_all("tr"):
            tds = tr.find_all("td", recursive=False)
            if len(tds) != 2:
                continue
            k = tds[0].get_text(strip=True)
            if k in ("整体院名", "所在地", "住所", "お問い合わせ電話番号", "ホームページ") and k not in row:
                row[k] = tds[1].get_text(" ", strip=True)
                if k == "ホームページ":
                    a = tds[1].find("a", href=True)
                    link = a["href"] if a else row[k]
        name = row.get("整体院名", "")
        if not name:
            continue
        addr = _nfkc(row.get("住所", ""))
        pref_city = _nfkc(row.get("所在地", "")).replace(" ", "")
        if not addr.startswith(PREF) and not _MUNI_RE.match(addr):
            addr = pref_city + addr
        out.append(_rec("トレセイ", name, addr, row.get("お問い合わせ電話番号", ""), clean_url(link) if link else ""))
    _save_cache("toresei.json", out)
    logger.info(f"Phase 0: トレセイ 完了 {len(out)} 件")
    return out


# ── Phase 1: 埼玉県柔道整復師会 ───────────────────────────

def fetch_saisetsu() -> list[dict]:
    cached = _cache("saisetsu.json")
    if cached is not None:
        logger.info(f"Phase 1: 柔道整復師会 キャッシュ {len(cached)} 件を使用")
        return cached
    if not _is_allowed(SAISETSU_BASE):
        logger.warning("Phase 1: robots.txt により柔道整復師会の取得不可")
        return []
    soup = BeautifulSoup(_get_html(SAISETSU_SEARCH), "lxml")
    ptypes: list[tuple[str, str]] = []
    for a in soup.find_all("a", href=re.compile(r"bone_setting/\?ptype=")):
        code = a["href"].split("ptype=")[1]
        label = a.get_text(strip=True)
        if re.fullmatch(r"\d{5}", code):
            ptypes.append((code, label))
    # 五十音別ページ（サイト側のリンクに誤りがある「ぶ」も含めて全行を直接指定）
    kana = "あいうえおかきくけこがぎぐげごさしすせそざじずぜぞたちつてとだぢづでどなにぬねの" \
           "はひふへほばびぶべぼぱぴぷぺぽまみむめもやゆよらりるれろわ"
    ptypes = list(dict.fromkeys(ptypes)) + [("A" + k, k) for k in kana]
    logger.info(f"Phase 1: 柔道整復師会 {len(ptypes)} ページ（市町村別 + 五十音別）を巡回")
    seen: set[tuple[str, str]] = set()
    out = []
    for code, label in ptypes:
        html = _get_html(SAISETSU_BASE + "?ptype=" + quote(code), delay=1.0)
        if not html:
            continue
        d = BeautifulSoup(html, "lxml")
        n = 0
        for tr in d.select("article.item table tr"):
            tds = tr.find_all("td")
            if len(tds) < 5:
                continue
            name = tds[0].get_text(" ", strip=True)
            addr = tds[3].get_text(" ", strip=True)
            tel = tds[4].get_text(" ", strip=True)
            key = (name_core(name), _digits(tel) or addr)
            n += 1
            if not name or key in seen:
                continue
            seen.add(key)
            out.append(_rec("柔道整復師会", name, PREF + _nfkc(addr), tel))
        logger.info(f"  柔道整復師会 {label}: {n} 件（累計 {len(out)}）")
    _save_cache("saisetsu.json", out)
    logger.info(f"Phase 1: 柔道整復師会 完了 {len(out)} 件")
    return out


# ── Phase 2: 整骨院振興協同組合 ───────────────────────────

def fetch_seishinkyo() -> list[dict]:
    cached = _cache("seishinkyo.json")
    if cached is not None:
        logger.info(f"Phase 2: 整骨院振興協同組合 キャッシュ {len(cached)} 件を使用")
        return cached
    if not _is_allowed(SEISHINKYO_URL):
        logger.warning("Phase 2: robots.txt により整骨院振興協同組合の取得不可")
        return []
    soup = BeautifulSoup(_get_html(SEISHINKYO_URL), "lxml")
    out = []
    h3 = next((h for h in soup.find_all("h3") if h.get_text(strip=True) == PREF), None)
    table = h3.find_next("table") if h3 else None
    if table:
        for tr in table.find_all("tr"):
            th, tds = tr.find("th"), tr.find_all("td")
            if not th or len(tds) < 2:
                continue
            a = th.find("a", href=True)
            out.append(_rec("整骨院振興協同組合", th.get_text(" ", strip=True), tds[0].get_text(" ", strip=True),
                            tds[1].get_text(" ", strip=True), clean_url(a["href"]) if a else ""))
    _save_cache("seishinkyo.json", out)
    logger.info(f"Phase 2: 整骨院振興協同組合 完了 {len(out)} 件（各院サイトへのリンクあり {sum(1 for r in out if r['web'])}）")
    return out


# ── Phase 3: 接骨ネット ───────────────────────────────────

def _judo_detail(path: str) -> dict | None:
    html = _get_html(urljoin(JUDO_BASE, path), delay=random.uniform(0.8, 1.5))
    if not html:
        return None
    d = BeautifulSoup(html, "lxml")
    info = {"path": path, "name": "", "addr": "", "web": "", "contact": ""}
    for tr in d.find_all("tr"):
        th, td = tr.find("th"), tr.find("td")
        if not th or not td:
            continue
        k = th.get_text(strip=True)
        if k == "施設名" and not info["name"]:
            info["name"] = td.get_text(" ", strip=True)
        elif k == "所在地":
            v = td.get_text(" ", strip=True)
            v = re.sub(r"〒\s*\d{3}-?\d{4}\s*", "", _nfkc(v)).strip()
            if len(v) > len(info["addr"]):
                info["addr"] = v
        elif k == "URL":
            for a in td.find_all("a", href=True):
                href = a["href"].strip()
                if not href.startswith("http") or "judo-ch.jp" in href:
                    continue
                if re.search(r"お問い?合わ?せ", a.get_text(strip=True)):
                    info["contact"] = info["contact"] or href
                elif not info["web"]:
                    info["web"] = href
    return info


def fetch_judo() -> list[dict]:
    cached = _cache("judo.json")
    if cached is not None:
        logger.info(f"Phase 3: 接骨ネット キャッシュ {len(cached)} 件を使用")
        return cached
    if not _is_allowed(JUDO_BASE + JUDO_LIST):
        logger.warning("Phase 3: robots.txt により接骨ネットの取得不可")
        return []
    items: dict[str, dict] = _cache("judo_list.json") or {}
    if not items:
        page, last = 1, 1
        while page <= last:
            html = _get_html(JUDO_BASE + JUDO_LIST + ("" if page == 1 else f"{page}/"), delay=random.uniform(1.0, 1.5))
            if not html:
                break
            d = BeautifulSoup(html, "lxml")
            if page == 1:
                m = re.search(r"/([\d,]+)院）", d.get_text(" "))
                if m:
                    total = int(m.group(1).replace(",", ""))
                    last = (total + 29) // 30
                    logger.info(f"Phase 3: 接骨ネット 埼玉県 {total} 院 / {last} ページ")
            n = 0
            for li in d.select("main ul > li"):
                a = li.select_one("h3 a[href]")
                if not a or not re.match(r"^/sekkotsuinsrch/11/\d+/\d+/$", a["href"]):
                    continue
                addr = ""
                for tr in li.find_all("tr"):
                    th, td = tr.find("th"), tr.find("td")
                    if th and td and th.get_text(strip=True) == "所在地":
                        addr = td.get_text(" ", strip=True)
                        break
                items[a["href"]] = {"name": a.get_text(" ", strip=True), "addr": addr}
                n += 1
            logger.info(f"  接骨ネット 一覧 p{page}/{last}: {n} 件（累計 {len(items)}）")
            page += 1
        _save_cache("judo_list.json", items)

    details: dict[str, dict] = _cache("judo_details.json") or {}
    todo = [p for p in items if p not in details]
    logger.info(f"Phase 3: 接骨ネット 詳細ページ {len(todo)} 件を取得（取得済 {len(details)}）")
    lock = threading.Lock()

    def _worker(paths: list[str]) -> None:
        for p in paths:
            info = _judo_detail(p)
            if info:
                with lock:
                    details[p] = info
                    if len(details) % 50 == 0:
                        logger.info(f"  接骨ネット 詳細 {len(details)}/{len(items)}")
                        _save_cache("judo_details.json", details)

    threads = [threading.Thread(target=_worker, args=(todo[i::3],)) for i in range(3)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    _save_cache("judo_details.json", details)

    out = []
    for p, it in items.items():
        dt = details.get(p, {})
        out.append(_rec("接骨ネット", dt.get("name") or it["name"], dt.get("addr") or it["addr"], "",
                        dt.get("web", ""), dt.get("contact", ""), "接骨院・整骨院"))
    _save_cache("judo.json", out)
    logger.info(f"Phase 3: 接骨ネット 完了 {len(out)} 件（公式サイトあり {sum(1 for r in out if r['web'])}）")
    return out


# ── Phase 4: Google マップ ───────────────────────────────

def _gm_is_target(name: str, card: str) -> bool:
    """検索結果カード（名称・カテゴリ）から整体・接骨院かどうかを判定する。"""
    name = _nfkc(name)
    if _NON_TARGET_NAME_RE.search(name):
        return False
    return bool(_TARGET_RE.search(name) or _TARGET_RE.search(_nfkc(card)))


async def fetch_gmaps() -> list[dict]:
    if os.environ.get("GMAPS_NO_RETRY") == "1" and (_cache("gmaps_details.json") is not None):
        out = [r for r in _cache("gmaps_details.json").values() if not r.get("closed")]
        logger.info(f"Phase 4: Google マップ 取得済みの詳細 {len(out)} 件を使用（再取得なし）")
        return out
    from playwright.async_api import async_playwright

    links: dict[str, dict] = _cache("gmaps_links.json") or {}
    done_q: dict[str, int] = _cache("gmaps_done_queries.json") or {}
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
                    await pg.goto("https://www.google.com/maps/search/" + quote(q.replace(" ", "+"), safe="+") + "?hl=ja",
                                  wait_until="domcontentloaded", timeout=60000)
                    await pg.wait_for_timeout(5000)
                    feed = pg.locator('div[role="feed"]')
                    if await feed.count():
                        last, same = 0, 0
                        for _ in range(100):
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
                            "a.hfpxzc",
                            "as => as.map(a => [a.getAttribute('aria-label'), a.href, "
                            "((a.closest('div.Nv2PK') || a.parentElement || {}).innerText || '')])")
                    else:
                        # 1件だけヒットした場合は詳細ページが直接開く
                        items = [[await pg.locator("h1").first.inner_text(), pg.url, ""]] if "/place/" in pg.url else []
                    new = 0
                    for label, href, card in items:
                        key = href.split("?")[0]
                        if key not in links:
                            links[key] = {"label": label or "", "card": card or ""}
                            new += 1
                    done_q[q] = len(items)
                    logger.info(f"  検索「{q}」{len(items)} 件（新規 {new} / 累計 {len(links)}）")
                except Exception as e:
                    logger.warning(f"  検索失敗「{q}」: {e}")
                finally:
                    await pg.close()
                    _save_cache("gmaps_links.json", links)
                    _save_cache("gmaps_done_queries.json", done_q)

        base_q = [f"{GMAPS_BASE_KW} {PREF}{a}" for a in GMAPS_AREAS]
        logger.info(f"Phase 4: Google マップ 市町村単位の検索 {len(base_q)} クエリ（済 {sum(1 for q in base_q if q in done_q)}）")
        await asyncio.gather(*[_search(q) for q in base_q])
        # 業種別（整体・接骨院・整骨院）に分けて再検索
        split_q = [f"{kw} {PREF}{a}" for a in GMAPS_AREAS
                   if done_q.get(f"{GMAPS_BASE_KW} {PREF}{a}", 0) >= GMAPS_SPLIT_THRESHOLD
                   for kw in GMAPS_SPLIT_KWS]
        if split_q:
            logger.info(f"Phase 4: 業種別に再検索 {len(split_q)} クエリ")
            await asyncio.gather(*[_search(q) for q in split_q])

        details: dict[str, dict] = _cache("gmaps_details.json") or {}
        todo = [h for h, v in links.items() if h not in details and _gm_is_target(v["label"], v["card"])]
        logger.info(f"Phase 4: Google マップ 候補 {len(links)} 件中 整体・接骨院らしき {len(todo)} 件の詳細を取得"
                    f"（取得済 {len(details)}）")
        sem = asyncio.Semaphore(GMAPS_TABS)
        cnt = {"n": 0}

        async def _detail(href: str, name: str) -> None:
            async with sem:
                tab = await ctx.new_page()
                rec = {"src": "Googleマップ", "name": _nfkc(name), "addr": "", "tel": "", "web": "",
                       "contact": "", "category": ""}
                try:
                    await tab.goto(href + "?hl=ja", wait_until="domcontentloaded", timeout=60000)
                    try:
                        await tab.wait_for_selector(
                            'button[data-item-id="address"], button[data-item-id^="phone:tel:"]', timeout=20000)
                    except Exception:
                        pass
                    await tab.wait_for_timeout(1000)
                    if await (h1 := tab.locator("h1").first).count():
                        rec["name"] = _nfkc(await h1.inner_text()) or rec["name"]
                    if await (a := tab.locator('button[data-item-id="address"]').first).count():
                        rec["addr"] = norm_addr(await a.get_attribute("aria-label") or "")
                    if await (t := tab.locator('button[data-item-id^="phone:tel:"]').first).count():
                        rec["tel"] = format_phone(await t.get_attribute("aria-label") or "")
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
                if cnt["n"] % 50 == 0:
                    logger.info(f"  詳細 {cnt['n']}/{len(todo)}")
                    _save_cache("gmaps_details.json", details)

        await asyncio.gather(*[_detail(h, links[h]["label"]) for h in todo])
        _save_cache("gmaps_details.json", details)
        await browser.close()
    out = [r for r in details.values() if not r.get("closed")]
    logger.info(f"Phase 4: Google マップ 完了 {len(out)} 件（閉業除く）")
    return out


def is_target(rec: dict) -> bool:
    name, cat = _nfkc(rec["name"]), _nfkc(rec.get("category", ""))
    if _NON_TARGET_NAME_RE.search(name):
        return False
    if cat and _NON_TARGET_CAT_RE.search(cat) and not _TARGET_RE.search(name):
        return False
    return bool(_TARGET_RE.search(cat) or _TARGET_RE.search(name))


# ── Phase 5: 名寄せ ──────────────────────────────────────

SRC_ORDER = ("柔道整復師会", "整骨院振興協同組合", "トレセイ", "接骨ネット", "Googleマップ")


def merge(all_recs: list[dict]) -> list[dict]:
    for r in all_recs:  # キャッシュ済みの値にも最新の住所整形を適用
        r["addr"] = norm_addr(r["addr"])
    recs = [r for r in all_recs if r["src"] != "Googleマップ" or (r["addr"].startswith(PREF) and is_target(r))]
    recs = [r for r in recs if r["addr"].startswith(PREF) or not r["addr"]]
    recs.sort(key=lambda r: SRC_ORDER.index(r["src"]))
    counts = {s: sum(1 for r in recs if r["src"] == s) for s in SRC_ORDER}
    logger.info(f"Phase 5: 名寄せ 入力 {counts}")

    groups: list[dict] = []
    by_tel: dict[str, dict] = {}
    by_name: dict[tuple[str, str], dict] = {}
    by_addr: dict[str, list[dict]] = {}
    for r in recs:
        tel = _digits(r["tel"])
        core = name_core(r["name"])
        key_n = (core, city_of(r["addr"]))
        ak = addr_key(r["addr"])
        g = (by_tel.get(tel) if tel else None) or by_name.get(key_n)
        if g is None and ak:
            # 同一住所で名称が包含関係（「〇〇整骨院」と「〇〇整骨院 大宮院」等）
            for cand in by_addr.get(ak, []):
                cc = name_core(cand["名称"])
                if len(core) >= 3 and len(cc) >= 3 and (core in cc or cc in core or core[:4] == cc[:4]):
                    g = cand
                    break
        if g is None:
            g = {"名称": r["name"], "所在地": r["addr"], "電話番号": r["tel"], "公式サイトURL": "",
                 "メールアドレス": "", "インスタURL": "", "問い合わせフォームURL": "", "_src": set(),
                 "_url_src": ""}
            groups.append(g)
        else:
            if not g["電話番号"] and r["tel"]:
                g["電話番号"] = r["tel"]
            # 住所は番地まで詳しいもの（Google マップ以外を優先）
            if not g["所在地"] or (len(r["addr"]) > len(g["所在地"]) and r["src"] != "Googleマップ"
                                   and addr_key(r["addr"]) == addr_key(g["所在地"])):
                g["所在地"] = r["addr"]
        web = (r.get("web") or "").strip()
        if web:
            if "instagram.com" in web:
                g["インスタURL"] = g["インスタURL"] or web.split("?")[0].rstrip("/")
            elif not g["公式サイトURL"] and not _is_skip(web):
                g["公式サイトURL"] = clean_url(web)
                g["_url_src"] = r["src"]
        if r.get("contact") and not g["問い合わせフォームURL"] and not _is_skip(r["contact"]):
            g["問い合わせフォームURL"] = r["contact"]
        g["_src"].add(r["src"])
        if tel:
            by_tel.setdefault(tel, g)
        by_name.setdefault(key_n, g)
        if ak and not any(x is g for x in by_addr.setdefault(ak, [])):
            by_addr[ak].append(g)
    logger.info(f"Phase 5: 名寄せ後 {len(groups)} 院"
                f"（複数ソース {sum(1 for g in groups if len(g['_src']) >= 2)} / "
                + " / ".join(f"{s}のみ {sum(1 for g in groups if g['_src'] == {s})}" for s in SRC_ORDER) + "）")
    return groups


def dedupe_same_tel_addr(groups: list[dict]) -> list[dict]:
    """電話番号と住所がともに一致するグループを統合する。

    電話番号なしで先にできたグループ（接骨ネット等）は名寄せ時に電話番号で統合されず、
    電話番号は公式サイトから後で補われることもあるため、公式サイト処理の後に行う。
    部屋番号の有無だけが違う住所も同一とみなす。電話番号が同じでも住所が違うもの（系列院の代表番号）は
    別の院として残す。
    """
    by_tel: dict[str, list[tuple[str, dict]]] = {}
    kept: list[dict] = []

    def _same_place(a: str, b: str) -> bool:
        # 部屋番号の有無だけが違う住所（「1-9-6」と「1-9-6-103」）も同一とみなす
        s1, s2 = sorted((a, b), key=len)
        return s2 == s1 or s2.startswith(s1 + "-")

    for g in groups:
        tel, ak = _digits(g["電話番号"]), addr_key(g["所在地"])
        base = next((b for k, b in by_tel.get(tel, []) if _same_place(k, ak)), None) if tel and ak else None
        if base is not None:
            for col in OUTPUT_COLS:
                if not base.get(col) and g.get(col):
                    base[col] = g[col]
            if not base.get("_url_src"):
                base["_url_src"] = g.get("_url_src", "")
            base["_src"] |= g["_src"]
            continue
        if tel and ak:
            by_tel.setdefault(tel, []).append((ak, g))
        kept.append(g)
    logger.info(f"  電話番号・住所の一致で統合: {len(groups) - len(kept)} 件（{len(kept)} 院）")
    return kept


# ── Phase 6: 公式サイトから追加情報 ──────────────────────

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


_EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9\-]+(?:\.[a-zA-Z0-9\-]+)*\.[a-zA-Z]{2,}")
# 「form」だけだと「information」に一致してしまうため除外する
_CONTACT_HREF_RE = re.compile(r"contact|inquiry|toiawase|otoiawase|/form(?!ation)|mailform", re.I)
_CONTACT_TEXT_RE = re.compile(r"お問い?合わ?せ|問い?合わ?せ|メールフォーム|ご相談フォーム")
_BAD_EMAIL_RE = re.compile(r"\.(png|jpe?g|gif|svg|webp)$|example|sample|sentry|wixpress|@2x|xxx|domain\.|"
                           r"@(?:ekiten|epark|hotpepper|judo-ch|toresei|group\.com)|town-guide|"
                           r"\.(?:com|net|jp)\.info$", re.I)


def _parse_site(url: str, html: str, result: dict) -> list[str]:
    """メール・インスタ・問い合わせフォーム・電話を result に入れ、追加で見るべき同一サイト内リンクを返す。"""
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
            ms = [e for e in _EMAIL_RE.findall(soup.get_text(" ")) if not _BAD_EMAIL_RE.search(e)]
            mail = ms[0] if ms else ""
        if mail and _EMAIL_RE.fullmatch(mail) and not _BAD_EMAIL_RE.search(mail):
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
        for a in soup.find_all("a", href=True):
            if a["href"].lower().startswith("tel:"):
                t = format_phone(a["href"][4:])
                if t:
                    result["_tel"] = t
                    break
    follow: list[str] = []
    for a in soup.find_all("a", href=True):
        href, text = a["href"].strip(), a.get_text(strip=True)
        if href.startswith(("#", "mailto:", "tel:", "javascript:")):
            continue
        try:
            full = urljoin(url, href)
            urlparse(full)
        except ValueError:  # ホスト名に不正な文字を含む壊れたリンク
            continue
        if urlparse(full).netloc != host:
            # 外部の問い合わせフォーム（Googleフォーム等）は問い合わせフォームとして採用
            if not result.get("問い合わせフォームURL") and re.search(
                    r"docs\.google\.com/forms|forms\.gle|formrun|form\.run|tayori\.com|formzu|form-mailer", full):
                result["問い合わせフォームURL"] = full
            continue
        if (_CONTACT_HREF_RE.search(href) or _CONTACT_TEXT_RE.search(text)) and not re.search(r"recruit|saiyo", href, re.I):
            # トップページへ戻るだけのリンクは採用しない
            if not result.get("問い合わせフォームURL") and urlparse(full).path.strip("/") not in ("", "index.html", "index.php"):
                result["問い合わせフォームURL"] = full
            follow.append(full)
        elif re.search(r"access|about|clinic|info|概要|アクセス|院内|院の紹介|医院案内", href.lower() + text):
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


def _verify(html: str, name: str, tel: str, addr: str) -> bool:
    """検索で見つけたページがその院のものか（電話番号一致、または院名+市町村/電話下4桁の一致）。"""
    d = _digits(tel)
    page_digits = _digits(html)
    if d and len(d) >= 10 and d in page_digits:
        return True
    core = name_core(name)
    t = name_core(_title(html))
    if len(core) < 3 or core not in t:
        return False
    if d:
        return d[-4:] in page_digits
    city = city_of(addr)
    return bool(city) and city in _nfkc(html)


def search_official(name: str, addr: str, tel: str) -> str:
    city = city_of(addr) or PREF
    query = f"{name} {city}"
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
        if _verify(html, name, tel, addr):
            return final
    return ""


async def enrich_all(groups: list[dict]) -> None:
    sem = asyncio.Semaphore(int(os.environ.get("SITE_WORKERS", "16")))
    cnt = {"n": 0, "found": 0}
    cache: dict[str, dict] = {} if os.environ.get("SITE_REFRESH") == "1" else (_cache("site_cache.json") or {})

    async def _one(g: dict) -> None:
        async with sem:
            key = g["名称"] + "|" + g["電話番号"] + "|" + g["所在地"]
            if key in cache:
                c = cache[key]
            else:
                c = {}
                url = g["公式サイトURL"]
                if not url:
                    try:
                        url = await asyncio.wait_for(
                            asyncio.to_thread(search_official, g["名称"], g["所在地"], g["電話番号"]), timeout=90)
                    except Exception as e:  # タイムアウトや想定外のエラーでも全体は止めない
                        logger.debug(f"検索失敗 {g['名称']}: {e}")
                        url = ""
                    await asyncio.sleep(random.uniform(1.0, 2.0))
                    if url:
                        c["公式サイトURL"] = clean_url(url)
                        c["_url_src"] = "search"
                        cnt["found"] += 1
                if url:
                    try:
                        info = await asyncio.wait_for(asyncio.to_thread(enrich_site, url), timeout=90)
                    except Exception as e:
                        logger.debug(f"サイト取得失敗 {url}: {e}")
                        info = {}
                    c.update(info)
                cache[key] = c
            for k, v in c.items():
                if k == "_tel":
                    if v and not g["電話番号"]:
                        g["電話番号"] = v
                elif v and not g.get(k):
                    g[k] = v
            cnt["n"] += 1
            if cnt["n"] % 50 == 0 or cnt["n"] == len(groups):
                logger.info(f"  公式サイト処理 {cnt['n']}/{len(groups)}（検索で発見 {cnt['found']}）")
                _save_cache("site_cache.json", cache)

    await asyncio.gather(*[_one(g) for g in groups])
    _save_cache("site_cache.json", cache)


# ── メイン ────────────────────────────────────────────────

async def main() -> None:
    logger.info("=" * 65)
    logger.info("埼玉県 整体・接骨院 収集開始")
    logger.info("=" * 65)
    start = datetime.now()

    ts_recs = await asyncio.to_thread(fetch_toresei)
    ss_recs = await asyncio.to_thread(fetch_saisetsu)
    sk_recs = await asyncio.to_thread(fetch_seishinkyo)
    jd_recs = await asyncio.to_thread(fetch_judo)
    gm_recs = await fetch_gmaps()
    groups = merge(ts_recs + ss_recs + sk_recs + jd_recs + gm_recs)

    logger.info("Phase 6: 公式サイトからメール・インスタ・問い合わせフォームを取得")
    await enrich_all(groups)
    groups = dedupe_same_tel_addr(groups)

    # 検索で見つけた URL が同一ドメインで複数院に付いた場合はポータル等の誤採用として除去
    dom: dict[str, list[dict]] = {}
    for g in groups:
        if g["公式サイトURL"] and g.get("_url_src") == "search":
            dom.setdefault(urlparse(g["公式サイトURL"]).netloc, []).append(g)
    for d, gs in dom.items():
        cores = {name_core(g["名称"])[:3] for g in gs}
        if len(gs) > 2 and len(cores) > 1:
            logger.info(f"  ポータル判定で除去: {d}（{len(gs)} 院）")
            for g in gs:
                for col in ("公式サイトURL", "メールアドレス", "問い合わせフォームURL"):
                    g[col] = ""

    # キャッシュ済みの結果にも最新の除外ルールを適用（ポータルの URL とその URL から取った値、ダミーのメール）
    for g in groups:
        if g["公式サイトURL"] and _is_skip(g["公式サイトURL"]):
            for col in ("公式サイトURL", "メールアドレス", "問い合わせフォームURL"):
                g[col] = ""
        if g["問い合わせフォームURL"] and _is_skip(g["問い合わせフォームURL"]):
            g["問い合わせフォームURL"] = ""
        if g["メールアドレス"] and _BAD_EMAIL_RE.search(g["メールアドレス"]):
            g["メールアドレス"] = ""

    city_order = {c: i for i, c in enumerate(CITIES)}
    groups.sort(key=lambda g: (city_order.get(city_of(g["所在地"]), 99), g["所在地"], g["名称"]))
    df = pd.DataFrame([{c: g.get(c, "") for c in OUTPUT_COLS} for g in groups], columns=OUTPUT_COLS)
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as xw:
        df.to_excel(xw, index=False, sheet_name="整体・接骨院")
        ws = xw.sheets["整体・接骨院"]
        for col, w in zip("ABCDEFG", (34, 30, 40, 48, 15, 36, 44)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    by_city: dict[str, int] = {}
    for g in groups:
        c = city_of(g["所在地"]) or "不明"
        by_city[c] = by_city.get(c, 0) + 1
    elapsed = int((datetime.now() - start).total_seconds())
    logger.info("=" * 65)
    logger.info(f"完了: {OUTPUT_FILE} に {len(df)} 件を出力")
    logger.info(f"  市町村別: {by_city}")
    logger.info(f"  電話番号 {(df['電話番号'] != '').sum()} / 公式サイト {(df['公式サイトURL'] != '').sum()} /"
                f" メール {(df['メールアドレス'] != '').sum()} / インスタ {(df['インスタURL'] != '').sum()} /"
                f" 問い合わせフォーム {(df['問い合わせフォームURL'] != '').sum()}")
    logger.info(f"所要時間: {elapsed // 60}分{elapsed % 60}秒")
    logger.info("=" * 65)


if __name__ == "__main__":
    asyncio.run(main())
