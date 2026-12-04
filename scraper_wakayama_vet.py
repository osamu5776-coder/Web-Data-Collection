"""
和歌山県 動物病院リスト作成（市町村単位で収集し、各詳細ページまで取得）

データソース:
  Phase 0 - 和歌山県獣医師会「和歌山県の動物病院」（wakaju.com/hospi.html）
              地域別の表（名称・所在地・電話番号）と、名称に付いた各病院サイトへのリンク
              （リンク先＝詳細ページは Phase 4 で取得し、メール・インスタ・問い合わせフォームを抽出）
  Phase 1 - 動物病院ドクターズ・ファイル（animal.doctorsfile.jp）
              和歌山県一覧 /search/pf30/ の全ページ → 各病院の詳細ページ /ah/{id}/
              詳細ページのパンくずから市町村ページ /search/pv{id}/ を集め、
              市町村ごとの一覧（全ページ）→ 未取得の詳細ページを取得
              robots.txt の Crawl-delay: 2 に従い 2 秒間隔で逐次取得する
  Phase 2 - Google マップ「動物病院 和歌山県{市町村}」（県内30市町村 + 県全体）の
              検索結果 → 各スポットの詳細（名称・住所・電話・Webサイト・カテゴリ）
              カテゴリ/名称が動物病院のもの、住所が和歌山県のもの、閉業していないものに限る
  Phase 3 - 名寄せ: 電話番号（数字のみ）→ 病院名のコア（法人格・空白を除去）+ 市町村 で統合
              名称・所在地は 獣医師会 → ドクターズ・ファイル の順に優先、欠けている値を Google マップで補完
  Phase 4 - 公式サイトからメールアドレス・インスタURL・問い合わせフォームURL を取得
              公式サイト未判明の病院は検索（ddgs）し、電話番号一致・病院名一致で検証して採用

Google マップの詳細が読み込めなかった分は、再実行すると未取得の分だけ取り直す（data/wakayama_vet/ にキャッシュ）。
環境変数 GMAPS_NO_RETRY=1 で Google マップを再取得せず、SITE_REFRESH=1 で公式サイト情報を取り直す。

出力列: 名称, メールアドレス, 公式サイトURL, 所在地, 電話番号, インスタURL, 問い合わせフォームURL
出力ファイル: 和歌山県_動物病院リスト.xlsx（市町村順 → 名称順）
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
from urllib.parse import urljoin, urlparse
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

LOG_FILE = "scraper_wakayama_vet.log"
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
OUTPUT_FILE = "和歌山県_動物病院リスト.xlsx"
CACHE_DIR = os.path.join("data", "wakayama_vet")
PREF = "和歌山県"
WAKAJU_URL = "https://wakaju.com/hospi.html"
UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/130.0.0.0 Safari/537.36"
)
HEADERS = {"User-Agent": UA}
DF_BASE = "https://animal.doctorsfile.jp"
DF_PREF_PATH = "/search/pf30/"
DF_DELAY = 2.0  # robots.txt の Crawl-delay

CITIES = (
    "和歌山市", "海南市", "橋本市", "有田市", "御坊市", "田辺市", "新宮市", "紀の川市", "岩出市",
    "紀美野町", "かつらぎ町", "九度山町", "高野町", "湯浅町", "広川町", "有田川町", "美浜町", "日高町",
    "由良町", "印南町", "みなべ町", "日高川町", "白浜町", "上富田町", "すさみ町", "那智勝浦町", "太地町",
    "古座川町", "北山村", "串本町",
)
# 「日高郡みなべ町」のように郡名が入る住所も市町村を判定できるよう郡名も列挙
GUN = ("海草郡", "伊都郡", "有田郡", "日高郡", "西牟婁郡", "東牟婁郡")
GMAPS_QUERIES = [f"動物病院 {PREF}"] + [f"動物病院 {PREF}{c}" for c in CITIES]
GMAPS_TABS = 2

OUTPUT_COLS = [
    "名称", "メールアドレス", "公式サイトURL",
    "所在地", "電話番号", "インスタURL", "問い合わせフォームURL",
]

_VET_RE = re.compile(r"動物病院|獣医|ペットクリニック|アニマルクリニック|動物医療|どうぶつ病院|犬猫.{0,6}病院|"
                     r"動物クリニック|どうぶつクリニック|ANIMAL\s*(?:HOSPITAL|CLINIC)|VET", re.I)
# 動物病院のカテゴリではない施設（ペットショップ・トリミング・行政等）
_NON_VET_RE = re.compile(r"ペットショップ|トリミング|ペットホテル|ペット用品|保健所|役所|役場|大学(?!.*動物病院)|"
                         r"家畜保健衛生所|動物愛護センター|ペット霊園|葬|獣医師会|畜産研修センター|人工授精")

SKIP_DOMAINS = [
    "navitime.co.jp", "itp.ne.jp", "mapion.co.jp", "mapfan.com", "goo.ne.jp", "wikipedia.org",
    "google.com", "google.co.jp", "bing.com", "yahoo.co.jp", "yahoo.com", "mynavi.jp",
    "jp.indeed.com", "indeed.com", "stanby.com", "job-medley.com", "hellowork", "houjin",
    "ameblo.jp", "seesaa.net", "livedoor.jp", "hatenablog.com", "blogspot.com", "exblog.jp",
    "note.com", "instagram.com", "facebook.com", "twitter.com", "x.com", "youtube.com",
    "tiktok.com", "line.me", "lin.ee", "jpnumber.com", "telnavi.jp", "ekiten.jp",
    "doctorsfile.jp", "pet.caloo.jp", "ipetclub.jp", "anicom-ah.com", "epark.jp", "petlife.asia",
    "localplace.jp", "1-2-pet.com", "pfirst.jp", "qlife.jp", "trimtrim.jp",
    "homemate-research-pet-clinic.com", "animal-clinic.biz", "vet-navi.jp", "hotfrog.jp",
    "tellogs.com", "postmap.org", "baseconnect.in", "townpage", "byoinnavi.jp", "pet-hospital",
    "petpedia", "animal-hospital-navi", "petsmile", "e-doctor", "jmty.jp", ".lg.jp", ".go.jp",
    "wakaju.com", "matomame.jp", "tabelog.com", "hotpepper.jp", "retty.me",
    # 動物病院の紹介ポータル（病院の公式サイトではない）
    "dog-family.com", "ugpet.com", "shisetsu-zukan.com", "xn--db-vv5cr11j4rdj25d.com",
    "vets-s.com", "wannyan-navi.jp", "wanstown.com", "pethomeweb.com", "everytown.info",
    "tekuteku.pet", "pet-systems.com", "j-pcm.com", "inudia.com",
]

PORTAL_TITLE_KWS = [
    "求人", "アルバイト", "転職", "口コミ", "クチコミ", "ランキング", "一覧｜", "一覧 |", "一覧】",
    "検索｜", "検索 |", "を探す", "まとめ", "電話番号", "企業情報", "法人番号", "の詳細",
    "動物病院検索", "病院検索", "予約サイト", "比較", "おすすめ", "選び方", "件】",
]


# ── 共通ユーティリティ ────────────────────────────────────

def _cache(name: str):
    path = os.path.join(CACHE_DIR, name)
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return json.load(f)
    return None


def _save_cache(name: str, data) -> None:
    os.makedirs(CACHE_DIR, exist_ok=True)
    with open(os.path.join(CACHE_DIR, name), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)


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
    """所在地を「和歌山県…」形式に整える（郵便番号・「日本、」を除去）。"""
    a = _nfkc(s)
    a = re.sub(r"^(?:住所|所在地)[:：]?\s*", "", a)
    a = re.sub(r"^日本、\s*", "", a)
    a = re.sub(r"〒?\s*\d{3}-?\d{4}\s*", "", a).strip()
    i = a.find(PREF)
    if i > 0:
        a = a[i:]
    if not a.startswith(PREF) and _MUNI_RE.match(a):
        a = PREF + a
    # Google マップの「5−16」（U+2212）等を半角ハイフンに統一
    a = re.sub(r"(?<=\d)[−‐ー–―](?=\d)", "-", a)
    return re.sub(r"\s+", " ", a)


def city_of(addr: str) -> str:
    a = norm_addr(addr)
    if not a.startswith(PREF):
        return ""
    m = _MUNI_RE.match(a[len(PREF):])
    return m.group(1) if m else ""


def name_core(name: str) -> str:
    s = _nfkc(name)
    s = re.sub(r"[【\[(（][^】\])）]*[】\])）]", "", s)
    s = re.sub(r"医療法人(?:社団|財団)?|社会医療法人|株式会社|有限会社|合同会社|一般社団法人|\((?:株|有)\)", "", s)
    s = re.sub(r"[\s・･\-‐ー]", "", s)
    return s.lower()


_robots_cache: dict[str, RobotFileParser] = {}


def _is_allowed(url: str) -> bool:
    parsed = urlparse(url)
    origin = f"{parsed.scheme}://{parsed.netloc}"
    if origin not in _robots_cache:
        rp = RobotFileParser()
        try:
            resp = requests.get(f"{origin}/robots.txt", headers=HEADERS, timeout=10)
            if resp.status_code < 400:
                rp.parse(resp.text.splitlines())
            else:
                rp.allow_all = True
        except Exception:
            rp.allow_all = True
        _robots_cache[origin] = rp
    try:
        return _robots_cache[origin].can_fetch(UA, url)
    except Exception:
        return True


def _is_skip(url: str) -> bool:
    return any(d in url for d in SKIP_DOMAINS)


def clean_url(url: str) -> str:
    """Google マップ・SNS 経由で付くトラッキング用パラメータ（utm_*, fbclid 等）を除く。"""
    p = urlparse(url)
    q = "&".join(kv for kv in p.query.split("&")
                 if kv and not re.match(r"(utm_\w+|fbclid|gclid|yclid)=", kv))
    return p._replace(query=q).geturl()


# ── Phase 0: 和歌山県獣医師会 ─────────────────────────────

def fetch_wakaju() -> list[dict]:
    """和歌山県獣医師会の動物病院一覧（1ページの表）。名称のリンク先を公式サイトとして持つ。"""
    cached = _cache("wakaju.json")
    if cached is not None:
        logger.info(f"Phase 0: 獣医師会 キャッシュ {len(cached)} 件を使用")
        return cached
    if not _is_allowed(WAKAJU_URL):
        logger.warning("Phase 0: robots.txt により獣医師会ページの取得不可")
        return []
    res = requests.get(WAKAJU_URL, headers=HEADERS, timeout=30)
    res.raise_for_status()
    html = res.content.decode("cp932", errors="replace")  # shift_jis（「川﨑」等の機種依存文字を含む）
    soup = BeautifulSoup(html, "lxml")
    out = []
    for tr in soup.select("table tr"):
        tds = tr.find_all("td")
        if len(tds) < 3:
            continue
        name = re.sub(r"\s+", " ", _nfkc(tds[0].get_text(" "))).strip()
        if not name:
            continue
        a = tds[0].find("a", href=True)
        web = a["href"].strip() if a else ""
        addr = tds[1].get_text(" ", strip=True)
        out.append({"src": "獣医師会", "name": name, "addr": norm_addr(PREF + _nfkc(addr)),
                    "tel": format_phone(tds[2].get_text(" ", strip=True)), "web": web, "category": "動物病院"})
    _save_cache("wakaju.json", out)
    logger.info(f"Phase 0: 獣医師会 完了 {len(out)} 件（サイトリンクあり {sum(1 for r in out if r['web'])}）")
    return out


# ── Phase 1: 動物病院ドクターズ・ファイル ─────────────────

_df_session = requests.Session()
_df_session.headers.update(HEADERS)
_df_last = {"t": 0.0}


def _df_get(path: str) -> dict | None:
    """ページの __NEXT_DATA__ の pageProps を返す。Crawl-delay を守って逐次取得する。"""
    url = urljoin(DF_BASE, path)
    for i in range(3):
        wait = DF_DELAY - (time.time() - _df_last["t"])
        if wait > 0:
            time.sleep(wait)
        _df_last["t"] = time.time()
        try:
            res = _df_session.get(url, timeout=30)
            if res.status_code == 404:
                return None
            if res.status_code == 200:
                raw = res.content
                try:
                    html = raw.decode("utf-8")
                except UnicodeDecodeError:
                    html = raw.decode("cp932", errors="replace")
                m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
                if m:
                    return json.loads(m.group(1))["props"]["pageProps"]
        except (requests.RequestException, ValueError, KeyError) as e:
            logger.debug(f"取得失敗 {url}: {e}")
        time.sleep(3 * (i + 1))
    logger.warning(f"  取得失敗: {url}")
    return None


def _df_list_all(path: str) -> list[dict]:
    """一覧の全ページの doctorhospitals を返す。"""
    out: list[dict] = []
    page, last = 1, 1
    while page <= last:
        props = _df_get(path if page == 1 else f"{path}?page={page}")
        if not props:
            break
        res = props.get("data", {}).get("result", {}) or {}
        out.extend(res.get("doctorhospitals") or [])
        last = int(res.get("last_page") or 1)
        page += 1
    return out


def fetch_doctorsfile() -> list[dict]:
    cached = _cache("doctorsfile.json")
    if cached is not None:
        logger.info(f"Phase 1: ドクターズ・ファイル キャッシュ {len(cached)} 件を使用")
        return cached

    details: dict[str, dict] = _cache("df_details.json") or {}
    city_pages: dict[str, str] = {}  # pv パス → 市町村名

    def _detail(hid: int) -> None:
        key = str(hid)
        if key in details:
            for bc in details[key].get("_breadcrumbs", []):
                if re.match(r"/search/pv\d+", bc.get("url", "")):
                    city_pages.setdefault(bc["url"].rstrip("/") + "/", bc["text"])
            return
        props = _df_get(f"/ah/{hid}/")
        if not props:
            return
        h = (props.get("data") or {}).get("doctorhospital") or {}
        bcs = props.get("breadcrumbs") or []
        for bc in bcs:
            if re.match(r"/search/pv\d+", bc.get("url", "")):
                city_pages.setdefault(bc["url"].rstrip("/") + "/", bc["text"])
        details[key] = {
            "hid": hid,
            "name": _nfkc(h.get("hospital", "")),
            "corporate": _nfkc(h.get("corporate_name", "")),
            "city": h.get("district_name", ""),
            "addr": norm_addr((h.get("address1") or "") + (h.get("address2") or "")),
            "tel": format_phone((h.get("phones") or [""])[0]),
            "web": (h.get("homepage_url") or "").strip(),
            "_breadcrumbs": bcs,
        }
        if len(details) % 10 == 0:
            _save_cache("df_details.json", details)

    # 1) 県一覧 → 各詳細
    pref_list = _df_list_all(DF_PREF_PATH)
    logger.info(f"Phase 1: 和歌山県一覧 {len(pref_list)} 件 → 詳細ページを取得")
    for item in pref_list:
        _detail(item["hid"])
    _save_cache("df_details.json", details)

    # 2) 市町村ページ（市町村単位）→ 未取得の詳細
    logger.info(f"Phase 1: 市町村ページ {len(city_pages)} 件を巡回")
    for path, city in sorted(city_pages.items(), key=lambda kv: kv[1]):
        items = _df_list_all(path)
        new = [it for it in items if str(it["hid"]) not in details]
        logger.info(f"  {city}: {len(items)} 件（新規 {len(new)}）")
        for it in new:
            _detail(it["hid"])
    _save_cache("df_details.json", details)

    out = []
    for d in details.values():
        if not d["addr"].startswith(PREF):
            continue
        out.append({"src": "ドクターズ・ファイル", "name": d["name"], "addr": d["addr"],
                    "tel": d["tel"], "web": d["web"], "category": "動物病院"})
    _save_cache("doctorsfile.json", out)
    logger.info(f"Phase 1: ドクターズ・ファイル 完了 {len(out)} 件")
    return out


# ── Phase 2: Google マップ ───────────────────────────────

async def fetch_gmaps() -> list[dict]:
    if os.environ.get("GMAPS_NO_RETRY") == "1" and (_cache("gmaps_details.json") is not None):
        out = [r for r in _cache("gmaps_details.json").values() if not r.get("closed")]
        logger.info(f"Phase 2: Google マップ 取得済みの詳細 {len(out)} 件を使用（再取得なし）")
        return out
    from playwright.async_api import async_playwright

    links: dict[str, str] = _cache("gmaps_links.json") or {}
    done_q: list[str] = _cache("gmaps_done_queries.json") or []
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
                            links[key] = label
                            new += 1
                    done_q.append(q)
                    logger.info(f"  検索「{q}」{len(items)} 件（新規 {new} / 累計 {len(links)}）")
                except Exception as e:
                    logger.warning(f"  検索失敗「{q}」: {e}")
                finally:
                    await pg.close()
                    _save_cache("gmaps_links.json", links)
                    _save_cache("gmaps_done_queries.json", done_q)

        logger.info(f"Phase 2: Google マップ 検索 {len(GMAPS_QUERIES)} クエリ（済 {len(done_q)}）")
        await asyncio.gather(*[_search(q) for q in GMAPS_QUERIES])

        details: dict[str, dict] = _cache("gmaps_details.json") or {}
        # 名称から明らかに動物病院でないものは詳細を取りに行かない
        todo = [h for h in links if h not in details and not _NON_VET_RE.search(_nfkc(links[h]))]
        logger.info(f"Phase 2: Google マップ {len(todo)} 件の詳細を取得（取得済 {len(details)}）")
        sem = asyncio.Semaphore(GMAPS_TABS)
        cnt = {"n": 0}

        async def _detail(href: str, name: str) -> None:
            async with sem:
                tab = await ctx.new_page()
                rec = {"src": "Googleマップ", "name": _nfkc(name), "addr": "", "tel": "", "web": "", "category": ""}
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
                if cnt["n"] % 25 == 0:
                    logger.info(f"  詳細 {cnt['n']}/{len(todo)}")
                    _save_cache("gmaps_details.json", details)

        await asyncio.gather(*[_detail(h, links[h]) for h in todo])
        _save_cache("gmaps_details.json", details)
        await browser.close()
    out = [r for r in details.values() if not r.get("closed")]
    logger.info(f"Phase 2: Google マップ 完了 {len(out)} 件（閉業除く）")
    return out


def is_vet(rec: dict) -> bool:
    name, cat = _nfkc(rec["name"]), rec.get("category", "")
    if _NON_VET_RE.search(name):
        return False
    if re.search(r"動物病院|獣医", cat):
        return True
    return bool(_VET_RE.search(name)) and not re.search(r"ペットショップ|トリミング|ペットホテル|ペット用品", cat)


# ── Phase 3: 名寄せ ──────────────────────────────────────

def merge(wk_recs: list[dict], df_recs: list[dict], gm_recs: list[dict]) -> list[dict]:
    for r in wk_recs + df_recs + gm_recs:  # キャッシュ済みの値にも最新の住所整形を適用
        r["addr"] = norm_addr(r["addr"])
    gm_vet = [r for r in gm_recs if r["addr"].startswith(PREF) and is_vet(r)]
    logger.info(f"Phase 3: 名寄せ（獣医師会 {len(wk_recs)} / ドクターズ・ファイル {len(df_recs)} / Googleマップ 動物病院・県内 {len(gm_vet)}）")
    groups: list[dict] = []
    by_tel: dict[str, dict] = {}
    by_name: dict[tuple[str, str], dict] = {}
    for r in wk_recs + df_recs + gm_vet:  # 獣医師会 → ドクターズ・ファイルの順に入れて名称・住所を優先
        tel = _digits(r["tel"])
        key_n = (name_core(r["name"]), city_of(r["addr"]))
        g = (by_tel.get(tel) if tel else None) or by_name.get(key_n)
        if g is None:
            g = {"名称": r["name"], "所在地": r["addr"], "電話番号": r["tel"], "公式サイトURL": "",
                 "メールアドレス": "", "インスタURL": "", "問い合わせフォームURL": "", "_src": set()}
            groups.append(g)
        else:
            if not g["電話番号"] and r["tel"]:
                g["電話番号"] = r["tel"]
            if len(r["addr"]) > len(g["所在地"]) and r["src"] != "Googleマップ":
                g["所在地"] = r["addr"]
            if not g["所在地"]:
                g["所在地"] = r["addr"]
        web = (r.get("web") or "").strip()
        if web and not g["公式サイトURL"]:
            if "instagram.com" in web:
                g["インスタURL"] = g["インスタURL"] or web.split("?")[0].rstrip("/")
            elif not _is_skip(web):
                g["公式サイトURL"] = clean_url(web)
        g["_src"].add(r["src"])
        if tel:
            by_tel.setdefault(tel, g)
        by_name.setdefault(key_n, g)
    logger.info(f"Phase 3: 名寄せ後 {len(groups)} 院"
                f"（3ソース {sum(1 for g in groups if len(g['_src']) == 3)} /"
                f" 2ソース {sum(1 for g in groups if len(g['_src']) == 2)} /"
                f" 獣医師会のみ {sum(1 for g in groups if g['_src'] == {'獣医師会'})} /"
                f" DFのみ {sum(1 for g in groups if g['_src'] == {'ドクターズ・ファイル'})} /"
                f" Gマップのみ {sum(1 for g in groups if g['_src'] == {'Googleマップ'})}）")
    return groups


# ── Phase 4: 公式サイトから追加情報 ──────────────────────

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
# 「form」だけだと「information」（診療案内）に一致してしまうため除外する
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
            ms = [e for e in _EMAIL_RE.findall(soup.get_text(" "))
                  if not re.search(r"\.(png|jpe?g|gif|svg|webp)$|example|sentry|wixpress|@2x", e, re.I)]
            mail = ms[0] if ms else ""
        if mail and _EMAIL_RE.fullmatch(mail):
            result["メールアドレス"] = mail
    if not result.get("インスタURL"):
        for a in soup.find_all("a", href=True):
            href = a["href"]
            # 画像 CDN（cdninstagram.com）等を除き、アカウントのページだけを採用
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
            # 外部の予約・問い合わせフォーム（Googleフォーム等）は問い合わせフォームとして採用
            if not result.get("問い合わせフォームURL") and re.search(r"docs\.google\.com/forms|forms\.gle|formrun|form\.run|"
                                                                    r"tayori\.com", full):
                result["問い合わせフォームURL"] = full
            continue
        if (_CONTACT_HREF_RE.search(href) or _CONTACT_TEXT_RE.search(text)) and not re.search(r"recruit|saiyo", href, re.I):
            # トップページへ戻るだけのリンク（「お問い合わせ」がページ内アンカー等）は採用しない
            if not result.get("問い合わせフォームURL") and urlparse(full).path.strip("/") not in ("", "index.html", "index.php"):
                result["問い合わせフォームURL"] = full
            follow.append(full)
        elif re.search(r"access|about|clinic|info|概要|アクセス|病院案内|医院案内", href.lower() + text):
            follow.append(full)
    return list(dict.fromkeys(follow))[:3]


def enrich_site(url: str) -> dict:
    result: dict = {}
    final, html = _get(url)
    if not html:
        return result
    result["_final"] = final
    result["_html"] = html
    for sub in _parse_site(final, html, result):
        if result.get("メールアドレス") and result.get("インスタURL"):
            break
        f2, h2 = _get(sub)
        if h2:
            _parse_site(f2, h2, result)
    return result


def _title(html: str) -> str:
    m = re.search(r"<title[^>]*>(.*?)</title>", html, re.I | re.S)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""


def _verify(html: str, name: str, tel: str) -> bool:
    d = _digits(tel)
    if d and len(d) >= 10 and d in _digits(html):
        return True
    core = name_core(name)
    t = name_core(_title(html))
    return len(core) >= 3 and core in t and _digits(tel)[-4:] in _digits(html) if tel else (len(core) >= 3 and core in t)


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
        if _verify(html, name, tel):
            return final
    return ""


async def enrich_all(groups: list[dict]) -> None:
    sem = asyncio.Semaphore(4)
    cnt = {"n": 0, "found": 0}
    # 環境変数 SITE_REFRESH=1 のときは公式サイトのキャッシュを使わず取り直す
    cache: dict[str, dict] = {} if os.environ.get("SITE_REFRESH") == "1" else (_cache("site_cache.json") or {})

    async def _one(g: dict) -> None:
        async with sem:
            key = g["名称"] + "|" + g["電話番号"]
            if key in cache:
                c = cache[key]
            else:
                c = {}
                url = g["公式サイトURL"]
                if not url:
                    try:
                        url = await asyncio.wait_for(
                            asyncio.to_thread(search_official, g["名称"], g["所在地"], g["電話番号"]), timeout=60)
                    except asyncio.TimeoutError:
                        url = ""
                    await asyncio.sleep(random.uniform(1.0, 2.0))
                    if url:
                        c["公式サイトURL"] = clean_url(url)
                        cnt["found"] += 1
                if url:
                    info = await asyncio.to_thread(enrich_site, url)
                    info.pop("_html", None)
                    info.pop("_final", None)
                    c.update(info)
                cache[key] = c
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
    logger.info("和歌山県 動物病院 収集開始")
    logger.info("=" * 65)
    start = datetime.now()

    wk_recs = await asyncio.to_thread(fetch_wakaju)
    df_recs = await asyncio.to_thread(fetch_doctorsfile)
    gm_recs = await fetch_gmaps()
    groups = merge(wk_recs, df_recs, gm_recs)

    logger.info("Phase 4: 公式サイトからメール・インスタ・問い合わせフォームを取得")
    await enrich_all(groups)

    # 同一ドメインが複数院に付いた場合はポータル等の誤採用として除去（系列病院は同ドメインでも残す）
    dom: dict[str, list[dict]] = {}
    for g in groups:
        if g["公式サイトURL"]:
            dom.setdefault(urlparse(g["公式サイトURL"]).netloc, []).append(g)
    for d, gs in dom.items():
        cores = {name_core(g["名称"])[:3] for g in gs}
        if len(gs) > 2 and len(cores) > 1:
            logger.info(f"  ポータル判定で除去: {d}（{len(gs)} 院）")
            for g in gs:
                for col in ("公式サイトURL", "メールアドレス", "問い合わせフォームURL"):
                    g[col] = ""

    city_order = {c: i for i, c in enumerate(CITIES)}
    groups.sort(key=lambda g: (city_order.get(city_of(g["所在地"]), 99), g["所在地"]))
    df = pd.DataFrame([{c: g.get(c, "") for c in OUTPUT_COLS} for g in groups], columns=OUTPUT_COLS)
    df.to_excel(OUTPUT_FILE, index=False)

    by_city: dict[str, int] = {}
    for g in groups:
        by_city[city_of(g["所在地"]) or "不明"] = by_city.get(city_of(g["所在地"]) or "不明", 0) + 1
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
