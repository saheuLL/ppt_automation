"""Search and download missing PPTs from Tistory blogs (standard library only)."""
from __future__ import annotations

import csv
import html as html_lib
import json
import re
import time
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from .finder import PPT_EXTS, clean_query, normalize

CACHE_DIR = Path.home() / ".ppt_merger_cache"
HYMNS_CSV = Path(__file__).resolve().parent / "public" / "hymns.csv"
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) ppt-merger/0.1"

CWY_SITEMAP = "https://cwy0675.tistory.com/sitemap.xml"
CWY_TTL_SEC = 7 * 24 * 3600  # 1주일 캐시
CWY_PPT_CAT = "https://cwy0675.tistory.com/category/PPT%EC%95%85%EB%B3%B4"
CWY_CAT_TTL_SEC = 30 * 24 * 3600  # 한 달 캐시
MAX_CWY_PAGES = 350  # 비정상 HTML로 인한 과도한 페이지 요청 방지

GETWATER_HYMN_CAT = (
    "https://getwater.tistory.com/category/"
    "%EC%83%88%EC%B0%AC%EC%86%A1%EA%B0%80PPT_%EB%B0%B0%EA%B2%BD%20O"
)
GETWATER_TTL_SEC = 30 * 24 * 3600  # 한 달 캐시
MAX_HYMN_PAGES = 100  # 비정상 HTML로 인한 과도한 페이지 요청 방지

_MEM_CACHE: dict[Path, list[dict[str, str]]] = {}

_HYMN_NUM_RE = re.compile(r"(?:새?찬송가\s*)?(\d{1,3})\s*장?")

_FILEBLOCK_RE = re.compile(r"<figure[^>]*fileblock[^>]*>(.*?)</figure>", re.S | re.I)
_HREF_RE = re.compile(r'<a[^>]+href="([^"]+)"', re.I)
_NAME_RE = re.compile(r'<span[^>]*class="name"[^>]*>(.*?)</span>', re.S | re.I)
_LEGACY_LINK_RE = re.compile(
    r'<a[^>]+href=["\']([^"\']*(?:cfile/tistory|kakaocdn\.net/dna|/attachment/)[^"\']*)["\'][^>]*>(.*?)</a>',
    re.S | re.I,
)
_TAG_RE = re.compile(r"<[^>]+>")
_JSONLD_RE = re.compile(r'application/ld\+json[^>]*>(.*?)</script>', re.S | re.I)
_PAGE_NUM_RE = re.compile(r"page=(\d+)")
_BAD_CHARS_RE = re.compile(r'[<>:"/\\|?*]+')


@dataclass(frozen=True)
class WebCandidate:
    source: str  # "찬송가" | "PPT악보"
    title: str
    url: str

    @property
    def label(self) -> str:
        return f"[{self.source}] {self.title}"


def _fetch_bytes(url: str, timeout: int = 20) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def _fetch_text(url: str, timeout: int = 20) -> str:
    return _fetch_bytes(url, timeout=timeout).decode("utf-8", errors="ignore")


def _load_cache(path: Path, ttl_sec: int) -> list[dict[str, str]] | None:
    try:
        if not path.is_file():
            return None
        if time.time() - path.stat().st_mtime > ttl_sec:
            return None
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, list) and data:
            return data
    except Exception:
        return None
    return None


def _save_cache(path: Path, items: list[dict[str, str]]) -> None:
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(items, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def parse_cwy_sitemap(xml_text: str) -> list[dict[str, str]]:
    """Extract (/entry/<slug>, decoded title) records from cwy0675 sitemap XML."""
    root = ET.fromstring(xml_text)
    items: list[dict[str, str]] = []
    seen: set[str] = set()
    for elem in root.iter():
        if not elem.tag.endswith("loc") or not elem.text:
            continue
        url = elem.text.strip()
        if "/entry/" not in url or url in seen:
            continue
        seen.add(url)
        slug = url.split("/entry/", 1)[1]
        title = urllib.parse.unquote(slug).replace("-", " ").strip()
        if title:
            items.append({"url": url, "title": title})
    return items


def parse_getwater_category_page(page_html: str) -> tuple[list[dict[str, str]], int]:
    """Return (items on this page, max page number seen)."""
    items: list[dict[str, str]] = []
    for raw in _JSONLD_RE.findall(page_html):
        if "BreadcrumbList" not in raw:
            continue
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            continue
        for el in data.get("itemListElement", []):
            item = el.get("item") if isinstance(el, dict) else None
            if not isinstance(item, dict):
                continue
            url = item.get("@id", "").strip()
            name = html_lib.unescape(item.get("name", "")).strip()
            if url and name:
                items.append({"url": url, "title": name})
    pages = [int(n) for n in _PAGE_NUM_RE.findall(page_html)]
    return items, max(pages, default=1)


def get_cwy_index(log=print, cache_dir: Path = CACHE_DIR) -> list[dict[str, str]]:
    cache = cache_dir / "cwy0675.json"
    if cache in _MEM_CACHE:
        return _MEM_CACHE[cache]
    cached = _load_cache(cache, CWY_TTL_SEC)
    if cached is not None:
        _MEM_CACHE[cache] = cached
        return cached
    log("PPT악보(cwy0675) 목록을 불러오는 중...")
    xml_text = _fetch_text(CWY_SITEMAP, timeout=30)
    items = parse_cwy_sitemap(xml_text)
    _MEM_CACHE[cache] = items
    _save_cache(cache, items)
    log(f"PPT악보 목록 캐시 완료 ({len(items)}건)")
    return items


def _fetch_category_index(
    cat_url: str,
    cache_path: Path,
    ttl_sec: int,
    max_pages_cap: int,
    label: str,
    log=print,
) -> list[dict[str, str]]:
    if cache_path in _MEM_CACHE:
        return _MEM_CACHE[cache_path]
    cached = _load_cache(cache_path, ttl_sec)
    if cached is not None:
        _MEM_CACHE[cache_path] = cached
        return cached
    log(f"{label} 목록을 불러오는 중... (최초 1회만 소요)")
    first_html = _fetch_text(cat_url, timeout=20)
    first_items, max_page = parse_getwater_category_page(first_html)
    max_page = min(max_page, max_pages_cap)

    all_items: list[dict[str, str]] = list(first_items)
    if max_page > 1:
        urls = [f"{cat_url}?page={p}" for p in range(2, max_page + 1)]
        with ThreadPoolExecutor(max_workers=6) as ex:
            for page_html in ex.map(_fetch_text, urls):
                page_items, _ = parse_getwater_category_page(page_html)
                all_items.extend(page_items)

    dedup: dict[str, dict[str, str]] = {}
    for it in all_items:
        dedup.setdefault(it["url"], it)
    result = list(dedup.values())
    _MEM_CACHE[cache_path] = result
    _save_cache(cache_path, result)
    log(f"{label} 목록 캐시 완료 ({len(result)}건)")
    return result


def get_cwy_category_index(log=print, cache_dir: Path = CACHE_DIR) -> list[dict[str, str]]:
    """Full PPT악보 category index (includes older posts beyond sitemap's 6,000-URL cap)."""
    return _fetch_category_index(
        CWY_PPT_CAT,
        cache_dir / "cwy0675_all.json",
        CWY_CAT_TTL_SEC,
        MAX_CWY_PAGES,
        "PPT악보 전체(오래된 곡 포함)",
        log=log,
    )


def get_hymn_index(log=print, cache_dir: Path = CACHE_DIR) -> list[dict[str, str]]:
    return _fetch_category_index(
        GETWATER_HYMN_CAT,
        cache_dir / "getwater_hymns.json",
        GETWATER_TTL_SEC,
        MAX_HYMN_PAGES,
        "새찬송가(배경 O)",
        log=log,
    )


@lru_cache(maxsize=4)
def load_hymns_csv(path: Path = HYMNS_CSV) -> tuple[tuple[str, str], ...]:
    """Load (number, title) pairs from bundled public/hymns.csv."""
    if not path.is_file():
        return ()
    rows: list[tuple[str, str]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        for row in reader:
            if len(row) < 2:
                continue
            num, title = row[0].strip(), row[1].strip()
            if not num.isdigit() or not title:
                continue
            rows.append((num, title))
    return tuple(rows)


def is_hymn_query(query: str, hymns_csv: tuple[tuple[str, str], ...] | None = None) -> bool:
    """Return True if query matches a hymn title or '새찬송가 N장' in hymns.csv."""
    rows = load_hymns_csv() if hymns_csv is None else hymns_csv
    if not rows:
        return False

    raw = query.strip()
    m = _HYMN_NUM_RE.fullmatch(raw)
    if m and any(num == m.group(1) for num, _ in rows):
        return True

    cleaned = clean_query(raw) or raw
    key = normalize(cleaned)
    if not key:
        return False
    return any(key == normalize(title) or key in normalize(title) for _, title in rows)


def search_entries(
    query: str,
    hymns: list[dict[str, str]],
    cwy: list[dict[str, str]],
    limit: int = 30,
) -> list[WebCandidate]:
    """Pure search over cached hymn + cwy indexes (no network, CI-testable)."""
    raw = query.strip()
    num_m = _HYMN_NUM_RE.fullmatch(raw)
    if num_m:
        hymn_key = normalize(f"{num_m.group(1)}장")
        hymn_hits = [
            WebCandidate("찬송가", it["title"], it["url"])
            for it in hymns
            if hymn_key in normalize(it["title"])
        ]
        if hymn_hits:
            return hymn_hits[:limit]

    cleaned = clean_query(raw) or raw
    key = normalize(cleaned)
    if not key:
        return []

    hymn_hits = [
        WebCandidate("찬송가", it["title"], it["url"])
        for it in hymns
        if key in normalize(it["title"])
    ]
    cwy_hits = [
        WebCandidate("PPT악보", it["title"], it["url"])
        for it in cwy
        if key in normalize(it["title"])
    ]
    # Prefer PPT-tagged posts and shorter/closer titles within cwy0675
    cwy_hits.sort(key=lambda c: (0 if "ppt" in c.title.casefold() else 1, len(c.title)))
    return (hymn_hits + cwy_hits)[:limit]


def search_web(
    query: str,
    *,
    log=print,
    cache_dir: Path = CACHE_DIR,
    hymns_csv_path: Path = HYMNS_CSV,
    limit: int = 30,
) -> list[WebCandidate]:
    """Branch by hymns.csv: hymns -> getwater (배경O), otherwise -> cwy0675 (PPT악보)."""
    hymn_rows = load_hymns_csv(hymns_csv_path)
    want_hymn = is_hymn_query(query, hymn_rows)

    if want_hymn:
        try:
            hymns = get_hymn_index(log=log, cache_dir=cache_dir)
            hits = search_entries(query, hymns, [], limit=limit)
            if hits:
                return hits
        except Exception as e:
            log(f"[경고] 찬송가 목록 불러오기 실패: {e}")

    try:
        cwy = get_cwy_index(log=log, cache_dir=cache_dir)
        hits = search_entries(query, [], cwy, limit=limit)
        if hits:
            return hits
    except Exception as e:
        log(f"[경고] PPT악보 목록 불러오기 실패: {e}")

    # 2단계 폴백: sitemap(최신 6,000건)에 없는 오래된 곡은 전체 카테고리에서 검색
    try:
        cwy_all = get_cwy_category_index(log=log, cache_dir=cache_dir)
        return search_entries(query, [], cwy_all, limit=limit)
    except Exception as e:
        log(f"[경고] PPT악보 전체 목록 불러오기 실패: {e}")
        return []


def parse_attachments(page_html: str) -> list[tuple[str, str]]:
    """Extract (download_url, filename) pairs from both new and legacy Tistory posts."""
    results: list[tuple[str, str]] = []
    seen_urls: set[str] = set()

    # 1) New Tistory editor: <figure class="fileblock">
    for block in _FILEBLOCK_RE.findall(page_html):
        href_m = _HREF_RE.search(block)
        name_m = _NAME_RE.search(block)
        if not href_m or not name_m:
            continue
        url = html_lib.unescape(href_m.group(1)).strip()
        filename = html_lib.unescape(name_m.group(1)).strip()
        if url and filename and url not in seen_urls:
            seen_urls.add(url)
            results.append((url, filename))

    # 2) Legacy Tistory editor: <a href="...cfile/tistory/..."><img .../>filename.PPT</a>
    for raw_url, inner_html in _LEGACY_LINK_RE.findall(page_html):
        url = html_lib.unescape(raw_url).strip()
        filename = html_lib.unescape(_TAG_RE.sub("", inner_html)).strip()
        if url and filename and url not in seen_urls:
            seen_urls.add(url)
            results.append((url, filename))

    return results


def pick_attachment(
    attachments: list[tuple[str, str]], *, prefer_wide: bool = True
) -> tuple[str, str] | None:
    """Choose a PPT/PPTX attachment, preferring 'wide' versions when available."""
    ppts = [(u, fn) for u, fn in attachments if Path(fn).suffix.lower() in PPT_EXTS]
    if not ppts:
        return None
    if prefer_wide:
        for u, fn in ppts:
            if "wide" in fn.casefold():
                return (u, fn)
    return ppts[0]


def sanitize_filename(name: str) -> str:
    return _BAD_CHARS_RE.sub("_", name).strip()


def download_candidate(
    candidate: WebCandidate,
    dest_dir: Path,
    *,
    prefer_wide: bool = True,
    log=print,
) -> Path | None:
    """Fetch the post, pick the best PPT attachment (wide first), and save into dest_dir."""
    log(f"게시글 확인 중: {candidate.label}")
    page_html = _fetch_text(candidate.url, timeout=20)
    picked = pick_attachment(parse_attachments(page_html), prefer_wide=prefer_wide)
    if not picked:
        log(f"[실패] PPT 첨부파일이 없습니다: {candidate.title}")
        return None

    dl_url, filename = picked
    safe_name = sanitize_filename(filename)
    dest = dest_dir / safe_name
    if dest.is_file():
        log(f"[이미 있음] {dest.name}")
        return dest

    log(f"다운로드 중: {safe_name}")
    data = _fetch_bytes(dl_url, timeout=60)
    part = dest.with_name(dest.name + ".part")
    part.write_bytes(data)
    part.replace(dest)
    log(f"다운로드 완료: {dest.name}")
    return dest
