from ppt_merger.downloader import (
    is_hymn_query,
    load_hymns_csv,
    parse_attachments,
    parse_cwy_sitemap,
    parse_getwater_category_page,
    pick_attachment,
    sanitize_filename,
    search_entries,
)


def test_parse_cwy_sitemap():
    xml = """<?xml version="1.0" encoding="UTF-8"?>
    <urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
      <url><loc>https://cwy0675.tistory.com</loc></url>
      <url><loc>https://cwy0675.tistory.com/entry/%EA%BD%83%EB%93%A4%EB%8F%84-NWC-PPT-%EC%95%85%EB%B3%B4</loc></url>
    </urlset>"""
    items = parse_cwy_sitemap(xml)
    assert len(items) == 1
    assert items[0]["title"] == "꽃들도 NWC PPT 악보"


def test_parse_getwater_category_page():
    html = """
    <script type="application/ld+json">{"@context":"http://schema.org","@type":"BreadcrumbList",
    "itemListElement":[{"@type":"ListItem","position":0,"item":
    {"@id":"https://getwater.tistory.com/278","name":"[새찬송가_PPT] 370장 주안에 있는 나에게"}}]}</script>
    <a href="?page=1">1</a><a href="?page=72">72</a>
    """
    items, max_page = parse_getwater_category_page(html)
    assert max_page == 72
    assert items == [
        {
            "url": "https://getwater.tistory.com/278",
            "title": "[새찬송가_PPT] 370장 주안에 있는 나에게",
        }
    ]


def test_search_entries_hymn_first_and_cleans_query():
    hymns = [
        {"url": "https://getwater.tistory.com/278", "title": "[새찬송가_PPT] 370장 주안에 있는 나에게"},
    ]
    cwy = [
        {"url": "https://cwy0675.tistory.com/entry/a", "title": "주안에 있는 나에게 가사"},
        {"url": "https://cwy0675.tistory.com/entry/b", "title": "이곳에 생명샘 솟아나 꽃들도 NWC PPT 악보"},
    ]
    r1 = search_entries("주안에 있는 나에게", hymns, cwy)
    assert [c.source for c in r1] == ["찬송가", "PPT악보"]

    r2 = search_entries("1. 꽃들도(G)", hymns, cwy)
    assert len(r2) == 1
    assert r2[0].source == "PPT악보"


def test_parse_and_pick_wide_attachment():
    html = """
    <figure class="fileblock"><a href="https://ex/1">
      <div class="desc"><div class="filename"><span class="name">곡.nwc</span></div></div>
    </a></figure>
    <figure class="fileblock"><a href="https://ex/2">
      <div class="desc"><div class="filename"><span class="name">곡.PPT</span></div></div>
    </a></figure>
    <figure class="fileblock"><a href="https://ex/3">
      <div class="desc"><div class="filename"><span class="name">곡_Wide.PPT</span></div></div>
    </a></figure>
    """
    atts = parse_attachments(html)
    assert len(atts) == 3
    assert pick_attachment(atts, prefer_wide=True) == ("https://ex/3", "곡_Wide.PPT")
    assert pick_attachment(atts[:2], prefer_wide=True) == ("https://ex/2", "곡.PPT")
    assert pick_attachment(atts[:1], prefer_wide=True) is None


def test_sanitize_filename():
    assert sanitize_filename('a:b/c*d?.pptx') == "a_b_c_d_.pptx"


def test_hymns_csv_branching():
    rows = load_hymns_csv()
    assert len(rows) == 645
    assert is_hymn_query("주안에 있는 나에게", rows) is True
    assert is_hymn_query("1. 주안에 있는 나에게(G)", rows) is True
    assert is_hymn_query("370장", rows) is True
    assert is_hymn_query("찬송가 370", rows) is True
    assert is_hymn_query("꽃들도", rows) is False
    assert is_hymn_query("1. 꽃들도(G)", rows) is False


def test_search_entries_by_hymn_number():
    hymns = [
        {"url": "https://getwater.tistory.com/278", "title": "[새찬송가_PPT] 370장 주안에 있는 나에게"},
        {"url": "https://getwater.tistory.com/650", "title": "[새찬송가_PPT] 1장 만복의 근원 하나님"},
    ]
    res = search_entries("370장", hymns, [])
    assert [c.url for c in res] == ["https://getwater.tistory.com/278"]


def test_parse_legacy_tistory_attachments():
    html = """
    <a href="https://t1.daumcdn.net/cfile/tistory/AAA"><img src="unknown.gif"/>어두워진 세상 길.nwc</a>
    <a href="https://t1.daumcdn.net/cfile/tistory/BBB"><img src="ppt.gif"/>어두워진 세상 길.PPT</a>
    <a href="https://t1.daumcdn.net/cfile/tistory/CCC"><img src="ppt.gif"/>어두워진 세상 길_Wide.PPT</a>
    """
    atts = parse_attachments(html)
    assert len(atts) == 3
    assert pick_attachment(atts, prefer_wide=True) == (
        "https://t1.daumcdn.net/cfile/tistory/CCC",
        "어두워진 세상 길_Wide.PPT",
    )


def test_search_web_falls_back_to_cwy_category_cache(tmp_path):
    import json
    from ppt_merger.downloader import _MEM_CACHE, search_web

    _MEM_CACHE.clear()
    # Sitemap cache has only newer songs, missing "오소서 진리의 성령님"
    (tmp_path / "cwy0675.json").write_text(
        json.dumps([{"url": "https://cwy0675.tistory.com/entry/other", "title": "다른곡 PPT"}]),
        encoding="utf-8",
    )
    # Full category cache has the older song
    (tmp_path / "cwy0675_all.json").write_text(
        json.dumps(
            [
                {
                    "url": "https://cwy0675.tistory.com/1393",
                    "title": "오소서 진리의 성령님 이 땅 흔들며 임하소서 (부흥 2000) NWC PPT 악보 가사",
                }
            ]
        ),
        encoding="utf-8",
    )
    hits = search_web("오소서 진리의 성령님", cache_dir=tmp_path, log=lambda _m: None)
    assert len(hits) == 1
    assert hits[0].url == "https://cwy0675.tistory.com/1393"
