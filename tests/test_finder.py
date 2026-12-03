from pathlib import Path

from ppt_merger.finder import find_candidates, match_all, parse_names


def test_parse_names_strips_blanks_keeps_order():
    assert parse_names("aaa\n\n  bbb \nccc\n") == ["aaa", "bbb", "ccc"]


def test_exact_match_beats_substring(tmp_path: Path):
    for n in ["aaa.pptx", "aaa_v2.pptx"]:
        (tmp_path / n).touch()
    res = match_all(["aaa"], tmp_path)[0]
    assert [p.name for p in res.candidates] == ["aaa.pptx"]


def test_multiple_and_missing(tmp_path: Path):
    for n in ["bbb_v1.pptx", "bbb_v2.pptx", "~$bbb_v3.pptx"]:
        (tmp_path / n).touch()
    r = match_all(["bbb", "zzz"], tmp_path)
    assert len(r[0].candidates) == 2  # temp file excluded
    assert r[1].candidates == []


def test_ignores_spaces_and_separators():
    files = [Path("주 님 의 사랑.pptx"), Path("a_b-c.pptx")]
    assert find_candidates("주님의사랑", files) == [files[0]]
    assert find_candidates("a b c", files) == [files[1]]


def test_case_insensitive():
    assert find_candidates("AAA", [Path("aaa.pptx")]) == [Path("aaa.pptx")]
