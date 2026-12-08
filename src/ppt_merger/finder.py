"""Pure-Python file lookup logic (no PowerPoint needed, CI-testable)."""
from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

PPT_EXTS = {".pptx", ".ppt"}


def normalize(s: str) -> str:
    """Compare-friendly form: NFC, lowercase, whitespace/underscore/hyphen removed."""
    s = unicodedata.normalize("NFC", s).casefold()
    return re.sub(r"[\s_\-]+", "", s)


def parse_names(text: str) -> list[str]:
    """Split pasted text into names: one per line, blanks removed, order kept."""
    return [ln.strip() for ln in text.splitlines() if ln.strip()]


@dataclass
class Match:
    name: str
    candidates: list[Path] = field(default_factory=list)


def list_ppts(folder: Path) -> list[Path]:
    """PPT files directly inside folder (no recursion in v0.1). Skips ~$ temp files."""
    return sorted(
        p for p in folder.iterdir()
        if p.is_file() and p.suffix.lower() in PPT_EXTS and not p.name.startswith("~$")
    )


_LEAD_NUM = re.compile(r"^\s*\d+\s*[.)\]:-]*\s*")
_TRAIL_KEY = re.compile(r"\s*[(\[]\s*[A-Ga-g][#b♯♭]?m?\s*[)\]]\s*$")


def clean_query(name: str) -> str:
    """Strip list decoration: leading numbering ("1. ") and trailing key marks ("(G)")."""
    s = _LEAD_NUM.sub("", name)
    s = _TRAIL_KEY.sub("", s)
    return s.strip()


def _search(key: str, files: list[Path]) -> list[Path]:
    if not key:
        return []
    exact = [p for p in files if normalize(p.stem) == key]
    if exact:
        return exact
    return [p for p in files if key in normalize(p.stem)]


def find_candidates(name: str, files: list[Path]) -> list[Path]:
    """Exact stem match wins, then substring match (case-insensitive).

    If the raw text finds nothing, retry with numbering / key marks removed
    ("1. 꽃들도(G)" -> "꽃들도").
    """
    found = _search(normalize(name), files)
    if found:
        return found
    cleaned = clean_query(name)
    if cleaned and cleaned != name.strip():
        return _search(normalize(cleaned), files)
    return []


def match_all(names: list[str], folder: Path) -> list[Match]:
    files = list_ppts(folder)
    return [Match(n, find_candidates(n, files)) for n in names]
