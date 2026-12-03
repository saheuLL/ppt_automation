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


def find_candidates(name: str, files: list[Path]) -> list[Path]:
    """Exact stem match wins; otherwise fall back to substring match (case-insensitive)."""
    key = normalize(name)
    if not key:
        return []
    exact = [p for p in files if normalize(p.stem) == key]
    if exact:
        return exact
    return [p for p in files if key in normalize(p.stem)]


def match_all(names: list[str], folder: Path) -> list[Match]:
    files = list_ppts(folder)
    return [Match(n, find_candidates(n, files)) for n in names]
