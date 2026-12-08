"""CLI: paste a name list -> resolve files (ask on ambiguity) -> merge."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .downloader import WebCandidate, download_candidate, search_web
from .finder import Match, match_all, parse_names


def read_pasted_text() -> str:
    print("파일명을 한 줄에 하나씩 붙여넣고, 빈 줄을 한 번 더 입력하면 끝납니다:")
    lines: list[str] = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if not line.strip() and lines:
            break
        lines.append(line)
    return "\n".join(lines)


def choose(match: Match) -> Path | None:
    print(f"\n'{match.name}' 후보가 {len(match.candidates)}개입니다:")
    for i, p in enumerate(match.candidates, 1):
        print(f"  {i}. {p.name}")
    while True:
        ans = input("번호 선택 (s=건너뛰기, q=중단): ").strip().lower()
        if ans == "q":
            sys.exit("중단했습니다.")
        if ans == "s":
            return None
        if ans.isdigit() and 1 <= int(ans) <= len(match.candidates):
            return match.candidates[int(ans) - 1]


def choose_web(name: str, candidates: list[WebCandidate]) -> WebCandidate | None:
    print(f"\n'{name}' 온라인 후보가 {len(candidates)}개입니다:")
    for i, c in enumerate(candidates, 1):
        print(f"  {i}. {c.label}")
    while True:
        ans = input("번호 선택 (s=건너뛰기, q=중단): ").strip().lower()
        if ans == "q":
            sys.exit("중단했습니다.")
        if ans == "s":
            return None
        if ans.isdigit() and 1 <= int(ans) <= len(candidates):
            return candidates[int(ans) - 1]


def main() -> None:
    ap = argparse.ArgumentParser(description="PPT list merger")
    ap.add_argument("--folder", required=True, type=Path, help="PPT가 있는 폴더")
    ap.add_argument("--base", required=True, type=Path, help="베이스 PPT (1번 슬라이드만 유지)")
    ap.add_argument("--out", type=Path, help="결과 PPT (생략하면 베이스에 직접 추가, 이름 유지)")
    ap.add_argument("--list", type=Path, help="이름 리스트 txt 파일 (생략하면 붙여넣기 입력)")
    ap.add_argument("--no-web", action="store_true", help="없는 파일 온라인 검색/다운로드 비활성화")
    args = ap.parse_args()

    if args.list:
        text = args.list.read_text(encoding="utf-8-sig")
    else:
        text = read_pasted_text()
    names = parse_names(text)
    if not names:
        sys.exit("입력된 이름이 없습니다.")

    resolved: list[Path] = []
    missing: list[str] = []
    for m in match_all(names, args.folder):
        if not m.candidates:
            print(f"[없음] '{m.name}' 에 해당하는 PPT를 찾지 못했습니다.")
            if not args.no_web:
                cands = search_web(m.name)
                if cands:
                    picked_web = choose_web(m.name, cands)
                    if picked_web:
                        dl = download_candidate(picked_web, args.folder, prefer_wide=True)
                        if dl:
                            resolved.append(dl)
                            continue
            missing.append(m.name)
        elif len(m.candidates) == 1:
            print(f"[확인] {m.name} -> {m.candidates[0].name}")
            resolved.append(m.candidates[0])
        else:
            picked = choose(m)
            if picked:
                resolved.append(picked)
            else:
                missing.append(m.name)

    if missing:
        print(f"\n찾지 못했거나 건너뛴 항목: {', '.join(missing)}")
    if not resolved:
        sys.exit("합칠 파일이 없습니다.")
    if input(f"\n{len(resolved)}개 파일을 합칠까요? (y/n): ").strip().lower() != "y":
        sys.exit("취소했습니다.")

    from .merger import merge

    merge(args.base, resolved, args.out)
    print(f"완료: {args.out or args.base}")


if __name__ == "__main__":
    main()
