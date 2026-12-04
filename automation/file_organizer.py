#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
file_organizer.py — 폴더 안 파일 이름을 한 번에 바꾸고, 확장자별로 정리합니다.

  · 기본은 "미리보기"입니다. --apply 를 붙여야 실제로 바뀝니다.
  · 실행할 때마다 기록 파일(_rename_log_….json)을 남겨 --undo 로 되돌릴 수 있습니다.
  · 같은 이름이 이미 있으면 덮어쓰지 않고 번호를 붙입니다.

명령 창에서:
  python -m automation.file_organizer ./samples/files --prefix 2026_ --apply
  python -m automation.file_organizer ./samples/files --replace "IMG:사진" --apply
  python -m automation.file_organizer ./samples/files --organize ext --apply
  python -m automation.file_organizer ./samples/files --undo outputs/_rename_log_….json

필요한 라이브러리: 없음 (파이썬 기본 기능만 사용)
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import shutil
import sys
from pathlib import Path

from ._display import display_path, human

LOG_PREFIX = "_rename_log_"
CATEGORY = {
    "이미지": {".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".heic"},
    "문서": {".pdf", ".doc", ".docx", ".hwp", ".hwpx", ".txt", ".md"},
    "표": {".xlsx", ".xls", ".csv"},
    "발표": {".ppt", ".pptx"},
    "압축": {".zip", ".7z", ".rar"},
    "오디오": {".mp3", ".wav", ".m4a"},
    "영상": {".mp4", ".mov", ".mkv"},
}


def safe_name(name: str) -> str:
    """윈도우·맥에서 문제가 되는 문자를 바꿉니다."""
    for bad in '<>:"/\\|?*':
        name = name.replace(bad, "_")
    return re.sub(r"\s+", " ", name).strip().strip(".")


def free_target(folder: Path, name: str, taken: set[str]) -> str:
    stem, suffix = Path(name).stem, Path(name).suffix
    candidate, i = name, 2
    while candidate.lower() in taken or (folder / candidate).exists():
        candidate = f"{stem}_{i}{suffix}"
        i += 1
    taken.add(candidate.lower())
    return candidate


def plan_files(folder: Path, args) -> list[tuple[Path, Path]]:
    """(원본, 바뀔 이름) 목록을 만듭니다."""
    if not folder.is_dir():
        raise SystemExit(f"[오류] 폴더를 찾을 수 없습니다: {folder}")

    files = [p for p in sorted(folder.iterdir()) if p.is_file() and not p.name.startswith(LOG_PREFIX)]
    if args.pattern != "*":
        files = [p for p in files if p.match(args.pattern)]

    plan: list[tuple[Path, Path]] = []
    if args.organize:
        for p in files:
            if args.organize == "ext":
                group = (p.suffix.lower().lstrip(".") or "기타")
            else:                                     # date
                group = dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m")
            plan.append((p, folder / group / p.name))
        return plan

    taken = set()
    for index, p in enumerate(files, start=1):
        stem, suffix = p.stem, p.suffix
        if args.replace:
            for pair in args.replace.split(","):
                if ":" in pair:
                    old, new = pair.split(":", 1)
                    stem = stem.replace(old, new)
        if args.number:
            stem = f"{index:0{args.pad}d}"
            if args.keep_name:
                stem = f"{stem}_{p.stem}"
        if args.date:
            stamp = dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y%m%d")
            stem = f"{stamp}_{stem}"
        stem = safe_name(f"{args.prefix or ''}{stem}{args.suffix or ''}") or "이름없음"
        plan.append((p, p.with_name(free_target(folder, f"{stem}{suffix}", taken))))
    return plan


def apply_plan(plan: list[tuple[Path, Path]], root: Path, apply: bool, log_path: Path) -> int:
    changed = 0
    log: list[dict] = []
    for src, dst in plan:
        if src == dst:
            print(f"  = {src.name}")
            continue
        try:
            shown = dst.relative_to(root)
        except ValueError:
            shown = dst
        print(f"  {'→' if apply else '(미리보기)'} {src.name}")
        print(f"      → {shown}")
        if apply:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(src), str(dst))
            log.append({"from": str(src), "to": str(dst)})
            changed += 1
    if apply and log:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        log_path.write_text(json.dumps(log, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n기록 저장 : {display_path(log_path)}  (--undo {log_path.name} 로 되돌리기)")
    return changed


def undo(log_path: Path) -> int:
    entries = json.loads(log_path.read_text(encoding="utf-8"))
    restored = 0
    for entry in reversed(entries):
        src, dst = Path(entry["from"]), Path(entry["to"])
        if not dst.exists():
            print(f"  [건너뜀] {dst.name} 이(가) 없습니다.")
            continue
        if src.exists():
            print(f"  [건너뜀] {src.name} 이(가) 이미 있습니다.")
            continue
        src.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(dst), str(src))
        print(f"  ← {dst.name} → {src.name}")
        restored += 1
    print(f"\n되돌린 파일 : {restored}개")
    return restored


def main(argv=None) -> int:
    p = argparse.ArgumentParser(prog="file_organizer", description="파일 이름 일괄 변경·폴더 정리")
    p.add_argument("folder")
    p.add_argument("--prefix", default="", help="이름 앞에 붙일 글자")
    p.add_argument("--suffix", default="", help="이름 뒤에 붙일 글자")
    p.add_argument("--replace", default="", help='글자 바꾸기  예) "IMG:사진"')
    p.add_argument("--number", action="store_true", help="일련번호로 바꾸기")
    p.add_argument("--keep-name", action="store_true", help="일련번호 뒤에 원래 이름 유지")
    p.add_argument("--pad", type=int, default=2, help="일련번호 자리수 (기본 2)")
    p.add_argument("--date", action="store_true", help="파일 날짜를 이름 앞에 붙이기")
    p.add_argument("--pattern", default="*", help='대상 파일  예) "*.jpg"')
    p.add_argument("--organize", choices=["ext", "date"], help="확장자별 / 날짜별 폴더로 정리")
    p.add_argument("--copy", action="store_true", help="정리할 때 이동 대신 복사")
    p.add_argument("--apply", action="store_true", help="실제로 실행 (없으면 미리보기)")
    p.add_argument("--undo", metavar="LOG", help="기록 파일로 되돌리기")
    args = p.parse_args(argv)

    folder = Path(args.folder).expanduser()
    if args.undo:
        return 0 if undo(Path(args.undo)) >= 0 else 1

    plan = plan_files(folder, args)
    print("=" * 62)
    print(f" 파일 정리 — {'실행' if args.apply else '미리보기 (실행하려면 --apply)'}")
    print("=" * 62)
    print(f"대상 폴더 : {display_path(folder)}")
    print(f"대상 파일 : {len(plan)}개\n")

    log_path = Path("outputs") / f"{LOG_PREFIX}{dt.datetime.now():%Y%m%d_%H%M%S}.json"
    if args.organize and args.copy:
        moved = 0
        for src, dst in plan:
            dst.parent.mkdir(parents=True, exist_ok=True)
            print(f"  → {dst.relative_to(folder)}")
            shutil.copy2(src, dst)
            moved += 1
        print(f"\n복사한 파일 : {moved}개")
        return 0

    changed = apply_plan(plan, folder, args.apply, log_path)
    print("\n" + "=" * 62)
    print(f" {'완료' if args.apply else '미리보기 끝'}")
    print("=" * 62)
    print(f"{'바꾼 파일' if args.apply else '바뀔 파일'} : {human(changed)}개")
    if not args.apply:
        print("실제로 바꾸려면 같은 명령에 --apply 를 붙이세요.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
