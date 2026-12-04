#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
pdf_toolkit.py — PDF 병합 · 페이지 분할 · 정보 확인을 한 번에 처리합니다.

  merge    폴더 안의 PDF를 하나로 합칩니다. (파일마다 책갈피 추가)
  split    한 PDF를 페이지 범위별로 잘라 여러 파일로 만듭니다.
  info     PDF 페이지 수·용지 크기·암호 여부를 보여 줍니다.

명령 창에서:
  python -m automation.pdf_toolkit merge ./samples/docs --out ./outputs/합본.pdf --bookmarks
  python -m automation.pdf_toolkit split ./samples/docs/계약서_1.pdf --pages 1-2 --out-dir ./outputs/분할
  python -m automation.pdf_toolkit info ./samples/docs/계약서_1.pdf

필요한 라이브러리: pypdf
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from ._display import display_path, pad

MM_PER_PT = 25.4 / 72.0
PAPERS = {"A4": (210.0, 297.0), "A3": (297.0, 420.0), "Letter": (215.9, 279.4)}


def _reader(path: Path, password: str = ""):
    from pypdf import PdfReader

    reader = PdfReader(str(path))
    if reader.is_encrypted:
        if not password:
            raise SystemExit(f"[안내] 암호가 걸린 PDF입니다: {path.name}  (--password 암호 로 열 수 있습니다)")
        if not reader.decrypt(password):
            raise SystemExit(f"[오류] 암호가 맞지 않습니다: {path.name}")
    return reader


def paper_name(width_pt: float, height_pt: float) -> str:
    w, h = width_pt * MM_PER_PT, height_pt * MM_PER_PT
    for name, (pw, ph) in PAPERS.items():
        if abs(min(w, h) - min(pw, ph)) < 2 and abs(max(w, h) - max(pw, ph)) < 2:
            return name
    return f"{w:.0f}×{h:.0f}mm"


def parse_pages(spec: str, total: int) -> list[int]:
    """'1-3,5,8-' → [1,2,3,5,8,...] (1부터 시작, 끝 번호 포함)."""
    pages: list[int] = []
    for chunk in spec.replace(" ", "").split(","):
        if not chunk:
            continue
        if "-" in chunk:
            start, end = chunk.split("-", 1)
            first = int(start) if start else 1
            last = int(end) if end else total
            pages.extend(range(first, last + 1))
        else:
            pages.append(int(chunk))
    pages = [p for p in dict.fromkeys(pages) if 1 <= p <= total]
    if not pages:
        raise SystemExit(f"[오류] 페이지 범위가 비어 있습니다: {spec}  (이 PDF는 {total}쪽)")
    return pages


def merge(folder: Path, out: Path, *, bookmarks: bool = False, password: str = "") -> dict:
    from pypdf import PdfWriter

    files = sorted(p for p in folder.glob("*.pdf") if p.is_file()) if folder.is_dir() else [folder]
    if not files:
        raise SystemExit(f"[안내] {folder} 안에 PDF가 없습니다.")

    print("=" * 62)
    print(" PDF 병합")
    print("=" * 62)
    writer = PdfWriter()
    total = 0
    for path in files:
        reader = _reader(path, password)
        first_index = total + 1
        for page in reader.pages:
            writer.add_page(page)
            total += 1
        if bookmarks:
            writer.add_outline_item(path.stem, first_index - 1)
        print(f"  · {pad(path.name, 38)} {len(reader.pages):>3}쪽")
    writer.add_metadata({"/Producer": "office-automation-toolkit"})

    out.parent.mkdir(parents=True, exist_ok=True)
    with out.open("wb") as fh:
        writer.write(fh)
    writer.close()
    print(f"\n저장 위치 : {display_path(out)}")
    print(f"합친 파일 : {len(files)}개 · 총 {total}쪽")
    return {"path": out, "files": len(files), "pages": total}


def split(path: Path, out_dir: Path, pages_spec: str = "", *, every: int = 0,
          password: str = "") -> list[Path]:
    from pypdf import PdfWriter

    reader = _reader(path, password)
    total = len(reader.pages)
    print("=" * 62)
    print(" PDF 페이지 분할")
    print("=" * 62)
    print(f"원본 : {path.name}  ({total}쪽)")

    groups: list[tuple[str, list[int]]] = []
    if every > 0:                                   # N쪽씩 나누기
        for start in range(1, total + 1, every):
            end = min(start + every - 1, total)
            groups.append((f"{start}-{end}", list(range(start, end + 1))))
    elif pages_spec:                                # 쉼표로 구분한 범위마다 파일 하나
        for chunk in [c.strip() for c in pages_spec.split(",") if c.strip()]:
            groups.append((chunk, parse_pages(chunk, total)))
    else:                                           # 범위를 안 주면 1쪽씩
        groups = [(str(n), [n]) for n in range(1, total + 1)]

    out_dir.mkdir(parents=True, exist_ok=True)
    made: list[Path] = []
    for label, pages in groups:
        writer = PdfWriter()
        for number in pages:
            writer.add_page(reader.pages[number - 1])
        target = out_dir / f"{path.stem}_{label.replace('-', '~')}.pdf"
        with target.open("wb") as fh:
            writer.write(fh)
        writer.close()
        made.append(target)
        print(f"  · {pad(target.name, 38)} {len(pages):>3}쪽")
    print(f"\n저장 폴더 : {display_path(out_dir)}")
    print(f"만든 파일 : {len(made)}개")
    return made


def info(path: Path, password: str = "") -> dict:
    reader = _reader(path, password)
    total = len(reader.pages)
    first = reader.pages[0].mediabox
    width, height = float(first.width), float(first.height)
    result = {
        "name": path.name,
        "pages": total,
        "width_mm": round(width * MM_PER_PT, 1),
        "height_mm": round(height * MM_PER_PT, 1),
        "paper": paper_name(width, height),
        "encrypted": bool(reader.is_encrypted),
        "title": (reader.metadata or {}).get("/Title", ""),
    }
    print("=" * 62)
    print(" PDF 정보")
    print("=" * 62)
    print(f"파일   : {result['name']}")
    print(f"쪽 수  : {total}쪽")
    print(f"용지   : {result['paper']} ({result['width_mm']} × {result['height_mm']} mm)")
    if result["title"]:
        print(f"제목   : {result['title']}")
    return result


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="pdf_toolkit", description="PDF 병합·분할·정보 확인")
    sub = p.add_subparsers(dest="command", required=True)

    m = sub.add_parser("merge", help="폴더 안의 PDF를 하나로 합칩니다")
    m.add_argument("folder", help="PDF가 있는 폴더 또는 파일")
    m.add_argument("--out", default="합본.pdf")
    m.add_argument("--bookmarks", action="store_true", help="파일마다 책갈피 추가")
    m.add_argument("--password", default="")

    s = sub.add_parser("split", help="페이지 범위별로 자릅니다")
    s.add_argument("pdf")
    s.add_argument("--pages", default="", help="예: 1-3,5,8-  (비우면 전체)")
    s.add_argument("--every", type=int, default=0, help="N쪽씩 나누기")
    s.add_argument("--out-dir", default="분할")
    s.add_argument("--password", default="")

    i = sub.add_parser("info", help="쪽 수·용지 크기를 보여 줍니다")
    i.add_argument("pdf")
    i.add_argument("--password", default="")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    if args.command == "merge":
        merge(Path(args.folder).expanduser(), Path(args.out), bookmarks=args.bookmarks, password=args.password)
    elif args.command == "split":
        split(Path(args.pdf).expanduser(), Path(args.out_dir), args.pages,
              every=args.every, password=args.password)
    else:
        info(Path(args.pdf).expanduser(), args.password)
    return 0


if __name__ == "__main__":
    sys.exit(main())
