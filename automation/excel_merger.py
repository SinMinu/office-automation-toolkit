#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
excel_merger.py — 폴더 안의 엑셀(.xlsx) 파일 여러 개를 하나로 취합합니다.

  · 파일마다 열 이름(헤더) 순서가 달라도 이름을 기준으로 맞춰 줍니다.
  · 한 시트에 이어 붙이기 / 파일마다 시트로 나누기 두 가지 방식
  · 중복 행 제거, 원본 파일명 열 추가, 특정 열 기준 정렬
  · 머리글이 1번째 줄이 아닌 파일(위에 제목 줄이 있는 양식)도 처리

명령 창에서:
  python -m automation.excel_merger ./samples/sales --out ./outputs/취합결과.xlsx

필요한 라이브러리: openpyxl
"""
from __future__ import annotations

import argparse
import datetime as dt
import fnmatch
import sys
from pathlib import Path

from ._display import display_path, human, pad

EXCEL_EXT = {".xlsx", ".xlsm"}
DEFAULT_OUT = "취합결과"


# --------------------------------------------------------------------------- #
# 도우미
# --------------------------------------------------------------------------- #
def unique_path(path: Path) -> Path:
    """같은 이름의 파일이 있으면 _2, _3 … 을 붙여 덮어쓰지 않습니다."""
    if not path.exists():
        return path
    i = 2
    while True:
        cand = path.with_name(f"{path.stem}_{i}{path.suffix}")
        if not cand.exists():
            return cand
        i += 1


def cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d") if value.time() == dt.time() else value.strftime("%Y-%m-%d %H:%M")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    return str(value).strip()


# --------------------------------------------------------------------------- #
# 읽기
# --------------------------------------------------------------------------- #
def find_workbooks(folder: Path, recursive: bool, pattern: str, exclude: Path | None) -> list[Path]:
    if folder.is_file():
        return [folder]
    if not folder.is_dir():
        raise SystemExit(f"[오류] 폴더를 찾을 수 없습니다: {folder}")

    globber = folder.rglob if recursive else folder.glob
    pat = (pattern or "*.xlsx").lower()
    files: list[Path] = []
    for p in sorted(globber("*")):
        if not p.is_file() or p.suffix.lower() not in EXCEL_EXT:
            continue
        if not fnmatch.fnmatch(p.name.lower(), pat):
            continue
        if p.name.startswith("~$"):          # 엑셀이 열어 둔 임시 파일
            continue
        if exclude is not None and p.resolve() == exclude.resolve():
            continue
        files.append(p)
    return files


def _pick_sheet(wb, sheet: str):
    """--sheet 값('이름' 또는 1부터 시작하는 번호)에 맞는 시트를 돌려줍니다."""
    if not sheet or sheet == "first":
        return wb.worksheets[0]
    if sheet.isdigit() and 1 <= int(sheet) <= len(wb.worksheets):
        return wb.worksheets[int(sheet) - 1]
    for name in wb.sheetnames:
        if name.lower() == sheet.lower():
            return wb[name]
    print(f"[경고] '{sheet}' 시트가 없어 첫 시트를 사용합니다.")
    return wb.worksheets[0]


def detect_header_row(rows: list[tuple], limit: int = 5) -> int:
    """위쪽 제목 줄을 건너뛰고 실제 머리글 줄(1부터)을 찾습니다."""
    for idx in range(min(limit, len(rows))):
        filled = [v for v in rows[idx] if cell_text(v)]
        if len(filled) >= 2:
            return idx + 1
    return 1


def read_table(ws, header_row: int = 0) -> tuple[list[str], list[list]]:
    """워크시트 → (헤더 목록, 데이터 행 목록). 빈 행·반복 머리글 줄은 건너뜁니다.

    header_row 가 0 이면 위쪽 5줄에서 머리글 줄을 스스로 찾습니다.
    """
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []
    if header_row <= 0:
        header_row = detect_header_row(rows)
    if header_row > len(rows):
        return [], []

    headers: list[str] = []
    seen: dict[str, int] = {}
    for i, h in enumerate(rows[header_row - 1]):
        name = cell_text(h) or f"(빈 열 {i + 1})"
        if name in seen:
            seen[name] += 1
            name = f"{name}({seen[name]})"
        else:
            seen[name] = 1
        headers.append(name)

    data: list[list] = []
    for row in rows[header_row:]:
        values = list(row)[: len(headers)] + [None] * max(0, len(headers) - len(row))
        if all(cell_text(v) == "" for v in values):
            continue
        if [cell_text(v) for v in values] == headers:   # 이어 붙인 자료의 반복 머리글
            continue
        data.append(values)
    return headers, data


# --------------------------------------------------------------------------- #
# 쓰기
# --------------------------------------------------------------------------- #
def write_sheet(ws, headers: list[str], rows: list[list]) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    header_fill = PatternFill("solid", fgColor="1F3864")
    thin = Side(style="thin", color="D9D9D9")

    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF", size=11)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=thin)
    ws.row_dimensions[1].height = 26

    for row in rows:
        ws.append(row)

    for i, name in enumerate(headers, start=1):
        width = len(name) + 4
        for r in range(2, min(len(rows), 400) + 2):
            text = cell_text(ws.cell(row=r, column=i).value)
            width = max(width, sum(2 if ord(ch) > 127 else 1 for ch in text))
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 42)

    ws.freeze_panes = "A2"
    if headers and rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"


# --------------------------------------------------------------------------- #
# 취합
# --------------------------------------------------------------------------- #
def merge(folder: Path, out: Path, *, mode: str = "single", sheet: str = "first",
          header_row: int = 0, recursive: bool = False, pattern: str = "*.xlsx",
          dedupe: bool = False, dedupe_by: str = "", add_source: bool = True,
          sort_by: str = "", overwrite: bool = False) -> dict:
    from openpyxl import Workbook, load_workbook

    files = find_workbooks(folder, recursive, pattern, out)
    print("=" * 62)
    print(" 엑셀 취합")
    print("=" * 62)
    if not files:
        raise SystemExit(f"[안내] {folder} 안에 취합할 엑셀 파일이 없습니다. (찾는 이름: {pattern})")
    print(f"대상 폴더 : {display_path(folder)}")
    print(f"엑셀 파일 : {len(files)}개  (하위 폴더 포함: {'예' if recursive else '아니오'})")
    print(f"취합 방식 : {'한 시트에 이어 붙이기' if mode == 'single' else '파일마다 시트 하나'}")

    merged_headers: list[str] = []
    merged_rows: list[tuple[list, str]] = []   # (행 값, 원본 파일명)
    per_file: list[tuple[str, int]] = []
    skipped: list[tuple[str, str]] = []
    book: list[tuple[str, list[str], list[list]]] = []

    for path in files:
        wb = load_workbook(path, data_only=True)
        try:
            targets = [_pick_sheet(wb, sheet)] if mode != "sheets" else wb.worksheets
            for ws in targets:
                headers, rows = read_table(ws, header_row)
                if not any(not h.startswith("(빈 열") for h in headers) or not rows:
                    skipped.append((path.name, ws.title))
                    continue
                if mode == "sheets":
                    book.append((f"{path.stem}" if len(targets) == 1 else f"{path.stem}_{ws.title}",
                                 headers, rows))
                else:
                    for h in headers:
                        if h not in merged_headers:
                            merged_headers.append(h)
                    index = {h: i for i, h in enumerate(headers)}
                    merged_rows.extend(([row[index[h]] if h in index else None for h in merged_headers],
                                        path.name)
                                       for row in rows)
                per_file.append((path.name, len(rows)))
        finally:
            wb.close()

    print("\n파일별 읽은 행 수")
    for name, n in per_file:
        print(f"  · {pad(name, 38)} {human(n):>6}행")
    if skipped:
        print("  · 데이터가 없어 건너뛴 시트: " + ", ".join(f"{a}[{b}]" for a, b in skipped))

    removed = 0
    total = 0
    if mode == "single":
        width = len(merged_headers)
        rows = [list(r) + [None] * (width - len(r)) + ([src] if add_source else [])
                for r, src in merged_rows]
        if add_source:
            merged_headers.append("원본 파일")
        if dedupe and rows:
            check = [i for i, h in enumerate(merged_headers) if h != "원본 파일"]
            if dedupe_by:
                wanted = [c.strip() for c in dedupe_by.split(",") if c.strip()]
                chosen = [merged_headers.index(c) for c in wanted if c in merged_headers]
                check = chosen or check
            seen, kept = set(), []
            for row in rows:
                key = tuple(cell_text(row[i]).lower() for i in check)
                if key in seen:
                    removed += 1
                    continue
                seen.add(key)
                kept.append(row)
            rows = kept
        if sort_by:
            if sort_by.isdigit() and 1 <= int(sort_by) <= len(merged_headers):
                idx = int(sort_by) - 1
            elif sort_by in merged_headers:
                idx = merged_headers.index(sort_by)
            else:
                print(f"[경고] 정렬 기준 열 '{sort_by}'를 찾지 못해 정렬을 건너뜁니다.")
                idx = None
            if idx is not None:
                rows.sort(key=lambda r: (cell_text(r[idx]) == "", cell_text(r[idx])))
        wb_out = Workbook()
        ws_out = wb_out.active
        ws_out.title = "취합"
        write_sheet(ws_out, merged_headers, rows)
        total = len(rows)
        cols = len(merged_headers)
    else:
        if not book:
            raise SystemExit("[안내] 취합할 데이터가 없습니다. 머리글 줄(--header-row)을 확인해 주세요.")
        wb_out = Workbook()
        wb_out.remove(wb_out.active)
        used: set[str] = set()
        cols = 0
        for name, headers, rows in book:
            title = name[:31] or "시트"
            base, i = title, 2
            while title.lower() in used:
                title = f"{base[:28]}_{i}"
                i += 1
            used.add(title.lower())
            ws_out = wb_out.create_sheet(title)
            write_sheet(ws_out, headers, rows)
            total += len(rows)
            cols = max(cols, len(headers))

    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists() and not overwrite:
        new_out = unique_path(out)
        print(f"\n[안내] 같은 이름의 파일이 있어 {new_out.name} 로 저장합니다. (덮어쓰려면 --overwrite)")
        out = new_out
    wb_out.save(out)

    print("\n" + "=" * 62)
    print(" 완료")
    print("=" * 62)
    print(f"저장 위치 : {display_path(out)}")
    print(f"총 {human(total)}행 · {cols}열")
    if dedupe:
        print(f"중복 제거 : {human(removed)}행")
    return {"path": out, "rows": total, "columns": cols, "removed": removed, "files": len(files)}


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="excel_merger", description="엑셀 여러 개를 하나로 취합합니다.")
    p.add_argument("folder", nargs="?", default=".", help="엑셀 파일이 있는 폴더")
    p.add_argument("-o", "--out", default="", help="저장할 파일 경로")
    p.add_argument("--mode", choices=["single", "sheets"], default="single")
    p.add_argument("--sheet", default="first", help="읽을 시트 이름 또는 번호")
    p.add_argument("--header-row", type=int, default=0,
                   help="머리글이 있는 줄 번호 (0이면 자동으로 찾음)")
    p.add_argument("--recursive", action="store_true", help="하위 폴더까지 찾기")
    p.add_argument("--pattern", default="*.xlsx")
    p.add_argument("--dedupe", action="store_true", help="중복 행 제거")
    p.add_argument("--dedupe-by", default="", help="중복 판단 열 이름 (쉼표로 여러 개)")
    p.add_argument("--no-source", dest="add_source", action="store_false", help="원본 파일명 열 제외")
    p.add_argument("--sort-by", default="", help="정렬할 열 이름 또는 번호")
    p.add_argument("--overwrite", action="store_true")
    return p


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    out = Path(args.out) if args.out else Path(f"{DEFAULT_OUT}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
    merge(Path(args.folder).expanduser(), out, mode=args.mode, sheet=args.sheet,
          header_row=args.header_row, recursive=args.recursive, pattern=args.pattern,
          dedupe=args.dedupe, dedupe_by=args.dedupe_by, add_source=args.add_source,
          sort_by=args.sort_by, overwrite=args.overwrite)
    return 0


if __name__ == "__main__":
    sys.exit(main())
