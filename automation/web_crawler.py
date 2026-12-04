#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
web_crawler.py — 게시판·공고 목록 같은 표(HTML table)를 읽어 CSV/엑셀로 저장합니다.

  · 표의 머리글 줄을 찾아 열 이름으로 씁니다. (rowspan/colspan이 섞여도 최대한 맞춤)
  · 여러 쪽을 이어서 받을 수 있습니다. (--pages 1-5 , 주소에 {page} 넣기)
  · robots.txt 를 확인하고, 요청 사이에 쉬는 시간을 둡니다. (예의 있는 수집)
  · 파일로 저장된 HTML도 읽을 수 있어, 연습·테스트에 그대로 쓸 수 있습니다.

명령 창에서:
  python -m automation.web_crawler --html ./samples/html/notice_list.html --out ./outputs/공고목록.xlsx
  python -m automation.web_crawler --url "https://example.com/notice?page={page}" --pages 1-3 --out ./outputs/공고목록.csv

필요한 라이브러리: openpyxl (엑셀로 저장할 때만)
"""
from __future__ import annotations

import argparse
import csv
import re
import sys
import time
import urllib.error
import urllib.request
from html.parser import HTMLParser
from pathlib import Path

from ._display import display_path

USER_AGENT = "office-automation-toolkit/1.0 (+personal office automation; contact: repo owner)"
SKIP_TAGS = {"script", "style", "noscript"}


class TableParser(HTMLParser):
    """HTML에서 <table>의 행/칸 글자만 뽑아 냅니다."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.tables: list[list[list[str]]] = []
        self._table: list[list[str]] | None = None
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag in SKIP_TAGS:
            self._skip += 1
        elif tag == "table":
            if self._table is None:
                self._table = []
        elif tag == "tr" and self._table is not None:
            self._row = []
        elif tag in ("td", "th") and self._row is not None:
            self._cell = []

    def handle_endtag(self, tag):
        if tag in SKIP_TAGS and self._skip:
            self._skip -= 1
        elif tag in ("td", "th") and self._cell is not None and self._row is not None:
            self._row.append(re.sub(r"\s+", " ", "".join(self._cell)).strip())
            self._cell = None
        elif tag == "tr" and self._row is not None and self._table is not None:
            if any(cell for cell in self._row):
                self._table.append(self._row)
            self._row = None
        elif tag == "table" and self._table is not None:
            self.tables.append(self._table)
            self._table = None

    def handle_data(self, data):
        if self._skip:
            return
        if self._cell is not None:
            self._cell.append(data)


def fetch(url: str, timeout: int = 15, retries: int = 2) -> str:
    """한 번에 실패해도 조금 쉬었다가 다시 시도합니다."""
    last_error: Exception | None = None
    for attempt in range(retries + 1):
        try:
            request = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(request, timeout=timeout) as response:
                charset = response.headers.get_content_charset() or "utf-8"
                return response.read().decode(charset, errors="replace")
        except (urllib.error.URLError, TimeoutError) as error:
            last_error = error
            if attempt < retries:
                time.sleep(2 * (attempt + 1))
    raise SystemExit(f"[오류] 페이지를 받지 못했습니다: {url}\n       {last_error}")


def allowed_by_robots(url: str) -> bool:
    from urllib.parse import urljoin, urlparse
    from urllib.robotparser import RobotFileParser

    parts = urlparse(url)
    robots_url = urljoin(f"{parts.scheme}://{parts.netloc}", "/robots.txt")
    parser = RobotFileParser()
    try:
        parser.parse(fetch(robots_url, timeout=10, retries=0).splitlines())
    except SystemExit:
        return True                     # robots.txt 가 없으면 제한 없음으로 봅니다.
    return parser.can_fetch(USER_AGENT, url)


def clean_headers(row: list[str]) -> list[str]:
    headers, seen = [], {}
    for i, name in enumerate(row):
        name = name or f"열{i + 1}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 1
        headers.append(name)
    return headers


def rows_to_records(table: list[list[str]], header_index: int, mapping: dict[str, str]) -> list[dict]:
    width = max(len(r) for r in table)
    header_row = (table[header_index] + [""] * width)[:width]
    headers = clean_headers(header_row)
    records = []
    for row in table[header_index + 1:]:
        row = (row + [""] * width)[:width]
        record = {(mapping.get(h, h)): value for h, value in zip(headers, row)}
        if any(record.values()):
            records.append(record)
    return records


def parse_mapping(text: str) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for pair in (text or "").split(","):
        if ":" in pair:
            old, new = pair.split(":", 1)
            mapping[old.strip()] = new.strip()
    return mapping


def save_csv(records: list[dict], out: Path) -> None:
    with out.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(records[0].keys()))
        writer.writeheader()
        writer.writerows(records)


def save_xlsx(records: list[dict], out: Path) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "수집결과"
    headers = list(records[0].keys())
    ws.append(headers)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
        cell.alignment = Alignment(horizontal="center")
    for record in records:
        ws.append([record.get(h, "") for h in headers])
    for i, name in enumerate(headers, start=1):
        longest = max([len(name)] + [sum(2 if ord(c) > 127 else 1 for c in str(r.get(name, ""))) for r in records])
        ws.column_dimensions[get_column_letter(i)].width = min(max(longest + 4, 10), 48)
    ws.freeze_panes = "A2"
    if records:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(records) + 1}"
    wb.save(out)


def crawl(*, url: str = "", html_path: str = "", pages: str = "", delay: float = 1.0,
          table_index: int = 1, header_index: int = 0, mapping: dict[str, str] | None = None,
          out: Path | None = None, quiet: bool = False) -> list[dict]:
    mapping = mapping or {}
    documents: list[str] = []
    print("=" * 62)
    print(" 웹 페이지 표 수집")
    print("=" * 62)

    if html_path:
        documents.append(Path(html_path).read_text(encoding="utf-8", errors="replace"))
        print(f"원본 : {display_path(Path(html_path))} (저장된 파일)")
    else:
        if not url:
            raise SystemExit("[오류] --url 또는 --html 중 하나가 필요합니다.")
        first, last = 1, 1
        if pages and "-" in pages:
            a, b = pages.split("-", 1)
            first, last = int(a), int(b or a)
        elif pages:
            first = last = int(pages)
        if not allowed_by_robots(url.replace("{page}", str(first))):
            raise SystemExit("[중단] 이 사이트의 robots.txt 가 수집을 허용하지 않습니다.")
        for page in range(first, last + 1):
            target = url.replace("{page}", str(page))
            print(f"받는 중 : {target}")
            documents.append(fetch(target))
            if page < last:
                time.sleep(delay)

    records: list[dict] = []
    for document in documents:
        parser = TableParser()
        parser.feed(document)
        if len(parser.tables) < table_index:
            print(f"[안내] 표를 찾지 못했습니다. (발견: {len(parser.tables)}개)")
            continue
        table = parser.tables[table_index - 1]
        records.extend(rows_to_records(table, header_index, mapping))

    if not records:
        raise SystemExit("[안내] 수집된 행이 없습니다. --table / --header-row 값을 확인해 주세요.")

    print(f"\n수집 결과 : {len(records)}행 · {len(records[0])}열")
    for record in records[:5]:
        print("  · " + " | ".join(str(v)[:24] for v in list(record.values())[:4]))
    if len(records) > 5:
        print(f"  · … 외 {len(records) - 5}행")

    if out:
        out.parent.mkdir(parents=True, exist_ok=True)
        if out.suffix.lower() == ".csv":
            save_csv(records, out)
        else:
            save_xlsx(records, out)
        if not quiet:
            print(f"\n저장 위치 : {display_path(out)}")
    return records


def main(argv=None) -> int:
    p = argparse.ArgumentParser(prog="web_crawler", description="표(HTML table)를 CSV/엑셀로 수집")
    p.add_argument("--url", default="", help='목록 주소 (쪽 번호는 {page} 로 표시)')
    p.add_argument("--html", default="", help="저장된 HTML 파일")
    p.add_argument("--pages", default="", help="받을 쪽 범위  예) 1-5")
    p.add_argument("--delay", type=float, default=1.0, help="요청 사이 쉬는 시간(초) 기본 1.0")
    p.add_argument("--table", type=int, default=1, help="몇 번째 표를 읽을지 (기본 1)")
    p.add_argument("--header-row", type=int, default=0, help="머리글 줄 위치 (0부터, 기본 0)")
    p.add_argument("--map", default="", help='열 이름 바꾸기  예) "제목:공고명,작성일:등록일"')
    p.add_argument("--out", default="", help="저장할 파일 (.xlsx 또는 .csv)")
    args = p.parse_args(argv)

    crawl(url=args.url, html_path=args.html, pages=args.pages, delay=args.delay,
          table_index=args.table, header_index=args.header_row,
          mapping=parse_mapping(args.map), out=Path(args.out) if args.out else None)
    return 0


if __name__ == "__main__":
    sys.exit(main())
