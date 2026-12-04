#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
간단한 자동 점검(tests) — 샘플 데이터로 네 가지 기능이 실제로 도는지 확인합니다.

  python -m unittest discover -s tests -v

새로 파이썬을 배우는 분이 "테스트는 이렇게 쓰는구나"를 볼 수 있게 짧게 적었습니다.
"""
from __future__ import annotations

import shutil
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from automation import excel_merger, file_organizer, pdf_toolkit, web_crawler  # noqa: E402


class AutomationTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = Path(tempfile.mkdtemp(prefix="oat-test-"))

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_excel_merge_alines_columns_and_drops_duplicates(self) -> None:
        out = self.tmp / "merged.xlsx"
        result = excel_merger.merge(ROOT / "samples/sales", out, dedupe=True, sort_by="날짜")

        self.assertEqual(result["files"], 4)
        self.assertEqual(result["columns"], 6)          # 날짜·지역·품목·수량·단가 + 원본 파일
        self.assertEqual(result["removed"], 2)          # 4월 파일에 일부러 넣은 중복 행
        self.assertEqual(result["rows"], 15)

        from openpyxl import load_workbook

        ws = load_workbook(out).active
        rows = list(ws.iter_rows(values_only=True))
        self.assertEqual(rows[0][:3], ("날짜", "지역", "품목"))
        self.assertTrue(all(row[0] for row in rows[1:]))
        dates = [row[0] for row in rows[1:]]
        self.assertEqual(dates, sorted(dates))

    def test_excel_merge_finds_header_under_title_row(self) -> None:
        single = self.tmp / "one"
        single.mkdir()
        shutil.copy(ROOT / "samples/sales/2026-04_정산_제목있음.xlsx", single)
        result = excel_merger.merge(single, self.tmp / "apr.xlsx")
        self.assertEqual(result["rows"], 4)
        self.assertEqual(result["columns"], 6)

    def test_pdf_merge_and_split(self) -> None:
        combined = self.tmp / "all.pdf"
        merged = pdf_toolkit.merge(ROOT / "samples/docs", combined, bookmarks=True)
        self.assertEqual(merged["pages"], 4)

        pieces = pdf_toolkit.split(combined, self.tmp / "split", "1-2,3-")
        self.assertEqual(len(pieces), 2)
        self.assertEqual(pdf_toolkit.info(pieces[0])["pages"], 2)

    def test_file_organizer_dry_run_changes_nothing(self) -> None:
        folder = self.tmp / "files"
        shutil.copytree(ROOT / "samples/files", folder)
        before = sorted(p.name for p in folder.iterdir())

        class Args:
            prefix = "2026_"
            suffix = ""
            replace = "IMG:사진"
            number = False
            keep_name = False
            pad = 2
            date = False
            pattern = "*"
            organize = None

        plan = file_organizer.plan_files(folder, Args)
        self.assertEqual(len(plan), len(before))
        self.assertEqual(sorted(p.name for p in folder.iterdir()), before)   # 아직 안 바뀜
        self.assertIn("사진", plan[0][1].name)

    def test_crawler_reads_table_from_saved_html(self) -> None:
        records = web_crawler.crawl(
            html_path=str(ROOT / "samples/html/notice_list.html"),
            mapping=web_crawler.parse_mapping("공고명:공고"),
            out=self.tmp / "list.csv",
        )
        self.assertEqual(len(records), 8)
        self.assertIn("공고", records[0])
        self.assertEqual(records[0]["지역"], "부산 강서구")


if __name__ == "__main__":
    unittest.main()
