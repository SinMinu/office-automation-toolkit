#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
run_pipeline.py — 샘플 데이터로 자동화 4가지를 한 번에 실행합니다.

  1) 게시판 표 수집   → outputs/공고목록.xlsx
  2) 엑셀 취합        → outputs/매출취합.xlsx
  3) PDF 합치기       → outputs/계약서_합본.pdf
  4) 파일 이름 정리   → outputs/정리연습/ (샘플을 복사해서 실행)
  5) 결과 요약        → outputs/일일리포트.md

  python run_pipeline.py

매일 같은 시간에 돌리려면 README 의 "정기 실행" 을 보세요.
"""
from __future__ import annotations

import datetime as dt
import shutil
import sys
from pathlib import Path

from automation import excel_merger, file_organizer, pdf_toolkit, web_crawler
from automation._display import display_path

ROOT = Path(__file__).resolve().parent
SAMPLES = ROOT / "samples"
OUTPUTS = ROOT / "outputs"


def main() -> int:
    started = dt.datetime.now()
    OUTPUTS.mkdir(exist_ok=True)

    print("\n[1/4] 게시판 표 수집")
    crawled = web_crawler.crawl(html_path=str(SAMPLES / "html/notice_list.html"),
                                mapping=web_crawler.parse_mapping("공고명:공고,마감일:마감"),
                                out=OUTPUTS / "공고목록.xlsx", quiet=True)

    print("\n[2/4] 엑셀 취합")
    merged = excel_merger.merge(SAMPLES / "sales", OUTPUTS / "매출취합.xlsx",
                                dedupe=True, sort_by="날짜", overwrite=True)

    print("\n[3/4] PDF 합치기")
    combined = pdf_toolkit.merge(SAMPLES / "docs", OUTPUTS / "계약서_합본.pdf",
                                 bookmarks=True)

    print("\n[4/4] 파일 이름 정리 (샘플을 outputs/정리연습 으로 복사해서 실행)")
    practice = OUTPUTS / "정리연습"
    if practice.exists():
        shutil.rmtree(practice)
    shutil.copytree(SAMPLES / "files", practice)
    renamed = _rename_practice(practice)

    elapsed = (dt.datetime.now() - started).total_seconds()
    report = OUTPUTS / "일일리포트.md"
    report.write_text(
        "\n".join([
            "# 일일 업무 자동화 리포트",
            "",
            f"- 실행 시각: {started:%Y-%m-%d %H:%M:%S}",
            f"- 수집한 공고: {len(crawled)}건 → `outputs/공고목록.xlsx`",
            f"- 취합한 엑셀: {merged['files']}개 파일 → {merged['rows']}행"
            f" (중복 {merged['removed']}행 제거) → `outputs/매출취합.xlsx`",
            f"- 합친 PDF: {combined['files']}개 파일 / {combined['pages']}쪽 → `outputs/계약서_합본.pdf`",
            f"- 이름을 바꾼 파일: {renamed}개 → `outputs/정리연습/`",
            f"- 걸린 시간: {elapsed:.1f}초",
            "",
            "> 같은 작업을 손으로 하면 보통 20~30분 걸립니다.",
        ]) + "\n",
        encoding="utf-8",
    )

    print("\n" + "=" * 62)
    print(" 전체 실행 완료")
    print("=" * 62)
    print(f"결과 폴더 : {display_path(OUTPUTS)}")
    print(f"리포트    : {report.name}")
    print(f"걸린 시간 : {elapsed:.1f}초")
    return 0


def _rename_practice(folder: Path) -> int:
    """연습 폴더의 파일 이름을 'YYYYMMDD_원래이름' 형태로 바꿉니다."""
    class Args:
        prefix = "확인_"
        suffix = ""
        replace = "IMG:사진"
        number = False
        keep_name = False
        pad = 2
        date = False
        pattern = "*"
        organize = None
        copy = False
        apply = True
        undo = None

    plan = file_organizer.plan_files(folder, Args)
    print(f"대상 파일 : {len(plan)}개")
    for src, dst in plan:
        print(f"  → {src.name}  ⇒  {dst.name}")
        if src != dst:
            shutil.move(str(src), str(dst))
    return sum(1 for src, dst in plan if src != dst)


if __name__ == "__main__":
    sys.exit(main())
