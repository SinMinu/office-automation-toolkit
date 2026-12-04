# -*- coding: utf-8 -*-
"""화면 출력용 작은 도우미들 (숫자·경로·글자 폭)."""
from __future__ import annotations

from pathlib import Path


def human(n: int) -> str:
    """12345 → '12,345'"""
    return f"{n:,}"


def display_width(text: str) -> int:
    """한글·한자는 두 칸으로 세어 정렬을 맞춥니다."""
    return sum(2 if ord(ch) > 127 else 1 for ch in text)


def pad(text: str, width: int) -> str:
    return text + " " * max(0, width - display_width(text))


def display_path(path: Path) -> str:
    """현재 폴더 기준의 짧은 경로로 보여 줍니다. (폴더 밖이면 그대로)"""
    path = Path(path)
    try:
        return str(path.resolve().relative_to(Path.cwd().resolve()))
    except ValueError:
        return str(path.resolve())
