# 업무 자동화 툴팩 · office-automation-toolkit

**엑셀 취합 · PDF 병합/분할 · 파일 이름 정리 · 게시판 표 수집** —
매달 반복하는 사무 작업을 파이썬 스크립트로 대신하는 도구 모음입니다.
샘플 데이터가 들어 있어서 설치하고 명령 한 줄이면 바로 결과를 볼 수 있습니다.

![실행 화면](docs/screenshots/demo-run.png)

---

## 1. 무엇을 하나요

| 도구 | 하는 일 | 손으로 하면 | 스크립트로 |
|---|---|---|---|
| `excel_merger` | 폴더 안 엑셀 여러 개를 하나로 취합 (열 순서가 달라도 OK, 중복 제거) | 파일마다 복사·붙여넣기 | 명령 한 줄 |
| `pdf_toolkit` | PDF 병합(책갈피 포함) · 페이지 범위 분할 · 쪽수/용지 확인 | PDF 프로그램에서 반복 클릭 | 명령 한 줄 |
| `file_organizer` | 파일 이름 일괄 변경 · 확장자별 폴더 정리 · **되돌리기** | 파일 탐색기에서 하나씩 | 명령 한 줄 (미리보기 기본) |
| `web_crawler` | 게시판·공고 목록의 표를 읽어 CSV/엑셀로 저장 (여러 쪽 수집) | 복사 → 엑셀 붙여넣기 반복 | 명령 한 줄 |
| `run_pipeline` | 위 네 가지를 한 번에 실행하고 일일 리포트 작성 | 반나절 | 1초 |

- **파이썬 3.10 이상**에서 동작합니다. (윈도우·맥·리눅스 공통)
- 외부 라이브러리는 `openpyxl`(엑셀 읽기/쓰기)과 `pypdf`(PDF) 두 개뿐입니다. 나머지는 파이썬 기본 기능만 씁니다.
- 모든 도구는 **콘솔에서 바로 쓰거나**, 다른 스크립트에서 함수로 불러 쓸 수 있습니다.

---

## 2. 바로 실행해 보기

```bash
git clone https://github.com/SinMinu/office-automation-toolkit.git
cd office-automation-toolkit

python -m pip install -r requirements.txt
python run_pipeline.py
```

```
[1/4] 게시판 표 수집
==============================================================
 웹 페이지 표 수집
==============================================================
원본 : samples/html/notice_list.html (저장된 파일)

수집 결과 : 8행 · 6열
  · 1201 | 물류센터 입출고 담당 | 한빛물류 | 부산 강서구
  ...

[2/4] 엑셀 취합
==============================================================
 엑셀 취합
==============================================================
대상 폴더 : samples/sales
엑셀 파일 : 4개  (하위 폴더 포함: 아니오)
취합 방식 : 한 시트에 이어 붙이기

파일별 읽은 행 수
  · 2026-01_매출.xlsx                     4행
  · 2026-02_매출.xlsx                     4행
  · 2026-03_매출.xlsx                     5행
  · 2026-04_정산_제목있음.xlsx              4행
...
저장 위치 : outputs/매출취합.xlsx
총 15행 · 6열
중복 제거 : 2행
```

결과는 `outputs/` 폴더에 생깁니다.

```
outputs/
├── 공고목록.xlsx       게시판 표 8행 → 엑셀
├── 매출취합.xlsx       4개 파일 15행 취합 (중복 2행 제거)
├── 계약서_합본.pdf      3개 파일 4쪽 병합 (파일별 책갈피)
├── 정리연습/            이름을 바꾼 샘플 파일 8개
└── 일일리포트.md        오늘 한 일 요약
```

**취합 결과** — 파일마다 열 순서가 달라도 열 이름을 기준으로 맞추고, 위에 제목 줄이 있는 양식은 머리글 줄을 스스로 찾습니다.

![취합 결과](docs/screenshots/merged-excel.png)

---

## 3. 도구별 사용법

### 3.1 엑셀 취합 — `automation/excel_merger.py`

```bash
# 가장 단순한 사용
python -m automation.excel_merger "C:\업무\1분기 매출" --out 취합.xlsx

# 중복 빼고, 날짜 순으로 정렬
python -m automation.excel_merger ./samples/sales --dedupe --sort-by 날짜 --out outputs/매출취합.xlsx

# 파일마다 시트 하나씩 (원본 모양 유지)
python -m automation.excel_merger ./samples/sales --mode sheets --out outputs/나눠담기.xlsx

# 하위 폴더까지, 파일명 패턴 지정
python -m automation.excel_merger ./자료 --recursive --pattern "*매출*.xlsx"
```

| 옵션 | 설명 |
|---|---|
| `--mode single\|sheets` | `single`=한 시트에 이어 붙이기(기본), `sheets`=파일마다 시트 하나 |
| `--header-row N` | 머리글이 있는 줄 (기본 `0`=자동으로 찾기) |
| `--dedupe`, `--dedupe-by 주문번호` | 중복 행 제거 / 특정 열 기준으로 비교 |
| `--no-source` | '원본 파일' 열을 넣지 않음 |
| `--sort-by 열이름` | 날짜·숫자는 숫자로, 글자는 가나다순으로 정렬 |
| `--overwrite` | 같은 이름 파일이 있으면 덮어쓰기 (기본은 `_2` 붙여 저장) |

- 결과 파일에는 **머리글 고정, 자동 필터, 열 너비 자동 맞춤**이 들어갑니다.
- `~$` 로 시작하는 엑셀 임시 파일, 빈 행, 이어 붙인 자료의 반복 머리글 줄은 자동으로 건너뜁니다.

### 3.2 PDF — `automation/pdf_toolkit.py`

```bash
python -m automation.pdf_toolkit merge ./samples/docs --out outputs/계약서_합본.pdf --bookmarks
python -m automation.pdf_toolkit split ./outputs/계약서_합본.pdf --pages 1-2,3- --out-dir outputs/분할
python -m automation.pdf_toolkit split ./보고서.pdf --every 10          # 10쪽씩 나누기
python -m automation.pdf_toolkit info ./samples/docs/계약서_1.pdf
```

```
==============================================================
 PDF 정보
==============================================================
파일   : 계약서_1.pdf
쪽 수  : 2쪽
용지   : A4 (210.0 × 297.0 mm)
```

- `merge` 는 파일마다 책갈피를 넣어, 합친 뒤에도 문서를 찾기 쉽습니다.
- 암호가 걸린 PDF는 `--password 암호` 로 열 수 있고, 암호가 틀리면 원본을 건드리지 않고 멈춥니다.

### 3.3 파일 이름 정리 — `automation/file_organizer.py`

**기본이 '미리보기'** 입니다. 무엇이 어떻게 바뀔지 먼저 보여 주고, `--apply` 를 붙여야 실제로 바뀝니다.

```bash
python -m automation.file_organizer ./사진 --prefix "2026_"                  # 미리보기
python -m automation.file_organizer ./사진 --prefix "2026_" --apply          # 실제 변경
python -m automation.file_organizer ./받은파일 --organize ext --apply        # 확장자별 폴더로 정리
python -m automation.file_organizer ./사진 --number --keep-name --apply      # 01_원래이름
python -m automation.file_organizer ./사진 --replace "IMG:사진" --apply
python -m automation.file_organizer ./사진 --undo outputs/_rename_log_20261204_101500.json
```

- 실행할 때마다 `outputs/_rename_log_날짜_시간.json` 기록이 남아 **한 번에 되돌릴 수 있습니다.**
- 같은 이름이 이미 있으면 덮어쓰지 않고 `_2` 를 붙입니다.
- 원본을 지우지 않습니다. 정리할 때도 기본은 '이동'이고, `--copy` 로 복사할 수 있습니다.

### 3.4 게시판 표 수집 — `automation/web_crawler.py`

```bash
# 저장해 둔 HTML로 연습 (인터넷 없이도 실행)
python -m automation.web_crawler --html ./samples/html/notice_list.html \
       --map "공고명:공고,마감일:마감" --out outputs/공고목록.xlsx

# 실제 사이트의 여러 쪽을 이어서
python -m automation.web_crawler \
       --url "https://example.com/notice?page={page}" --pages 1-5 \
       --table 1 --delay 1.5 --out outputs/공고목록.csv
```

- `robots.txt` 를 먼저 확인하고, 수집이 금지된 사이트는 **시작하지 않고 멈춥니다.**
- 요청 사이에 기본 1초를 쉽니다(`--delay`). 실패하면 조금 쉬었다가 두 번 더 시도합니다.
- 표의 머리글 줄을 찾아 열 이름으로 쓰고, `--map` 으로 이름을 바꿀 수 있습니다.
- `--table N` 으로 페이지 안의 몇 번째 표를 읽을지 고릅니다. (게시판·공고·견적 목록처럼 표로 된 자료에 맞춰져 있습니다.)

### 3.5 한 번에 · 정기 실행

```bash
python run_pipeline.py        # 네 가지를 순서대로 실행하고 outputs/일일리포트.md 작성
```

매일 같은 시간에 자동으로 돌리려면 **작업 스케줄러**에 한 줄만 등록하면 됩니다.

```bat
:: 윈도우 — 평일 오전 8시 30분
schtasks /create /tn "업무자동화" /tr "python C:\tools\office-automation-toolkit\run_pipeline.py" /sc weekly /d MON,TUE,WED,THU,FRI /st 08:30
```

```cron
# 맥·리눅스 — 평일 오전 8시 30분
30 8 * * 1-5 cd /opt/office-automation-toolkit && /usr/bin/python3 run_pipeline.py >> logs/pipeline.log 2>&1
```

---

## 4. 안전장치

사무용 자동화에서 제일 무서운 건 **원본을 망가뜨리는 것**이라, 아래를 기본으로 넣었습니다.

- **미리보기 기본** — 이름 변경·정리는 `--apply` 없이는 아무것도 바꾸지 않습니다.
- **되돌리기** — 이름 변경 기록을 JSON으로 남겨 `--undo` 한 번으로 원래대로.
- **덮어쓰지 않음** — 결과 파일 이름이 겹치면 `_2`, `_3` 을 붙입니다.
- **원본 보존** — 정리는 기본이 '이동'이고 복사 옵션이 따로 있습니다. 실패한 파일은 건너뛰고 알려 줍니다.
- **예의 있는 수집** — robots.txt 확인, 요청 간 대기, 재시도 제한.

---

## 5. 폴더 구조

```
office-automation-toolkit/
├── automation/
│   ├── excel_merger.py      엑셀 취합
│   ├── pdf_toolkit.py       PDF 병합·분할·정보
│   ├── file_organizer.py    이름 변경·폴더 정리·되돌리기
│   ├── web_crawler.py       게시판 표 수집
│   └── _display.py          출력 정렬 도우미
├── samples/                 연습용 샘플 (엑셀 4 · PDF 3 · 파일 8 · HTML 1)
├── tests/                   자동 점검 5개
├── docs/screenshots/        README 그림
├── run_pipeline.py          전체 실행 데모
└── requirements.txt
```

## 6. 테스트

```bash
python -m unittest discover -s tests -v
```

```
Ran 5 tests in 0.34s
OK
```

## 7. 라이선스

MIT — 회사 업무에 쓰셔도 되고, 고쳐서 쓰셔도 됩니다. (LICENSE 참고)

---

> 이 저장소는 납품용 '업무 자동화 툴팩'의 **핵심 기능을 샘플 데이터로 공개한 데모**입니다.
> 실제 납품본에는 더 많은 옵션(엑셀 서식 유지·PDF 도장/쪽번호·대량 처리), 그림으로 된 사용 가이드, 설치 지원이 포함됩니다.

문의: **신민우 (SinMinu)** · alsdn4344@gmail.com
