"""사방넷 주문내역 엑셀 자동 정렬기

사방넷에서 내려받은 주문내역(.xlsx)을 출력용으로 자동 정리합니다.

  1. 행 높이를 18로 맞춤
  2. 옵션(수집) 오름차순 정렬 후 모델명 오름차순 정렬
     (= 모델명이 1순위, 같은 모델명 안에서는 옵션(수집)이 2순위)
  3. 한 페이지(가로 기준)에 인쇄되도록 칸 넓이 조정 + 가로 방향 A4 설정

사용법:
    python sabangnet_sorter.py 파일1.xlsx 파일2.xlsx
    python sabangnet_sorter.py 파일.xlsx --one-page      # 행까지 전부 1페이지로
"""
from __future__ import annotations

import argparse
import sys
import unicodedata
import warnings
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

warnings.filterwarnings("ignore", message="Workbook contains no default style")

# ---------------------------------------------------------------- 설정값
ROW_HEIGHT = 18                      # 행 높이
SORT_COLUMNS = ["옵션(수집)", "모델명"]  # 엑셀에서 정렬한 순서 (나중에 한 것이 1순위)
HEADER_KEY = "모델명"                 # 이 글자가 있는 행을 제목 행으로 인식
MIN_WIDTH = 4.0                      # 칸 최소 넓이
MAX_WIDTH = 50.0                     # 칸 최대 넓이
WIDTH_PADDING = 2.0                  # 글자 폭 + 여유
# (1)번 파일과 동일한 인쇄 여백(인치)
MARGINS = dict(left=0.3937, right=0.7087, top=0.3937, bottom=0.0,
               header=0.0, footer=0.0)
PAPER_A4 = 9
SUFFIX = "_정렬완료"


# ---------------------------------------------------------------- 유틸
def display_width(value) -> float:
    """셀 글자의 화면 폭 (한글·전각은 2칸, 영문·숫자는 1칸)."""
    if value is None:
        return 0.0
    text = str(value)
    return float(sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1
                     for ch in text))


def text_key(value):
    """엑셀의 '텍스트 오름차순'과 같게: 대소문자 무시, 빈칸은 맨 뒤."""
    if value is None or str(value).strip() == "":
        return (1, "")
    return (0, str(value).casefold())


def find_header_row(ws, limit: int = 20):
    for r in range(1, min(ws.max_row, limit) + 1):
        values = [c.value for c in ws[r]]
        if HEADER_KEY in values:
            return r
    return None


# ---------------------------------------------------------------- 본체
def process_sheet(ws, one_page: bool = False) -> int:
    header_row = find_header_row(ws)
    if header_row is None:
        raise ValueError(f"'{HEADER_KEY}' 열을 찾지 못했습니다 (시트: {ws.title})")

    max_col = ws.max_column
    headers = {ws.cell(header_row, c).value: c for c in range(1, max_col + 1)}
    missing = [h for h in SORT_COLUMNS if h not in headers]
    if missing:
        raise ValueError(f"열을 찾지 못했습니다: {', '.join(missing)} (시트: {ws.title})")

    # 데이터 행 읽기 (끝의 완전히 빈 행은 제외)
    last = ws.max_row
    while last > header_row and all(
            ws.cell(last, c).value in (None, "") for c in range(1, max_col + 1)):
        last -= 1
    rows = [[ws.cell(r, c).value for c in range(1, max_col + 1)]
            for r in range(header_row + 1, last + 1)]

    # 정렬: 엑셀에서 옵션 → 모델명 순으로 두 번 정렬한 것과 같은 결과 (안정 정렬)
    for name in SORT_COLUMNS:
        idx = headers[name] - 1
        rows.sort(key=lambda row: text_key(row[idx]))

    # 정렬 결과를 같은 칸에 다시 기록 (서식은 열마다 동일하므로 값만 교체)
    for offset, row in enumerate(rows):
        for c, value in enumerate(row, start=1):
            if isinstance(value, float) and value.is_integer():
                value = int(value)           # 수량 1.0 -> 1
            ws.cell(header_row + 1 + offset, c).value = value

    # 행 높이
    for r in range(1, last + 1):
        ws.row_dimensions[r].height = ROW_HEIGHT

    # 칸 넓이: 내용 중 가장 긴 글자에 맞춤
    for c in range(1, max_col + 1):
        longest = max(
            (display_width(ws.cell(r, c).value) for r in range(header_row, last + 1)),
            default=0.0)
        width = min(max(longest + WIDTH_PADDING, MIN_WIDTH), MAX_WIDTH)
        ws.column_dimensions[get_column_letter(c)].width = round(width, 1)

    # 인쇄 설정: A4 가로, 가로폭 1페이지에 맞춤, 제목 행 반복
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = PAPER_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1 if one_page else 0   # 0 = 행은 필요한 만큼
    for side, inch in MARGINS.items():
        setattr(ws.page_margins, side, inch)
    ws.print_title_rows = f"{header_row}:{header_row}"
    ws.print_area = f"A1:{get_column_letter(max_col)}{last}"

    return len(rows)


def process_file(src: Path, dst: Path | None = None, one_page: bool = False) -> Path:
    src = Path(src)
    if src.suffix.lower() != ".xlsx":
        raise ValueError(f".xlsx 파일만 지원합니다: {src.name}")
    dst = Path(dst) if dst else src.with_name(f"{src.stem}{SUFFIX}.xlsx")

    wb = load_workbook(src)
    done = 0
    errors = []
    for ws in wb.worksheets:
        try:
            done += process_sheet(ws, one_page=one_page)
        except ValueError as exc:
            errors.append(str(exc))
    if done == 0 and errors:
        raise ValueError(errors[0])
    wb.save(dst)
    return dst


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="사방넷 주문내역 엑셀 자동 정렬기")
    parser.add_argument("files", nargs="+", help="정렬할 .xlsx 파일 (여러 개 가능)")
    parser.add_argument("--one-page", action="store_true",
                        help="행 개수와 상관없이 전체를 1페이지에 맞춤 (기본: 가로폭만 1페이지)")
    args = parser.parse_args(argv)

    failed = 0
    for f in args.files:
        try:
            out = process_file(Path(f), one_page=args.one_page)
            print(f"완료: {out}")
        except Exception as exc:  # noqa: BLE001
            failed += 1
            print(f"실패: {f} -> {exc}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
