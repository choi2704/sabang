"""가짜 데이터로 정렬·서식 규칙을 검증 (실제 주문 데이터는 사용하지 않음)."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook, load_workbook  # noqa: E402

from sabangnet_sorter import process_file  # noqa: E402

HEADER = ["쇼핑몰명(2)", "수집일", "수취인명", "상품명(확정)", "모델명", "옵션(수집)", "수량"]
DATA = [
    ["[A몰]", "2026-12-11 06:16", "가나다", "상품1", "BBB200", "Navy(NV2)_M", 1.0],
    ["[A몰]", "2026-12-11 06:17", "라마바", "상품2", "AAA100", "Black(BK2)_S", 1.0],
    ["[B몰]", "2026-12-11 06:18", "사아자", "상품3", "BBB200", "Beige(BG2)_F", 2.0],
    ["[B몰]", "2026-12-11 06:19", "차카타", "상품4", "aaa100", "Black(BK2)_M", 1.0],
    ["[B몰]", "2026-12-11 06:20", "파하거", "상품5", "BBB200", "Beige(BG2)_F", 1.0],
]


def make(tmp: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.append(HEADER)
    for row in DATA:
        ws.append(row)
    path = tmp / "order.xlsx"
    wb.save(path)
    return path


def test_sort_and_format(tmp_path):
    out = process_file(make(tmp_path))
    ws = load_workbook(out).active
    rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
    # 모델명 1순위(대소문자 무시), 같은 모델명은 옵션(수집) 순, 완전 동률은 원래 순서 유지
    assert [r[4] for r in rows] == ["aaa100", "AAA100", "BBB200", "BBB200", "BBB200"]
    assert [r[5] for r in rows][2:] == ["Beige(BG2)_F", "Beige(BG2)_F", "Navy(NV2)_M"]
    assert [r[2] for r in rows][2:4] == ["사아자", "파하거"]
    assert rows[2][6] == 2 and isinstance(rows[2][6], int)
    assert all(ws.row_dimensions[r].height == 18 for r in range(1, 7))
    assert ws.page_setup.orientation == "landscape"
    assert ws.page_setup.fitToWidth == 1
    assert ws.sheet_properties.pageSetUpPr.fitToPage is True
