"""구글시트 공유링크 / 로컬 xlsx / csv 를 읽어 표준 행 리스트로 반환.

반환 형식:
  [{"row": 2, "no": "12345678" | None, "name": "상품명" | None, "qty": 3 | None}, ...]

헤더명은 유연하게 매핑한다. 자동 감지에 실패하면 호출부에서
col_no / col_name / col_qty (엑셀 열 문자 또는 헤더명)로 지정할 수 있다.
"""
import csv
import io
import os
import re
import sys

import requests
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string


# 헤더명 후보 (소문자/공백제거 비교)
NO_KEYS = ["물품번호", "물품등록번호", "등록번호", "상품번호", "품번", "no"]
NAME_KEYS = ["상품명", "품명", "상품", "물품명", "name", "productname"]
QTY_KEYS = ["수량", "개수", "qty", "quantity", "count"]


def setup_utf8_stdout():
    try:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
    except Exception:
        pass


def _norm(s):
    return re.sub(r"\s+", "", str(s)).strip().lower() if s is not None else ""


def is_google_sheet_url(s):
    return isinstance(s, str) and "docs.google.com/spreadsheets" in s


def gsheet_to_csv_url(url):
    """구글시트 공유 URL → CSV export URL 로 변환."""
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)
    if not m:
        raise SystemExit(f"구글시트 URL에서 문서 ID를 찾지 못했습니다: {url}")
    doc_id = m.group(1)
    gid_match = re.search(r"[#&?]gid=([0-9]+)", url)
    gid = gid_match.group(1) if gid_match else "0"
    return f"https://docs.google.com/spreadsheets/d/{doc_id}/export?format=csv&gid={gid}"


def _download_gsheet_csv(url):
    csv_url = gsheet_to_csv_url(url)
    resp = requests.get(csv_url, timeout=30)
    if resp.status_code != 200:
        raise SystemExit(
            f"구글시트 다운로드 실패(status {resp.status_code}). "
            "공유 설정이 '링크가 있는 모든 사용자(뷰어)'인지 확인하세요."
        )
    resp.encoding = "utf-8"
    return list(csv.reader(io.StringIO(resp.text)))


def _read_csv_file(path):
    # BOM 대응
    with open(path, "r", encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def _read_xlsx(path, sheet_name):
    wb = load_workbook(path, data_only=True)
    sh = wb[sheet_name] if sheet_name else wb.active
    grid = []
    for row in sh.iter_rows(values_only=True):
        grid.append(list(row))
    return grid


def _detect_col(header, keys):
    """헤더 행에서 keys 후보에 매칭되는 0-based 열 인덱스 반환, 없으면 None."""
    norm_header = [_norm(h) for h in header]
    for i, h in enumerate(norm_header):
        for k in keys:
            if _norm(k) == h or (_norm(k) and _norm(k) in h):
                return i
    return None


def _resolve_col(spec, header):
    """col 지정(spec)을 0-based 인덱스로 변환.
    spec 이 엑셀 열문자(B 등)면 그걸로, 아니면 헤더명으로 매칭."""
    if spec is None:
        return None
    spec = str(spec).strip()
    if re.fullmatch(r"[A-Za-z]{1,3}", spec):
        return column_index_from_string(spec.upper()) - 1
    # 헤더명 매칭
    idx = _detect_col(header, [spec])
    if idx is None:
        raise SystemExit(f"열 '{spec}' 을(를) 헤더에서 찾지 못했습니다. 헤더: {header}")
    return idx


def _to_qty(v):
    if v is None or str(v).strip() == "":
        return None
    m = re.search(r"\d+", str(v))
    return int(m.group()) if m else None


def load_rows(source, sheet_name=None, start_row=2,
              col_no=None, col_name=None, col_qty=None):
    """source: 구글시트 URL 또는 로컬 .xlsx/.csv 경로.
    start_row: 데이터 시작 행(1-based). 1행은 헤더로 가정.
    col_*: 자동 감지 실패 시 수동 지정(엑셀 열문자 또는 헤더명).

    returns: (header, rows, meta)
      meta = {"has_qty_col": bool}
    """
    if is_google_sheet_url(source):
        grid = _download_gsheet_csv(source)
    else:
        if not os.path.exists(source):
            raise SystemExit(f"파일을 찾을 수 없습니다: {source}")
        ext = os.path.splitext(source)[1].lower()
        if ext in (".xlsx", ".xlsm"):
            grid = _read_xlsx(source, sheet_name)
        elif ext == ".csv":
            grid = _read_csv_file(source)
        else:
            raise SystemExit(f"지원하지 않는 파일 형식: {ext} (xlsx/csv 또는 구글시트 링크)")

    if not grid:
        raise SystemExit("시트가 비어 있습니다.")

    header = grid[0]

    # 열 인덱스 결정: 수동 지정 우선, 아니면 자동 감지
    i_no = _resolve_col(col_no, header) if col_no else _detect_col(header, NO_KEYS)
    i_name = _resolve_col(col_name, header) if col_name else _detect_col(header, NAME_KEYS)
    i_qty = _resolve_col(col_qty, header) if col_qty else _detect_col(header, QTY_KEYS)

    if i_no is None and i_name is None:
        raise SystemExit(
            "물품번호 열과 상품명 열을 둘 다 찾지 못했습니다.\n"
            f"헤더: {header}\n"
            "--col-no / --col-name 으로 열을 지정하세요 (예: --col-no A --col-name B)."
        )

    def cell(row, idx):
        if idx is None or idx >= len(row):
            return None
        v = row[idx]
        if v is None:
            return None
        s = str(v).strip()
        return s if s != "" else None

    rows = []
    for r in range(start_row - 1, len(grid)):  # 0-based grid
        raw = grid[r]
        if raw is None:
            continue
        no = cell(raw, i_no)
        name = cell(raw, i_name)
        qty = _to_qty(raw[i_qty]) if (i_qty is not None and i_qty < len(raw)) else None
        if no is None and name is None:
            continue  # 빈 행 skip
        rows.append({"row": r + 1, "no": no, "name": name, "qty": qty})

    meta = {"has_qty_col": i_qty is not None,
            "col_index": {"no": i_no, "name": i_name, "qty": i_qty}}
    return header, rows, meta


if __name__ == "__main__":
    # 단독 실행 시 간단 미리보기
    setup_utf8_stdout()
    import argparse
    ap = argparse.ArgumentParser()
    ap.add_argument("--sheet", required=True)
    ap.add_argument("--sheet-name", default=None)
    ap.add_argument("--start-row", type=int, default=2)
    ap.add_argument("--col-no", default=None)
    ap.add_argument("--col-name", default=None)
    ap.add_argument("--col-qty", default=None)
    a = ap.parse_args()
    header, rows, meta = load_rows(a.sheet, a.sheet_name, a.start_row,
                                   a.col_no, a.col_name, a.col_qty)
    print("헤더:", header)
    print("감지된 열 인덱스(0-based):", meta["col_index"], "| 수량열:", meta["has_qty_col"])
    print(f"총 {len(rows)}행")
    for row in rows[:15]:
        print(f"  행{row['row']:>3}  번호={row['no']}  상품명={row['name']}  수량={row['qty']}")
