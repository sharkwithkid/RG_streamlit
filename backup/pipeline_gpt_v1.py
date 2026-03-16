# pipeline_gpt_v1.py
# core/pipeline.py
from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple, Any, Sequence
from collections import Counter, defaultdict

from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border
from openpyxl.worksheet.views import Selection
from pyxlsb import open_workbook as open_xlsb_workbook

from core.utils import normalize_text, text_contains, text_eq


# =========================
# Result types
# =========================
@dataclass
class PipelineResult:
    ok: bool
    outputs: List[Path]
    logs: List[str]

    transfer_in_done: int = 0
    transfer_in_hold: int = 0
    transfer_out_done: int = 0
    transfer_out_hold: int = 0

    withdraw_done: int = 0
    withdraw_hold: int = 0


@dataclass
class ScanResult:
    ok: bool
    logs: List[str]

    # project dirs
    work_root: Optional[Path] = None
    resources_dir: Optional[Path] = None
    db_dir: Optional[Path] = None
    templates_dir: Optional[Path] = None
    notices_dir: Optional[Path] = None

    # school
    school_name: str = ""
    school_folder: Optional[Path] = None
    work_dir: Optional[Path] = None
    year_str: str = ""
    year_int: Optional[int] = None

    # files
    freshmen_file: Optional[Path] = None
    transfer_in_file: Optional[Path] = None
    transfer_out_file: Optional[Path] = None
    roster_file: Optional[Path] = None
    teacher_request_file: Optional[Path] = None

    # templates
    reg_template: Optional[Path] = None
    notice_template: Optional[Path] = None

    # flags
    db_ok: bool = False
    school_ok: bool = False
    templates_ok: bool = False

    # layout info (for UI overrides)
    freshmen_layout: Dict[str, int] = field(default_factory=dict)
    transfer_in_layout: Dict[str, int] = field(default_factory=dict)
    transfer_out_layout: Dict[str, int] = field(default_factory=dict)
    roster_layout: Dict[str, int] = field(default_factory=dict)
    teacher_layout: Dict[str, int] = field(default_factory=dict)

    # summary
    can_execute: bool = False
    message: str = ""


# =========================
# L0: infra / excel utils
# =========================


def openpyxl_load(path: Path):
    """
    openpyxl.load_workbook wrapper.
    - data_only=True: 수식 대신 값
    - keep_vba: 필요 없으므로 False
    """
    return load_workbook(path, data_only=True)


def load_xlsx_only(path: Path):
    if path.suffix.lower() != ".xlsx":
        raise ValueError(f"파일 형식이 .xlsx가 아닙니다: {path.name}")
    return openpyxl_load(path)


def is_xlsx(path: Path) -> bool:
    return path.suffix.lower() == ".xlsx"


def is_xlsb(path: Path) -> bool:
    return path.suffix.lower() == ".xlsb"


def backup_if_exists(out_path: Path) -> Optional[Path]:
    """기존 파일이 있으면 작업/_backup으로 복사."""
    if not out_path.exists():
        return None

    backup_dir = out_path.parent / "_backup"
    backup_dir.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = backup_dir / f"{out_path.stem}_{ts}{out_path.suffix}"
    out_path.rename(backup_path)
    return backup_path


def iter_rows_values(ws, min_row: int = 1):
    for row in ws.iter_rows(min_row=min_row, values_only=True):
        yield row


def any_cell_has_value(row: Sequence[Any]) -> bool:
    return any((c is not None and str(c).strip() != "") for c in row)


def safe_int(val: Any, default: int = 0) -> int:
    try:
        return int(str(val).strip())
    except Exception:
        return default


def ensure_xlsx_only(p: Path) -> None:
    if p.suffix.lower() != ".xlsx":
        raise ValueError(f"파일 형식이 .xlsx가 아닙니다: {p.name}")


def guess_year_from_filename(p: Path) -> Optional[int]:
    """
    파일명에서 4자리 연도를 추출 (예: 2026학년도)
    """
    m = re.search(r"(20\d{2})", p.stem)
    if not m:
        return None
    try:
        y = int(m.group(1))
    except ValueError:
        return None
    if 2000 <= y <= 2100:
        return y
    return None


def normalize_class_name(val: Any) -> str:
    """
    반 표기 통일:
    - '1-1반', '1-1', '01-01', '1학년 1반' -> '1-1'
    - '3 5' 같은 것도 '3-5' 정도로 정리
    """
    if val is None:
        return ""

    s = str(val).strip()
    if not s:
        return ""

    # 예: '1학년 3반' -> '1-3'
    m = re.search(r"(\d+)\s*학년\s*(\d+)\s*반", s)
    if m:
        return f"{int(m.group(1))}-{int(m.group(2))}"

    # 예: '01-01' -> '1-1'
    m = re.search(r"(\d+)\s*[-~]\s*(\d+)", s)
    if m:
        g1 = int(m.group(1))
        g2 = int(m.group(2))
        return f"{g1}-{g2}"

    # 예: '1-1반' -> '1-1'
    m = re.search(r"(\d+)\s*-\s*(\d+)", s)
    if m:
        return f"{int(m.group(1))}-{int(m.group(2))}"

    # 예: '1반', '3반'
    m = re.search(r"(\d+)\s*반", s)
    if m:
        # 학년 정보가 없는 '1반'은 그대로 두되,
        # 나중에 학년 정보와 합쳐서 쓸 수 있으므로 숫자만 남긴다.
        return str(int(m.group(1)))

    # 그 외 숫자+문자 섞인 건 일단 원문 유지
    return s


def normalize_grade(val: Any) -> Optional[int]:
    """
    학년 표기 통일:
    - '1', '1학년' -> 1
    - '01' -> 1
    """
    if val is None:
        return None
    s = str(val).strip()
    if not s:
        return None

    # '1학년'
    m = re.search(r"(\d+)\s*학년", s)
    if m:
        try:
            return int(m.group(1))
        except ValueError:
            return None

    # 그냥 숫자
    try:
        return int(s)
    except ValueError:
        return None


def write_text_cell(ws, row: int, col: int, value: Any):
    """openpyxl 셀에 항상 문자열로 기록."""
    cell = ws.cell(row=row, column=col)
    if value is None:
        cell.value = ""
    else:
        cell.value = str(value)
    return cell


def clear_format_workbook_from_row(ws, start_row: int):
    """
    start_row 이전 행은 서식을 그대로 두고,
    start_row~아래쪽은 값과 스타일을 초기화.
    """
    max_row = ws.max_row
    max_col = ws.max_column

    for r in range(start_row, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.value = None
            cell._style = cell._style.__class__()  # reset style


def freeze_panes_and_select(ws, cell_ref: str):
    """
    특정 셀 기준으로 틀 고정을 하고, 선택도 그 셀로 맞춰준다.
    """
    ws.freeze_panes = ws[cell_ref]
    ws.views.selection = [Selection(activeCell=cell_ref, sqref=cell_ref)]


def get_sheet_from_template_data(xlsx_bytes: bytes, sheet_name: str):
    """
    템플릿(.xlsx) 바이너리에서 특정 시트만 복사해서 새 Workbook을 만든다.
    - 여기서는 단순화: load_workbook 후 해당 시트를 사용
    """
    wb = load_workbook(BytesIO(xlsx_bytes))
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"템플릿에 '{sheet_name}' 시트가 없습니다.")
    return wb, wb[sheet_name]


def load_xlsx_as_bytes(path: Path) -> bytes:
    with open(path, "rb") as f:
        return f.read()


# =========================
# L1: domain utils (names / headers / examples)
# =========================

def normalize_korean_name(name: str) -> str:
    """이름 문자열 전처리."""
    s = normalize_text(str(name))
    return s.replace(" ", "")


def make_name_key(grade: Any, name: str) -> str:
    """
    학년 + 이름 조합으로 동명이인 판정용 키 생성.
    - 학년은 normalize_grade를 거치고, None이면 0으로.
    """
    g = normalize_grade(grade)
    g = g if g is not None else 0
    return f"{g}:{normalize_korean_name(name)}"


def bool_from_str(val: Any) -> bool:
    """
    엑셀에서 'Y', 'y', '예', 'TRUE' 등을 True로 인식.
    """
    if val is None:
        return False
    s = str(val).strip().lower()
    if s in ("y", "yes", "true", "1", "예", "ㅇ", "o"):
        return True
    return False


def safe_strip(val: Any) -> str:
    return "" if val is None else str(val).strip()


def detect_header_row(
    rows: Sequence[Sequence[Any]],
    keyword_slots: Dict[str, List[str]],
    min_match_slots: int = 3,
    search_limit: int = 10,
) -> Optional[int]:
    """
    공통 헤더 행 탐지:
    - keyword_slots: {"grade": ["학년"], "class": ["반"], ...}
      → 각 슬롯에서 하나라도 매칭되면 1점
    - 한 행에서 min_match_slots 이상이면 헤더로 인정
    """
    best_row = None
    best_score = 0

    for idx, row in enumerate(rows[:search_limit], start=1):
        score = 0
        line = [normalize_text(str(c)) for c in row]

        for slot, keywords in keyword_slots.items():
            if any(any(text_contains(cell, kw) for kw in keywords) for cell in line):
                score += 1

        if score > best_score:
            best_score = score
            best_row = idx

    if best_row is None or best_score < min_match_slots:
        raise ValueError(
            "인풋 파일에서 헤더를 자동으로 찾지 못했습니다. "
            "헤더 행에 학년/반/이름/NO 등의 키워드가 동시에 3개 이상 있어야 합니다."
        )

    return best_row


def detect_example_and_data_start(
    rows: Sequence[Sequence[Any]],
    header_row: int,
    max_search_rows: int = 10,
) -> Tuple[List[int], int]:
    """
    헤더 아래에서 '예시' 행과 실제 데이터 시작 행을 탐지.
    - 예시: '예시', '예)' 같은 텍스트가 포함되어 있으면 예시 행으로 판단
    - 빈 행은 건너뜀
    """
    example_rows = []
    data_start = header_row + 1
    n = len(rows)

    for r in range(header_row + 1, min(n, header_row + max_search_rows) + 1):
        row = rows[r - 1]
        line = [normalize_text(str(c)) for c in row]
        if not any_cell_has_value(row):
            continue

        if any(text_contains(cell, "예시") or text_contains(cell, "예)") for cell in line):
            example_rows.append(r)
            continue

        data_start = r
        break

    return example_rows, data_start


# 학년/반/이름/NO 등 키워드 정의
FRESHMEN_HEADER_SLOTS = {
    "no": ["no", "번호"],
    "grade": ["학년"],
    "class": ["반"],
    "name": ["성명", "이름"],
    "birth": ["생년월일", "생년월일(6자리)"],
    "id": ["아이디", "id"],
}

TRANSFER_IN_HEADER_SLOTS = {
    "no": ["no", "번호"],
    "grade": ["학년"],
    "class": ["반"],
    "name": ["성명", "이름"],
    "birth": ["생년월일", "생년월일(6자리)"],
    "from_school": ["전출학교", "이전학교"],
}

TRANSFER_OUT_HEADER_SLOTS = {
    "no": ["no", "번호"],
    "grade": ["학년"],
    "class": ["반"],
    "name": ["성명", "이름"],
    "withdraw_class": ["퇴원반", "퇴원반명"],
    "reason": ["사유", "퇴원사유"],
}

ROSTER_HEADER_SLOTS = {
    "no": ["no", "번호"],
    "grade": ["학년"],
    "class": ["반", "현반", "현재반"],
    "name": ["성명", "이름"],
    "id": ["아이디", "id"],
}

TEACHER_HEADER_SLOTS = {
    "no": ["no", "번호"],
    "name": ["성명", "이름"],
    "class": ["담임반", "담당반", "반명"],
    "login_id": ["로그인id", "로그인아이디", "로그인 id"],
}


# =========================
# L2: input readers
# =========================

def read_freshmen_rows(
    path: Path,
    layout_override: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    신입생 명단 읽기.
    - header_row, data_start_row는 자동 탐지하되, layout_override가 있으면 우선 적용
    """
    ensure_xlsx_only(path)
    wb = load_xlsx_only(path)
    ws = wb.active

    rows = list(iter_rows_values(ws, min_row=1))

    if layout_override and "header_row" in layout_override and "data_start_row" in layout_override:
        header_row = layout_override["header_row"]
        data_start_row = layout_override["data_start_row"]
        example_rows = layout_override.get("example_rows", [])
    else:
        header_row = detect_header_row(rows, FRESHMEN_HEADER_SLOTS, min_match_slots=3)
        example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    header = [normalize_text(str(c)) for c in rows[header_row - 1]]

    col_map: Dict[str, int] = {}

    def find_col(keywords: List[str]) -> Optional[int]:
        for idx, cell in enumerate(header, start=1):
            for kw in keywords:
                if text_contains(cell, kw):
                    return idx
        return None

    col_map["no"] = find_col(FRESHMEN_HEADER_SLOTS["no"])
    col_map["grade"] = find_col(FRESHMEN_HEADER_SLOTS["grade"])
    col_map["class"] = find_col(FRESHMEN_HEADER_SLOTS["class"])
    col_map["name"] = find_col(FRESHMEN_HEADER_SLOTS["name"])
    col_map["birth"] = find_col(FRESHMEN_HEADER_SLOTS["birth"])
    col_map["id"] = find_col(FRESHMEN_HEADER_SLOTS["id"])

    missing = [k for k, v in col_map.items() if k in ("grade", "class", "name") and v is None]
    if missing:
        raise ValueError(
            "신입생 파일 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다. 헤더명을 확인해 주세요."
        )

    result = []
    for row_idx in range(data_start_row, len(rows) + 1):
        row = rows[row_idx - 1]
        if not any_cell_has_value(row):
            continue

        grade = row[(col_map["grade"] or 0) - 1] if col_map["grade"] else None
        cls = row[(col_map["class"] or 0) - 1] if col_map["class"] else None
        name = row[(col_map["name"] or 0) - 1] if col_map["name"] else None
        birth = row[(col_map["birth"] or 0) - 1] if col_map["birth"] else None
        std_id = row[(col_map["id"] or 0) - 1] if col_map["id"] else None

        if not all([grade, cls, name]):
            raise ValueError(
                f"신입생 파일 {row_idx}행에서 학년/반/이름 중 비어 있는 값이 있습니다."
            )

        grade_i = normalize_grade(grade)
        class_name = normalize_class_name(cls)
        if not grade_i or not class_name:
            raise ValueError(
                f"신입생 파일 {row_idx}행에서 학년/반 값을 해석하지 못했습니다."
            )

        rec = {
            "row": row_idx,
            "grade": grade_i,
            "class": class_name,
            "name": safe_strip(name),
            "birth": safe_strip(birth),
            "id": safe_strip(std_id),
        }
        result.append(rec)

    layout_info = {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }
    return result, layout_info


def read_transfer_in_rows(
    path: Path,
    layout_override: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    전입생 명단 읽기.
    """
    ensure_xlsx_only(path)
    wb = load_xlsx_only(path)
    ws = wb.active

    rows = list(iter_rows_values(ws, min_row=1))

    if layout_override and "header_row" in layout_override and "data_start_row" in layout_override:
        header_row = layout_override["header_row"]
        data_start_row = layout_override["data_start_row"]
        example_rows = layout_override.get("example_rows", [])
    else:
        header_row = detect_header_row(rows, TRANSFER_IN_HEADER_SLOTS, min_match_slots=3)
        example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    header = [normalize_text(str(c)) for c in rows[header_row - 1]]

    def find_col(keywords: List[str]) -> Optional[int]:
        for idx, cell in enumerate(header, start=1):
            for kw in keywords:
                if text_contains(cell, kw):
                    return idx
        return None

    col_no = find_col(TRANSFER_IN_HEADER_SLOTS["no"])
    col_grade = find_col(TRANSFER_IN_HEADER_SLOTS["grade"])
    col_class = find_col(TRANSFER_IN_HEADER_SLOTS["class"])
    col_name = find_col(TRANSFER_IN_HEADER_SLOTS["name"])
    col_birth = find_col(TRANSFER_IN_HEADER_SLOTS["birth"])
    col_from_school = find_col(TRANSFER_IN_HEADER_SLOTS["from_school"])

    missing = [k for k, v in {
        "grade": col_grade,
        "class": col_class,
        "name": col_name,
    }.items() if v is None]
    if missing:
        raise ValueError(
            "전입생 파일 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다. 헤더명을 확인해 주세요."
        )

    result = []
    for row_idx in range(data_start_row, len(rows) + 1):
        row = rows[row_idx - 1]
        if not any_cell_has_value(row):
            continue

        no = row[col_no - 1] if col_no else None
        grade = row[col_grade - 1] if col_grade else None
        cls = row[col_class - 1] if col_class else None
        name = row[col_name - 1] if col_name else None
        birth = row[col_birth - 1] if col_birth else None
        from_school = row[col_from_school - 1] if col_from_school else None

        if not all([grade, cls, name]):
            raise ValueError(
                f"전입생 파일 {row_idx}행에서 학년/반/이름 중 비어 있는 값이 있습니다."
            )

        grade_i = normalize_grade(grade)
        class_name = normalize_class_name(cls)
        if not grade_i or not class_name:
            raise ValueError(
                f"전입생 파일 {row_idx}행에서 학년/반 값을 해석하지 못했습니다."
            )

        rec = {
            "row": row_idx,
            "no": safe_strip(no),
            "grade": grade_i,
            "class": class_name,
            "name": safe_strip(name),
            "birth": safe_strip(birth),
            "from_school": safe_strip(from_school),
        }
        result.append(rec)

    layout_info = {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }
    return result, layout_info


def read_transfer_out_rows(
    path: Path,
    layout_override: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    전출생 명단 읽기.
    """
    ensure_xlsx_only(path)
    wb = load_xlsx_only(path)
    ws = wb.active

    rows = list(iter_rows_values(ws, min_row=1))

    if layout_override and "header_row" in layout_override and "data_start_row" in layout_override:
        header_row = layout_override["header_row"]
        data_start_row = layout_override["data_start_row"]
        example_rows = layout_override.get("example_rows", [])
    else:
        header_row = detect_header_row(rows, TRANSFER_OUT_HEADER_SLOTS, min_match_slots=3)
        example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    header = [normalize_text(str(c)) for c in rows[header_row - 1]]

    def find_col(keywords: List[str]) -> Optional[int]:
        for idx, cell in enumerate(header, start=1):
            for kw in keywords:
                if text_contains(cell, kw):
                    return idx
        return None

    col_no = find_col(TRANSFER_OUT_HEADER_SLOTS["no"])
    col_grade = find_col(TRANSFER_OUT_HEADER_SLOTS["grade"])
    col_class = find_col(TRANSFER_OUT_HEADER_SLOTS["class"])
    col_name = find_col(TRANSFER_OUT_HEADER_SLOTS["name"])
    col_withdraw_class = find_col(TRANSFER_OUT_HEADER_SLOTS["withdraw_class"])
    col_reason = find_col(TRANSFER_OUT_HEADER_SLOTS["reason"])

    missing = [k for k, v in {
        "grade": col_grade,
        "class": col_class,
        "name": col_name,
    }.items() if v is None]
    if missing:
        raise ValueError(
            "전출생 파일 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다. 헤더명을 확인해 주세요."
        )

    result = []
    for row_idx in range(data_start_row, len(rows) + 1):
        row = rows[row_idx - 1]
        if not any_cell_has_value(row):
            continue

        no = row[col_no - 1] if col_no else None
        grade = row[col_grade - 1] if col_grade else None
        cls = row[col_class - 1] if col_class else None
        name = row[col_name - 1] if col_name else None
        withdraw_class = row[col_withdraw_class - 1] if col_withdraw_class else None
        reason = row[col_reason - 1] if col_reason else None

        if not all([grade, cls, name]):
            raise ValueError(
                f"전출생 파일 {row_idx}행에서 학년/반/이름 중 비어 있는 값이 있습니다."
            )

        grade_i = normalize_grade(grade)
        class_name = normalize_class_name(cls)
        if not grade_i or not class_name:
            raise ValueError(
                f"전출생 파일 {row_idx}행에서 학년/반 값을 해석하지 못했습니다."
            )

        rec = {
            "row": row_idx,
            "no": safe_strip(no),
            "grade": grade_i,
            "class": class_name,
            "name": safe_strip(name),
            "withdraw_class": safe_strip(withdraw_class),
            "reason": safe_strip(reason),
        }
        result.append(rec)

    layout_info = {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }
    return result, layout_info


def read_roster_from_school_folder(
    roster_path: Path,
    layout_override: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    학생명부(.xlsx / .xlsb) 읽기.
    - 현재반/학년/이름/ID
    """
    if not roster_path.exists():
        raise ValueError(f"학생명부 파일을 찾지 못했습니다: {roster_path.name}")

    rows: List[Sequence[Any]] = []

    if is_xlsx(roster_path):
        wb = load_xlsx_only(roster_path)
        ws = wb.active
        rows = list(iter_rows_values(ws, min_row=1))
    elif is_xlsb(roster_path):
        with open_xlsb_workbook(roster_path) as wb:
            with wb.get_sheet(1) as sheet:
                for row in sheet.rows():
                    rows.append([c.v for c in row])
    else:
        raise ValueError(f"학생명부는 .xlsx 또는 .xlsb 형식만 지원합니다: {roster_path.name}")

    if layout_override and "header_row" in layout_override and "data_start_row" in layout_override:
        header_row = layout_override["header_row"]
        data_start_row = layout_override["data_start_row"]
        example_rows = layout_override.get("example_rows", [])
    else:
        header_row = detect_header_row(rows, ROSTER_HEADER_SLOTS, min_match_slots=3)
        example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    header = [normalize_text(str(c)) for c in rows[header_row - 1]]

    def find_col(keywords: List[str]) -> Optional[int]:
        for idx, cell in enumerate(header, start=1):
            for kw in keywords:
                if text_contains(cell, kw):
                    return idx
        return None

    col_no = find_col(ROSTER_HEADER_SLOTS["no"])
    col_grade = find_col(ROSTER_HEADER_SLOTS["grade"])
    col_class = find_col(ROSTER_HEADER_SLOTS["class"])
    col_name = find_col(ROSTER_HEADER_SLOTS["name"])
    col_id = find_col(ROSTER_HEADER_SLOTS["id"])

    missing = [k for k, v in {
        "grade": col_grade,
        "class": col_class,
        "name": col_name,
        "id": col_id,
    }.items() if v is None]
    if missing:
        raise ValueError(
            "학생명부 파일 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다. 헤더명을 확인해 주세요."
        )

    result = []
    for row_idx in range(data_start_row, len(rows) + 1):
        row = rows[row_idx - 1]
        if not any_cell_has_value(row):
            continue

        no = row[col_no - 1] if col_no else None
        grade = row[col_grade - 1] if col_grade else None
        cls = row[col_class - 1] if col_class else None
        name = row[col_name - 1] if col_name else None
        std_id = row[col_id - 1] if col_id else None

        if not all([grade, cls, name, std_id]):
            raise ValueError(
                f"학생명부 {row_idx}행에서 학년/반/이름/ID 중 비어 있는 값이 있습니다."
            )

        grade_i = normalize_grade(grade)
        class_name = normalize_class_name(cls)
        if not grade_i or not class_name:
            raise ValueError(
                f"학생명부 {row_idx}행에서 학년/반 값을 해석하지 못했습니다."
            )

        rec = {
            "row": row_idx,
            "no": safe_strip(no),
            "grade": grade_i,
            "class": class_name,
            "name": safe_strip(name),
            "id": safe_strip(std_id),
        }
        result.append(rec)

    layout_info = {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }
    return result, layout_info


def read_teacher_request_rows(
    path: Path,
    layout_override: Optional[Dict[str, int]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, int]]:
    """
    교사 ID 신청 파일 읽기.
    """
    ensure_xlsx_only(path)
    wb = load_xlsx_only(path)
    ws = wb.active

    rows = list(iter_rows_values(ws, min_row=1))

    if layout_override and "header_row" in layout_override and "data_start_row" in layout_override:
        header_row = layout_override["header_row"]
        data_start_row = layout_override["data_start_row"]
        example_rows = layout_override.get("example_rows", [])
    else:
        header_row = detect_header_row(rows, TEACHER_HEADER_SLOTS, min_match_slots=2)
        example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    header = [normalize_text(str(c)) for c in rows[header_row - 1]]

    def find_col(keywords: List[str]) -> Optional[int]:
        for idx, cell in enumerate(header, start=1):
            for kw in keywords:
                if text_contains(cell, kw):
                    return idx
        return None

    col_no = find_col(TEACHER_HEADER_SLOTS["no"])
    col_name = find_col(TEACHER_HEADER_SLOTS["name"])
    col_class = find_col(TEACHER_HEADER_SLOTS["class"])
    col_login_id = find_col(TEACHER_HEADER_SLOTS["login_id"])

    missing = [k for k, v in {
        "name": col_name,
    }.items() if v is None]
    if missing:
        raise ValueError(
            "교사 ID 신청 파일 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다. 헤더명을 확인해 주세요."
        )

    result = []
    for row_idx in range(data_start_row, len(rows) + 1):
        row = rows[row_idx - 1]
        if not any_cell_has_value(row):
            continue

        no = row[col_no - 1] if col_no else None
        name = row[col_name - 1] if col_name else None
        cls = row[col_class - 1] if col_class else None
        login_id = row[col_login_id - 1] if col_login_id else None

        if not name:
            raise ValueError(
                f"교사 ID 신청 파일 {row_idx}행에서 이름이 비어 있습니다."
            )

        rec = {
            "row": row_idx,
            "no": safe_strip(no),
            "name": safe_strip(name),
            "class": normalize_class_name(cls) if cls else "",
            "login_id": safe_strip(login_id),
        }
        result.append(rec)

    layout_info = {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }
    return result, layout_info


# =========================
# L3: roster / transfer / withdraw core logic
# =========================

def build_name_key_map(records: List[Dict[str, Any]]) -> Dict[str, List[Dict[str, Any]]]:
    """
    학년+이름 키 기준으로 레코드들을 그룹핑.
    """
    m: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for r in records:
        key = make_name_key(r.get("grade"), r.get("name", ""))
        m[key].append(r)
    return m


def merge_freshmen_and_transfer(
    freshmen_rows: List[Dict[str, Any]],
    transfer_in_rows: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """
    신입생 + 전입생을 하나의 리스트로 합친다.
    - is_transfer: 전입 여부
    - from_school: 전입 학교명 (신입생은 "")
    """
    result = []
    for r in freshmen_rows:
        merged = dict(r)
        merged["is_transfer"] = False
        merged["from_school"] = ""
        result.append(merged)

    for r in transfer_in_rows:
        merged = dict(r)
        merged["is_transfer"] = True
        result.append(merged)

    return result


def analyze_transfers_against_roster(
    merged_rows: List[Dict[str, Any]],
    roster_rows: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], Counter]:
    """
    전입생 & 신입생과 현재 학생명부를 비교하여,
    동명이인/중복 여부를 판정하는 정보 부가.
    """
    roster_map = build_name_key_map(roster_rows)
    merged_map = build_name_key_map(merged_rows)

    stats = Counter()
    analyzed = []

    for rec in merged_rows:
        key = make_name_key(rec.get("grade"), rec.get("name", ""))
        roster_matches = roster_map.get(key, [])
        same_name_count_in_merged = len(merged_map.get(key, []))

        rec2 = dict(rec)

        rec2["is_dup_in_merged"] = same_name_count_in_merged >= 2
        rec2["is_exist_in_roster"] = len(roster_matches) > 0
        rec2["is_transfer_dup_with_roster"] = rec["is_transfer"] and len(roster_matches) >= 1

        if rec2["is_exist_in_roster"]:
            stats["exist_in_roster"] += 1
        if rec2["is_dup_in_merged"]:
            stats["dup_in_merged"] += 1
        if rec2["is_transfer_dup_with_roster"]:
            stats["transfer_dup_with_roster"] += 1

        analyzed.append(rec2)

    return analyzed, stats


def normalize_withdraw_class(val: Any, current_class: str) -> str:
    """
    전출 명단에 기재된 퇴원반명이 애매한 경우,
    학생명부의 현재반(current_class)로 보정.
    """
    s = safe_strip(val)
    if not s:
        return current_class

    norm = normalize_class_name(s)
    if "-" not in norm:
        return current_class

    return norm


def build_withdraw_rows(
    transfer_out_rows: List[Dict[str, Any]],
    roster_rows: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], Counter]:
    """
    전출생 명단과 학생명부를 매칭하여 퇴원 처리용 레코드 생성.
    - 퇴원반명은 항상 '현재 학생명부 기준 반명'으로 사용.
    """
    roster_map = build_name_key_map(roster_rows)
    stats = Counter()
    result = []

    for tr in transfer_out_rows:
        key = make_name_key(tr.get("grade"), tr.get("name", ""))
        roster_matches = roster_map.get(key, [])

        rec = dict(tr)
        rec["match_count"] = len(roster_matches)

        if len(roster_matches) == 0:
            rec["status"] = "hold"
            rec["reason_detail"] = "학생명부에서 일치하는 학생을 찾지 못했습니다."
            stats["hold_no_match"] += 1
        elif len(roster_matches) >= 2:
            rec["status"] = "hold"
            rec["reason_detail"] = "학생명부에서 동명이인이 여럿 발견되었습니다."
            stats["hold_multi_match"] += 1
        else:
            roster_rec = roster_matches[0]
            current_class = roster_rec.get("class", "")

            # 퇴원반명은 무조건 명부 기준 현재반으로
            rec["withdraw_class"] = normalize_withdraw_class(
                rec.get("withdraw_class"), current_class
            )
            rec["status"] = "done"
            rec["reason_detail"] = ""
            stats["done"] += 1

        result.append(rec)

    return result, stats


# =========================
# L4: output writers
# =========================

FILL_DUP = PatternFill(start_color="FFF9E79F", end_color="FFF9E79F", fill_type="solid")
FILL_TRANSFER = PatternFill(start_color="FFFAD7A0", end_color="FFFAD7A0", fill_type="solid")
FILL_WITHDRAW = PatternFill(start_color="FFEBDEF0", end_color="FFEBDEF0", fill_type="solid")


def make_register_class_name(kind_prefix: str, grade: int, class_name: str) -> str:
    """
    등록파일 반명: '1-1' 또는 '1-1-1'처럼 표현.
    - kind_prefix가 있으면 앞에 붙임 (예: 'E1-1')
    """
    if kind_prefix:
        return f"{kind_prefix}{grade}-{class_name}"
    return f"{grade}-{class_name}"


def build_register_workbook(
    template_path: Path,
    merged_rows: List[Dict[str, Any]],
    roster_rows: List[Dict[str, Any]],
    school_name: str,
    year_str: str,
) -> Tuple[Any, Dict[str, Any]]:
    """
    등록작업파일(.xlsx)을 템플릿 기반으로 생성.
    - 학생/교사 ID 생성까지 포함.
    """
    tpl_bytes = load_xlsx_as_bytes(template_path)
    wb = load_workbook(BytesIO(tpl_bytes))
    if "학생" not in wb.sheetnames:
        raise ValueError("등록 템플릿에 '학생' 시트가 없습니다.")
    if "교사" not in wb.sheetnames:
        raise ValueError("등록 템플릿에 '교사' 시트가 없습니다.")

    ws_students = wb["학생"]
    ws_teachers = wb["교사"]

    start_row = 5
    clear_format_workbook_from_row(ws_students, start_row)

    roster_map = build_name_key_map(roster_rows)

    for idx, rec in enumerate(merged_rows, start=1):
        row = start_row + idx - 1

        gradestr = rec.get("grade")
        class_name = rec.get("class")
        name = rec.get("name")
        from_school = rec.get("from_school", "")
        is_transfer = rec.get("is_transfer", False)

        class_disp = make_register_class_name("", gradestr, class_name)

        key = make_name_key(rec.get("grade"), name)
        exists_in_roster = len(roster_map.get(key, [])) > 0

        kind = "전입생" if is_transfer else "신입생"
        status = "대상"
        if exists_in_roster:
            status = "명부중복"

        write_text_cell(ws_students, row, 1, idx)
        write_text_cell(ws_students, row, 2, gradestr)
        write_text_cell(ws_students, row, 3, class_disp)
        write_text_cell(ws_students, row, 4, name)
        write_text_cell(ws_students, row, 5, from_school)
        write_text_cell(ws_students, row, 6, status)

    freeze_panes_and_select(ws_students, "A5")

    info = {
        "student_count": len(merged_rows),
    }

    return wb, info


def build_withdraw_workbook(
    template_path: Path,
    withdraw_rows: List[Dict[str, Any]],
    school_name: str,
    year_str: str,
) -> Tuple[Any, Dict[str, Any]]:
    """
    퇴원(전출) 작업파일(.xlsx) 생성.
    """
    tpl_bytes = load_xlsx_as_bytes(template_path)
    wb = load_workbook(BytesIO(tpl_bytes))
    if "퇴원" not in wb.sheetnames:
        raise ValueError("퇴원 템플릿에 '퇴원' 시트가 없습니다.")

    ws_withdraw = wb["퇴원"]
    start_row = 5
    clear_format_workbook_from_row(ws_withdraw, start_row)

    done_count = 0
    hold_count = 0

    for idx, rec in enumerate(withdraw_rows, start=1):
        row = start_row + idx - 1

        status = rec.get("status", "")
        name = rec.get("name", "")
        grade = rec.get("grade", "")
        withdraw_class = rec.get("withdraw_class", "")
        reason = rec.get("reason", "")

        write_text_cell(ws_withdraw, row, 1, idx)
        write_text_cell(ws_withdraw, row, 2, grade)
        write_text_cell(ws_withdraw, row, 3, withdraw_class)
        write_text_cell(ws_withdraw, row, 4, name)
        write_text_cell(ws_withdraw, row, 5, reason)

        if status == "done":
            done_count += 1
            for c in range(1, 6):
                ws_withdraw.cell(row=row, column=c).fill = FILL_WITHDRAW
        else:
            hold_count += 1

    freeze_panes_and_select(ws_withdraw, "A5")

    info = {
        "withdraw_done": done_count,
        "withdraw_hold": hold_count,
    }
    return wb, info


def build_notice_student_sheet(
    wb,
    merged_rows: List[Dict[str, Any]],
    roster_rows: List[Dict[str, Any]],
):
    if "학생" not in wb.sheetnames:
        raise ValueError("안내 템플릿에 '학생' 시트가 없습니다.")

    ws_notice = wb["학생"]

    start_row = 5
    clear_format_workbook_from_row(ws_notice, start_row)

    roster_map = build_name_key_map(roster_rows)

    analyzed, stats = analyze_transfers_against_roster(merged_rows, roster_rows)

    cur_row = start_row
    running_no = 1

    for rec in analyzed:
        key = make_name_key(rec.get("grade"), rec.get("name", ""))

        dup_flag = rec["is_dup_in_merged"]
        if rec["is_transfer"] and rec.get("is_transfer_dup_with_roster"):
            dup_flag = True

        row_cells = [ws_notice.cell(row=cur_row, column=c) for c in range(1, 7)]

        if rec["is_transfer"]:
            for cell in row_cells:
                cell.fill = FILL_TRANSFER

        if dup_flag:
            for cell in row_cells:
                cell.fill = FILL_DUP

        cell_no = write_text_cell(ws_notice, cur_row, 1, running_no)
        cell_grade = write_text_cell(ws_notice, cur_row, 2, rec["grade"])
        cell_class = write_text_cell(ws_notice, cur_row, 3, rec["class"])
        cell_name = write_text_cell(ws_notice, cur_row, 4, rec["name"])
        cell_id = write_text_cell(ws_notice, cur_row, 5, "")
        cell_type = write_text_cell(ws_notice, cur_row, 6, "전입" if rec["is_transfer"] else "신입")

        running_no += 1
        cur_row += 1

    freeze_panes_and_select(ws_notice, "A5")

    return {
        "transfer_in_done": stats.get("exist_in_roster", 0),
        "transfer_in_hold": stats.get("dup_in_merged", 0) + stats.get("transfer_dup_with_roster", 0),
    }


def build_notice_teacher_sheet(
    wb,
    teacher_rows: List[Dict[str, Any]],
):
    if "교사" not in wb.sheetnames:
        raise ValueError("안내 템플릿에 '교사' 시트가 없습니다.")

    ws_t = wb["교사"]
    start_row = 5
    clear_format_workbook_from_row(ws_t, start_row)

    cur_row = start_row
    running_no = 1

    for rec in teacher_rows:
        write_text_cell(ws_t, cur_row, 1, running_no)
        write_text_cell(ws_t, cur_row, 2, rec.get("name", ""))
        write_text_cell(ws_t, cur_row, 3, rec.get("class", ""))
        write_text_cell(ws_t, cur_row, 4, rec.get("login_id", ""))

        running_no += 1
        cur_row += 1

    freeze_panes_and_select(ws_t, "A5")

    return {
        "teacher_count": len(teacher_rows),
    }


# =========================
# L5: orchestrator (scan / execute)
# =========================

def get_project_dirs(work_root: Path) -> Dict[str, Path]:
    work_root = work_root.resolve()

    resources_candidates = list(work_root.glob("resources")) + list(work_root.glob("*/resources"))
    if not resources_candidates:
        raise ValueError("작업 루트 하위에서 'resources' 폴더를 찾지 못했습니다.")
    if len(resources_candidates) >= 2:
        raise ValueError("작업 루트에 'resources' 폴더가 두 개 이상입니다. 하나만 남겨주세요.")

    resources_dir = resources_candidates[0]

    db_dir = resources_dir / "DB"
    templates_dir = resources_dir / "templates"
    notices_dir = resources_dir / "notices"

    return {
        "work_root": work_root,
        "resources_dir": resources_dir,
        "db_dir": db_dir,
        "templates_dir": templates_dir,
        "notices_dir": notices_dir,
    }


def find_school_folder(
    work_root: Path,
    school_name: str,
) -> Optional[Path]:
    school_dirs = [d for d in work_root.iterdir() if d.is_dir() and not d.name.startswith("_") and d.name != "resources"]

    matches = []
    for d in school_dirs:
        if text_contains(d.name, school_name):
            matches.append(d)

    if not matches:
        return None

    if len(matches) >= 2:
        raise ValueError(
            f"작업 루트에서 '{school_name}'을(를) 포함하는 학교 폴더가 두 개 이상입니다: "
            + ", ".join(d.name for d in matches)
        )

    return matches[0]


def find_templates(templates_dir: Path) -> Tuple[Optional[Path], Optional[Path], List[str]]:
    reg_tpl_candidates = list(templates_dir.glob("*등록*")) + list(templates_dir.glob("*등록작업파일*"))
    notice_tpl_candidates = list(templates_dir.glob("*안내*"))

    errors: List[str] = []
    reg = []
    notice = []

    for p in reg_tpl_candidates:
        if is_xlsx(p):
            reg.append(p)
    for p in notice_tpl_candidates:
        if is_xlsx(p):
            notice.append(p)

    if len(reg) == 0:
        errors.append("[templates] 폴더에서 '등록' 템플릿을 찾지 못했습니다. (파일명에 '등록' 포함)")
    elif len(reg) > 1:
        errors.append("[templates] 폴더에 '등록' 템플릿이 여러 개입니다.")

    if len(notice) == 0:
        errors.append("[templates] 폴더에서 '안내' 템플릿을 찾지 못했습니다. (파일명에 '안내' 포함)")
    elif len(notice) > 1:
        errors.append("[templates] 폴더에 '안내' 템플릿이 여러 개입니다.")

    if errors:
        return None, None, errors

    return reg[0], notice[0], []

# =========================
# Public API for UI layer (Streamlit / PyQt 등)
# =========================


def scan_work_root(work_root: Path) -> Dict[str, Any]:
    """
    작업 루트에서 resources/DB, resources/templates, resources/notices, 학교 폴더 구조를 점검.
    """
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    result: Dict[str, Any] = {
        "ok": False,
        "logs": logs,
        "work_root": None,
        "resources_dir": None,
        "db_dir": None,
        "templates_dir": None,
        "notices_dir": None,
        "errors": [],
    }

    try:
        dirs = get_project_dirs(work_root)
        work_root = dirs["work_root"]
        resources_dir = dirs["resources_dir"]
        db_dir = dirs["db_dir"]
        templates_dir = dirs["templates_dir"]
        notices_dir = dirs["notices_dir"]

        result["work_root"] = work_root
        result["resources_dir"] = resources_dir
        result["db_dir"] = db_dir
        result["templates_dir"] = templates_dir
        result["notices_dir"] = notices_dir

        errors: List[str] = []

        if not db_dir.exists():
            errors.append("resources/DB 폴더가 없습니다.")
        else:
            db_files = list(db_dir.glob("*.xlsb"))
            if len(db_files) == 0:
                errors.append("DB 폴더에 .xlsb 파일이 없습니다.")
            elif len(db_files) >= 2:
                errors.append("DB 폴더에 .xlsb 파일이 두 개 이상입니다. 하나만 남겨주세요.")

        if not templates_dir.exists():
            errors.append("resources/templates 폴더가 없습니다.")
        else:
            reg_tpl, notice_tpl, tpl_errors = find_templates(templates_dir)
            if tpl_errors:
                errors.extend(tpl_errors)

        if not notices_dir.exists():
            errors.append("resources/notices 폴더가 없습니다.")

        if errors:
            result["errors"] = errors
            log("[ERROR] 작업 루트 구조 점검 중 오류가 발생했습니다.")
            for e in errors:
                log(f"[ERROR] {e}")
            return result

        result["ok"] = True
        log("[OK] 작업 루트 구조 점검 통과")
        return result

    except Exception as e:
        log(f"[ERROR] scan_work_root 실행 중 예외 발생: {e}")
        result["errors"] = [str(e)]
        return result


def scan_pipeline(
    work_root: Path,
    school_name: str,
    school_start_date: date,
    work_date: date,
    roster_basis_date: Optional[date] = None,
) -> ScanResult:
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    sr = ScanResult(ok=False, logs=logs)

    try:
        dirs = get_project_dirs(work_root)
        work_root = dirs["work_root"]
        resources_dir = dirs["resources_dir"]
        db_dir = dirs["db_dir"]
        templates_dir = dirs["templates_dir"]
        notices_dir = dirs["notices_dir"]

        sr.work_root = work_root
        sr.resources_dir = resources_dir
        sr.db_dir = db_dir
        sr.templates_dir = templates_dir
        sr.notices_dir = notices_dir

        db_files = list(db_dir.glob("*.xlsb"))
        if len(db_files) != 1:
            raise ValueError("DB 폴더에는 .xlsb 파일이 정확히 1개 있어야 합니다.")
        db_path = db_files[0]
        log(f"[OK] DB 검증 통과 | 사용 파일: {db_path.name}")
        sr.db_ok = True

        if roster_basis_date is None:
            roster_basis_date = work_date

        school_folder = find_school_folder(work_root, school_name)
        if not school_folder:
            raise ValueError(f"작업 루트에서 '{school_name}' 학교 폴더를 찾지 못했습니다.")
        sr.school_folder = school_folder
        sr.school_name = school_name

        log(f"[OK] 학교 폴더 매칭: {school_folder.name}")

        work_dir = school_folder / "작업"
        if not work_dir.exists():
            raise ValueError(f"학교 폴더 하위에 '작업' 폴더가 없습니다: {school_folder.name}")

        sr.work_dir = work_dir

        all_files = list(work_dir.glob("*.xlsx")) + list(work_dir.glob("*.xlsb"))
        log(f"[DEBUG] input files: {[p.name for p in all_files]}")

        freshmen_candidates = [p for p in all_files if text_contains(p.name, "신입") or text_contains(p.name, "신입생")]
        transfer_in_candidates = [p for p in all_files if text_contains(p.name, "전입")]
        transfer_out_candidates = [p for p in all_files if text_contains(p.name, "전출") or text_contains(p.name, "퇴원")]
        roster_candidates = [p for p in all_files if text_contains(p.name, "학생명부")]
        teacher_candidates = [p for p in all_files if text_contains(p.name, "교사") or text_contains(p.name, "교직원")]

        def pick_latest(files: List[Path]) -> Optional[Path]:
            if not files:
                return None
            return max(files, key=lambda p: p.stat().st_mtime)

        sr.freshmen_file = pick_latest(freshmen_candidates)
        sr.transfer_in_file = pick_latest(transfer_in_candidates)
        sr.transfer_out_file = pick_latest(transfer_out_candidates)
        sr.roster_file = pick_latest(roster_candidates)
        sr.teacher_request_file = pick_latest(teacher_candidates)

        if sr.freshmen_file:
            log(f"[OK] 신입생: {sr.freshmen_file.name}")
        else:
            log("[INFO] 신입생 파일 없음")

        if sr.transfer_in_file:
            log(f"[OK] 전입생: {sr.transfer_in_file.name}")
        else:
            log("[INFO] 전입생 파일 없음")

        if sr.transfer_out_file:
            log(f"[OK] 전출생: {sr.transfer_out_file.name}")
        else:
            log("[INFO] 전출생 파일 없음")

        if sr.roster_file:
            log(f"[OK] 학생명부: {sr.roster_file.name}")
        else:
            log("[INFO] 학생명부 파일 없음")

        if sr.teacher_request_file:
            log(f"[OK] 교사 ID 신청: {sr.teacher_request_file.name}")
        else:
            log("[INFO] 교사 ID 신청 파일 없음")

        reg_tpl, notice_tpl, tpl_errors = find_templates(templates_dir)
        if tpl_errors:
            for e in tpl_errors:
                log(f"[ERROR] {e}")
            raise ValueError("등록/안내 템플릿을 올바르게 찾지 못했습니다.")

        sr.reg_template = reg_tpl
        sr.notice_template = notice_tpl
        sr.templates_ok = True
        log(f"[OK] 등록 템플릿: {reg_tpl.name}")
        log(f"[OK] 안내 템플릿: {notice_tpl.name}")

        if sr.freshmen_file:
            _, layout = read_freshmen_rows(sr.freshmen_file)
            sr.freshmen_layout = layout
            log(f"[DEBUG] 신입생 data_start_row={layout}")

        if sr.transfer_in_file:
            _, layout = read_transfer_in_rows(sr.transfer_in_file)
            sr.transfer_in_layout = layout
            log(f"[DEBUG] 전입생 data_start_row={layout}")

        if sr.transfer_out_file:
            _, layout = read_transfer_out_rows(sr.transfer_out_file)
            sr.transfer_out_layout = layout
            log(f"[DEBUG] 전출생 data_start_row={layout}")

        if sr.roster_file:
            _, layout = read_roster_from_school_folder(sr.roster_file)
            sr.roster_layout = layout
            log(f"[DEBUG] 학생명부 data_start_row={layout}")

        if sr.teacher_request_file:
            _, layout = read_teacher_request_rows(sr.teacher_request_file)
            sr.teacher_layout = layout
            log(f"[DEBUG] 교사 data_start_row={layout}")

        has_students = sr.freshmen_file or sr.transfer_in_file
        has_roster_and_out = sr.roster_file and sr.transfer_out_file
        has_teacher = sr.teacher_request_file

        if not has_students and not has_roster_and_out and not has_teacher:
            sr.ok = False
            sr.can_execute = False
            sr.message = "실행할 대상(신입/전입/전출/교사)이 없습니다."
            log("[WARN] 실행 대상이 없습니다.")
        else:
            sr.ok = True
            sr.can_execute = True
            sr.message = "실행 가능합니다."
            log("[OK] 실행 가능 상태입니다.")

        return sr

    except Exception as e:
        log(f"[ERROR] scan_pipeline 실행 중 예외 발생: {e}")
        sr.ok = False
        sr.can_execute = False
        sr.message = str(e)
        return sr


def detect_input_layout(path: Path, kind: str) -> Dict[str, int]:
    wb = load_xlsx_only(path)
    ws = wb.active
    rows = list(iter_rows_values(ws, min_row=1))

    if kind == "freshmen":
        header_row = detect_header_row(rows, FRESHMEN_HEADER_SLOTS, min_match_slots=3)
    elif kind == "transfer_in":
        header_row = detect_header_row(rows, TRANSFER_IN_HEADER_SLOTS, min_match_slots=3)
    elif kind == "transfer_out":
        header_row = detect_header_row(rows, TRANSFER_OUT_HEADER_SLOTS, min_match_slots=3)
    elif kind == "roster":
        header_row = detect_header_row(rows, ROSTER_HEADER_SLOTS, min_match_slots=3)
    elif kind == "teacher":
        header_row = detect_header_row(rows, TEACHER_HEADER_SLOTS, min_match_slots=2)
    else:
        raise ValueError(f"알 수 없는 kind: {kind}")

    example_rows, data_start_row = detect_example_and_data_start(rows, header_row)

    return {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "example_rows": example_rows,
    }


def execute_pipeline(
    scan: ScanResult,
    work_date: date,
    school_start_date: Optional[date] = None,
    layout_overrides: Optional[Dict[str, Dict[str, int]]] = None,
) -> PipelineResult:
    """
    scan 결과를 기반으로 등록파일 + 안내파일을 한 번에 생성.
    - 신입생만 있어도 동작
    - 전입/전출/교사 파일이 없으면 그 부분은 자동으로 스킵
    - 전출은 학생명부 + 개학일이 모두 있어야 처리
    """
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    layout_overrides = layout_overrides or {}

    try:
        if not scan.ok:
            raise ValueError("scan 결과가 ok=False 입니다. 스캔 단계 오류를 먼저 확인해 주세요.")

        school_name = scan.school_name
        year_str = scan.year_str
        year_int = scan.year_int or int(year_str)

        log(f"[INFO] 실행 시작 | 학교={school_name}, 학년도={year_int}")
        log(f"[INFO] 작업 폴더: {scan.work_dir}")

        outputs: List[Path] = []

        merged_rows: List[Dict[str, Any]] = []
        roster_rows: List[Dict[str, Any]] = []
        withdraw_rows: List[Dict[str, Any]] = []
        teacher_rows: List[Dict[str, Any]] = []

        transfer_in_done = 0
        transfer_in_hold = 0
        transfer_out_done = 0
        transfer_out_hold = 0
        withdraw_done = 0
        withdraw_hold = 0

        if scan.roster_file:
            roster_rows, _ = read_roster_from_school_folder(
                scan.roster_file,
                layout_overrides.get("roster"),
            )
            log(f"[OK] 학생명부 로딩 완료: {len(roster_rows)}명")

        freshmen_rows: List[Dict[str, Any]] = []
        transfer_in_rows: List[Dict[str, Any]] = []

        if scan.freshmen_file:
            freshmen_rows, _ = read_freshmen_rows(
                scan.freshmen_file,
                layout_overrides.get("freshmen"),
            )
            log(f"[OK] 신입생 로딩 완료: {len(freshmen_rows)}명")

        if scan.transfer_in_file:
            transfer_in_rows, _ = read_transfer_in_rows(
                scan.transfer_in_file,
                layout_overrides.get("transfer_in"),
            )
            log(f"[OK] 전입생 로딩 완료: {len(transfer_in_rows)}명")

        if freshmen_rows or transfer_in_rows:
            merged_rows = merge_freshmen_and_transfer(freshmen_rows, transfer_in_rows)
            log(f"[INFO] 신입+전입 병합: 총 {len(merged_rows)}명")

        if scan.transfer_out_file and roster_rows:
            transfer_out_rows, _ = read_transfer_out_rows(
                scan.transfer_out_file,
                layout_overrides.get("transfer_out"),
            )
            log(f"[OK] 전출생 로딩 완료: {len(transfer_out_rows)}명")

            withdraw_rows, wstats = build_withdraw_rows(transfer_out_rows, roster_rows)
            withdraw_done = wstats.get("done", 0)
            withdraw_hold = wstats.get("hold_no_match", 0) + wstats.get("hold_multi_match", 0)
            log(f"[INFO] 전출 처리 결과: done={withdraw_done}, hold={withdraw_hold}")

        if scan.teacher_request_file:
            teacher_rows, _ = read_teacher_request_rows(
                scan.teacher_request_file,
                layout_overrides.get("teacher"),
            )
            log(f"[OK] 교사 ID 신청 로딩 완료: {len(teacher_rows)}명")

        if merged_rows:
            reg_tpl = scan.reg_template
            notice_tpl = scan.notice_template

            if not reg_tpl or not notice_tpl:
                raise ValueError("등록/안내 템플릿 경로가 scan 결과에 없습니다.")

            reg_wb, reg_info = build_register_workbook(
                reg_tpl,
                merged_rows,
                roster_rows,
                school_name,
                year_str,
            )

            reg_out_path = scan.work_dir / f"{school_name}_등록작업파일.xlsx"
            backup_if_exists(reg_out_path)
            reg_wb.save(reg_out_path)
            outputs.append(reg_out_path)
            log(f"[DONE] 등록작업파일 생성: {reg_out_path.name}")

            notice_bytes = load_xlsx_as_bytes(notice_tpl)
            notice_wb = load_workbook(BytesIO(notice_bytes))

            st_info = build_notice_student_sheet(notice_wb, merged_rows, roster_rows)

            if teacher_rows:
                t_info = build_notice_teacher_sheet(notice_wb, teacher_rows)
            else:
                t_info = {"teacher_count": 0}

            transfer_in_done = st_info.get("transfer_in_done", 0)
            transfer_in_hold = st_info.get("transfer_in_hold", 0)

            notice_out_path = scan.work_dir / f"{school_name}_신입생,전입생,교직원_ID,PW안내.xlsx"
            backup_if_exists(notice_out_path)
            notice_wb.save(notice_out_path)
            outputs.append(notice_out_path)
            log(f"[DONE] 안내파일 생성: {notice_out_path.name}")
        else:
            log("[INFO] 신입/전입이 없으므로 등록/안내파일 생성 스킵")

        if withdraw_rows:
            reg_tpl = scan.reg_template
            if not reg_tpl:
                raise ValueError("등록 템플릿 경로가 scan 결과에 없습니다.")

            withdraw_tpl = scan.templates_dir / "퇴원작업파일.xlsx"
            if not withdraw_tpl.exists():
                withdraw_tpl = reg_tpl

            withdraw_wb, w_info = build_withdraw_workbook(
                withdraw_tpl,
                withdraw_rows,
                school_name,
                year_str,
            )

            withdraw_out_path = scan.work_dir / f"{school_name}_퇴원작업파일.xlsx"
            backup_if_exists(withdraw_out_path)
            withdraw_wb.save(withdraw_out_path)
            outputs.append(withdraw_out_path)
            log(f"[DONE] 퇴원작업파일 생성: {withdraw_out_path.name}")
        else:
            log("[INFO] 전출 대상이 없으므로 퇴원파일 생성 스킵")

        result = PipelineResult(
            ok=True,
            outputs=outputs,
            logs=logs,
            transfer_in_done=transfer_in_done,
            transfer_in_hold=transfer_in_hold,
            transfer_out_done=transfer_out_done,
            transfer_out_hold=transfer_out_hold,
            withdraw_done=withdraw_done,
            withdraw_hold=withdraw_hold,
        )
        log("[OK] 실행 완료")
        return result

    except Exception as e:
        log(f"[ERROR] {e}")
        return PipelineResult(ok=False, outputs=[], logs=logs)


def run_pipeline(
    work_root: Path,
    school_name: str,
    school_start_date: date,
    work_date: date,
    layout_overrides: Optional[Dict[str, Dict[str, int]]] = None,
    roster_basis_date: Optional[date] = None,
) -> PipelineResult:
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    school_name = (school_name or "").strip()

    if not school_name:
        log("[ERROR] 학교명이 비어 있습니다.")
        return PipelineResult(ok=False, outputs=[], logs=logs)

    try:
        scan = scan_pipeline(work_root, school_name, school_start_date, work_date, roster_basis_date)
        logs.extend(scan.logs)

        if not scan.ok:
            log("[ERROR] 스캔 단계에서 오류가 발생하여 실행을 중단합니다.")
            return PipelineResult(ok=False, outputs=[], logs=logs)

        if not scan.can_execute:
            msg = scan.message or "scan.can_execute=False 상태입니다."
            log(f"[ERROR] 실행 불가 상태입니다. ({msg})")
            return PipelineResult(ok=False, outputs=[], logs=logs)

        result = execute_pipeline(scan, work_date, school_start_date, layout_overrides)
        logs.extend(result.logs)

        return PipelineResult(
            ok=result.ok,
            outputs=result.outputs,
            logs=logs,
            transfer_in_done=result.transfer_in_done,
            transfer_in_hold=result.transfer_in_hold,
            transfer_out_done=result.transfer_out_done,
            transfer_out_hold=result.transfer_out_hold,
            withdraw_done=result.withdraw_done,
            withdraw_hold=result.withdraw_hold,
        )

    except Exception as e:
        log(f"[ERROR] run_pipeline 실행 중 예외 발생: {e}")
        return PipelineResult(ok=False, outputs=[], logs=logs)