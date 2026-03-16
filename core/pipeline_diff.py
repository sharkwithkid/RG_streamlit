from __future__ import annotations

from logging import log
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from numpy import diff
from openpyxl import Workbook

from core.pipeline_main import (
    PipelineResult,
    get_project_dirs,
    school_exists_in_db,
    load_roster_sheet,
    parse_roster_year_from_filename,
    safe_load_workbook,
    ensure_xlsx_only,
    backup_if_exists,
    write_text_cell,
    clear_format_workbook_from_row,
    reset_view_to_a1,
    normalize_name,
    normalize_name_key,
    _build_header_slot_map,
    _detect_header_row_generic,
)
from core.utils import text_contains


# =========================
# Result types
# =========================

@dataclass
class DiffScanResult:
    ok: bool = False
    logs: List[str] = field(default_factory=list)

    school_name: str = ""
    year_str: str = ""
    year_int: int = 0

    project_root: Path = Path(".")
    input_dir: Path = Path(".")
    output_dir: Path = Path(".")

    db_path: Optional[Path] = None
    roster_path: Optional[Path] = None
    roster_year: Optional[int] = None

    compare_file: Optional[Path] = None
    template_transfer_in: Optional[Path] = None
    template_transfer_out: Optional[Path] = None

    compare_layout: Optional[Dict[str, Any]] = None

    missing_fields: List[str] = field(default_factory=list)
    can_execute: bool = False

    roster_basis_date: Optional[date] = None
    school_start_date: Optional[date] = None
    work_date: Optional[date] = None
    ref_grade_shift: int = 0


@dataclass
class DiffPipelineResult:
    ok: bool
    outputs: List[Path]
    logs: List[str]

    transfer_in_done: int = 0
    transfer_in_hold: int = 0
    transfer_out_done: int = 0
    transfer_out_hold: int = 0


# =========================
# Constants
# =========================

# 전출 제외 대상
EXCLUDED_CLASS_KEYWORDS = [
    "선생님반",
    "유치원반",
    "선생님자녀반",
    "테스트반",
]

COMPARE_FILE_KEYWORDS = [
    "명렬표",
    "명렬",
    "재학생",
    "학생명단",
    "학생 명단",
]

DIFF_TRANSFER_IN_TEMPLATE_KEYWORDS = ["전입생"]
DIFF_TRANSFER_OUT_TEMPLATE_KEYWORDS = ["전출생"]

COMPARE_HEADER_SLOTS = {
    "grade": ["학년"],
    "class": ["반", "학급"],
    "name": ["이름", "성명", "학생이름"],
}

TARGET_GRADES = set(range(2, 7))


# =========================
# Header / Layout
# =========================

def detect_header_row_compare(ws) -> int:
    """
    비교용 재학생 명렬표 헤더 탐지.
    - 필수는 학년, 이름
    - 반은 보통 오지만 없어도 허용
    """
    try:
        return _detect_header_row_generic(
            ws,
            COMPARE_HEADER_SLOTS,
            max_search_row=15,
            max_col=10,
            min_match_slots=2,
        )
    except Exception:
        raise ValueError(
            "[오류] 재학생 명렬표 파일에서 헤더를 자동으로 찾지 못했습니다. "
            "'학년', '이름' 헤더가 있어야 합니다."
        )


def detect_compare_input_layout(xlsx_path: Path) -> Dict[str, Any]:
    ensure_xlsx_only(xlsx_path)
    wb = safe_load_workbook(xlsx_path, data_only=True)
    ws = wb.worksheets[0]

    header_row = detect_header_row_compare(ws)
    slot_cols = _build_header_slot_map(ws, header_row, COMPARE_HEADER_SLOTS)

    name_col = slot_cols.get("name")
    if name_col is None:
        raise ValueError("[오류] 재학생 명렬표 헤더에서 이름 열을 찾지 못했습니다.")

    data_start_row = header_row + 1
    while data_start_row <= ws.max_row:
        vals = [ws.cell(row=data_start_row, column=c).value for c in range(1, min(ws.max_column, 10) + 1)]
        if any(v is not None and str(v).strip() != "" for v in vals):
            break
        data_start_row += 1

    if data_start_row > ws.max_row:
        raise ValueError("[오류] 재학생 명렬표에서 데이터 시작 행을 찾지 못했습니다.")

    return {
        "header_row": header_row,
        "data_start_row": data_start_row,
        "slot_cols": slot_cols,
    }


# =========================
# Template finders
# =========================

def find_diff_templates(template_dir: Path) -> Tuple[Optional[Path], Optional[Path], List[str]]:
    """
    resources/templates 폴더에서
    - 파일명에 '전입생' 포함된 템플릿 1개
    - 파일명에 '전출생' 포함된 템플릿 1개
    를 찾는다.
    """
    template_dir = Path(template_dir).resolve()
    if not template_dir.exists():
        return None, None, [f"[오류] templates 폴더가 없습니다: {template_dir}"]

    xlsx_files = [
        p for p in template_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
    ]
    if not xlsx_files:
        return None, None, [f"[오류] templates 폴더에 .xlsx 파일이 없습니다: {template_dir}"]

    transfer_in_files = [p for p in xlsx_files if "전입생" in p.stem]
    transfer_out_files = [p for p in xlsx_files if "전출생" in p.stem]

    errors: List[str] = []

    if len(transfer_in_files) == 0:
        errors.append("[오류] templates 폴더에서 '전입생' 템플릿을 찾지 못했습니다.")
    elif len(transfer_in_files) > 1:
        errors.append("[오류] templates 폴더에 '전입생' 템플릿이 여러 개입니다.")

    if len(transfer_out_files) == 0:
        errors.append("[오류] templates 폴더에서 '전출생' 템플릿을 찾지 못했습니다.")
    elif len(transfer_out_files) > 1:
        errors.append("[오류] templates 폴더에 '전출생' 템플릿이 여러 개입니다.")

    if errors:
        return None, None, errors

    return transfer_in_files[0], transfer_out_files[0], []


# =========================
# Compare file finder
# =========================

def find_compare_file(input_dir: Path) -> Optional[Path]:
    """
    학교 폴더 안 xlsx 중에서 비교용 재학생 명렬표 파일 1개를 찾는다.
    1차: 파일명 키워드 후보 수집
    2차: 헤더 구조 검증
    """
    if not input_dir.exists():
        return None

    xlsx_files = [
        p for p in input_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
    ]
    if not xlsx_files:
        return None

    keyword_candidates = [
        p for p in xlsx_files
        if any(text_contains(p.name, kw) for kw in COMPARE_FILE_KEYWORDS)
    ]

    candidates = keyword_candidates if keyword_candidates else xlsx_files

    valid: List[Path] = []
    for p in candidates:
        try:
            detect_compare_input_layout(p)
            valid.append(p)
        except Exception:
            continue

    if len(valid) == 0:
        return None
    if len(valid) > 1:
        raise ValueError(f"[오류] 비교용 재학생 명렬표 후보가 여러 개입니다: {[p.name for p in valid]}")
    return valid[0]


# =========================
# Normalize helpers
# =========================

def is_excluded_misc_class(raw: Any) -> bool:
    if raw is None:
        return False

    s = str(raw).strip()
    if not s:
        return False

    s = re.sub(r"\s+", "", s)

    return any(text_contains(s, kw) for kw in EXCLUDED_CLASS_KEYWORDS)


def parse_grade_int(raw: Any) -> Optional[int]:
    if raw is None:
        return None
    s = str(raw).strip()
    if not s:
        return None
    m = re.search(r"\d+", s)
    if not m:
        return None
    return int(m.group(0))


def normalize_class_value(raw: Any) -> str:
    """
    비교용 파일/명부 공통 반 표기 정규화.
    - 없으면 ""
    - 숫자 추출 가능하면 숫자만 반환
    - 아니면 공백만 정리한 원문 반환
    """
    if raw is None:
        return ""
    s = str(raw).strip()
    if not s:
        return ""

    s = s.replace("\u3000", " ").replace("\u00A0", " ")
    s = re.sub(r"\s+", "", s)

    nums = re.findall(r"\d+", s)
    if nums:
        return str(int(nums[-1]))
    return s


def build_compare_key(grade: int, name_key: str) -> Tuple[int, str]:
    return grade, name_key


# =========================
# Readers
# =========================

def read_compare_rows(
    xlsx_path: Path,
    header_row: Optional[int] = None,
    data_start_row: Optional[int] = None,
) -> List[Dict[str, Any]]:
    """
    재학생 명렬표 비교용 입력 읽기.
    필수: 학년, 이름
    선택: 반
    """
    ensure_xlsx_only(xlsx_path)
    wb = safe_load_workbook(xlsx_path, data_only=True)
    ws = wb.worksheets[0]

    if header_row is None or data_start_row is None:
        layout = detect_compare_input_layout(xlsx_path)
        header_row = layout["header_row"]
        data_start_row = layout["data_start_row"]

    slot_cols = _build_header_slot_map(ws, header_row, COMPARE_HEADER_SLOTS)
    col_grade = slot_cols.get("grade")
    col_class = slot_cols.get("class")
    col_name = slot_cols.get("name")

    missing: List[str] = []
    if col_grade is None:
        missing.append("학년")
    if col_name is None:
        missing.append("이름")

    if missing:
        raise ValueError(
            "[오류] 재학생 명렬표 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다."
        )

    out: List[Dict[str, Any]] = []
    row = data_start_row

    while row <= ws.max_row:
        grade_v = ws.cell(row=row, column=col_grade).value
        class_v = ws.cell(row=row, column=col_class).value if col_class is not None else None
        name_v = ws.cell(row=row, column=col_name).value

        vals = [grade_v, class_v, name_v]

        # 완전 빈 줄은 건너뛰고 끝까지 읽기
        if all(v is None or str(v).strip() == "" for v in vals):
            row += 1
            continue

        # 학년/이름이 비어 있으면 잘못된 데이터이므로 에러
        if grade_v is None or str(grade_v).strip() == "" or name_v is None or str(name_v).strip() == "":
            raise ValueError(
                f"[오류] 재학생 명렬표 {row}행에서 학년/이름 중 비어 있는 값이 있습니다."
            )

        grade_i = parse_grade_int(grade_v)
        if grade_i is None:
            raise ValueError(
                f"[오류] 재학생 명렬표 {row}행 학년에서 숫자를 찾지 못했습니다: {grade_v!r}"
            )

        if grade_i not in TARGET_GRADES:
            row += 1
            continue

        name_n = normalize_name(name_v)
        if not name_n:
            raise ValueError(
                f"[오류] 재학생 명렬표 {row}행 이름 정규화 결과가 비어 있습니다."
            )
        
        class_raw = "" if class_v is None else str(class_v).strip()
        class_s = normalize_class_value(class_v)

        out.append(
            {
                "grade": grade_i,
                "class": class_s,
                "class_raw": class_raw,
                "name": name_n,
                "name_key": normalize_name_key(name_n),
                "source_row": row,
            }
        )
        row += 1

    return out


def collect_text_only_classes_from_roster(
    roster_ws,
    target_grades: Optional[set[int]] = None,
    ref_grade_shift: int = 0,
) -> List[str]:
    
    """
    학생명부에서 숫자가 전혀 없는 반명을 수집한다.
    단, '선생님반', '유치원반'은 경고 대상에서 제외한다.
    예)
    - 경고 대상: 테스트반, 임시반, 체험반
    - 제외: 선생님반, 유치원반
    - 제외(정상 가능): 1-온누리반, 2-A, 3반
    """
    
    if target_grades is None:
        target_grades = TARGET_GRADES

    roster_header_slots = {
        "grade": ["학년"],
        "class": ["반", "학급"],
        "name": ["이름", "성명", "학생이름"],
    }

    header_row = _detect_header_row_generic(
        roster_ws,
        roster_header_slots,
        max_search_row=20,
        max_col=20,
        min_match_slots=3,
    )
    slot_cols = _build_header_slot_map(roster_ws, header_row, roster_header_slots)

    col_grade = slot_cols.get("grade")
    col_class = slot_cols.get("class")
    col_name = slot_cols.get("name")

    if col_grade is None or col_class is None or col_name is None:
        return []

    found = set()
    data_start_row = header_row + 1

    row = data_start_row
    while row <= roster_ws.max_row:
        grade_v = roster_ws.cell(row=row, column=col_grade).value
        class_v = roster_ws.cell(row=row, column=col_class).value
        name_v = roster_ws.cell(row=row, column=col_name).value

        vals = [grade_v, class_v, name_v]
        if all(v is None or str(v).strip() == "" for v in vals):
            row += 1
            continue

        if any(v is None or str(v).strip() == "" for v in vals):
            row += 1
            continue

        grade_i = parse_grade_int(grade_v)
        if grade_i is None:
            row += 1
            continue

        compare_grade = grade_i - ref_grade_shift
        if compare_grade not in target_grades:
            row += 1
            continue

        class_raw = "" if class_v is None else str(class_v).strip()
        if not class_raw:
            row += 1
            continue

        class_compact = re.sub(r"\s+", "", class_raw)

        if is_excluded_misc_class(class_compact):
            row += 1
            continue

        # 숫자가 하나도 없는 반명만 경고 후보
        if not re.search(r"\d", class_compact):
            found.add(class_raw)

        row += 1

    return sorted(found)


def read_roster_compare_rows(
    roster_ws,
    target_grades: Optional[set[int]] = None,
    ref_grade_shift: int = 0,
) -> List[Dict[str, Any]]:
    """
    학생명부 ws에서 비교용 (학년, 반, 이름) 목록만 읽는다.

    현재 명부 구조가 학교마다 완전히 달라질 수 있어서,
    1차 초안은 아래 헤더를 느슨하게 찾는다:
    - 학년
    - 반
    - 이름/성명

    필요하면 네 실제 명부 구조 보고 여기만 맞추면 된다.
    """
    if target_grades is None:
        target_grades = TARGET_GRADES

    roster_header_slots = {
        "grade": ["학년"],
        "class": ["반", "학급"],
        "name": ["이름", "성명", "학생이름"],
    }

    header_row = _detect_header_row_generic(
        roster_ws,
        roster_header_slots,
        max_search_row=20,
        max_col=20,
        min_match_slots=3,
    )
    slot_cols = _build_header_slot_map(roster_ws, header_row, roster_header_slots)

    col_grade = slot_cols.get("grade")
    col_class = slot_cols.get("class")
    col_name = slot_cols.get("name")

    missing: List[str] = []
    if col_grade is None:
        missing.append("학년")
    if col_class is None:
        missing.append("반")
    if col_name is None:
        missing.append("이름")

    if missing:
        raise ValueError(
            "[오류] 학생명부 헤더에서 "
            + ", ".join(missing)
            + " 열을 찾지 못했습니다."
        )

    data_start_row = header_row + 1
    out: List[Dict[str, Any]] = []

    row = data_start_row
    while row <= roster_ws.max_row:
        grade_v = roster_ws.cell(row=row, column=col_grade).value
        class_v = roster_ws.cell(row=row, column=col_class).value
        name_v = roster_ws.cell(row=row, column=col_name).value

        vals = [grade_v, class_v, name_v]

        if all(v is None or str(v).strip() == "" for v in vals):
            row += 1
            continue

        if any(v is None or str(v).strip() == "" for v in vals):
            row += 1
            continue

        grade_i = parse_grade_int(grade_v)
        if grade_i is None:
            row += 1
            continue

        compare_grade = grade_i - ref_grade_shift
        if compare_grade not in target_grades:
            row += 1
            continue

        name_n = normalize_name(name_v)
        if not name_n:
            row += 1
            continue

        class_raw = "" if class_v is None else str(class_v).strip()
        class_s = normalize_class_value(class_v)

        out.append(
            {
                "grade": compare_grade,
                "class": class_s,
                "class_raw": class_raw,
                "name": name_n,
                "name_key": normalize_name_key(name_n),
                "source_row": row,
            }
        )
        
        row += 1

    return out


# =========================
# Diff logic
# =========================

def _group_by_key(rows: List[Dict[str, Any]]) -> Dict[Tuple[int, str], List[Dict[str, Any]]]:
    grouped: Dict[Tuple[int, str], List[Dict[str, Any]]] = {}
    for r in rows:
        key = build_compare_key(r["grade"], r["name_key"])
        grouped.setdefault(key, []).append(r)
    return grouped


def build_diff_rows(
    roster_rows: List[Dict[str, Any]],
    compare_rows: List[Dict[str, Any]],
) -> Dict[str, List[Dict[str, Any]]]:
    """
    분류 결과:
    - transfer_in_done
    - transfer_in_hold
    - transfer_out_done
    - transfer_out_hold
    """
    roster_map = _group_by_key(roster_rows)
    compare_map = _group_by_key(compare_rows)

    all_keys = sorted(set(roster_map.keys()) | set(compare_map.keys()))

    transfer_in_done: List[Dict[str, Any]] = []
    transfer_in_hold: List[Dict[str, Any]] = []
    transfer_out_done: List[Dict[str, Any]] = []
    transfer_out_hold: List[Dict[str, Any]] = []

    for key in all_keys:
        roster_group = roster_map.get(key, [])
        compare_group = compare_map.get(key, [])

        roster_count = len(roster_group)
        compare_count = len(compare_group)

        # 한쪽이라도 중복이면 자동 판정 제외
        if roster_count >= 2 or compare_count >= 2:
            if compare_count > roster_count:
                for r in compare_group:
                    transfer_in_hold.append(
                        {
                            "grade": r["grade"],
                            "class": r.get("class", ""),
                            "name": r["name"],
                            "hold_reason": "학년+이름 중복으로 자동 판정 불가",
                        }
                    )

            elif roster_count > compare_count:
                for r in roster_group:
                    cls_raw = r.get("class_raw", r.get("class", ""))
                    if is_excluded_misc_class(cls_raw):
                        continue

                    transfer_out_hold.append(
                        {
                            "grade": r["grade"],
                            "class": r.get("class", ""),
                            "name": r["name"],
                            "hold_reason": "학년+이름 중복으로 자동 판정 불가",
                        }
                    )
            else:
                # 양쪽 다 같은 수의 중복이면 차집합은 없다고 보고 아무 것도 생성 안 함
                # 필요하면 이 부분을 보류로 바꿔도 됨
                pass
            continue

        # compare에만 있으면 전입 후보
        if compare_count == 1 and roster_count == 0:
            r = compare_group[0]
            if r.get("class", ""):
                transfer_in_done.append(
                    {
                        "grade": r["grade"],
                        "class": r.get("class", ""),
                        "name": r["name"],
                        "remark": "",
                    }
                )
            else:
                transfer_in_hold.append(
                    {
                        "grade": r["grade"],
                        "class": "",
                        "name": r["name"],
                        "hold_reason": "반 정보 없음",
                    }
                )
            continue

        # roster에만 있으면 전출 후보
        if roster_count == 1 and compare_count == 0:
            r = roster_group[0]
            cls = r.get("class", "")
            cls_raw = r.get("class_raw", cls)

            if is_excluded_misc_class(cls_raw):
                continue

            if cls:
                transfer_out_done.append(
                    {
                        "grade": r["grade"],
                        "class": cls,
                        "name": r["name"],
                        "remark": "",
                    }
                )
            else:
                transfer_out_hold.append(
                    {
                        "grade": r["grade"],
                        "class": "",
                        "name": r["name"],
                        "hold_reason": "명부 반 정보 없음",
                    }
                )
            continue

        # 양쪽 1건씩 있으면 재학생으로 판단 → diff 없음
        if roster_count == 1 and compare_count == 1:
            continue

    def _sort_key(r: Dict[str, Any]):
        cls = r.get("class", "")
        try:
            cls_order = (0, int(cls))
        except Exception:
            cls_order = (1, cls)
        return (r.get("grade", 999), cls_order, r.get("name", ""))

    transfer_in_done.sort(key=_sort_key)
    transfer_in_hold.sort(key=_sort_key)
    transfer_out_done.sort(key=_sort_key)
    transfer_out_hold.sort(key=_sort_key)

    return {
        "transfer_in_done": transfer_in_done,
        "transfer_in_hold": transfer_in_hold,
        "transfer_out_done": transfer_out_done,
        "transfer_out_hold": transfer_out_hold,
    }


# =========================
# Sheet writers
# =========================

def _ensure_hold_sheet(wb, base_sheet_name: str = "보류"):
    if "보류" in wb.sheetnames:
        return wb["보류"]

    ws_hold = wb.create_sheet("보류")
    return ws_hold


def fill_transfer_in_workbook(
    template_path: Path,
    out_path: Path,
    done_rows: List[Dict[str, Any]],
    hold_rows: List[Dict[str, Any]],
):
    ensure_xlsx_only(template_path)
    backup_if_exists(out_path)

    wb = safe_load_workbook(template_path, data_only=False)
    ws = wb.worksheets[0]

    clear_format_workbook_from_row(wb, start_row=2)

    # 본 시트: A no / B 학년 / C 반 / D 번호(빈칸) / E 이름 / F 비고
    cur_row = 3
    for idx, rec in enumerate(done_rows, start=1):
        write_text_cell(ws, cur_row, 1, idx)
        write_text_cell(ws, cur_row, 2, rec.get("grade", ""))
        write_text_cell(ws, cur_row, 3, rec.get("class", ""))
        write_text_cell(ws, cur_row, 4, "")  # 번호는 사용 안 함
        write_text_cell(ws, cur_row, 5, rec.get("name", ""))
        write_text_cell(ws, cur_row, 6, rec.get("remark", ""))
        cur_row += 1

    if hold_rows:
        ws_hold = _ensure_hold_sheet(wb)

        # 보류 시트 헤더
        write_text_cell(ws_hold, 1, 1, "no")
        write_text_cell(ws_hold, 1, 2, "학년")
        write_text_cell(ws_hold, 1, 3, "반")
        write_text_cell(ws_hold, 1, 4, "이름")
        write_text_cell(ws_hold, 1, 5, "보류사유")

        hold_row = 2
        for idx, rec in enumerate(hold_rows, start=1):
            write_text_cell(ws_hold, hold_row, 1, idx)
            write_text_cell(ws_hold, hold_row, 2, rec.get("grade", ""))
            write_text_cell(ws_hold, hold_row, 3, rec.get("class", ""))
            write_text_cell(ws_hold, hold_row, 4, rec.get("name", ""))
            write_text_cell(ws_hold, hold_row, 5, rec.get("hold_reason", ""))
            hold_row += 1

    reset_view_to_a1(wb)
    wb.save(out_path)


def fill_transfer_out_workbook(
    template_path: Path,
    out_path: Path,
    done_rows: List[Dict[str, Any]],
    hold_rows: List[Dict[str, Any]],
):
    ensure_xlsx_only(template_path)
    backup_if_exists(out_path)

    wb = safe_load_workbook(template_path, data_only=False)
    ws = wb.worksheets[0]

    clear_format_workbook_from_row(wb, start_row=2)

    # 본 시트: A no / B 학년 / C 반 / D 이름 / E 비고
    cur_row = 3
    for idx, rec in enumerate(done_rows, start=1):
        write_text_cell(ws, cur_row, 1, idx)
        write_text_cell(ws, cur_row, 2, rec.get("grade", ""))
        write_text_cell(ws, cur_row, 3, rec.get("class", ""))
        write_text_cell(ws, cur_row, 4, rec.get("name", ""))
        write_text_cell(ws, cur_row, 5, rec.get("remark", ""))
        cur_row += 1

    if hold_rows:
        ws_hold = _ensure_hold_sheet(wb)

        write_text_cell(ws_hold, 1, 1, "no")
        write_text_cell(ws_hold, 1, 2, "학년")
        write_text_cell(ws_hold, 1, 3, "반")
        write_text_cell(ws_hold, 1, 4, "이름")
        write_text_cell(ws_hold, 1, 5, "보류사유")

        hold_row = 2
        for idx, rec in enumerate(hold_rows, start=1):
            write_text_cell(ws_hold, hold_row, 1, idx)
            write_text_cell(ws_hold, hold_row, 2, rec.get("grade", ""))
            write_text_cell(ws_hold, hold_row, 3, rec.get("class", ""))
            write_text_cell(ws_hold, hold_row, 4, rec.get("name", ""))
            write_text_cell(ws_hold, hold_row, 5, rec.get("hold_reason", ""))
            hold_row += 1

    reset_view_to_a1(wb)
    wb.save(out_path)


# =========================
# Scan
# =========================

def scan_diff_pipeline(
    work_root: Path,
    school_name: str,
    target_year: int,
    school_start_date: date,
    work_date: date,
    roster_basis_date: Optional[date] = None,
) -> DiffScanResult:
    
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    sr = DiffScanResult(
        ok=False,
        logs=logs,
        school_name=(school_name or "").strip(),
        year_int=int(target_year),
        year_str=str(target_year),
        school_start_date=school_start_date,
        work_date=work_date,
        roster_basis_date=roster_basis_date,

    )

    try:
        work_root = Path(work_root).resolve()
        school_name = (school_name or "").strip()

        if not school_name:
            raise ValueError("[오류] 학교명이 비어 있습니다.")

        sr.project_root = work_root
        dirs = get_project_dirs(work_root)

        school_dir_candidates = [
            p for p in dirs["SCHOOL_ROOT"].iterdir()
            if p.is_dir() and text_contains(p.name, school_name)
        ]
        if not school_dir_candidates:
            raise ValueError(f"[오류] 학교 폴더를 찾지 못했습니다. ({school_name})")
        if len(school_dir_candidates) > 1:
            raise ValueError(f"[오류] 학교 폴더 후보가 여러 개입니다: {[p.name for p in school_dir_candidates]}")

        school_dir = school_dir_candidates[0]
        sr.input_dir = school_dir
        sr.output_dir = school_dir

        log(f"[OK] 학교 폴더 매칭: {school_dir.name}")

        # DB 검증
        sr.db_path = school_exists_in_db(dirs["DB"], school_name)
        log(f"[OK] DB 검증 통과 | 사용 파일: {sr.db_path.name}")

        # 템플릿 검증
        tpl_in, tpl_out, tpl_errors = find_diff_templates(dirs["TEMPLATES"])
        if tpl_errors:
            raise ValueError(tpl_errors[0])

        sr.template_transfer_in = tpl_in
        sr.template_transfer_out = tpl_out
        log(f"[OK] 전입생 템플릿: {tpl_in.name}")
        log(f"[OK] 전출생 템플릿: {tpl_out.name}")

        # 올해 명부 강제
        roster_ws, roster_path, roster_year = load_roster_sheet(dirs, school_name)
        sr.roster_path = roster_path
        sr.roster_year = roster_year

        if roster_path is None:
            raise ValueError("[오류] 비교 기준 학생명부를 찾지 못했습니다.")

        detected_year = parse_roster_year_from_filename(roster_path)
        if detected_year is None:
            detected_year = roster_year

        if detected_year != target_year:
            raise ValueError(
                f"[오류] 비교 기준 명부는 올해 학년도 명부여야 합니다. "
                f"(감지 학년도: {detected_year}, 대상 학년도: {target_year})"
            )

        log(f"[OK] 올해 학생명부 감지: {roster_path.name}")

                # 명부 기준일 계산
        try:
            modified_date = datetime.fromtimestamp(roster_path.stat().st_mtime).date()
            auto_basis = modified_date

            if roster_basis_date is not None and roster_basis_date != auto_basis:
                sr.roster_basis_date = roster_basis_date
                log(
                    f"[INFO] 학생명부 마지막 수정일은 {auto_basis.isoformat()} 이지만, "
                    f"사용자가 명부 기준일을 {roster_basis_date.isoformat()} 로 수정했습니다."
                )
            else:
                sr.roster_basis_date = auto_basis
                log(
                    f"[INFO] 학생명부 마지막 수정일({auto_basis.isoformat()})을 "
                    "명부 기준일로 자동 감지했습니다."
                )

            if sr.roster_basis_date != work_date:
                log(
                    "[INFO] 현재 작업일과 명부 기준일이 다릅니다. "
                    f"(작업일={work_date.isoformat()}, 명부 기준일={sr.roster_basis_date.isoformat()})"
                )

        except Exception as e:
            log(f"[WARN] 학생명부 파일 수정일 조회 중 오류: {e}")
            sr.roster_basis_date = roster_basis_date or work_date

        # 명부 기준일 vs 개학일로 비교용 학년 shift 결정
        basis_date = sr.roster_basis_date or work_date
        if basis_date < school_start_date:
            sr.ref_grade_shift = -1
            log(
                "[INFO] 명부 기준일/개학일 기준으로 '작년 학년도 명부'로 간주합니다. "
                "(ref_grade_shift=-1)"
            )
        else:
            sr.ref_grade_shift = 0
            log(
                "[INFO] 명부 기준일/개학일 기준으로 '올해 학년도 명부'로 간주합니다. "
                "(ref_grade_shift=0)"
            )

        # 비교용 명렬표
        compare_file = find_compare_file(school_dir)
        sr.compare_file = compare_file

        if compare_file is None:
            raise ValueError("[오류] 비교용 재학생 명렬표(.xlsx)를 찾지 못했습니다.")

        compare_layout = detect_compare_input_layout(compare_file)
        sr.compare_layout = compare_layout
        log(f"[OK] 비교용 재학생 명렬표 감지: {compare_file.name}")
        log(
            f"[DEBUG] 재학생 명렬표 layout: "
            f"header_row={compare_layout['header_row']}, "
            f"data_start_row={compare_layout['data_start_row']}"
        )

        missing_fields: List[str] = []
        if sr.db_path is None:
            missing_fields.append("DB 파일")
        if sr.roster_path is None:
            missing_fields.append("올해 학생명부")
        if sr.compare_file is None:
            missing_fields.append("재학생 명렬표")
        if sr.template_transfer_in is None:
            missing_fields.append("전입생 템플릿")
        if sr.template_transfer_out is None:
            missing_fields.append("전출생 템플릿")

        sr.missing_fields = missing_fields
        sr.can_execute = len(missing_fields) == 0
        sr.ok = True

        log("[DONE] 비교 파이프라인 스캔 완료")
        return sr

    except Exception as e:
        log(f"[ERROR] {e}")
        sr.ok = False
        sr.can_execute = False
        return sr


# =========================
# Execute
# =========================

def execute_diff_pipeline(
    scan: DiffScanResult,
) -> DiffPipelineResult:
    logs: List[str] = list(scan.logs)

    def log(msg: str):
        logs.append(msg)

    try:
        if not scan.ok:
            raise ValueError("[오류] scan 결과가 ok=False 입니다.")
        if not scan.can_execute:
            missing = ", ".join(scan.missing_fields) if scan.missing_fields else "필수 파일 누락"
            raise ValueError(f"[오류] 실행 불가 상태입니다. ({missing})")

        school_name = scan.school_name
        year_int = scan.year_int

        log(f"[INFO] 비교 실행 시작 | 학교={school_name}, 학년도={year_int}")

        if not scan.compare_file or not scan.roster_path:
            raise ValueError("[오류] 스캔 결과에 필수 경로가 없습니다.")


        # 명부 다시 로드
        dirs = get_project_dirs(scan.project_root)
        roster_ws, roster_path, _ = load_roster_sheet(dirs, school_name)

        text_only_classes = collect_text_only_classes_from_roster(
            roster_ws,
            target_grades=TARGET_GRADES,
            ref_grade_shift=scan.ref_grade_shift,
        )
        
        if text_only_classes:
            log(
                "[WARN] 학생명부에서 반을 확인해 주세요. : "
                + ", ".join(text_only_classes)
            )

        roster_rows = read_roster_compare_rows(
            roster_ws,
            target_grades=TARGET_GRADES,
            ref_grade_shift=scan.ref_grade_shift,
        )

        compare_rows = read_compare_rows(
            scan.compare_file,
            header_row=scan.compare_layout["header_row"] if scan.compare_layout else None,
            data_start_row=scan.compare_layout["data_start_row"] if scan.compare_layout else None,
        )

        log(f"[INFO] 명부 비교 대상 수: {len(roster_rows)}명")
        log(f"[INFO] 재학생 명렬표 대상 수: {len(compare_rows)}명")

        diff = build_diff_rows(roster_rows, compare_rows)

        log(f"[DEBUG] compare only 샘플 후보: {[r for r in compare_rows if (r['grade'], r['name_key']) not in {(x['grade'], x['name_key']) for x in roster_rows}][:10]}")
        log(f"[DEBUG] roster only 샘플 후보: {[r for r in roster_rows if (r['grade'], r['name_key']) not in {(x['grade'], x['name_key']) for x in compare_rows}][:10]}")

        transfer_in_done = diff["transfer_in_done"]
        transfer_in_hold = diff["transfer_in_hold"]
        transfer_out_done = diff["transfer_out_done"]
        transfer_out_hold = diff["transfer_out_hold"]

        log(f"[DEBUG] 전입 완료 {len(transfer_in_done)} / 보류 {len(transfer_in_hold)}")
        log(f"[DEBUG] 전출 완료 {len(transfer_out_done)} / 보류 {len(transfer_out_hold)}")

        out_transfer_in = scan.output_dir / f"{school_name}_전입생 명단.xlsx"
        out_transfer_out = scan.output_dir / f"{school_name}_전출생 명단.xlsx"

        if not scan.template_transfer_in:
            raise ValueError("[오류] 전입생 템플릿 경로가 없습니다.")
        if not scan.template_transfer_out:
            raise ValueError("[오류] 전출생 템플릿 경로가 없습니다.")

        fill_transfer_in_workbook(
            template_path=scan.template_transfer_in,
            out_path=out_transfer_in,
            done_rows=transfer_in_done,
            hold_rows=transfer_in_hold,
        )
        log(f"[OK] 전입생 명단 생성 완료: {out_transfer_in.name}")

        fill_transfer_out_workbook(
            template_path=scan.template_transfer_out,
            out_path=out_transfer_out,
            done_rows=transfer_out_done,
            hold_rows=transfer_out_hold,
        )
        log(f"[OK] 전출생 명단 생성 완료: {out_transfer_out.name}")

        pr = DiffPipelineResult(
            ok=True,
            outputs=[out_transfer_in, out_transfer_out],
            logs=logs,
            transfer_in_done=len(transfer_in_done),
            transfer_in_hold=len(transfer_in_hold),
            transfer_out_done=len(transfer_out_done),
            transfer_out_hold=len(transfer_out_hold),
        )

        log("[DONE] 비교 실행 완료")
        return pr

    except Exception as e:
        log(f"[ERROR] {e}")
        return DiffPipelineResult(
            ok=False,
            outputs=[],
            logs=logs,
        )


# =========================
# Run wrapper
# =========================

def run_diff_pipeline(
    work_root: Path,
    school_name: str,
    target_year: int,
    school_start_date: date,
    work_date: date,
    roster_basis_date: Optional[date] = None,
) -> DiffPipelineResult:
    
    logs: List[str] = []

    def log(msg: str):
        logs.append(msg)

    work_root = Path(work_root).resolve()
    school_name = (school_name or "").strip()

    if not school_name:
        log("[오류] 학교명이 비어 있습니다.")
        return DiffPipelineResult(ok=False, outputs=[], logs=logs)

    try:
        scan = scan_diff_pipeline(
            work_root=work_root,
            school_name=school_name,
            target_year=target_year,
            school_start_date=school_start_date,
            work_date=work_date,
            roster_basis_date=roster_basis_date,
        )

        logs.extend(scan.logs)

        if not scan.ok:
            log("[오류] 스캔 단계에서 오류가 발생하여 실행을 중단합니다.")
            return DiffPipelineResult(ok=False, outputs=[], logs=logs)

        if not scan.can_execute:
            msg = ", ".join(scan.missing_fields) if scan.missing_fields else "필수 파일 누락"
            log(f"[오류] 실행 불가 상태입니다. ({msg})")
            return DiffPipelineResult(ok=False, outputs=[], logs=logs)

        result = execute_diff_pipeline(scan=scan)
        result.logs = logs + [m for m in result.logs if m not in logs]
        return result

    except Exception as e:
        log(f"[ERROR] 실행 중 예외 발생: {e}")
        return DiffPipelineResult(
            ok=False,
            outputs=[],
            logs=logs,
        )