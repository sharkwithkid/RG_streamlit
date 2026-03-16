# app.py (Streamlit)
from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Optional, List
import re

import streamlit as st

from core.utils import text_contains
from core.pipeline_diff import run_diff_pipeline

from core.pipeline_streamlit import (
    scan_work_root,
    scan_pipeline,
    run_pipeline,
    search_schools_in_db,
    get_school_domain_from_db,
    domain_missing_message,
    detect_input_layout,  # 자동 레이아웃 감지
    load_notice_templates,
    get_project_dirs,
)

from core.tasklog import (
    get_next_seq,
    append_tasklog_entry,
    build_main_tasklog_entry,
    build_diff_tasklog_entry,
    find_latest_school_log,
    find_tasklog_row_by_seq,
    update_tasklog_progress_by_seq,
    export_format_log_csv,
)

st.set_page_config(page_title="리딩게이트 반편성", layout="wide")

LOG_PATTERN = re.compile(r"\[(\w+)\]\s*(.*)")


def split_log_level(line: str) -> tuple[str, str]:
    """
    예: "[WARN] 학생명부 파일명 학년도(2024)가 ..."
    -> ("WARN", "학생명부 파일명 학년도(2024)가 ...")
    """
    m = LOG_PATTERN.match(line)
    if not m:
        return "INFO", line
    return m.group(1), m.group(2)


def get_all_school_names(work_root_str: str) -> List[str]:
    if not work_root_str:
        return []

    root = Path(work_root_str)
    names: set[str] = set()

    for kw in ("초", "중", "고"):
        try:
            results = search_schools_in_db(root, kw, limit=10000)
        except TypeError:
            results = search_schools_in_db(root, kw)

        for s in results:
            names.add(s)

    return sorted(names)


# -------------------------
# session init
# -------------------------
ss = st.session_state

ss.setdefault("work_root", "")
ss.setdefault("path_scan", None)
ss.setdefault("config_applied", False)

ss.setdefault("school_keyword", "")
ss.setdefault("school_selected", "")
ss.setdefault("school_folder_name", "")
ss.setdefault("school_ok", False)

ss.setdefault("open_date", date.today())
ss.setdefault("work_date", date.today())

ss.setdefault("scan", None)
ss.setdefault("scan_ok", False)
ss.setdefault("layout_overrides", {})
ss.setdefault("run_result", None)
ss.setdefault("run_logs", [])

ss.setdefault("work_root_applied", False)

# 안내문 텍스트 자동 갱신 기준
ss.setdefault("notice_last_school", None)
ss.setdefault("notice_last_open_date", None)

ss.setdefault("diff_result", None)
ss.setdefault("diff_logs", [])

# tasklog 입력값 / 상태
ss.setdefault("worker_name", "")
ss.setdefault("mail_received_date", date.today())
ss.setdefault("sidebar_task_note", "")

ss.setdefault("main_tasklog_seq", None)
ss.setdefault("diff_tasklog_seq", None)

ss.setdefault("format_log_export_path", "")

# 사이드바 진행 상태
ss.setdefault("sidebar_bm_registered", False)
ss.setdefault("sidebar_email_sent", False)
ss.setdefault("sidebar_sms_sent", False)
ss.setdefault("sidebar_extra_needed", False)
ss.setdefault("sidebar_extra_done", False)
ss.setdefault("sidebar_extra_note", "")
ss.setdefault("sidebar_sync_payload", None)

ss.setdefault("active_tasklog_mode", "main")

ss.setdefault("roster_basis_date", None)
ss.setdefault("roster_basis_draft", None)

# -------------------------
# helpers
# -------------------------
def box_errors(msgs: List[str]):
    for m in msgs:
        st.error(m)


def box_success(msg: str):
    st.success(msg)


def box_warn(msg: str):
    st.warning(msg)


def fmt_path(p: Optional[Path]) -> str:
    return "-" if p is None else str(p)


def get_active_tasklog_seq(ss) -> Optional[int]:
    mode = ss.get("active_tasklog_mode", "main")

    if mode == "diff" and ss.get("diff_tasklog_seq"):
        return ss.diff_tasklog_seq
    if mode == "main" and ss.get("main_tasklog_seq"):
        return ss.main_tasklog_seq

    if ss.get("main_tasklog_seq"):
        return ss.main_tasklog_seq
    if ss.get("diff_tasklog_seq"):
        return ss.diff_tasklog_seq
    return None


def queue_sidebar_progress_reset(ss):
    ss.sidebar_sync_payload = {
        "sidebar_bm_registered": False,
        "sidebar_email_sent": False,
        "sidebar_sms_sent": False,
        "sidebar_extra_needed": False,
        "sidebar_extra_done": False,
        "sidebar_extra_note": "",
        "sidebar_task_note": "",
    }


def queue_sidebar_progress_from_log(ss):
    """
    현재 active seq 기준으로 tasklog 진행 상태를
    다음 rerun에서 사이드바 위젯 key에 반영하도록 예약.
    """
    if not ss.get("work_root"):
        queue_sidebar_progress_reset(ss)
        return

    seq = get_active_tasklog_seq(ss)
    if not seq:
        ss.active_tasklog_mode = "main"
        queue_sidebar_progress_reset(ss)
        return

    current_log = find_tasklog_row_by_seq(Path(ss.work_root), seq) or {}

    ss.sidebar_sync_payload = {
        "sidebar_bm_registered": current_log.get("bm_registered", "N") == "Y",
        "sidebar_email_sent": current_log.get("email_sent", "N") == "Y",
        "sidebar_sms_sent": current_log.get("sms_sent", "N") == "Y",
        "sidebar_extra_needed": current_log.get("extra_work_needed", "N") == "Y",
        "sidebar_extra_done": current_log.get("extra_work_done", "N") == "Y",
        "sidebar_extra_note": current_log.get("extra_work_note", ""),
        "sidebar_task_note": current_log.get("note", ""),
    }


def apply_sidebar_sync_payload(ss):
    payload = ss.get("sidebar_sync_payload")
    if not payload:
        return

    for k, v in payload.items():
        ss[k] = v

    ss.sidebar_sync_payload = None


def init_default_layout_from_scan(ss):
    """
    scan 결과 + detect_input_layout 기반으로
    각 파일 유형별 header_row / data_start_row / example_rows 기본값을 세팅한다.
    """
    scan = ss.get("scan")
    if scan is None or not getattr(scan, "ok", False):
        ss.layout_overrides = {}
        return

    layout: dict[str, dict] = {}

    def _fallback(kind: str):
        if kind == "freshmen":
            layout[kind] = {"header_row": 4, "data_start_row": 5, "example_rows": []}
        elif kind == "transfer":
            layout[kind] = {"header_row": 2, "data_start_row": 5, "example_rows": []}
        elif kind == "withdraw":
            layout[kind] = {"header_row": 2, "data_start_row": 5, "example_rows": []}
        elif kind == "teacher":
            layout[kind] = {"header_row": 3, "data_start_row": 4, "example_rows": []}

    for kind, attr, default_header, default_data in [
        ("freshmen", "freshmen_file", 4, 5),
        ("transfer", "transfer_file", 2, 5),
        ("withdraw", "withdraw_file", 2, 5),
        ("teacher", "teacher_file", 3, 4),
    ]:
        p: Optional[Path] = getattr(scan, attr, None)
        if not p:
            continue

        try:
            info = detect_input_layout(p, kind)
            layout[kind] = {
                "header_row": int(info.get("header_row", default_header)),
                "data_start_row": int(info.get("data_start_row", default_data)),
                "example_rows": list(info.get("example_rows", [])),
            }
        except Exception:
            _fallback(kind)

    ss.layout_overrides = layout

# -------------------------
# Header
# -------------------------
apply_sidebar_sync_payload(ss)
st.title("리딩게이트 반편성")
tab_main, tab_diff, tab_export = st.tabs(
    ["새학기 반편성", "재학생 명단 비교", "작업 기록"]
)

# ============================================================
# Sidebar: 현재 작업 상태
# ============================================================

with st.sidebar:
    st.header("작업 진행 상태")

    st.caption("현재 작업 학교")
    if ss.school_selected:
        st.success(ss.school_selected)
    else:
        st.info("선택된 학교 없음")

    active_seq = get_active_tasklog_seq(ss)

    if active_seq:
        st.caption(f"작업 로그 순번: {active_seq}")
    else:
        st.caption("작업 로그 없음")

    st.divider()
    st.caption("진행 상태")

    st.checkbox(
        "BM 등록 완료",
        key="sidebar_bm_registered",
    )
    st.checkbox(
        "메일 발송 완료",
        key="sidebar_email_sent",
    )
    st.checkbox(
        "문자 발송 완료",
        key="sidebar_sms_sent",
    )
    st.checkbox(
        "추가 작업 있음",
        key="sidebar_extra_needed",
    )

    st.divider()
    st.text_area(
        "비고",
        key="sidebar_task_note",
        height=100,
        placeholder="특이사항이 있으면 적어 주세요.",
    )

    if ss.sidebar_extra_needed:
        st.checkbox(
            "추가 작업 완료",
            key="sidebar_extra_done",
        )
        st.text_area(
            "추가 작업 메모",
            key="sidebar_extra_note",
            height=80,
        )

    if st.button("상태 저장", use_container_width=True, key="btn_save_sidebar_progress"):
        extra_done = ss.sidebar_extra_done if ss.sidebar_extra_needed else False
        extra_note = ss.sidebar_extra_note if ss.sidebar_extra_needed else ""

        if not ss.work_root.strip():
            st.error("먼저 작업 폴더를 설정해 주세요.")
        elif not active_seq:
            st.warning("저장할 작업 로그가 없습니다. 먼저 작업을 실행해 주세요.")
        else:
            ok = update_tasklog_progress_by_seq(
                Path(ss.work_root),
                active_seq,
                bm_registered=ss.sidebar_bm_registered,
                email_sent=ss.sidebar_email_sent,
                sms_sent=ss.sidebar_sms_sent,
                extra_work_needed=ss.sidebar_extra_needed,
                extra_work_done=extra_done,
                extra_work_note=extra_note,
                note=ss.sidebar_task_note,
            )
            if ok:
                st.success("작업 로그 진행 상태를 저장했습니다.")
            else:
                st.error("작업 로그 진행 상태 저장에 실패했습니다.")


# ============================================================
# 1) 기본 설정(최초 1회)
# ============================================================
with tab_main:
    st.header("기본 설정 (최초 1회)")

    st.markdown("작업 폴더 경로")

    st.caption(
        "작업 폴더 안에는 반드시 resources 폴더가 있어야 하며, "
        "그 안에 DB / 양식 / 안내문 파일이 모두 들어 있어야 합니다."
    )

    col1, col2 = st.columns([4, 1])
    with col1:
        ss.work_root = st.text_input(
            label="",
            value=ss.work_root,
            placeholder="/Users/.../2026반편성",
            label_visibility="collapsed",
        )
    with col2:
        if st.button("경로 적용", use_container_width=True, key="btn_apply_work_root"):
            if not ss.work_root.strip():
                ss.path_scan = {"ok": False, "errors": ["[오류] 작업 폴더 경로가 비어 있습니다."]}
                ss.work_root_applied = False
            else:
                ss.path_scan = scan_work_root(Path(ss.work_root))
                ss.work_root_applied = bool(ss.path_scan.get("ok", False))

            # 설정/상태 초기화
            ss.config_applied = False
            ss.school_selected = ""
            ss.school_folder_name = ""
            ss.school_ok = False

            ss.scan = None
            ss.scan_ok = False
            ss.layout_overrides = {}
            ss.run_result = None
            ss.run_logs = []
            ss.diff_result = None
            ss.diff_logs = []

            ss.notice_last_school = None
            ss.notice_last_open_date = None

            ss.main_tasklog_seq = None
            ss.diff_tasklog_seq = None
            ss.active_tasklog_mode = "main"

            # 양식 로그 export 경로 초기화
            ss.format_log_export_path = ""

            # 사이드바 후속 진행 상태 초기화
            queue_sidebar_progress_reset(ss)
            st.rerun()


    if ss.work_root_applied and ss.work_root and ss.path_scan:
        scan_info = ss.path_scan
        missing_msgs = []

        if not scan_info.get("db_ok", False):
            missing_msgs.append("resources / DB 폴더를 확인해 주세요.")

        if not scan_info.get("format_ok", False):
            missing_msgs.append("resources / templates 폴더를 확인해 주세요.")

        notice_titles = scan_info.get("notice_titles", [])
        if not notice_titles:
            missing_msgs.append("resources / notices 폴더를 확인해 주세요.")

        if missing_msgs:
            full_msg = "필수 자료가 누락되었습니다. " + " ".join(missing_msgs)
            st.error(full_msg)

    ss.worker_name = st.text_input(
        "작업자",
        value=ss.worker_name,
        key="tasklog_worker_name_input",
    )


    col_d1, col_d2 = st.columns(2)
    with col_d1:
        ss.open_date = st.date_input(
            label="개학일",
            value=ss.open_date,
            key="open_date_input",
        )
    with col_d2:
        ss.work_date = st.date_input(
            label="작업일",
            value=ss.work_date,
            key="work_date_input",
        )

    st.markdown("")

    can_apply = ss.path_scan is not None and ss.path_scan.get("ok", False)
    if st.button(
        "설정 저장",
        use_container_width=True,
        disabled=not can_apply,
        key="btn_config_save",
    ):
        ss.config_applied = True
        box_success("설정이 저장되었습니다.")

    st.divider()

    # ============================================================
    # 2) 학교 선택
    # ============================================================
    st.header("학교 선택")
    st.caption("작업 폴더 안에 있는 학교 폴더 이름은 DB에 등록된 학교명과 동일해야 합니다.")

    if not (ss.config_applied and ss.path_scan and ss.path_scan.get("ok", False)):
        box_warn("먼저 공통 설정을 저장해 주세요.")
    else:
        work_root = Path(ss.work_root).resolve()
        all_schools = get_all_school_names(str(work_root))

        if not all_schools:
            box_warn("DB에서 학교 목록을 불러오지 못했습니다. [DB] 폴더와 학교 전체 명단 파일을 확인해 주세요.")
        else:
            st.markdown("**학교**")
            col_s1, col_s2 = st.columns([4, 1])
            with col_s1:
                if ss.school_selected and ss.school_selected in all_schools:
                    current_index: Optional[int] = all_schools.index(ss.school_selected)
                else:
                    current_index = None

                selected_name = st.selectbox(
                    label="",
                    options=all_schools,
                    index=current_index,
                    placeholder="학교명을 입력하거나 선택하세요",
                    label_visibility="collapsed",
                    key="school_selectbox",
                )
            with col_s2:
                apply_clicked = st.button("선택", use_container_width=True, key="btn_school_select")

                ss.mail_received_date = st.date_input(
                "메일 수신일",
                value=ss.mail_received_date,
                key="tasklog_mail_received_date_input",
                )

            if apply_clicked:
                if not selected_name:
                    ss.school_ok = False
                    ss.school_selected = ""
                    ss.school_folder_name = ""
                    box_warn("학교를 선택해 주세요.")
                else:
                    name = selected_name.strip()

                    school_dirs = [
                        p for p in work_root.iterdir()
                        if p.is_dir()
                        and "resources" not in p.name.lower()
                        and not p.name.startswith(".")
                    ]

                    matched = [
                        p for p in school_dirs
                        if text_contains(p.name, name)
                    ]

                    if not matched:
                        ss.school_ok = False
                        ss.school_selected = ""
                        ss.school_folder_name = ""
                        st.error("설정한 작업 폴더 안에 해당 학교 폴더가 없습니다. 폴더를 생성한 후 다시 시도해 주세요.")
                    elif len(matched) > 1:
                        ss.school_ok = False
                        ss.school_selected = ""
                        ss.school_folder_name = ""
                        st.error(
                            f"'{name}' 이(가) 포함된 학교 폴더가 여러 개입니다: "
                            + ", ".join(p.name for p in matched)
                        )
                    else:
                        folder_name = matched[0].name

                        ss.school_selected = name
                        ss.school_folder_name = folder_name
                        ss.school_ok = True

                        ss.scan = None
                        ss.scan_ok = False
                        ss.layout_overrides = {}
                        ss.run_result = None
                        ss.run_logs = []
                        ss.diff_result = None
                        ss.diff_logs = []

                        ss.notice_last_school = None
                        ss.notice_last_open_date = None

                        ss.main_tasklog_seq = None
                        ss.diff_tasklog_seq = None
                        ss.active_tasklog_mode = "main"

                        ss.format_log_export_path = ""

                        latest_log = None
                        if ss.work_root and ss.school_selected:
                            latest_log = find_latest_school_log(Path(ss.work_root), ss.school_selected)
                            if latest_log:
                                ss.sidebar_task_note = latest_log.get("note", "") or ""

                        # 사이드바 후속 진행 상태 초기화
                        queue_sidebar_progress_reset(ss)
                        st.rerun()

    st.divider()



    # ============================================================
    # 3) 입력 파일 미리보기
    # ============================================================
    st.header("입력 파일 미리보기")
    if not ss.school_ok:
        box_warn("학교를 선택해 주세요.")
    else:
        work_root = Path(ss.work_root).resolve()

        if not ss.school_folder_name:
            box_warn("선택된 학교 폴더 정보를 찾을 수 없습니다. 학교를 다시 선택해 주세요.")
        else:
            school_dir = work_root / ss.school_folder_name
            try:
                files = [
                    p.name
                    for p in school_dir.iterdir()
                    if p.is_file() and not p.name.startswith("~$")
                ]
            except FileNotFoundError:
                files = []
                st.error("학교 폴더를 찾을 수 없습니다. 작업 폴더 구조를 다시 확인해 주세요.")

            st.caption(f"총 {len(files)}개의 파일이 존재합니다.")
            if files:
                for fn in files:
                    st.write(fn)
            else:
                box_warn("학교 폴더 안에 파일이 없습니다.")

    st.divider()

    # ============================================================
    # 4) 스캔
    # ============================================================
    st.header("스캔")

    if not ss.school_ok:
        box_warn("학교를 선택해 주세요.")
    else:
        if st.button("파일 내용 스캔", use_container_width=True, key="btn_scan"):
            try:
                ss.scan = scan_pipeline(
                    work_root=Path(ss.work_root),
                    school_name=ss.school_selected,
                    school_start_date=ss.open_date,
                    work_date=ss.work_date,
                    roster_basis_date=ss.roster_basis_date,
                )
                ss.scan_ok = bool(ss.scan.ok)

                if ss.scan_ok:
                    init_default_layout_from_scan(ss)
                else:
                    ss.layout_overrides = {}

            except Exception as e:
                ss.scan = None
                ss.scan_ok = False
                ss.layout_overrides = {}
                st.error(str(e))

        if ss.scan is None:
            st.info("파일 내용 스캔을 실행해 주세요.")
        else:
            scan = ss.scan

            first_error = None
            other_warns: list[str] = []

            for line in scan.logs or []:
                level, msg = split_log_level(line)

                if level == "ERROR" and first_error is None:
                    first_error = msg
                elif level == "WARN":
                    other_warns.append(msg)

            if not scan.ok:
                if first_error:
                    st.error(first_error)
                else:
                    st.error(
                        "입력 파일의 형식을 확인해 주세요. "
                        "(신입생 명단, 시트명, 학생명부 파일 여부 등)"
                    )
            else:
                for msg in other_warns:
                    st.warning(msg)

            with st.expander("스캔 로그", expanded=False):
                st.code("\n".join(scan.logs or []), language="text")

            st.markdown("<br>", unsafe_allow_html=True)

            if scan.ok:
                need_roster = getattr(scan, "need_roster", False)
                basis_from_scan = getattr(scan, "roster_basis_date", None)
                work_date_val = ss.work_date

                if need_roster and basis_from_scan is not None:
                    if ss.roster_basis_date is None:
                        ss.roster_basis_date = basis_from_scan

                    if ss.roster_basis_draft is None:
                        ss.roster_basis_draft = ss.roster_basis_date

                    if basis_from_scan == work_date_val:
                        st.caption(
                            f"명부 기준일: {basis_from_scan.isoformat()} "
                            "(학생명부 마지막 수정일과 작업일이 같습니다.)"
                        )
                    else:
                        st.caption(
                            f"자동 감지된 기준일: {basis_from_scan.isoformat()} "
                            "(학생명부 마지막 수정일)"
                        )
                        st.caption(f"작업일: {work_date_val.isoformat()}")

                        st.warning(
                            "감지된 기준일이 작업일과 다릅니다.\n"
                            "학생명부를 다운받을 때 설정한 기준일을 입력해 주세요."
                        )

                        col_b1, col_b2 = st.columns([4, 1])

                        with col_b1:
                            ss.roster_basis_draft = st.date_input(
                                label="명부 기준일",
                                value=ss.roster_basis_draft,
                                key="roster_basis_date_input",
                            )

                        with col_b2:
                            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                            apply_clicked_basis = st.button(
                                "적용", use_container_width=True, key="btn_roster_basis_apply"
                            )

                        if apply_clicked_basis:
                            ss.roster_basis_date = ss.roster_basis_draft

                layout = ss.layout_overrides or {}

                file_kinds: List[str] = [
                    k for k in ["freshmen", "transfer", "withdraw", "teacher"]
                    if getattr(scan, f"{k}_file", None)
                ]

                for idx, kind in enumerate(file_kinds):
                    file_path: Optional[Path] = getattr(scan, f"{kind}_file", None)
                    cfg = layout.get(kind, {})
                    header_row = int(cfg.get("header_row", 1))
                    data_start = int(cfg.get("data_start_row", header_row + 1))

                    with st.container():
                        st.markdown(f"**{file_path.name}**")

                        st.caption(
                            f"자동 감지된 데이터 시작 행: {data_start}행"
                        )

                        st.caption(
                            "파일을 열어 확인한 뒤, 필요하면 아래에서 실제 명단이 시작하는 위치를 수정해 주세요."
                        )

                        col_num, col_chk = st.columns([1, 2])
                        with col_num:
                            new_data_start = st.number_input(
                                label="",
                                min_value=1,
                                max_value=9999,
                                value=data_start,
                                step=1,
                                key=f"data_start_{kind}",
                                label_visibility="collapsed",
                            )
                        with col_chk:
                            st.checkbox(
                                "시작 행 위치를 확인했습니다.",
                                key=f"layout_ok_{kind}",
                            )

                    layout.setdefault(kind, {})
                    layout[kind]["header_row"] = header_row
                    layout[kind]["data_start_row"] = int(new_data_start)

                    if idx < len(file_kinds) - 1:
                        st.markdown("---")

                ss.layout_overrides = layout

    st.divider()

    # ============================================================
    # 6) 실행
    # ============================================================
    st.header("실행")

    if not ss.school_ok:
        box_warn("학교를 선택해 주세요.")
    else:
        required_kinds: List[str] = []
        if ss.scan and ss.scan.ok:
            for kind in ["freshmen", "transfer", "withdraw", "teacher"]:
                if getattr(ss.scan, f"{kind}_file", None):
                    required_kinds.append(kind)

        all_confirmed = bool(required_kinds) and all(
            st.session_state.get(f"layout_ok_{k}", False) for k in required_kinds
        )

        if not ss.scan_ok:
            st.info("먼저 [스캔]을 통과해야 실행할 수 있습니다.")
            run_disabled = True
        else:
            run_disabled = not all_confirmed
            if run_disabled:
                st.info("각 파일의 시작 행 위치를 모두 확인해 주세요.")

        if st.button("작업 실행", use_container_width=True, disabled=run_disabled, key="btn_run"):
            res = run_pipeline(
                work_root=Path(ss.work_root),
                school_name=ss.school_selected,
                school_start_date=ss.open_date,
                work_date=ss.work_date,
                layout_overrides=ss.layout_overrides,
                roster_basis_date=ss.roster_basis_date,
            )
            ss.run_result = res
            ss.run_logs = res.logs

            try:
                seq = get_next_seq(Path(ss.work_root))
                entry = build_main_tasklog_entry(
                    seq=seq,
                    school_name=ss.school_selected,
                    school_folder_name=ss.school_folder_name,
                    worker=ss.worker_name,
                    mail_received_date=ss.mail_received_date,
                    work_date=ss.work_date,
                    open_date=ss.open_date,
                    roster_basis_date=ss.roster_basis_date,
                    scan=ss.scan,
                    result=res,
                    note=ss.sidebar_task_note,
                )
                
                append_tasklog_entry(Path(ss.work_root), entry)
                ss.main_tasklog_seq = seq
                ss.active_tasklog_mode = "main"
                queue_sidebar_progress_from_log(ss)
                st.rerun()

            except Exception as e:
                st.warning(f"작업 로그 저장 실패: {e}")
                ss.main_tasklog_seq = None
                queue_sidebar_progress_reset(ss)
                st.rerun()

        if ss.run_result is not None:
            res = ss.run_result

            with st.expander("실행 로그", expanded=False):
                st.code("\n".join(ss.run_logs or []), language="text")

            warn_msgs = []
            for line in ss.run_logs or []:
                level, msg = split_log_level(line)
                if level == "WARN":
                    warn_msgs.append(msg)

            for msg in warn_msgs:
                st.warning(msg)

            if res.ok:
                ti_done = getattr(res, "transfer_in_done", 0)
                ti_hold = getattr(res, "transfer_in_hold", 0)
                to_done = getattr(res, "transfer_out_done", 0)
                to_hold = getattr(res, "transfer_out_hold", 0)
                to_auto_skip = getattr(res, "transfer_out_auto_skip", 0)

                lines = []

                if ss.scan and getattr(ss.scan, "transfer_file", None):
                    lines.append(f"전입생: 완료 {ti_done}명 / 보류 {ti_hold}명")

                if ss.scan and getattr(ss.scan, "withdraw_file", None):
                    withdraw_hold_manual = max(to_hold - to_auto_skip, 0)

                    line = (
                        f"전출생: 퇴원 {to_done}명 "
                        f"/ 보류 {withdraw_hold_manual}명"
                    )

                    if to_auto_skip > 0:
                        line += f" (자동 제외 {to_auto_skip}명)"

                    lines.append(line)

                if (ti_hold > 0 or (to_hold - to_auto_skip) > 0) and lines:
                    msg = "보류 건이 있습니다. 생성된 파일의 보류 시트를 확인해 주세요.\n\n"
                    msg += "\n".join(lines)
                    st.warning(msg)
                else:
                    st.success("작업이 완료되었습니다.")
            else:
                st.error("실행 중 오류가 발생했습니다. 로그를 확인해 주세요.")

            st.write("")

            if res.outputs:
                st.markdown("**생성 파일**")
                for p in res.outputs:
                    st.write(p.name)

                st.write("")

                out_dir = res.outputs[0].parent
                st.text_input(
                    label="",
                    value=str(out_dir),
                    label_visibility="collapsed",
                    key="run_result_outdir",
                )


    st.divider()

    # ============================================================
    # 7) 안내문
    # ============================================================
    st.header("안내문")
    st.caption("안내문 양식의 학교명·학년도·개학일·도메인이 자동으로 치환됩니다.")

    if not ss.school_ok:
        box_warn("학교를 먼저 선택하면, 안내문에 학교명/학년도/도메인이 자동으로 치환됩니다.")
    else:
        work_root = Path(ss.work_root).resolve()
        dirs = get_project_dirs(work_root)
        db_dir = dirs["DB"]

        domain: Optional[str] = None
        domain_error_msg: Optional[str] = None
        try:
            domain = get_school_domain_from_db(db_dir, ss.school_selected)
            if not domain and ss.school_selected:
                domain_error_msg = domain_missing_message(ss.school_selected)
        except Exception:
            if ss.school_selected:
                domain_error_msg = domain_missing_message(ss.school_selected)

        templates: dict[str, str] = load_notice_templates(work_root)

        if not templates:
            st.error("안내문 텍스트 템플릿을 찾지 못했습니다. resources/notices 폴더에 txt 파일을 넣어주세요.")
        else:
            if domain_error_msg:
                st.error(domain_error_msg)

            open_date_val = ss.open_date
            year = open_date_val.year
            prev_year = year - 1
            month = open_date_val.month
            day = open_date_val.day

            domain_for_format = ""
            if domain:
                domain_for_format = re.sub(r"\.readinggate\.com$", "", domain.strip())

            ordered_keys: List[str] = sorted(templates.keys())

            current_school = ss.school_selected
            current_open_date = ss.open_date

            for key in ordered_keys:
                raw_template = templates.get(key)
                height = 200

                if not raw_template:
                    continue

                try:
                    filled = raw_template.format(
                        school_name=current_school,
                        year=year,
                        prev_year=prev_year,
                        month=month,
                        day=day,
                        domain=domain_for_format,
                    )
                except KeyError as e:
                    with st.expander(key, expanded=False):
                        st.error(f"템플릿 치환 키 오류: {e}")
                    continue

                if not domain_for_format:
                    lines = filled.splitlines()
                    new_lines = []
                    err_line = domain_missing_message(current_school)
                    for line in lines:
                        if "readinggate.com" in line:
                            new_lines.append(err_line)
                        else:
                            new_lines.append(line)
                    filled = "\n".join(new_lines)

                state_key = f"notice_{key}"

                need_reset = False
                if state_key not in st.session_state:
                    need_reset = True
                else:
                    if (
                        ss.notice_last_school != current_school
                        or ss.notice_last_open_date != current_open_date
                    ):
                        need_reset = True

                if need_reset:
                    st.session_state[state_key] = filled

                with st.expander(key, expanded=False):
                    st.text_area(
                        label="",
                        key=state_key,
                        height=height,
                        label_visibility="collapsed",
                    )

            ss.notice_last_school = current_school
            ss.notice_last_open_date = current_open_date


# 재학생 명단 비교 탭
with tab_diff:
    st.header("재학생 명단 비교")
    st.caption("올해 학생명부와 학교 폴더 안의 재학생 명단(.xlsx)을 비교해 전입생/전출생 명단을 생성합니다.")

    if not ss.work_root_applied or not ss.config_applied:
        st.warning("먼저 새학기 반편성 탭에서 작업 폴더와 기본 설정을 완료해 주세요.")
    elif not ss.school_ok:
        st.warning("먼저 새학기 반편성 탭에서 학교를 선택해 주세요.")
    else:
        if st.button("명부 비교 실행", use_container_width=True, key="btn_run_diff"):
            res = run_diff_pipeline(
                work_root=Path(ss.work_root),
                school_name=ss.school_selected,
                target_year=ss.open_date.year,
            )
            ss.diff_result = res
            ss.diff_logs = res.logs

            try:
                seq = get_next_seq(Path(ss.work_root))
                entry = build_diff_tasklog_entry(
                    seq=seq,
                    school_name=ss.school_selected,
                    school_folder_name=ss.school_folder_name,
                    worker=ss.worker_name,
                    mail_received_date=ss.mail_received_date,
                    work_date=ss.work_date,
                    open_date=ss.open_date,
                    result=res,
                    note=ss.sidebar_task_note,
                )
                append_tasklog_entry(Path(ss.work_root), entry)
                ss.diff_tasklog_seq = seq
                ss.active_tasklog_mode = "diff"
                queue_sidebar_progress_from_log(ss)
                st.rerun()

            except Exception as e:
                st.warning(f"작업 로그 저장 실패: {e}")
                ss.diff_tasklog_seq = None
                queue_sidebar_progress_reset(ss)
                st.rerun()

        res = ss.diff_result

        if res is None:
            st.info("명부 비교 실행 버튼을 눌러 주세요.")
        else:
            first_error = None
            diff_warns = []

            for line in ss.diff_logs or []:
                level, msg = split_log_level(line)
                if level == "ERROR" and first_error is None:
                    first_error = msg
                elif level == "WARN":
                    diff_warns.append(msg)

            if not res.ok:
                if first_error:
                    st.error(first_error)
                else:
                    st.error("명단 비교 실행 중 오류가 발생했습니다. 로그를 확인해 주세요.")
            else:
                for msg in diff_warns:
                    st.warning(msg)

            with st.expander("실행 로그", expanded=False):
                st.code("\n".join(ss.diff_logs or []), language="text")

            if res.ok:
                ti_done = getattr(res, "transfer_in_done", 0)
                ti_hold = getattr(res, "transfer_in_hold", 0)
                to_done = getattr(res, "transfer_out_done", 0)
                to_hold = getattr(res, "transfer_out_hold", 0)

                hold_total = ti_hold + to_hold

                if hold_total > 0:
                    st.warning(
                        f"""
보류 건이 있습니다.

전입생 보류: **{ti_hold}명**  
전출생 보류: **{to_hold}명**  

생성된 파일의 보류 시트를 확인해 주세요.
"""
                    )
                else:
                    st.success("비교 작업이 완료되었습니다.")

            if res.outputs:
                st.markdown("**생성 파일**")
                for p in res.outputs:
                    st.write(p.name)

                out_dir = res.outputs[0].parent
                st.text_input(
                    label="저장 위치",
                    value=str(out_dir),
                    key="diff_result_outdir",
                )


# ============================================================
# 작업 기록 탭
# ============================================================
with tab_export:
    st.header("작업 기록 내보내기")
    st.caption("작업 내용을 기록한 CSV 파일을 생성합니다.")

    col_log1, col_log2 = st.columns([1, 3])

    with col_log1:
        if st.button("작업 기록 내보내기", use_container_width=True, key="btn_export_format_log"):
            if not ss.work_root.strip():
                st.error("먼저 작업 폴더를 설정해 주세요.")
            else:
                try:
                    export_path = export_format_log_csv(Path(ss.work_root))
                    st.success("작업 기록 파일을 생성했습니다.")
                    st.session_state["format_log_export_path"] = str(export_path)
                except Exception as e:
                    st.error(f"작업 기록 내보내기에 실패했습니다: {e}")

    with col_log2:
        export_path_text = st.session_state.get("format_log_export_path", "")
        st.text_input(
            "내보내기 파일",
            value=export_path_text,
            key="format_log_export_path_view",
            disabled=True,
        )