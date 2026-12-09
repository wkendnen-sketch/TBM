"""업체별 PPT 병합 · Streamlit 진입점"""
import hashlib
import shutil
import tempfile
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st

from .documents import COMPANIES, SCHEDULE, WORK
from .merger import Item, merge
from .workflow import arrange, group_key, inspect, message, prepare

UNKNOWN = "업체 확인 필요"


def file_identity(upload, kind, occurrences, state):
    identities = state.setdefault("identities", {})
    upload_id = (kind, upload.file_id)
    if upload_id not in identities:
        digest = hashlib.sha256(upload.getbuffer()).hexdigest()
        identities[upload_id] = hashlib.sha256(
            repr((kind, upload.name, digest)).encode("utf-8")
        ).hexdigest()
    base = identities[upload_id]
    occurrence = occurrences.get(base, 0)
    occurrences[base] = occurrence + 1
    return f"{base}-{occurrence}"


def load_source(root, key, upload, kind):
    directory = root / key
    directory.mkdir(exist_ok=True)
    path = directory / ("source" + Path(upload.name).suffix.lower())
    if not path.exists():
        with path.open("wb") as stream:
            stream.write(upload.getbuffer())
    return inspect(key, upload.name, kind, path)


def move_item(orders, group, keys, index, delta):
    keys[index], keys[index + delta] = keys[index + delta], keys[index]
    orders[group] = keys
    st.rerun()


def render():
    st.markdown("---")
    st.subheader("업체별 PPT 병합", anchor="contractor-ppt-merge")
    with st.container(key="contractor_merge_panel"):
        render_controls()


def render_controls():
    st.markdown("""
        <style>
        .st-key-contractor_merge_panel [data-testid="stFileUploaderDropzone"] button {font-size: 0}
        .st-key-contractor_merge_panel [data-testid="stFileUploaderDropzone"] button::after {
            content: "파일 선택"; font-size: 1rem;
        }
        </style>
        """, unsafe_allow_html=True)
    left, right = st.columns(2)
    work = left.file_uploader("업체별 작업자료 PPT", type=["ppt", "pptx"],
                              accept_multiple_files=True, key="contractor_work")
    schedules = right.file_uploader("업체별 공정표", type=["pdf", "xls", "xlsx", "ppt", "pptx"],
                                    accept_multiple_files=True, key="contractor_schedules")
    state = st.session_state.setdefault("contractor_merge_state", {})
    if "workspace" not in state:
        state["workspace"] = tempfile.TemporaryDirectory(prefix="meeting-")
    root = Path(state["workspace"].name)
    inputs = {}
    occurrences = {}
    for kind, files in ((WORK, work), (SCHEDULE, schedules)):
        for file in files:
            inputs[file_identity(file, kind, occurrences, state)] = (file, kind)
    cache = state.setdefault("sources", {})
    plans = state.setdefault("prepared", {})
    orders = state.setdefault("orders", {})
    removed = state.get("active_files", set()) - set(inputs)
    state["active_files"] = set(inputs)
    for key in removed:
        shutil.rmtree(root / key, ignore_errors=True)
        cache.pop(key, None)
        for tag in [tag for tag in plans if tag[0] == key]:
            del plans[tag]
    for group, keys in list(orders.items()):
        orders[group] = [key for key in keys if key in inputs]
    live_uploads = {(kind, file.file_id) for file, kind in inputs.values()}
    for token in set(state.get("identities", {})) - live_uploads:
        del state["identities"][token]
    if not inputs:
        state.pop("result", None)
        (root / "meeting.pptx").unlink(missing_ok=True)
        return

    st.subheader("병합 순서")
    sheet_controls = st.container()
    preview = st.container()
    items, detections, errors, selections = [], {}, {}, {}
    for key, (file, kind) in inputs.items():
        try:
            if key not in cache:
                cache[key] = load_source(root, key, file, kind)
            doc = cache[key]
            selection = ()
            if doc.sheets is not None:
                with sheet_controls:
                    selection = tuple(st.multiselect(
                        f"{file.name} · 사용할 시트", [s.name for s in doc.sheets],
                        default=[s.name for s in doc.sheets if s.visible and (s.bounds or not s.worksheet)],
                        key="contractor_sheets-" + key,
                    ))
            selections[key] = selection
            tag = (key, selection)
            if tag not in plans:
                plans[tag] = prepare(doc, selection)
            item, detection = plans[tag]
            items.append(item)
            detections[key] = detection
        except Exception as exc:
            errors[key] = message(exc)
            items.append(Item(key, file.name, None, kind, root, 0))

    corrected = []
    with st.expander("업체 지정", expanded=any(d.company is None for d in detections.values())):
        for item in items:
            detection = detections.get(item.key)
            if detection is None:
                corrected.append(item)
                continue
            select_key = f"contractor_firm-{item.key}-{selections[item.key]}"
            choice = st.selectbox(
                f"{item.name} · {item.kind}", [UNKNOWN, *COMPANIES],
                index=0 if detection.company is None else detection.company + 1, key=select_key,
            )
            if choice == UNKNOWN:
                candidates = " / ".join(COMPANIES[i] for i in detection.candidates)
                st.warning(" ".join(filter(None, (detection.reason, candidates))) or UNKNOWN)
            corrected.append(replace(item, company=None if choice == UNKNOWN else COMPANIES.index(choice)))
    ordered = arrange(corrected, orders)
    rows = []
    position = 1
    ready = all(f.company is not None and f.pages > 0 for f in ordered) and not errors
    for item in ordered:
        span = "—"
        if ready:
            end = position + item.pages - 1
            span = str(position) if end == position else f"{position}–{end}"
            position = end + 1
        rows.append({"업체명": COMPANIES[item.company] if item.company is not None else UNKNOWN,
                     "자료 구분": item.kind, "파일명": item.name,
                     "예상 슬라이드 수": item.pages or None, "배치 페이지": span})
    with preview:
        st.dataframe(rows, hide_index=True, use_container_width=True)

    groups = {}
    for item in ordered:
        if item.company is not None:
            groups.setdefault(group_key(item), []).append(item)
    if any(len(group) > 1 for group in groups.values()):
        with st.expander("파일 순서 변경"):
            for group, members in groups.items():
                if len(members) < 2:
                    continue
                st.write(f"{COMPANIES[group[0]]} · {members[0].kind}")
                keys = [f.key for f in members]
                for i, f in enumerate(members):
                    label, up, down = st.columns([6, 1, 1])
                    label.write(f"{i + 1}. {f.name}")
                    if up.button("위로", key="contractor_up-" + f.key, disabled=i == 0):
                        move_item(orders, group, keys, i, -1)
                    if down.button("아래로", key="contractor_down-" + f.key, disabled=i == len(keys) - 1):
                        move_item(orders, group, keys, i, 1)
    for key, error in errors.items():
        st.error(f"{inputs[key][0].name} — {error}")

    signature = tuple((i.key, i.company, selections.get(i.key), i.pages) for i in ordered)
    path = root / "meeting.pptx"
    if state.get("result", (None,))[0] != signature:
        state.pop("result", None)
        path.unlink(missing_ok=True)
    if st.button("PPT 생성", key="contractor_generate", type="primary", disabled=not ready):
        state.pop("result", None)
        path.unlink(missing_ok=True)
        try:
            with st.spinner("PPT 생성 중…"):
                count = merge(ordered, path)
                day = datetime.now(ZoneInfo("Asia/Seoul")).strftime("%Y%m%d")
                state["result"] = (signature, count, day)
        except Exception as exc:
            st.error(f"PPT 생성 실패 — {message(exc)}")
    if ready and state.get("result") and path.is_file():
        _, count, day = state["result"]
        st.success(f"업체 {len(set(i.company for i in ordered))}개 · 반영한 파일 {len(ordered)}개 · 최종 슬라이드 {count}장")
        with path.open("rb") as data:
            st.download_button("통합 PPT 다운로드", data=data, key="contractor_download",
                               file_name=f"일일안전회의_업체별통합_{day}.pptx",
                               mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
