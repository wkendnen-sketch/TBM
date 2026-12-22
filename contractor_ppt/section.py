"""업체별 PPT 병합 · Streamlit 진입점"""
import hashlib
import shutil
import tempfile
from dataclasses import replace
from datetime import datetime
from pathlib import Path
from zoneinfo import ZoneInfo

import streamlit as st

from .documents import COMPANIES, SCHEDULE, WORK, company_label
from .merger import canvas_for, merge_available
from .photo_sheet import PHOTO, photo_sheet, prepare_photo
from .workflow import arrange, group_key, inspect, message, page_ranges, prepare_schedule, work_items

UNKNOWN = "업체 미확인 · 맨 뒤"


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


def company_choices(companies):
    return [UNKNOWN, *COMPANIES, *sorted({c for c in companies if isinstance(c, str)})]


def selected_company(choice):
    if choice == UNKNOWN:
        return None
    return COMPANIES.index(choice) if choice in COMPANIES else choice


def assigned_work(doc):
    automatic = doc.assignments
    companies = {a.company for a in automatic}
    names = company_choices(companies)
    selected = UNKNOWN
    same_owner = len(companies) == 1
    if same_owner or None in companies:
        owner = automatic[0].company if same_owner else None
        selected = st.selectbox(
            "기본 업체" if same_owner else "미확인 장 일괄 지정", names,
            index=names.index(company_label(owner) or UNKNOWN), key="contractor_default-" + doc.key,
        )
    rows = [{"원본 장": n, "판독 업체": company_label(a.company) or UNKNOWN,
             "업체 수정": "기본값", "자료 구분": a.kind, "판독 근거": a.reason}
            for n, a in enumerate(automatic, 1)]
    if len(rows) > 1:
        rows = st.data_editor(
            rows, key="contractor_pages-" + doc.key, hide_index=True, use_container_width=True,
            disabled=["원본 장", "판독 업체", "판독 근거"],
            column_config={
                "업체 수정": st.column_config.SelectboxColumn(options=["기본값", *names], required=True),
                "자료 구분": st.column_config.SelectboxColumn(options=[WORK, SCHEDULE], required=True),
            },
        )
    else:
        rows[0]["자료 구분"] = st.selectbox("자료 구분", [WORK, SCHEDULE],
            index=int(automatic[0].kind == SCHEDULE), key="contractor_kind-" + doc.key)
        if automatic[0].company is None:
            st.caption(automatic[0].reason)
    rows = sorted(rows, key=lambda row: row["원본 장"])
    if [r["원본 장"] for r in rows] != list(range(1, doc.pages + 1)):
        raise ValueError("원본 장 번호가 누락되거나 중복되었습니다.")
    assignments = []
    for a, row in zip(automatic, rows):
        owner = a.company
        choice = row["업체 수정"]
        if choice == "기본값" and (same_owner or owner is None):
            choice = selected
        if choice != "기본값":
            owner = selected_company(choice)
        assignments.append((owner, row["자료 구분"]))
    return work_items(doc, assignments)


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
    photos = st.file_uploader(
        PHOTO, type=["jpg", "jpeg", "png", "webp", "heic", "heif", "mpo", "bmp", "tif", "tiff"],
        accept_multiple_files=True, key="contractor_photos",
    )
    state = st.session_state.setdefault("contractor_merge_state", {})
    if state.get("plan_version") != 7:
        for obsolete in ("sources", "prepared", "orders", "result"):
            state.pop(obsolete, None)
        state["plan_version"] = 7
    if "workspace" not in state:
        state["workspace"] = tempfile.TemporaryDirectory(prefix="meeting-")
    root = Path(state["workspace"].name)
    inputs = {}
    occurrences = {}
    for kind, files in ((WORK, work), (SCHEDULE, schedules), (PHOTO, photos)):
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
        orders[group] = [key for key in keys if key.partition(":")[0] in inputs]
    live_uploads = {(kind, file.file_id) for file, kind in inputs.values()}
    for token in set(state.get("identities", {})) - live_uploads:
        del state["identities"][token]
    if not photos:
        state.pop("sheet_cache", None)
        (root / "photos.pptx").unlink(missing_ok=True)
    if not inputs:
        state.pop("result", None)
        (root / "meeting.pptx").unlink(missing_ok=True)
        return

    st.subheader("병합 순서")
    sheet_controls = st.container()
    preview = st.container()
    items, detections, errors, selections = [], {}, {}, {}
    pictures = {}
    for key, (file, kind) in inputs.items():
        try:
            if kind == PHOTO:
                if key not in cache:
                    cache[key] = prepare_photo(file, root / key / "image.bin")
                pictures[key] = (file.name, cache[key])
                continue
            if key not in cache:
                cache[key] = load_source(root, key, file, kind)
            doc = cache[key]
            if doc.assignments:
                with sheet_controls.expander(
                    f"{file.name} · 슬라이드별 업체 지정",
                    expanded=False,
                ):
                    items.extend(assigned_work(doc))
                continue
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
                plans[tag] = prepare_schedule(doc, selection)
            item, detection = plans[tag]
            items.append(item)
            detections[key] = detection
        except Exception as exc:
            errors[key] = message(exc)


    corrected = [item for item in items if item.key not in detections]
    if detections:
        with st.expander("공정표 업체 지정", expanded=False):
            for item in items:
                detection = detections.get(item.key)
                if detection is None:
                    continue
                select_key = f"contractor_firm-{item.key}-{selections[item.key]}"
                names = company_choices([*(i.company for i in items), *detection.candidates])
                choice = st.selectbox(
                    f"{item.name} · {item.kind}", names,
                    index=names.index(company_label(detection.company) or UNKNOWN), key=select_key,
                )
                if choice == UNKNOWN:
                    candidates = " / ".join(company_label(i) for i in detection.candidates)
                    st.caption(" ".join(filter(None, (detection.reason, candidates))) or UNKNOWN)
                corrected.append(replace(item, company=selected_company(choice)))
    ordered = arrange(corrected, orders)
    groups = {}
    for item in ordered:
        groups.setdefault(group_key(item), []).append(item)
    if any(len(group) > 1 for group in groups.values()):
        with st.expander("파일 순서 변경"):
            for group, members in groups.items():
                if len(members) < 2:
                    continue
                st.write(f"{company_label(group[0]) or UNKNOWN} · {members[0].kind}")
                keys = [f.key for f in members]
                for i, f in enumerate(members):
                    label, up, down = st.columns([6, 1, 1])
                    label.write(f"{i + 1}. {f.name}")
                    if up.button("위로", key="contractor_up-" + f.key, disabled=i == 0):
                        move_item(orders, group, keys, i, -1)
                    if down.button("아래로", key="contractor_down-" + f.key, disabled=i == len(keys) - 1):
                        move_item(orders, group, keys, i, 1)

    signature = tuple((i.key, i.company, selections.get(i.key), i.pages, i.slide_numbers) for i in ordered)
    if pictures:
        sheet_key = (tuple(pictures), canvas_for(ordered))
        try:
            if state.get("sheet_cache", (None,))[0] != sheet_key:
                state.pop("sheet_cache", None)
                sheet = photo_sheet(ordered, list(pictures.values()), root / "photos.pptx")
                state["sheet_cache"] = (sheet_key, sheet)
            ordered.append(state["sheet_cache"][1])
        except Exception as exc:
            errors["photos"] = message(exc)
    signature = (signature, tuple(pictures), tuple(errors.items()))
    path = root / "meeting.pptx"
    if state.get("result", (None,))[0] != signature:
        state.pop("result", None)
        path.unlink(missing_ok=True)
    if st.button("PPT 생성", key="contractor_generate", type="primary", disabled=not ordered):
        state.pop("result", None)
        path.unlink(missing_ok=True)
        try:
            with st.spinner("PPT 생성 중…"):
                count, failed = merge_available(ordered, path)
                day = datetime.now(ZoneInfo("Asia/Seoul")).strftime("%Y%m%d")
                state["result"] = (signature, count, day, failed)
        except Exception as exc:
            st.error(f"PPT 생성 실패 — {message(exc)}")
    result = state.get("result")
    failed = result[3] if result else {}
    for key, error in {**errors, **failed}.items():
        name = PHOTO if key == "photos" else inputs[key][0].name
        st.warning(f"미반영 · {name} — {error}")
    included = [i for i in ordered if (i.source_key or i.key) not in failed]
    if not included:
        st.error("반영할 수 있는 자료가 없습니다.")
        return
    rows = []
    position = 1
    for item in included:
        end = position + item.pages - 1
        span = str(position) if end == position else f"{position}–{end}"
        position = end + 1
        rows.append({"업체명": "—" if item.kind == PHOTO else company_label(item.company) or UNKNOWN,
                     "자료 구분": item.kind, "파일명": item.name,
                     "원본 장": page_ranges(item.slide_numbers) or "전체",
                     "예상 슬라이드 수": item.pages or None, "배치 페이지": span})
    with preview:
        st.dataframe(rows, hide_index=True, use_container_width=True)

    if result and path.is_file():
        _, count, day, _ = result
        companies = {i.company for i in included if i.company is not None}
        files = {i.source_key or i.key for i in included if i.kind != PHOTO}
        if any(i.kind == PHOTO for i in included):
            files.update(pictures)
        unknown = sum(i.pages for i in included if i.company is None and i.kind != PHOTO)
        summary = f"업체 {len(companies)}개 · 반영한 파일 {len(files)}개 · 최종 슬라이드 {count}장"
        if unknown:
            summary += f" · 업체 미확인 {unknown}장 포함"
        if errors or failed:
            st.warning(f"일부 반영 · {summary}")
        else:
            st.success(summary)
        with path.open("rb") as data:
            st.download_button("통합 PPT 다운로드", data=data, key="contractor_download",
                               file_name=f"{day}_일일안전회의_업체별통합.pptx",
                               mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
