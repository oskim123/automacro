from __future__ import annotations

from datetime import date
from io import BytesIO
import math
from pathlib import Path
import shutil

import pytesseract
import streamlit as st
from PIL import Image, ImageFilter, ImageOps

from worklog import HEADERS, WorkLog, format_ocr_results, work_logs_to_xlsx_bytes


def _initialize_state() -> None:
    defaults = {
        "records": [],
        "record_picker": None,
        "edit_index": None,
        "form_date": date.today(),
        "form_worker": "",
        "form_details": "",
        "form_duration": "",
        "form_progress": "",
        "form_notes": "",
        "ocr_preview": "",
        "ocr_details": "",
        "form_error": "",
        "notice": "",
    }
    for key, value in defaults.items():
        st.session_state.setdefault(key, value)


def _reset_form() -> None:
    st.session_state["record_picker"] = None
    st.session_state["edit_index"] = None
    st.session_state["form_date"] = date.today()
    st.session_state["form_worker"] = ""
    st.session_state["form_details"] = ""
    st.session_state["form_duration"] = ""
    st.session_state["form_progress"] = ""
    st.session_state["form_notes"] = ""
    st.session_state["form_error"] = ""


def _load_selected_record() -> None:
    selected_index = st.session_state["record_picker"]
    st.session_state["edit_index"] = selected_index
    if selected_index is None:
        _reset_form()
        return

    record = st.session_state["records"][selected_index]
    try:
        st.session_state["form_date"] = date.fromisoformat(record.date)
    except ValueError:
        st.session_state["form_date"] = date.today()
    st.session_state["form_worker"] = record.worker
    st.session_state["form_details"] = record.details
    st.session_state["form_duration"] = record.duration
    st.session_state["form_progress"] = record.progress
    st.session_state["form_notes"] = record.notes
    st.session_state["form_error"] = ""


def _save_record() -> None:
    details = st.session_state["form_details"].strip()
    if not details:
        st.session_state["form_error"] = "작업 내용을 입력해 주세요."
        return

    record = WorkLog(
        date=st.session_state["form_date"].isoformat(),
        worker=st.session_state["form_worker"].strip(),
        details=details,
        duration=st.session_state["form_duration"].strip(),
        progress=st.session_state["form_progress"].strip(),
        notes=st.session_state["form_notes"].strip(),
    )
    selected_index = st.session_state["edit_index"]
    if selected_index is None:
        st.session_state["records"].append(record)
        st.session_state["notice"] = "작업일지를 추가했습니다."
    else:
        st.session_state["records"][selected_index] = record
        st.session_state["notice"] = "작업일지를 수정했습니다."
    _reset_form()


def _delete_selected_record() -> None:
    selected_index = st.session_state["edit_index"]
    if selected_index is None:
        return
    del st.session_state["records"][selected_index]
    st.session_state["notice"] = "선택한 작업일지를 삭제했습니다."
    _reset_form()


def _configure_tesseract() -> bool:
    executable = shutil.which("tesseract")
    if executable is None:
        windows_executable = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
        if windows_executable.is_file():
            executable = str(windows_executable)
    if executable is None:
        st.error("Tesseract OCR을 찾을 수 없습니다. 배포 설정에 packages.txt가 포함되어 있는지 확인해 주세요.")
        return False
    pytesseract.pytesseract.tesseract_cmd = executable
    return True


def _prepare_ocr_image(image: Image.Image) -> Image.Image:
    grayscale = ImageOps.grayscale(image)
    max_dimension = max(grayscale.size)
    scale = min(4, max(1, math.ceil(2000 / max_dimension)))
    if scale > 1:
        grayscale = grayscale.resize(
            (grayscale.width * scale, grayscale.height * scale),
            Image.Resampling.LANCZOS,
        )
    enhanced = ImageOps.autocontrast(grayscale)
    return enhanced.filter(
        ImageFilter.UnsharpMask(radius=2, percent=130, threshold=3)
    )


def _standard_worklog_reference_height(image: Image.Image) -> int | None:
    width, height = image.size
    if not width or not height:
        return None

    aspect_ratio = width / height
    template_aspect_ratio = 491 / 526
    if 0.8 <= aspect_ratio <= 1.05:
        reference_height = height
        expected_rules = (0.16, 0.42, 0.57, 0.69, 0.74, 0.84, 0.86, 0.915, 0.987)
        required_rules: tuple[float, ...] = ()
        minimum_matches = 6
    elif 1.05 < aspect_ratio <= 1.9:
        reference_height = round(width / template_aspect_ratio)
        visible_fraction = height / reference_height
        if not 0.45 <= visible_fraction <= 0.75:
            return None
        expected_rules = (0.16, 0.42)
        required_rules = expected_rules
        minimum_matches = len(expected_rules)
    else:
        return None

    grayscale = ImageOps.grayscale(image)
    tolerance = max(2, round(reference_height * 0.012))
    matched_rules = 0
    required_matches = 0
    for fraction in expected_rules:
        center = round(reference_height * fraction)
        start = max(0, center - tolerance)
        end = min(height - 1, center + tolerance)
        has_rule = any(
            sum(value < 150 for value in grayscale.crop((0, y, width, y + 1)).tobytes())
            >= width * 0.8
            for y in range(start, end + 1)
        )
        matched_rules += has_rule
        required_matches += has_rule and fraction in required_rules

    if required_matches != len(required_rules):
        return None
    if matched_rules < minimum_matches:
        return None
    return reference_height


def _is_standard_worklog_layout(image: Image.Image) -> bool:
    return _standard_worklog_reference_height(image) is not None


def _recognize_worklog_sections(image: Image.Image, reference_height: int) -> str:
    width, image_height = image.size
    split_x = round(width * 0.414)
    header_bottom = round(reference_height * 0.133)
    table_bottom = round(reference_height * 0.707)
    daily_bottom = round(reference_height * 0.395)
    tomorrow_bottom = round(reference_height * 0.578)
    notes_top = round(reference_height * 0.567)
    notes_bottom = round(reference_height * 0.687)
    materials_bottom = round(reference_height * 0.835)

    regions = (
        ("기본 정보", (0, 0, width, header_bottom)),
        ("공정별 투입 현황", (0, header_bottom, split_x, table_bottom)),
        ("금일 작업 보고", (split_x, header_bottom, width, daily_bottom)),
        ("명일 작업 보고", (split_x, daily_bottom, width, tomorrow_bottom)),
        ("특기사항", (split_x, notes_top, width, notes_bottom)),
        ("자재 투입 현황", (0, round(reference_height * 0.687), width, materials_bottom)),
        ("장비 투입 현황", (0, materials_bottom, width, reference_height)),
    )
    recognized_sections: list[str] = []
    for label, box in regions:
        left, top, right, bottom = box
        left = max(0, min(width, left))
        top = max(0, min(image_height, top))
        right = max(0, min(width, right))
        bottom = max(0, min(image_height, bottom))
        if right <= left or bottom <= top:
            continue
        section_image = image.crop((left, top, right, bottom))
        text = pytesseract.image_to_string(
            _prepare_ocr_image(section_image),
            lang="kor",
            config="--psm 6",
        ).strip()
        if text:
            recognized_sections.append(f"[{label}]\n{text}")
    return "\n\n".join(recognized_sections)


def _recognize_image(image: Image.Image, filename: str) -> None:
    if not _configure_tesseract():
        return
    try:
        available_languages = pytesseract.get_languages(config="")
        if "kor" not in available_languages:
            st.error("Tesseract 한국어 데이터(kor)가 설치되어 있지 않습니다.")
            return
        reference_height = _standard_worklog_reference_height(image)
        if reference_height is not None:
            text = _recognize_worklog_sections(image, reference_height)
        else:
            prepared_image = _prepare_ocr_image(image)
            text = pytesseract.image_to_string(
                prepared_image,
                lang="kor+eng",
                config="--psm 6",
            )
    except pytesseract.TesseractNotFoundError:
        st.error("Tesseract OCR 실행 파일을 찾을 수 없습니다.")
        return
    except pytesseract.TesseractError as error:
        st.error(f"사진 인식에 실패했습니다: {error}")
        return

    preview, details = format_ocr_results([(filename, text)])
    st.session_state["ocr_preview"] = preview
    st.session_state["ocr_details"] = details
    if details and not st.session_state["form_details"].strip():
        st.session_state["form_details"] = details
    if not details:
        st.session_state["notice"] = "인식된 글자가 없습니다. 사진을 확인하거나 직접 입력해 주세요."
    else:
        st.session_state["notice"] = "인식 결과를 작업 내용 입력란에 넣었습니다. 저장 전에 확인해 주세요."


def main() -> None:
    st.set_page_config(page_title="작업일지 정리", page_icon="📋", layout="wide")
    _initialize_state()

    st.title("작업일지 정리")
    st.warning(
        "이 앱이 Streamlit Cloud에서 실행 중이면 업로드한 사진이 클라우드 서버로 전송되어 처리됩니다. "
        "민감한 자료는 업로드하지 마세요."
    )

    uploaded_file = st.file_uploader(
        "종이 작업일지 사진",
        type=("png", "jpg", "jpeg", "bmp", "tif", "tiff"),
        help=(
            "공사일보 표 양식은 영역별로 나누어 인식합니다. "
            "그 외 문서는 전체 페이지를 인식합니다. 작은 글씨는 원본 해상도로 정면에서 촬영해 주세요. "
            "작업별 한 행으로 기록하려면 작업 단위로 사진을 나누어 인식해 주세요."
        ),
    )
    if uploaded_file is not None:
        try:
            with Image.open(BytesIO(uploaded_file.getvalue())) as source_image:
                image = source_image.convert("RGB")
        except OSError as error:
            st.error(f"이미지 파일을 열 수 없습니다: {error}")
        else:
            st.image(image, caption=uploaded_file.name, use_container_width=True)
            if st.button("사진에서 글자 인식", type="primary"):
                _recognize_image(image, uploaded_file.name)

    if st.session_state["ocr_preview"]:
        st.text_area("인식된 글자 (확인용)", key="ocr_preview", height=160)
        if (
            st.session_state["ocr_details"]
            and st.session_state["form_details"].strip()
            and st.session_state["form_details"].strip() != st.session_state["ocr_details"].strip()
        ):
            st.warning("기존 작업 내용은 유지했습니다. OCR 결과로 바꾸려면 아래 버튼을 누르세요.")
            if st.button("OCR 결과를 작업 내용에 옮기기"):
                st.session_state["form_details"] = st.session_state["ocr_details"]

    if st.session_state["notice"]:
        st.info(st.session_state["notice"])
        st.session_state["notice"] = ""

    records: list[WorkLog] = st.session_state["records"]
    if records:
        options: list[int | None] = [None, *range(len(records))]

        def format_record(index: int | None) -> str:
            if index is None:
                return "새 작업 입력"
            record = records[index]
            return f"{index + 1}. {record.date} - {record.details[:48]}"

        st.selectbox(
            "수정할 작업일지",
            options=options,
            format_func=format_record,
            key="record_picker",
            on_change=_load_selected_record,
        )
        if st.button("새 작업 입력", on_click=_reset_form):
            pass

    with st.form("work_log_form"):
        st.subheader("작업일지 입력 / 수정")
        left, right = st.columns(2)
        with left:
            st.date_input("날짜", key="form_date")
            st.text_input("작업자", key="form_worker")
            st.text_input("작업 시간", key="form_duration", placeholder="예: 09:00-11:00")
        with right:
            st.text_input("작업 진행률", key="form_progress", placeholder="예: 50%")
            st.text_area("작업 내용", key="form_details", height=110)
            st.text_area("특이사항", key="form_notes", height=80)
        submit_label = "수정 저장" if st.session_state["edit_index"] is not None else "일지 추가"
        st.form_submit_button(submit_label, on_click=_save_record, type="primary")

    if st.session_state["form_error"]:
        st.error(st.session_state["form_error"])
    if st.session_state["notice"]:
        st.success(st.session_state["notice"])
        st.session_state["notice"] = ""

    records = st.session_state["records"]
    if records:
        st.subheader("기록된 작업일지")
        table_rows = [
            {header: value for header, value in zip(HEADERS, record.as_row())}
            for record in records
        ]
        st.dataframe(table_rows, hide_index=True, use_container_width=True)

        if st.session_state["edit_index"] is not None:
            st.button("선택한 일지 삭제", on_click=_delete_selected_record)

        st.download_button(
            "엑셀로 저장",
            data=work_logs_to_xlsx_bytes(records),
            file_name="작업일지.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    main()
