from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


HEADERS = ("날짜", "작업자", "작업 내용", "작업 시간", "작업 진행률", "특이사항")
TEXT_FIELDS = ("작업 내용", "특이사항")
SINGLE_LINE_FIELDS = ("날짜", "작업자", "작업 시간", "작업 진행률")


@dataclass
class WorkLog:
    date: str
    worker: str
    details: str
    duration: str
    progress: str
    notes: str

    def as_row(self) -> tuple[str, ...]:
        return (
            self.date,
            self.worker,
            self.details,
            self.duration,
            self.progress,
            self.notes,
        )


def build_workbook(records: list[WorkLog]) -> Workbook:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "작업일지"
    sheet.append(HEADERS)

    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for record in records:
        sheet.append(record.as_row())
        for cell in sheet[sheet.max_row]:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    widths = (14, 16, 48, 16, 16, 36)
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    return workbook


def export_work_logs(records: list[WorkLog], output_path: str | Path) -> None:
    build_workbook(records).save(output_path)


def work_logs_to_xlsx_bytes(records: list[WorkLog]) -> bytes:
    output = BytesIO()
    build_workbook(records).save(output)
    return output.getvalue()


def format_ocr_results(results: list[tuple[str, str]]) -> tuple[str, str]:
    preview_parts: list[str] = []
    details_parts: list[str] = []
    for filename, text in results:
        cleaned_text = text.strip()
        preview_parts.append(f"[{filename}]\n{cleaned_text}")
        if cleaned_text:
            details_parts.append(cleaned_text)
    return "\n\n".join(preview_parts), "\n\n".join(details_parts)
