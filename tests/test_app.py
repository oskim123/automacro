import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image, ImageDraw

from app import _is_standard_worklog_layout, _prepare_ocr_image
from worklog import (
    HEADERS,
    WorkLog,
    export_work_logs,
    format_ocr_results,
    work_logs_to_xlsx_bytes,
)


class OcrPreprocessingTests(unittest.TestCase):
    def test_upscales_small_images_without_distorting_them(self) -> None:
        image = Image.new("RGB", (491, 526), "white")

        prepared = _prepare_ocr_image(image)

        self.assertEqual(prepared.mode, "L")
        self.assertGreaterEqual(max(prepared.size), 2000)
        self.assertAlmostEqual(prepared.width / prepared.height, 491 / 526)

    def test_detects_standard_worklog_grid(self) -> None:
        image = Image.new("L", (491, 526), "white")
        draw = ImageDraw.Draw(image)
        for fraction in (0.16, 0.42, 0.57, 0.69, 0.74, 0.84, 0.86, 0.915, 0.987):
            y = round(image.height * fraction)
            draw.line((0, y, image.width - 1, y), fill="black")

        self.assertTrue(_is_standard_worklog_layout(image))

    def test_detects_a_top_cropped_worklog_grid(self) -> None:
        image = Image.new("L", (488, 293), "white")
        draw = ImageDraw.Draw(image)
        reference_height = round(image.width / (491 / 526))
        for fraction in (0.16, 0.42):
            y = round(reference_height * fraction)
            draw.line((0, y, image.width - 1, y), fill="black")

        self.assertTrue(_is_standard_worklog_layout(image))

    def test_does_not_detect_a_blank_page_as_a_worklog(self) -> None:
        image = Image.new("RGB", (491, 526), "white")

        self.assertFalse(_is_standard_worklog_layout(image))


class FormatOcrResultsTests(unittest.TestCase):
    def test_builds_preview_and_combines_nonempty_text_for_work_details(self) -> None:
        preview, details = format_ocr_results(
            [
                ("첫째.png", "  배관 점검\n"),
                ("빈 이미지.png", "  "),
                ("둘째.png", "전기 배선 정리"),
            ]
        )

        self.assertIn("[첫째.png]", preview)
        self.assertIn("[둘째.png]", preview)
        self.assertEqual(details, "배관 점검\n\n전기 배선 정리")

    def test_empty_ocr_output_does_not_create_work_details(self) -> None:
        _, details = format_ocr_results([("빈 이미지.png", " \n ")])

        self.assertEqual(details, "")


class ExportWorkLogsTests(unittest.TestCase):
    def test_exports_headers_and_all_log_fields(self) -> None:
        record = WorkLog(
            date="2026-12-04",
            worker="홍길동",
            details="설비 점검",
            duration="09:00-11:00",
            progress="50%",
            notes="부품 교체 예정",
        )

        with tempfile.TemporaryDirectory() as directory:
            output_path = Path(directory) / "작업일지.xlsx"
            export_work_logs([record], output_path)

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["작업일지"]
            self.assertEqual(tuple(cell.value for cell in sheet[1]), HEADERS)
            self.assertEqual(tuple(cell.value for cell in sheet[2]), record.as_row())
            self.assertEqual(sheet.freeze_panes, "A2")
            self.assertEqual(sheet.auto_filter.ref, "A1:F2")

    def test_exports_excel_bytes_for_streamlit_download(self) -> None:
        from io import BytesIO

        record = WorkLog(
            "2026-12-04",
            "홍길동",
            "설비 점검",
            "09:00-11:00",
            "50%",
            "부품 교체 예정",
        )
        workbook = load_workbook(BytesIO(work_logs_to_xlsx_bytes([record])), data_only=True)

        self.assertEqual(tuple(cell.value for cell in workbook.active[2]), record.as_row())


if __name__ == "__main__":
    unittest.main()
