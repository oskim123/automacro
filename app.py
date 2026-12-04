from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from pathlib import Path
from tkinter import END, filedialog, messagebox, ttk
import tkinter as tk

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image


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


def export_work_logs(records: list[WorkLog], output_path: str | Path) -> None:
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
    workbook.save(output_path)


def format_ocr_results(results: list[tuple[str, str]]) -> tuple[str, str]:
    preview_parts: list[str] = []
    details_parts: list[str] = []
    for filename, text in results:
        cleaned_text = text.strip()
        preview_parts.append(f"[{filename}]\n{cleaned_text}")
        if cleaned_text:
            details_parts.append(cleaned_text)
    return "\n\n".join(preview_parts), "\n\n".join(details_parts)


class WorkLogApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("작업일지 정리")
        self.root.geometry("1100x760")
        self.root.minsize(860, 620)
        self.records: list[WorkLog] = []
        self.photo_paths: list[Path] = []
        self.selected_record: int | None = None
        self.ocr_details = ""

        self._build_ui()
        self._refresh_records()

    def _build_ui(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill="both", expand=True)
        container.columnconfigure(0, weight=1)
        container.rowconfigure(3, weight=1)

        ttk.Label(
            container,
            text="사진과 OCR 처리는 이 PC에서만 진행됩니다. 손글씨 인식 결과는 저장 전에 꼭 확인해 주세요.",
            wraplength=1000,
        ).grid(row=0, column=0, sticky="w", pady=(0, 10))

        photo_frame = ttk.LabelFrame(container, text="종이 작업일지 사진", padding=8)
        photo_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        photo_frame.columnconfigure(2, weight=1)
        ttk.Button(photo_frame, text="사진 선택", command=self._select_photos).grid(
            row=0, column=0, padx=(0, 8)
        )
        ttk.Button(photo_frame, text="사진에서 글자 인식", command=self._recognize_photos).grid(
            row=0, column=1, padx=(0, 8)
        )
        self.photo_label = ttk.Label(photo_frame, text="선택된 사진 없음")
        self.photo_label.grid(row=0, column=2, sticky="w")

        form = ttk.LabelFrame(container, text="작업일지 입력 / 수정", padding=8)
        form.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)

        self.entries: dict[str, ttk.Entry] = {}
        entry_layout = (
            ("날짜", 0, 0),
            ("작업자", 0, 2),
            ("작업 시간", 1, 0),
            ("작업 진행률", 1, 2),
        )
        for field, row, column in entry_layout:
            ttk.Label(form, text=field).grid(row=row, column=column, sticky="w", padx=4, pady=4)
            entry = ttk.Entry(form)
            entry.grid(row=row, column=column + 1, sticky="ew", padx=4, pady=4)
            self.entries[field] = entry

        self.entries["날짜"].insert(0, date.today().isoformat())

        self.text_boxes: dict[str, tk.Text] = {}
        for row, field in ((2, "작업 내용"), (3, "특이사항")):
            ttk.Label(form, text=field).grid(row=row, column=0, sticky="nw", padx=4, pady=4)
            text_box = tk.Text(form, height=3, wrap="word")
            text_box.grid(row=row, column=1, columnspan=3, sticky="ew", padx=4, pady=4)
            self.text_boxes[field] = text_box

        ttk.Label(
            form,
            text="인식된 글자 (작업 내용에 자동 복사됩니다. 저장 전에 확인·수정해 주세요.)",
        ).grid(row=4, column=0, columnspan=3, sticky="w", padx=4, pady=(8, 2))
        ttk.Button(form, text="작업 내용에 옮기기", command=self._transfer_ocr_to_details).grid(
            row=4, column=3, sticky="e", padx=4, pady=(8, 2)
        )
        self.ocr_box = tk.Text(form, height=5, wrap="word")
        self.ocr_box.grid(row=5, column=0, columnspan=4, sticky="ew", padx=4, pady=4)

        actions = ttk.Frame(form)
        actions.grid(row=6, column=0, columnspan=4, sticky="e", pady=(6, 0))
        ttk.Button(actions, text="입력 내용 지우기", command=self._clear_form).pack(
            side="right", padx=(8, 0)
        )
        ttk.Button(actions, text="일지 추가 / 수정", command=self._save_record).pack(side="right")

        records_frame = ttk.LabelFrame(container, text="기록된 작업일지", padding=8)
        records_frame.grid(row=3, column=0, sticky="nsew")
        records_frame.rowconfigure(0, weight=1)
        records_frame.columnconfigure(0, weight=1)

        columns = ("date", "worker", "details", "duration", "progress", "notes")
        self.tree = ttk.Treeview(records_frame, columns=columns, show="headings", selectmode="browse")
        for column, heading, width in zip(columns, HEADERS, (100, 100, 300, 100, 100, 220)):
            self.tree.heading(column, text=heading)
            self.tree.column(column, width=width, minwidth=70, anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(records_frame, orient="vertical", command=self.tree.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.bind("<<TreeviewSelect>>", self._load_selected_record)

        bottom = ttk.Frame(container)
        bottom.grid(row=4, column=0, sticky="e", pady=(10, 0))
        ttk.Button(bottom, text="선택한 일지 삭제", command=self._delete_record).pack(
            side="right", padx=(8, 0)
        )
        ttk.Button(bottom, text="엑셀로 저장", command=self._export).pack(side="right")

    def _select_photos(self) -> None:
        filenames = filedialog.askopenfilenames(
            title="작업일지 사진 선택",
            filetypes=(
                ("이미지 파일", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff"),
                ("모든 파일", "*.*"),
            ),
        )
        if filenames:
            self.photo_paths = [Path(filename) for filename in filenames]
            names = ", ".join(path.name for path in self.photo_paths)
            self.photo_label.configure(text=names)

    def _recognize_photos(self) -> None:
        if not self.photo_paths:
            messagebox.showinfo("사진 선택", "먼저 인식할 사진을 선택해 주세요.")
            return

        try:
            import pytesseract
        except ImportError:
            messagebox.showerror(
                "OCR 패키지 없음",
                "OCR 패키지가 설치되지 않았습니다.\n터미널에서 다음 명령을 실행해 주세요:\n"
                "python -m pip install -r requirements.txt",
            )
            return

        recognized: list[tuple[str, str]] = []
        try:
            for path in self.photo_paths:
                with Image.open(path) as image:
                    text = pytesseract.image_to_string(image, lang="kor+eng")
                recognized.append((path.name, text))
        except pytesseract.TesseractNotFoundError:
            messagebox.showerror(
                "Tesseract를 찾을 수 없음",
                "PC에 Tesseract OCR이 설치되어 있고 PATH에 등록되어 있는지 확인해 주세요. "
                "한국어 언어 데이터(kor.traineddata)도 필요합니다.",
            )
            return
        except (OSError, pytesseract.TesseractError) as error:
            messagebox.showerror("사진 인식 실패", f"사진을 인식하지 못했습니다.\n{error}")
            return

        preview, self.ocr_details = format_ocr_results(recognized)
        self.ocr_box.delete("1.0", END)
        self.ocr_box.insert("1.0", preview)
        self._transfer_ocr_to_details()

    def _transfer_ocr_to_details(self) -> None:
        content = self.ocr_details.strip()
        if not content:
            messagebox.showinfo("인식된 글자 없음", "작업 내용으로 옮길 인식 결과가 없습니다.")
            return

        details_box = self.text_boxes["작업 내용"]
        if details_box.get("1.0", END).strip():
            replace = messagebox.askyesno(
                "작업 내용 바꾸기",
                "작업 내용 입력란에 기존 내용이 있습니다. OCR 결과로 바꿀까요?",
            )
            if not replace:
                return

        details_box.delete("1.0", END)
        details_box.insert("1.0", content)
        details_box.focus_set()

    def _form_values(self) -> WorkLog:
        return WorkLog(
            date=self.entries["날짜"].get().strip(),
            worker=self.entries["작업자"].get().strip(),
            details=self.text_boxes["작업 내용"].get("1.0", END).strip(),
            duration=self.entries["작업 시간"].get().strip(),
            progress=self.entries["작업 진행률"].get().strip(),
            notes=self.text_boxes["특이사항"].get("1.0", END).strip(),
        )

    def _save_record(self) -> None:
        record = self._form_values()
        if not record.date or not record.details:
            messagebox.showwarning("필수 항목", "날짜와 작업 내용은 입력해 주세요.")
            return

        if self.selected_record is None:
            self.records.append(record)
        else:
            self.records[self.selected_record] = record

        self._refresh_records()
        self._clear_form()
        self.photo_paths.clear()
        self.photo_label.configure(text="선택된 사진 없음")

    def _refresh_records(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        for index, record in enumerate(self.records):
            self.tree.insert("", END, iid=str(index), values=record.as_row())

    def _load_selected_record(self, _event: tk.Event) -> None:
        selection = self.tree.selection()
        if not selection:
            return
        index = int(selection[0])
        self.selected_record = index
        record = self.records[index]
        for field, value in zip(SINGLE_LINE_FIELDS, (record.date, record.worker, record.duration, record.progress)):
            entry = self.entries[field]
            entry.delete(0, END)
            entry.insert(0, value)
        for field, value in zip(TEXT_FIELDS, (record.details, record.notes)):
            text_box = self.text_boxes[field]
            text_box.delete("1.0", END)
            text_box.insert("1.0", value)

    def _clear_form(self) -> None:
        self.selected_record = None
        for entry in self.entries.values():
            entry.delete(0, END)
        self.entries["날짜"].insert(0, date.today().isoformat())
        for text_box in self.text_boxes.values():
            text_box.delete("1.0", END)
        self.ocr_box.delete("1.0", END)
        self.ocr_details = ""
        for item in self.tree.selection():
            self.tree.selection_remove(item)

    def _delete_record(self) -> None:
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("일지 선택", "삭제할 일지를 목록에서 선택해 주세요.")
            return
        index = int(selection[0])
        del self.records[index]
        self._refresh_records()
        self._clear_form()

    def _export(self) -> None:
        if not self.records:
            messagebox.showinfo("저장할 일지 없음", "먼저 작업일지를 추가해 주세요.")
            return
        filename = filedialog.asksaveasfilename(
            title="작업일지 엑셀 저장",
            defaultextension=".xlsx",
            filetypes=(("Excel 파일", "*.xlsx"),),
            initialfile="작업일지.xlsx",
        )
        if not filename:
            return
        try:
            export_work_logs(self.records, filename)
        except OSError as error:
            messagebox.showerror("엑셀 저장 실패", f"파일을 저장하지 못했습니다.\n{error}")
            return
        messagebox.showinfo("저장 완료", f"작업일지를 저장했습니다.\n{filename}")


def main() -> None:
    root = tk.Tk()
    WorkLogApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
