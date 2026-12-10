import re
import tkinter as tk
from datetime import datetime
from itertools import groupby
from pathlib import Path
from tempfile import TemporaryDirectory
from tkinter import filedialog, messagebox, ttk
from zipfile import BadZipFile

from PyPDF2 import PdfReader, PdfWriter
from PyPDF2.errors import PdfReadError
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


DATA_DIR = Path(__file__).resolve().parent
PAGE_INDEX_PATH = DATA_DIR / "CIIP_2026_detail_index.xlsx"


def load_page_index(total_pages):
    workbook = load_workbook(PAGE_INDEX_PATH, read_only=True, data_only=True)
    try:
        sheet_rows = iter(workbook.worksheets[0].values)
        headers = next(sheet_rows, ())
        required = {"챕터", "항목 코드", "분할 접두어", "시작페이지", "종료페이지"}
        if not required.issubset(headers) or len(headers) != len(set(headers)):
            raise ValueError(f"{PAGE_INDEX_PATH.name}의 첫 행에서 열 이름을 확인해 주세요.")
        rows = [dict(zip(headers, row, strict=True)) for row in sheet_rows if any(value is not None for value in row)]
    finally:
        workbook.close()
    if not rows:
        raise ValueError(f"{PAGE_INDEX_PATH.name}에 페이지 범위 목록이 필요합니다.")

    next_page = 1
    for number, row in enumerate(rows, 2):
        start = row["시작페이지"]
        end = row["종료페이지"]
        if type(start) is not int or type(end) is not int or start != next_page or end < start:
            raise ValueError(f"{PAGE_INDEX_PATH.name}의 {number}번째 행에서 페이지 범위를 확인해 주세요.")
        if not all(isinstance(row.get(key), str) and row[key].strip() for key in ("챕터", "항목 코드")):
            raise ValueError(f"{PAGE_INDEX_PATH.name}의 {number}번째 행에 챕터와 항목 코드가 필요합니다.")
        next_page = end + 1

    if next_page - 1 != total_pages:
        raise ValueError(
            f"분할표는 {next_page - 1}페이지를 기준으로 합니다. "
            f"선택한 PDF는 {total_pages}페이지입니다."
        )
    return rows


def get_split_ranges(rows, detailed):
    if detailed:
        names = {row["챕터"]: row["분할 접두어"] for row in rows if row["분할 접두어"] is not None}
        item_chapters = {row["챕터"] for row in rows if row["항목 코드"] != "-"}
        ranges = []
        for row in rows:
            chapter = row["챕터"]
            prefix = names.get(chapter)
            if not isinstance(prefix, str) or not prefix.strip():
                raise ValueError(f"{PAGE_INDEX_PATH.name}에 '{chapter}'의 분할 접두어가 필요합니다.")
            code = row["항목 코드"]
            if code != "-":
                prefix = f"{prefix}_{code}"
            elif chapter in item_chapters:
                prefix = f"{prefix}_INTRO"
            ranges.append((prefix, row["시작페이지"], row["종료페이지"]))
        return ranges

    ranges = []
    for chapter, group in groupby(rows, key=lambda row: row["챕터"]):
        chapter_rows = list(group)
        if any(row["항목 코드"] != "-" for row in chapter_rows):
            name = "_".join(chapter.split())
            ranges.append((name, chapter_rows[0]["시작페이지"], chapter_rows[-1]["종료페이지"]))
    if not ranges:
        raise ValueError(f"{PAGE_INDEX_PATH.name}에 점검항목이 있는 챕터가 필요합니다.")

    # 기존 챕터별 분할과 같이 뒤표지를 마지막 챕터에 포함합니다.
    last_name, last_start, _ = ranges[-1]
    ranges[-1] = (last_name, last_start, rows[-1]["종료페이지"])
    return ranges


def split_pdf_by_sections(pdf_path, out_dir, detailed=False):
    reader = PdfReader(str(pdf_path))
    total_pages = len(reader.pages)
    ranges = get_split_ranges(load_page_index(total_pages), detailed)
    out_dir = Path(out_dir)

    outputs = []
    filenames = set()
    for name, start, end in ranges:
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", name).strip()
        filename = f"{safe_name}_{start}p_to_{end}p.pdf"
        if filename.casefold() in filenames:
            raise ValueError(f"중복된 분할 파일명입니다. {filename}")
        filenames.add(filename.casefold())
        outputs.append((name, start, end, out_dir / filename))

    # 모든 PDF가 저장되면 임시 폴더를 결과 폴더로 옮깁니다.
    with TemporaryDirectory(prefix=".ciip-split-", dir=out_dir.parent) as temp:
        staging_dir = Path(temp) / "pdfs"
        staging_dir.mkdir()
        for _, start, end, output_path in outputs:
            writer = PdfWriter()
            for index in range(start - 1, end):
                writer.add_page(reader.pages[index])
            with (staging_dir / output_path.name).open("wb") as file:
                writer.write(file)
        staging_dir.rename(out_dir)

    return total_pages, outputs


def choose_split_mode(root):
    mode = None

    def select(detailed):
        nonlocal mode
        mode = detailed
        root.quit()

    root.title("CIIP 가이드 분할")
    root.resizable(False, False)
    root.protocol("WM_DELETE_WINDOW", root.quit)
    root.bind("<Escape>", lambda _event: root.quit())

    frame = ttk.Frame(root, padding=16)
    frame.pack()
    ttk.Button(frame, text="챕터별 분할", command=lambda: select(False)).pack(side=tk.LEFT, padx=(0, 8))
    ttk.Button(frame, text="점검항목별 분할", command=lambda: select(True)).pack(side=tk.LEFT)

    root.deiconify()
    root.mainloop()
    root.withdraw()
    return mode


def main():
    root = tk.Tk()
    root.withdraw()
    try:
        selected = filedialog.askopenfilename(
            parent=root,
            title="2026년 CIIP 상세가이드 PDF 선택",
            filetypes=[("PDF files", "*.pdf")],
        )
        if not selected:
            return

        detailed = choose_split_mode(root)
        if detailed is None:
            return

        pdf_path = Path(selected)
        suffix = "SPLIT_DETAIL" if detailed else "SPLIT"
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_dir = pdf_path.with_name(f"{pdf_path.stem}_{suffix}_{timestamp}")
        total_pages, saved = split_pdf_by_sections(pdf_path, out_dir, detailed)

        messagebox.showinfo(
            "완료",
            f"원본 {total_pages}페이지에서 PDF {len(saved)}개를 저장했습니다.\n\n저장 폴더\n{out_dir}",
            parent=root,
        )
    except (OSError, ValueError, PdfReadError, BadZipFile, InvalidFileException) as error:
        messagebox.showerror("분할 오류", str(error), parent=root)
    finally:
        root.destroy()


if __name__ == "__main__":
    main()
