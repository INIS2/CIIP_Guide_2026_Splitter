import os
import re
import subprocess
import sys
import tkinter as tk
from itertools import groupby
from pathlib import Path
from queue import Empty, Queue
from tempfile import TemporaryDirectory
from threading import Thread
from tkinter import filedialog, font, ttk
from tkinter.scrolledtext import ScrolledText

from PyPDF2 import PdfReader, PdfWriter
from openpyxl import load_workbook


DATA_DIR = Path(__file__).resolve().parent
PAGE_INDEX_PATH = DATA_DIR / "CIIP_Guide_2026_index.xlsx"


def load_page_index(total_pages):
    workbook = load_workbook(PAGE_INDEX_PATH, read_only=True, data_only=True)
    try:
        sheet_rows = iter(workbook.worksheets[0].values)
        headers = next(sheet_rows, ())
        required = {"챕터", "항목 코드", "시작페이지", "종료페이지"}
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


def build_split_ranges(rows, by_item):
    if by_item:
        ranges = []
        for row in rows:
            chapter = row["챕터"]
            code = row["항목 코드"]
            name = chapter if code == "-" else f"{chapter}_{code}"
            ranges.append((name, row["시작페이지"], row["종료페이지"]))
        return ranges

    ranges = []
    for chapter, group in groupby(rows, key=lambda row: row["챕터"]):
        chapter_rows = list(group)
        if any(row["항목 코드"] != "-" for row in chapter_rows):
            ranges.append((chapter, chapter_rows[0]["시작페이지"], chapter_rows[-1]["종료페이지"]))
    if not ranges:
        raise ValueError(f"{PAGE_INDEX_PATH.name}에 점검항목이 있는 챕터가 필요합니다.")

    # 기존 챕터별 분할과 같이 뒤표지를 마지막 챕터에 포함합니다.
    last_name, last_start, _ = ranges[-1]
    ranges[-1] = (last_name, last_start, rows[-1]["종료페이지"])
    return ranges


def split_pdf(pdf_path, output_dir, by_item=False, *, include_page_range=True, report=None):
    output_dir = Path(output_dir)
    if output_dir.exists():
        raise FileExistsError(f"저장 위치에 같은 이름의 폴더 또는 파일이 있습니다. {output_dir}")

    if report is not None:
        report("원본 PDF를 여는 중입니다.")
    reader = PdfReader(str(pdf_path))
    total_pages = len(reader.pages)
    if report is not None:
        report(f"원본 {total_pages}페이지를 확인했습니다. 엑셀 분할표를 읽는 중입니다.")
    ranges = build_split_ranges(load_page_index(total_pages), by_item)

    outputs = []
    filenames = set()
    for name, start, end in ranges:
        safe_name = re.sub(r'[\\/:*?"<>|]', "_", "_".join(name.split()))
        page_suffix = f"_{start}p_to_{end}p" if include_page_range else ""
        filename = f"{safe_name}{page_suffix}.pdf"
        if filename.casefold() in filenames:
            raise ValueError(f"중복된 분할 파일명입니다. {filename}")
        filenames.add(filename.casefold())
        outputs.append((name, start, end, output_dir / filename))

    # 모든 PDF가 저장되면 임시 폴더를 결과 폴더로 옮깁니다.
    if report is not None:
        report(f"PDF {len(outputs)}개를 분할합니다.")
    with TemporaryDirectory(prefix=".ciip-split-", dir=output_dir.parent) as temp:
        staging_dir = Path(temp) / "pdfs"
        staging_dir.mkdir()
        for number, (_, start, end, output_path) in enumerate(outputs, 1):
            if report is not None:
                report(f"[{number}/{len(outputs)}] {output_path.name}")
            writer = PdfWriter()
            for index in range(start - 1, end):
                writer.add_page(reader.pages[index])
            with (staging_dir / output_path.name).open("wb") as file:
                writer.write(file)
        staging_dir.rename(output_dir)

    return total_pages, outputs


def open_result_folder(path):
    if sys.platform == "win32":
        os.startfile(path)
    else:
        command = "open" if sys.platform == "darwin" else "xdg-open"
        subprocess.Popen([command, str(path)])


class SplitWindow:
    def __init__(self, root):
        self.root = root
        self.pdf_path = tk.StringVar(master=root)
        self.by_item = tk.BooleanVar(master=root, value=False)
        self.include_page_range = tk.BooleanVar(master=root, value=True)
        self.status = tk.StringVar(master=root, value="PDF를 선택해 주세요.")
        self.events = Queue()
        self.running = False

        root.title("2026 CIIP 상세가이드 PDF 분할")
        root.geometry("780x610")
        root.minsize(640, 510)
        root.protocol("WM_DELETE_WINDOW", self.close)

        frame = ttk.Frame(root, padding=24)
        frame.pack(fill=tk.BOTH, expand=True)
        self.title_font = font.nametofont("TkDefaultFont", root=root).copy()
        self.title_font.configure(size=19, weight="bold")
        ttk.Label(frame, text="2026 CIIP 상세가이드 PDF 분할", font=self.title_font).pack(anchor=tk.W)
        ttk.Label(frame, text="원본 PDF를 챕터별 또는 점검항목별로 나눕니다. 결과는 원본 PDF와 같은 위치에 저장됩니다.",
                  wraplength=560).pack(anchor=tk.W, pady=(5, 18))

        source = ttk.LabelFrame(frame, text="원본 PDF", padding=12)
        source.pack(fill=tk.X)
        ttk.Entry(source, textvariable=self.pdf_path, state="readonly").pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.browse_button = ttk.Button(source, text="PDF 선택…", command=self.choose_pdf)
        self.browse_button.pack(side=tk.LEFT, padx=(8, 0))

        modes = ttk.LabelFrame(frame, text="분할 방식", padding=12)
        modes.pack(fill=tk.X, pady=(12, 0))
        self.chapter_button = ttk.Radiobutton(modes, text="챕터별 분할", variable=self.by_item, value=False)
        self.chapter_button.grid(row=0, column=0, sticky=tk.W)
        ttk.Label(modes, text="12개 챕터를 각각 저장").grid(row=1, column=0, sticky=tk.W, padx=(20, 24))
        self.item_button = ttk.Radiobutton(modes, text="점검항목별 분할", variable=self.by_item, value=True)
        self.item_button.grid(row=0, column=1, sticky=tk.W)
        ttk.Label(modes, text="점검 코드마다 별도 PDF로 저장").grid(row=1, column=1, sticky=tk.W, padx=(20, 0))

        self.page_range_checkbox = ttk.Checkbutton(
            frame, text="파일명에 페이지 범위 포함", variable=self.include_page_range
        )
        self.page_range_checkbox.pack(anchor=tk.W, pady=(10, 0))

        actions = ttk.Frame(frame)
        actions.pack(fill=tk.X, pady=(16, 12))
        self.start_button = ttk.Button(actions, text="분할 시작", command=self.start_split, state=tk.DISABLED, padding=(18, 7))
        self.start_button.pack(side=tk.LEFT)
        ttk.Label(actions, textvariable=self.status).pack(side=tk.LEFT, padx=12)

        ttk.Label(frame, text="진행 로그").pack(anchor=tk.W, pady=(0, 5))
        self.log = ScrolledText(frame, height=8, wrap=tk.CHAR, state=tk.DISABLED, font="TkTextFont",
                                padx=9, pady=8)
        self.log.pack(fill=tk.BOTH, expand=True)
        self.browse_button.focus_set()

    def choose_pdf(self):
        selected = filedialog.askopenfilename(
            parent=self.root,
            title="2026년 CIIP 상세가이드 PDF 선택",
            filetypes=[("PDF files", "*.pdf")],
        )
        if selected:
            self.pdf_path.set(selected)
            self.status.set("분할할 준비가 됐습니다.")
            self.start_button.state(["!disabled"])

    def start_split(self):
        pdf_path = Path(self.pdf_path.get())
        by_item = self.by_item.get()
        include_page_range = self.include_page_range.get()
        folder_name = "CIIP_Guide_2026_by_Items" if by_item else "CIIP_Guide_2026_by_Chapters"
        output_dir = pdf_path.parent / folder_name
        self.set_running(True)
        self.status.set("분할 중…")
        mode = "점검항목별 분할" if by_item else "챕터별 분할"
        self.write_log(f"\n{mode} 시작\n원본 PDF: {pdf_path}\n저장 폴더: {output_dir}")
        Thread(target=self.run_split, args=(pdf_path, output_dir, by_item, include_page_range)).start()
        self.root.after(60, self.read_events)

    def run_split(self, pdf_path, output_dir, by_item, include_page_range):
        try:
            total_pages, saved = split_pdf(
                pdf_path,
                output_dir,
                by_item,
                include_page_range=include_page_range,
                report=lambda line: self.events.put(("log", line)),
            )
        except Exception as error:
            self.events.put(("error", f"{type(error).__name__}: {error}"))
        else:
            self.events.put(("done", (output_dir, total_pages, len(saved))))

    def read_events(self):
        for _ in range(100):
            try:
                event, data = self.events.get_nowait()
            except Empty:
                break

            if event == "log":
                self.write_log(data)
                continue

            self.set_running(False)
            if event == "error":
                self.status.set("분할 중단. 로그를 확인해 주세요.")
                self.write_log(f"오류: {data}")
            else:
                output_dir, total_pages, saved_count = data
                self.status.set(f"완료 · PDF {saved_count}개 저장")
                self.write_log(f"완료: 원본 {total_pages}페이지에서 PDF {saved_count}개를 저장했습니다.\n{output_dir}")
                try:
                    open_result_folder(output_dir)
                except OSError as error:
                    self.write_log(f"결과 폴더 열기 실패: {error}")
            return
        self.root.after(60, self.read_events)

    def set_running(self, running):
        self.running = running
        state = ["disabled"] if running else ["!disabled"]
        for button in (
            self.browse_button, self.chapter_button, self.item_button,
            self.page_range_checkbox, self.start_button,
        ):
            button.state(state)

    def write_log(self, text):
        self.log.configure(state=tk.NORMAL)
        self.log.insert(tk.END, text + "\n")
        self.log.see(tk.END)
        self.log.configure(state=tk.DISABLED)

    def close(self):
        if self.running:
            self.write_log("분할이 끝난 뒤 창을 닫을 수 있습니다.")
        else:
            self.root.destroy()


def main():
    root = tk.Tk()
    SplitWindow(root)
    root.mainloop()


if __name__ == "__main__":
    main()
