"""Small Windows workshop: map values between two visible Excel workbooks."""

from datetime import datetime
from pathlib import Path
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


ROOT = Path(__file__).resolve().parent
SAMPLES = ROOT / "samples"
OUTPUT = ROOT / "output"
SOURCE_PATH = SAMPLES / "source.xlsx"
TARGET_PATH = SAMPLES / "target.xlsx"


def normalize(text):
    return re.sub(r"[^0-9a-z가-힣]", "", str(text).lower())


def match_rows(source_rows, target_rows):
    """Return (label, value, target address) for matching labels."""
    targets = {normalize(label): address for label, address in target_rows}
    return [(label, value, targets.get(normalize(label), "")) for label, value in source_rows]


def make_samples(excel):
    """Create two tiny workbooks in Excel, once, for the guided exercise."""
    SAMPLES.mkdir(exist_ok=True)
    if not SOURCE_PATH.exists():
        book = excel.Workbooks.Add()
        sheet = book.Worksheets(1)
        sheet.Name = "원본데이터"
        sheet.Range("A1:B1").Value = (("항목", "값"),)
        rows = (
            ("발전소명", "실습 태양광발전소"),
            ("대표자", "김실습"),
            ("설비용량", 99.9),
        )
        sheet.Range("A2:B4").Value = rows
        sheet.Range("A1:B1").Font.Bold = True
        sheet.Columns("A").ColumnWidth = 20
        sheet.Columns("B").ColumnWidth = 32
        book.SaveAs(str(SOURCE_PATH.resolve()), FileFormat=51)
        book.Close(SaveChanges=False)
    if not TARGET_PATH.exists():
        book = excel.Workbooks.Add()
        input_sheet = book.Worksheets(1)
        input_sheet.Name = "입력"
        input_sheet.Range("D5").Value = "대상 양식 — 초록색 칸에 자동 입력"
        input_sheet.Range("D5").Font.Bold = True
        input_sheet.Range("D5").Font.Size = 16
        input_sheet.Columns("D").ColumnWidth = 23
        input_sheet.Columns("F").ColumnWidth = 32
        for row, label in ((12, "발전소명"), (13, "대표자"), (20, "설비용량")):
            input_sheet.Range(f"D{row}").Value = label
            input_sheet.Range(f"F{row}").Interior.Color = 0xD7F3E3
        form = book.Worksheets.Add(After=input_sheet)
        form.Name = "신청서"
        form.Range("A1").Value = "신청서 — 입력 시트에서 자동 반영"
        form.Range("A1").Font.Bold = True
        form.Columns("A").ColumnWidth = 20
        form.Columns("B").ColumnWidth = 32
        for form_row, input_row, label in ((3, 12, "발전소명"), (4, 13, "대표자"), (5, 20, "설비용량")):
            form.Range(f"A{form_row}").Value = label
            form.Range(f"B{form_row}").Formula = f"='입력'!F{input_row}"
        book.SaveAs(str(TARGET_PATH.resolve()), FileFormat=51)
        book.Close(SaveChanges=False)


class Bridge:
    def __init__(self, root):
        self.root = root
        self.root.title("엑셀 연결 실습")
        self.root.geometry("830x520")
        self.excel = None
        self.source_book = None
        self.target_book = None
        self.source_path = tk.StringVar(value=str(SOURCE_PATH))
        self.target_path = tk.StringVar(value=str(TARGET_PATH))
        self.status = tk.StringVar(value="두 엑셀 파일을 선택하고 '파일 열기'를 누르세요.")
        self.rows = []
        self.current = 0
        self._build_ui()

    def _build_ui(self):
        frame = ttk.Frame(self.root, padding=18)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="엑셀 두 개를 연결해 값 옮기기", font=("Malgun Gothic", 16, "bold")).pack(anchor="w")
        ttk.Label(frame, text="원본의 항목과 대상 입력 시트의 항목명을 맞춰 보여줍니다. 대상 셀은 더블클릭해 바꿀 수 있습니다.").pack(anchor="w", pady=(5, 16))
        for title, var in (("원본 엑셀", self.source_path), ("대상 엑셀", self.target_path)):
            line = ttk.Frame(frame)
            line.pack(fill="x", pady=3)
            ttk.Label(line, text=title, width=10).pack(side="left")
            ttk.Entry(line, textvariable=var).pack(side="left", fill="x", expand=True, padx=5)
            ttk.Button(line, text="선택", command=lambda v=var: self.pick(v)).pack(side="left")
        actions = ttk.Frame(frame)
        actions.pack(fill="x", pady=12)
        ttk.Button(actions, text="1. 파일 열기·매칭", command=self.open_files).pack(side="left")
        self.run_button = ttk.Button(actions, text="2. Excel에 입력 실행", command=self.start, state="disabled")
        self.run_button.pack(side="left", padx=8)
        ttk.Label(actions, text="원본은 수정하지 않고 대상 복사본을 만듭니다.").pack(side="left", padx=8)
        self.table = ttk.Treeview(frame, columns=("label", "value", "address"), show="headings", height=8)
        for key, title, width in (("label", "원본 항목", 170), ("value", "원본 값", 330), ("address", "대상 셀", 150)):
            self.table.heading(key, text=title)
            self.table.column(key, width=width)
        self.table.pack(fill="both", expand=True)
        self.table.bind("<Double-1>", self.edit_address)
        ttk.Label(frame, textvariable=self.status, wraplength=780).pack(anchor="w", pady=(12, 0))

    def pick(self, var):
        path = filedialog.askopenfilename(filetypes=[("Excel 파일", "*.xlsx")])
        if path:
            var.set(path)

    def open_files(self):
        try:
            import win32com.client

            if self.excel is None:
                self.excel = win32com.client.DispatchEx("Excel.Application")
                self.excel.Visible = True
                self.excel.DisplayAlerts = False
                self.excel.ScreenUpdating = True
                make_samples(self.excel)
            for book in (self.source_book, self.target_book):
                if book is not None:
                    book.Close(SaveChanges=False)
            source = Path(self.source_path.get())
            target = Path(self.target_path.get())
            if not source.is_file() or not target.is_file():
                raise ValueError("선택한 엑셀 파일을 찾을 수 없습니다.")
            self.source_book = self.excel.Workbooks.Open(str(source.resolve()), ReadOnly=True)
            self.target_book = self.excel.Workbooks.Open(str(target.resolve()), ReadOnly=True)
            source_sheet = self.source_book.Worksheets(1)
            input_sheet = self.target_book.Worksheets("입력")
            source_rows = []
            source_last = source_sheet.UsedRange.Row + source_sheet.UsedRange.Rows.Count - 1
            for row in range(2, min(source_last, 100) + 1):
                label = source_sheet.Cells(row, 1).Value
                value = source_sheet.Cells(row, 2).Value
                if label is not None:
                    source_rows.append((str(label), value))
            target_rows = []
            target_last = input_sheet.UsedRange.Row + input_sheet.UsedRange.Rows.Count - 1
            for row in range(1, min(target_last, 250) + 1):
                label = input_sheet.Cells(row, 4).Value  # D: labels
                if label is not None:
                    target_rows.append((str(label), f"F{row}"))
            self.rows = match_rows(source_rows, target_rows)
            self.refresh_table()
            matched = sum(bool(address) for _, _, address in self.rows)
            self.status.set(f"원본 {len(self.rows)}개 항목 중 {matched}개를 연결했습니다. 빈 대상 셀은 더블클릭해 입력하세요.")
            self.run_button.config(state="normal" if matched else "disabled")
            try:
                self.excel.Windows.Arrange(1)  # Side-by-side Excel windows.
            except Exception:
                pass  # The matching screen still works if Excel cannot tile windows.
        except Exception as exc:
            messagebox.showerror("파일 열기 실패", str(exc))

    def refresh_table(self):
        self.table.delete(*self.table.get_children())
        for row in self.rows:
            self.table.insert("", "end", values=row)

    def edit_address(self, event):
        if self.table.identify_column(event.x) != "#3":
            return
        item = self.table.identify_row(event.y)
        if not item:
            return
        index = self.table.index(item)
        box = tk.Toplevel(self.root)
        box.title("대상 셀 변경")
        box.geometry("320x120")
        ttk.Label(box, text=f"{self.rows[index][0]}의 대상 셀 (예: F12)").pack(pady=8)
        entry = ttk.Entry(box)
        entry.insert(0, self.rows[index][2])
        entry.pack(fill="x", padx=18)
        entry.focus_set()

        def save():
            address = entry.get().strip().upper()
            if address and not re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]{0,5}", address):
                messagebox.showerror("잘못된 주소", "F12처럼 셀 주소를 입력하세요.", parent=box)
                return
            label, value, _ = self.rows[index]
            self.rows[index] = (label, value, address)
            self.refresh_table()
            self.run_button.config(state="normal" if any(r[2] for r in self.rows) else "disabled")
            box.destroy()

        ttk.Button(box, text="적용", command=save).pack(pady=8)
        box.bind("<Return>", lambda _: save())

    def start(self):
        try:
            if self.target_book is None:
                raise ValueError("먼저 파일을 열어주세요.")
            mapping = [(label, value, address) for label, value, address in self.rows if address]
            if not mapping:
                raise ValueError("연결된 항목이 없습니다.")
            OUTPUT.mkdir(exist_ok=True)
            result = OUTPUT / f"result_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
            self.target_book.SaveCopyAs(str(result.resolve()))
            self.target_book.Close(SaveChanges=False)
            self.target_book = self.excel.Workbooks.Open(str(result.resolve()))
            self.target_book.Worksheets("입력").Activate()
            self.rows_to_write = mapping
            self.current = 0
            self.run_button.config(state="disabled")
            self.status.set("대상 복사본에 입력 중…")
            self.root.withdraw()  # Let the participant watch Excel while cells fill.
            self.root.after(500, self.write_next)
        except Exception as exc:
            self.root.deiconify()
            messagebox.showerror("실행 실패", str(exc))

    def write_next(self):
        try:
            if self.current >= len(self.rows_to_write):
                self.excel.CalculateFull()
                self.target_book.Save()
                self.root.deiconify()
                self.status.set(f"완료! {self.target_book.FullName} — Excel의 '신청서' 시트도 확인하세요.")
                self.run_button.config(state="normal")
                return
            label, value, address = self.rows_to_write[self.current]
            cell = self.target_book.Worksheets("입력").Range(address)
            cell.Select()
            if isinstance(value, str):
                cell.NumberFormat = "@"
            cell.Value2 = value
            self.current += 1
            self.status.set(f"{self.current}/{len(self.rows_to_write)}  {label} → 입력!{address}: {value}")
            self.root.after(900, self.write_next)
        except Exception as exc:
            self.root.deiconify()
            self.run_button.config(state="normal")
            messagebox.showerror("입력 중 오류", str(exc))


def main():
    if sys.platform != "win32":
        raise SystemExit("이 실습은 Windows의 Microsoft Excel에서 실행하세요.")
    root = tk.Tk()
    Bridge(root)
    root.mainloop()


if __name__ == "__main__":
    main()
