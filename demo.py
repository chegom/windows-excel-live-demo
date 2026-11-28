"""Show CSV values being written into a visible Windows Excel workbook."""

import argparse
import csv
from pathlib import Path
import sys
import time


ROOT = Path(__file__).resolve().parent
FIELDS = [
    ("발전소·공사명", "F12", "text"),
    ("대표자 이름", "F13", "text"),
    ("주민·법인등록번호", "G14", "text"),
    ("발전소 현장주소", "F15", "text"),
    ("사업주 현주소", "F17", "text"),
    ("사업주 연락처", "F19", "text"),
    ("설비용량 (kW)", "F20", "number"),
    ("설치방법", "F21", "text"),
    ("공급전압 (V)", "F22", "number"),
    ("발전방식", "F23", "text"),
    ("총사업비 (천원)", "F24", "number"),
]


def read_source(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)
        if reader.fieldnames != ["항목", "값"]:
            raise ValueError("CSV 첫 줄은 정확히 '항목,값'이어야 합니다.")
        rows = list(reader)
    values = {}
    for row in rows:
        label = row["항목"].strip()
        if label in values:
            raise ValueError(f"중복 항목: {label}")
        values[label] = row["값"].strip()
    result = []
    for label, address, kind in FIELDS:
        value = values.get(label, "")
        if label in {"발전소·공사명", "대표자 이름", "발전소 현장주소", "설비용량 (kW)"} and not value:
            raise ValueError(f"필수 항목 누락: {label}")
        if kind == "number" and value:
            try:
                value = float(value)
            except ValueError as exc:
                raise ValueError(f"숫자 항목에 잘못된 값: {label}={value}") from exc
        result.append((label, address, value, kind))
    return result


def make_demo_workbook(excel):
    """Make a small workbook with the same input addresses as the supplied template."""
    book = excel.Workbooks.Add()
    sheet = book.Worksheets(1)
    sheet.Name = "입력"
    sheet.Range("D5").Value = "태양광 허가 정보 입력 실습"
    sheet.Range("D5").Font.Bold = True
    sheet.Range("D5").Font.Size = 18
    sheet.Range("D7").Value = "항목"
    sheet.Range("F7").Value = "입력값"
    sheet.Columns("D").ColumnWidth = 24
    sheet.Columns("E").ColumnWidth = 5
    sheet.Columns("F").ColumnWidth = 48
    sheet.Columns("G").ColumnWidth = 22
    for label, address, _ in FIELDS:
        sheet.Range("D" + address[1:]).Value = label
        sheet.Range(address).Interior.Color = 0xE8F5E9
    form = book.Worksheets.Add(After=sheet)
    form.Name = "신청서 예시"
    form.Columns("A").ColumnWidth = 24
    form.Columns("B").ColumnWidth = 48
    form.Range("A1").Value = "신청서 예시 — 입력 시트와 수식으로 연결"
    form.Range("A1").Font.Bold = True
    for row, (label, address, _) in enumerate(FIELDS, start=3):
        form.Cells(row, 1).Value = label
        form.Cells(row, 2).Formula = f"='입력'!{address}"
    return book


def run_excel(items, template, output, delay):
    if sys.platform != "win32":
        raise RuntimeError("화면 시연은 Windows와 Microsoft Excel에서 실행해야 합니다.")
    import win32com.client  # Installed from requirements.txt on Windows

    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False
    excel.ScreenUpdating = True
    book = None
    try:
        book = excel.Workbooks.Open(str(template.resolve())) if template else make_demo_workbook(excel)
        sheet = book.Worksheets("입력")
        # Save a copy before writing; the participant's template is never overwritten.
        output.parent.mkdir(parents=True, exist_ok=True)
        book.SaveAs(str(output.resolve()), FileFormat=51)  # .xlsx
        sheet.Activate()
        sheet.Range("D5").Select()
        print("Excel이 열렸습니다. 3초 뒤 입력을 시작합니다.", flush=True)
        time.sleep(3)
        for index, (label, address, value, kind) in enumerate(items, start=1):
            cell = sheet.Range(address)
            cell.Select()
            if kind == "text":
                cell.NumberFormat = "@"  # Keep IDs and phone numbers as text.
            cell.Value2 = value if value != "" else None
            print(f"{index:02d}/{len(items)}  {label} → 입력!{address}: {value}", flush=True)
            time.sleep(delay)
        excel.CalculateFull()
        book.Save()
        print(f"저장 완료: {output}", flush=True)
        print("Excel 창을 열어 둡니다. '신청서 예시' 또는 실제 양식의 신청서 시트를 확인하세요.")
    except Exception:
        if book is not None:
            book.Close(SaveChanges=False)
        excel.Quit()
        raise


def main():
    parser = argparse.ArgumentParser(description="CSV 값을 Excel 화면에 차례대로 입력합니다.")
    parser.add_argument("--source", type=Path, default=ROOT / "sample_source.csv")
    parser.add_argument("--template", type=Path, help="실제 허가 양식 파일. 생략하면 안전한 실습 양식을 만듭니다.")
    parser.add_argument("--output", type=Path, default=ROOT / "output" / "demo_result.xlsx")
    parser.add_argument("--delay", type=float, default=0.7, help="셀마다 대기할 초 (기본 0.7)")
    parser.add_argument("--dry-run", action="store_true", help="Excel 없이 CSV와 연결 규칙만 검사")
    args = parser.parse_args()
    if args.delay < 0:
        parser.error("--delay는 0 이상이어야 합니다.")
    if args.template and not args.template.is_file():
        parser.error(f"양식 파일이 없습니다: {args.template}")
    try:
        items = read_source(args.source)
        if args.dry_run:
            for label, address, value, _ in items:
                print(f"{label} → 입력!{address}: {value}")
            print("CSV 검사 완료. 실제 Excel은 열지 않았습니다.")
        else:
            run_excel(items, args.template, args.output, args.delay)
    except (OSError, ValueError, RuntimeError) as exc:
        parser.exit(1, f"오류: {exc}\n")


if __name__ == "__main__":
    main()
