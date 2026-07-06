"""
부서별 월간 지출 엑셀 자동 취합
사용법: python3 aggregate.py [input_dir] [output_file]
기본값: input/ -> output/summary.xlsx
"""
import sys
import os
import glob
from collections import defaultdict
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_DIR = sys.argv[1] if len(sys.argv) > 1 else "input"
OUTPUT_FILE = sys.argv[2] if len(sys.argv) > 2 else "output/summary.xlsx"

COLOR_DARK = "2D2A25"
COLOR_ACCENT = "C75C36"
COLOR_LIGHT = "F5F0EB"
COLOR_CARD = "EAE4DC"

def thin_border():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def load_all(input_dir):
    files = glob.glob(os.path.join(input_dir, "*.xlsx"))
    if not files:
        print(f"오류: {input_dir}/ 에 xlsx 파일 없음")
        sys.exit(1)

    records = []
    for path in sorted(files):
        dept = os.path.basename(path).split("_")[0]
        wb = openpyxl.load_workbook(path)
        ws = wb.active
        headers = [cell.value for cell in ws[1]]
        try:
            col_item = headers.index("항목") + 1
            col_amt  = headers.index("금액(원)") + 1
            col_date = headers.index("날짜") + 1
            col_mem  = headers.index("담당자") + 1
        except ValueError:
            print(f"경고: {path} 헤더 형식 불일치, 건너뜀")
            continue

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            records.append({
                "dept": dept,
                "date": row[col_date - 1],
                "member": row[col_mem - 1],
                "item": row[col_item - 1],
                "amount": row[col_amt - 1] or 0,
            })
        print(f"읽기 완료: {os.path.basename(path)} ({ws.max_row - 1}건)")

    return records

def aggregate(records):
    dept_total = defaultdict(int)
    item_total = defaultdict(int)
    dept_item  = defaultdict(lambda: defaultdict(int))

    for r in records:
        dept_total[r["dept"]] += r["amount"]
        item_total[r["item"]] += r["amount"]
        dept_item[r["dept"]][r["item"]] += r["amount"]

    return dept_total, item_total, dept_item

def write_summary(records, dept_total, item_total, dept_item, output_file):
    wb = openpyxl.Workbook()

    # ── 시트 1: 전사 요약 ──────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "전사 요약"

    def hcell(ws, row, col, value, bg=COLOR_DARK, fg="FFFFFF", bold=True, align="center"):
        c = ws.cell(row=row, column=col, value=value)
        c.font = Font(bold=bold, color=fg)
        c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border = thin_border()
        return c

    def dcell(ws, row, col, value, fmt=None, bg=None, bold=False, align="center"):
        c = ws.cell(row=row, column=col, value=value)
        c.font = Font(bold=bold, color="1E1C19")
        if bg:
            c.fill = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal=align, vertical="center")
        c.border = thin_border()
        if fmt:
            c.number_format = fmt
        return c

    ws1.row_dimensions[1].height = 30
    hcell(ws1, 1, 1, "부서")
    hcell(ws1, 1, 2, "총 지출(원)")
    hcell(ws1, 1, 3, "비율(%)")

    grand_total = sum(dept_total.values())
    for i, (dept, amt) in enumerate(sorted(dept_total.items(), key=lambda x: -x[1]), 2):
        ws1.row_dimensions[i].height = 22
        bg = COLOR_CARD if i % 2 == 0 else COLOR_LIGHT
        dcell(ws1, i, 1, dept, bg=bg, align="left")
        dcell(ws1, i, 2, amt, fmt="#,##0", bg=bg)
        dcell(ws1, i, 3, round(amt / grand_total * 100, 1), fmt="0.0", bg=bg)

    r = len(dept_total) + 2
    hcell(ws1, r, 1, "합계", bg=COLOR_ACCENT)
    hcell(ws1, r, 2, grand_total, bg=COLOR_ACCENT)
    ws1.cell(row=r, column=2).number_format = "#,##0"
    hcell(ws1, r, 3, "100.0", bg=COLOR_ACCENT)

    ws1.column_dimensions["A"].width = 16
    ws1.column_dimensions["B"].width = 18
    ws1.column_dimensions["C"].width = 12

    # ── 시트 2: 항목별 요약 ───────────────────────────────────────
    ws2 = wb.create_sheet("항목별 요약")
    ws2.row_dimensions[1].height = 30
    hcell(ws2, 1, 1, "항목")
    hcell(ws2, 1, 2, "총 지출(원)")

    for i, (item, amt) in enumerate(sorted(item_total.items(), key=lambda x: -x[1]), 2):
        ws2.row_dimensions[i].height = 22
        bg = COLOR_CARD if i % 2 == 0 else COLOR_LIGHT
        dcell(ws2, i, 1, item, bg=bg, align="left")
        dcell(ws2, i, 2, amt, fmt="#,##0", bg=bg)

    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 18

    # ── 시트 3: 부서×항목 크로스탭 ────────────────────────────────
    ws3 = wb.create_sheet("부서×항목")
    depts = sorted(dept_total.keys())
    items = sorted(item_total.keys())

    hcell(ws3, 1, 1, "항목 \\ 부서")
    for j, dept in enumerate(depts, 2):
        hcell(ws3, 1, j, dept)
    hcell(ws3, 1, len(depts) + 2, "합계", bg=COLOR_ACCENT)

    for i, item in enumerate(items, 2):
        bg = COLOR_CARD if i % 2 == 0 else COLOR_LIGHT
        dcell(ws3, i, 1, item, bg=bg, align="left")
        row_total = 0
        for j, dept in enumerate(depts, 2):
            amt = dept_item[dept].get(item, 0)
            row_total += amt
            dcell(ws3, i, j, amt or "-", fmt="#,##0" if amt else None, bg=bg)
        dcell(ws3, i, len(depts) + 2, row_total, fmt="#,##0", bg=COLOR_LIGHT, bold=True)

    col_totals_row = len(items) + 2
    hcell(ws3, col_totals_row, 1, "합계", bg=COLOR_ACCENT)
    for j, dept in enumerate(depts, 2):
        hcell(ws3, col_totals_row, j, dept_total[dept], bg=COLOR_ACCENT)
        ws3.cell(row=col_totals_row, column=j).number_format = "#,##0"
    hcell(ws3, col_totals_row, len(depts) + 2, grand_total, bg=COLOR_ACCENT)
    ws3.cell(row=col_totals_row, column=len(depts) + 2).number_format = "#,##0"

    ws3.column_dimensions["A"].width = 22
    for j in range(2, len(depts) + 3):
        ws3.column_dimensions[get_column_letter(j)].width = 16

    # ── 시트 4: 원본 데이터 ───────────────────────────────────────
    ws4 = wb.create_sheet("원본 데이터")
    headers = ["부서", "날짜", "담당자", "항목", "금액(원)"]
    ws4.row_dimensions[1].height = 28
    for j, h in enumerate(headers, 1):
        hcell(ws4, 1, j, h)

    for i, r in enumerate(sorted(records, key=lambda x: (x["dept"], str(x["date"]))), 2):
        bg = COLOR_CARD if i % 2 == 0 else COLOR_LIGHT
        dcell(ws4, i, 1, r["dept"], bg=bg, align="left")
        dcell(ws4, i, 2, str(r["date"]) if r["date"] else "", bg=bg)
        dcell(ws4, i, 3, r["member"], bg=bg)
        dcell(ws4, i, 4, r["item"], bg=bg, align="left")
        dcell(ws4, i, 5, r["amount"], fmt="#,##0", bg=bg)

    for col, w in zip("ABCDE", [14, 14, 12, 22, 16]):
        ws4.column_dimensions[col].width = w

    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    wb.save(output_file)
    print(f"\n취합 완료 → {output_file}")
    print(f"  총 {len(records)}건 / 전사 합계: {grand_total:,}원")
    print(f"  시트: 전사 요약 / 항목별 요약 / 부서×항목 / 원본 데이터")

if __name__ == "__main__":
    print(f"=== 엑셀 취합 시작: {INPUT_DIR}/ ===\n")
    records = load_all(INPUT_DIR)
    dept_total, item_total, dept_item = aggregate(records)
    write_summary(records, dept_total, item_total, dept_item, OUTPUT_FILE)
