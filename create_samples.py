import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import random
from datetime import date, timedelta

DEPARTMENTS = {
    "개발팀": [
        ("클라우드 비용", 380000),
        ("소프트웨어 라이선스", 120000),
        ("장비 구매", 250000),
        ("교육/세미나", 80000),
        ("도서 구입", 30000),
    ],
    "마케팅팀": [
        ("광고비", 500000),
        ("콘텐츠 제작", 200000),
        ("행사 운영", 350000),
        ("출장비", 150000),
        ("소모품", 40000),
    ],
    "영업팀": [
        ("고객 접대비", 180000),
        ("출장비", 220000),
        ("인쇄물 제작", 60000),
        ("교통비", 90000),
        ("소모품", 35000),
    ],
}

MEMBERS = {
    "개발팀": ["김철수", "이영희", "박민준", "정수연"],
    "마케팅팀": ["최지우", "한도윤", "오서현"],
    "영업팀": ["윤재호", "임나영", "송민석", "강태양"],
}

def make_sample(dept_name, items, members, year=2025, month=6):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{month}월 지출내역"

    header_fill = PatternFill("solid", fgColor="2D2A25")
    header_font = Font(bold=True, color="FFFFFF")
    headers = ["날짜", "담당자", "항목", "금액(원)", "비고"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 20

    start = date(year, month, 1)
    row = 2
    for item_name, base_amount in items:
        count = random.randint(1, 3)
        for _ in range(count):
            day_offset = random.randint(0, 27)
            d = start + timedelta(days=day_offset)
            amount = base_amount + random.randint(-base_amount // 5, base_amount // 5)
            amount = (amount // 1000) * 1000
            ws.cell(row=row, column=1, value=d.strftime("%Y-%m-%d"))
            ws.cell(row=row, column=2, value=random.choice(members))
            ws.cell(row=row, column=3, value=item_name)
            ws.cell(row=row, column=4, value=amount)
            ws.cell(row=row, column=5, value="")
            ws.cell(row=row, column=4).number_format = "#,##0"
            row += 1

    return wb

if __name__ == "__main__":
    for dept, items in DEPARTMENTS.items():
        wb = make_sample(dept, items, MEMBERS[dept])
        path = f"input/{dept}_2025년6월_지출내역.xlsx"
        wb.save(path)
        print(f"생성: {path}")
    print("샘플 데이터 생성 완료")
