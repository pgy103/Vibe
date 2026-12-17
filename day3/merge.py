#!/usr/bin/env python3
"""신청서 폴더의 엑셀 파일을 합쳐 참가자명단.xlsx를 만듭니다. (필요: pip install openpyxl)

실행: python3 merge.py

1. 열 이름 통일: '전화번호' → '연락처'. 빈 행은 버립니다.
2. 중복 처리: 이름과 연락처가 같으면 신청일이 가장 늦은 것만 남깁니다.
3. 지운 행 기록: 중복과 빈 행을 '지운 행' 시트에 적습니다.
4. 집계: '학과별 인원', '학년별 인원' 시트에 표와 막대 차트를 만듭니다.
5. 검증: 원본 행 수와 최종 인원, 집계 합계가 맞지 않으면 저장하지 않습니다.

원본은 수정하지 않고, 결과 파일이 이미 있으면 번호를 붙여 저장합니다.
"""
import re
import sys
import unicodedata
import zipfile
from collections import Counter
from io import BytesIO
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Font, PatternFill

HERE = Path(__file__).resolve().parent
SOURCE = HERE / "신청서"
OUTPUT = HERE / "참가자명단.xlsx"

COLUMNS = ["이름", "학과", "학년", "연락처", "신청일"]
RENAME = {"전화번호": "연락처"}
NO_GRADE = "미기재"

FONT = "맑은 고딕"
NAVY = "1F3864"
CENTERED = {"학년", "연락처", "신청일", "이유", "인원"}


# ── 읽기 ────────────────────────────────────────────────
def clean(column, value):
    """비교할 수 있도록 값의 형식을 통일한다."""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    value = "" if value is None else unicodedata.normalize("NFC", str(value)).strip()
    if column == "학과":
        return re.sub(r"\s+", "", value)
    if column == "학년":
        return int(value) if value.isdigit() else value or NO_GRADE
    if column == "연락처":
        digits = re.sub(r"\D", "", value)
        if len(digits) == 11:
            return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
    return value


def read_form(path):
    """(신청 목록, 빈 행의 출처 목록, 열 이름 아래의 행 수)를 반환한다."""
    rows = list(load_workbook(path, data_only=True).active.iter_rows(values_only=True))
    for head, row in enumerate(rows):       # 제목 줄이 있을 수 있어 열 이름 줄을 찾는다
        names = [RENAME.get(str(v).strip(), str(v).strip()) for v in row]
        if set(COLUMNS) <= set(names):
            break
    else:
        sys.exit(f"중단: {path.name}에서 열 이름({', '.join(COLUMNS)})을 찾지 못했습니다.")

    people, blanks = [], []
    for number, row in enumerate(rows[head + 1:], start=head + 2):
        # macOS에서 자모가 분리된 파일명을 일반 한글로 적는다.
        source = unicodedata.normalize("NFC", f"{path.name} {number}행")
        if all(v is None or not str(v).strip() for v in row):
            blanks.append(source)
            continue
        person = {c: clean(c, row[names.index(c)]) for c in COLUMNS}
        person["출처"] = source
        people.append(person)
    return people, blanks, len(rows) - head - 1


def split_duplicates(people):
    """(남길 사람, [(지울 사람, 남긴 사람)])을 반환한다."""
    latest = {}
    for i, p in enumerate(people):
        # 이름이나 연락처가 비어 있으면 같은 사람인지 알 수 없어 합치지 않는다.
        p["key"] = (p["이름"], p["연락처"]) if p["이름"] and p["연락처"] else i
        if p["key"] not in latest or p["신청일"] >= latest[p["key"]]["신청일"]:
            latest[p["key"]] = p
    kept = [p for p in people if latest[p["key"]] is p]
    removed = [(p, latest[p["key"]]) for p in people if latest[p["key"]] is not p]
    return kept, removed


# ── 쓰기 ────────────────────────────────────────────────
def text_width(value):
    return sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in str(value))


def add_sheet(book, title, header, rows):
    sheet = book.create_sheet(title)
    for row in [header, *rows]:
        sheet.append(row)
    for column in sheet.iter_cols():
        name = column[0].value
        for cell in column:
            cell.font = Font(name=FONT, size=11)
            if name in CENTERED:
                cell.alignment = Alignment(horizontal="center")
        column[0].font = Font(name=FONT, size=11, bold=True, color="FFFFFF")
        column[0].fill = PatternFill("solid", fgColor=NAVY)
        column[0].alignment = Alignment(horizontal="center", vertical="center")
        longest = max(text_width(c.value) for c in column
                      if c.value is not None and not str(c.value).startswith("="))
        sheet.column_dimensions[column[0].column_letter].width = longest * 1.1 + 3
    sheet.row_dimensions[1].height = 22
    sheet.freeze_panes = "A2"
    return sheet


def add_count_sheet(book, name, source_column, counts, bar_type):
    """항목별 인원표와 막대 차트를 만들고, 수식 칸의 계산값 {칸: 값}을 반환한다."""
    last = len(counts) + 1
    rows = [[item, f"=COUNTIF(명단!${source_column}:${source_column},A{i})"]
            for i, (item, _) in enumerate(counts, 2)]
    sheet = add_sheet(book, f"{name}별 인원", [name, "인원"],
                      [*rows, ["합계", f"=SUM(B2:B{last})"]])
    for cell in sheet[last + 1]:
        cell.font = Font(name=FONT, size=11, bold=True)

    chart = BarChart()
    chart.type = bar_type
    chart.title = f"{name}별 참가 인원 (명)"
    chart.title.overlay = False
    chart.legend = None
    chart.roundedCorners = False
    chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    # 학년처럼 숫자와 글자가 섞여도 항목 이름으로 표시되도록 글자 축으로 지정한다.
    chart.series[0].cat = AxDataSource(strRef=StrRef(f"'{sheet.title}'!$A$2:$A${last}"))
    chart.series[0].graphicalProperties.solidFill = NAVY
    chart.gapWidth = 50
    chart.dataLabels = DataLabelList(showVal=True, showSerName=False, showCatName=False,
                                     showLegendKey=False, showPercent=False)
    chart.x_axis.delete = chart.y_axis.delete = False
    if bar_type == "bar":
        chart.x_axis.scaling.orientation = "maxMin"     # 첫 항목이 맨 위에 오도록
    chart.y_axis.scaling.min = 0
    chart.y_axis.majorUnit = 2
    chart.y_axis.number_format = "0"
    chart.y_axis.majorGridlines = None
    chart.width, chart.height = 20, 10
    sheet.add_chart(chart, "D2")

    values = {f"B{i}": count for i, (_, count) in enumerate(counts, 2)}
    values[f"B{last + 1}"] = sum(count for _, count in counts)
    return values


def save_with_values(book, path, values_by_sheet):
    """openpyxl은 수식의 계산값을 저장하지 않으므로, 미리보기 앱에서도 보이게 채워 넣는다."""
    buffer = BytesIO()
    book.save(buffer)
    parts = {f"xl/worksheets/sheet{book.sheetnames.index(name) + 1}.xml": values
             for name, values in values_by_sheet.items()}
    with zipfile.ZipFile(buffer) as src, \
            zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item)
            for cell, value in parts.get(item.filename, {}).items():
                data = re.sub(rb'(<c r="%s"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)' % cell.encode(),
                              rb"\g<1><v>%d</v>" % value, data)
            dst.writestr(item, data)


# ── 실행 ────────────────────────────────────────────────
def main():
    files = sorted(p for p in SOURCE.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        sys.exit(f"엑셀 파일이 없습니다: {SOURCE}")

    people, blanks, total = [], [], 0
    for path in files:
        p, b, count = read_form(path)
        people += p
        blanks += b
        total += count
    kept, removed = split_duplicates(people)

    departments = sorted(Counter(p["학과"] for p in kept).items(), key=lambda t: (-t[1], t[0]))
    grades = sorted(Counter(p["학년"] for p in kept).items(),
                    key=lambda t: (isinstance(t[0], str), t[0]))

    checks = [
        ("원본 총 행 = 최종 인원 + 중복 + 빈 행", total, len(kept) + len(removed) + len(blanks)),
        ("원본의 서로 다른 신청자 = 최종 인원", len({p["key"] for p in people}), len(kept)),
        ("학과별 합계 = 최종 인원", sum(n for _, n in departments), len(kept)),
        ("학년별 합계 = 최종 인원", sum(n for _, n in grades), len(kept)),
    ]

    for p, w in removed:
        print(f"중복 제거: {p['이름']} {p['신청일']} ({p['출처']}) → {w['신청일']} ({w['출처']}) 남김")
    for p in kept:
        if p["학년"] == NO_GRADE:
            print(f"학년 {NO_GRADE}: {p['이름']} ({p['출처']})")
    print("\n[검증]")
    for label, left, right in checks:
        ok = left == right
        print(f"  {'통과' if ok else '실패'}  {label}  ({left} {'=' if ok else '≠'} {right})")
    if any(left != right for _, left, right in checks):
        sys.exit("검증에 실패해 저장하지 않았습니다.")

    header = [*COLUMNS, "출처"]
    book = Workbook()
    book.remove(book.active)
    add_sheet(book, "명단", header, [[p[c] for c in header] for p in kept])
    values = {
        "학과별 인원": add_count_sheet(book, "학과", "B", departments, "bar"),
        "학년별 인원": add_count_sheet(book, "학년", "C", grades, "col"),
    }
    add_sheet(book, "지운 행", ["이유", *header, "비고"],
              [["중복", *(p[c] for c in header), f"{w['출처']} ({w['신청일']} 신청)을 남김"]
               for p, w in removed]
              + [["빈 행", *[None] * len(COLUMNS), source, None] for source in blanks])

    output, n = OUTPUT, 1
    while output.exists():
        output = OUTPUT.with_name(f"{OUTPUT.stem} ({n}){OUTPUT.suffix}")
        n += 1
    save_with_values(book, output, values)

    print(f"\n저장: {output}")
    print(f"원본 총 행 수  : {total}행 (신청 {len(people)} + 빈 행 {len(blanks)})")
    print(f"중복 수        : {len(removed)}건")
    print(f"최종 인원      : {len(kept)}명")


if __name__ == "__main__":
    main()
