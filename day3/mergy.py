#!/usr/bin/env python3
"""신청서 폴더의 엑셀 파일을 합쳐 참가자명단.xlsx를 만듭니다. (필요: pip install openpyxl)

실행: python3 mergy.py

1. '전화번호' 열은 '연락처'로 통일하고, 빈 행은 버립니다.
2. 이름과 연락처가 같으면 중복으로 보고 신청일이 가장 늦은 것만 남깁니다.
3. 지운 행(중복, 빈 행)은 '지운 행' 시트에 기록합니다.
원본은 수정하지 않고, 결과 파일이 이미 있으면 번호를 붙여 저장합니다.
"""
import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

HERE = Path(__file__).resolve().parent
SOURCE = HERE / "신청서"
OUTPUT = HERE / "참가자명단.xlsx"

COLUMNS = ["이름", "학과", "학년", "연락처", "신청일"]
RENAME = {"전화번호": "연락처"}
NO_GRADE = "미기재"


def clean(column, value):
    """비교할 수 있도록 값의 형식을 통일한다."""
    if hasattr(value, "strftime"):
        return value.strftime("%Y-%m-%d")
    value = "" if value is None else str(value).strip()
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
    """(신청 목록, 빈 행의 출처 목록)을 반환한다."""
    rows = list(load_workbook(path, data_only=True).active.iter_rows(values_only=True))
    for head, row in enumerate(rows):       # 제목 줄이 있을 수 있어 열 이름 줄을 찾는다
        names = [RENAME.get(str(v).strip(), str(v).strip()) for v in row]
        if set(COLUMNS) <= set(names):
            break
    else:
        sys.exit(f"중단: {path.name}에서 열 이름({', '.join(COLUMNS)})을 찾지 못했습니다.")

    people, blanks = [], []
    for number, row in enumerate(rows[head + 1:], start=head + 2):
        source = f"{path.name} {number}행"
        if all(v is None or not str(v).strip() for v in row):
            blanks.append(source)
            continue
        person = {c: clean(c, row[names.index(c)]) for c in COLUMNS}
        person["출처"] = source
        people.append(person)
    return people, blanks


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


def write_sheet(sheet, header, rows, widths):
    sheet.append(header)
    for row in rows:
        sheet.append(row)
    for cell, width in zip(sheet[1], widths):
        cell.font = Font(bold=True)
        sheet.column_dimensions[cell.column_letter].width = width
    sheet.freeze_panes = "A2"


def main():
    files = sorted(p for p in SOURCE.glob("*.xlsx") if not p.name.startswith("~$"))
    if not files:
        sys.exit(f"엑셀 파일이 없습니다: {SOURCE}")

    people, blanks = [], []
    for path in files:
        p, b = read_form(path)
        people += p
        blanks += b
    kept, removed = split_duplicates(people)

    header = [*COLUMNS, "출처"]
    book = Workbook()
    book.active.title = "명단"
    write_sheet(book.active, header, [[p[c] for c in header] for p in kept],
                [16, 26, 8, 16, 12, 22])
    write_sheet(book.create_sheet("지운 행"), ["이유", *header, "비고"],
                [["중복", *(p[c] for c in header), f"{w['출처']} ({w['신청일']} 신청)을 남김"]
                 for p, w in removed]
                + [["빈 행", *[None] * len(COLUMNS), source, None] for source in blanks],
                [8, 16, 26, 8, 16, 12, 22, 44])

    output, n = OUTPUT, 1
    while output.exists():
        output = OUTPUT.with_name(f"{OUTPUT.stem} ({n}){OUTPUT.suffix}")
        n += 1
    book.save(output)

    print(f"저장: {output}\n")
    for p, w in removed:
        print(f"중복 제거: {p['이름']} {p['신청일']} ({p['출처']}) → {w['신청일']} ({w['출처']}) 남김")
    for p in kept:
        if p["학년"] == NO_GRADE:
            print(f"학년 {NO_GRADE}: {p['이름']} ({p['출처']})")
    print(f"\n파일 수        : {len(files)}개")
    print(f"원본 총 행 수  : {len(people) + len(blanks)}행 (신청 {len(people)} + 빈 행 {len(blanks)})")
    print(f"중복 수        : {len(removed)}건")
    print(f"최종 인원      : {len(kept)}명")


if __name__ == "__main__":
    main()
