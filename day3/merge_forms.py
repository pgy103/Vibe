#!/usr/bin/env python3
"""신청서 폴더의 엑셀 파일을 하나로 합칩니다. (필요: pip install openpyxl)

python3 merge_forms.py              미리보기 (파일을 만들지 않음)
python3 merge_forms.py --apply      신청서_취합.xlsx로 저장
python3 merge_forms.py 다른폴더      다른 폴더를 대상으로 실행

- 이름과 연락처가 같으면 중복으로 보고 신청일이 가장 늦은 것만 남깁니다.
- 빠지거나 이상한 값은 고치지 않고 '확인필요' 시트에 적습니다.
- 원본 신청서는 수정하지 않습니다.
"""
import argparse
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

# ── 설정 ────────────────────────────────────────────────
COLUMNS = ["이름", "학과", "학년", "연락처", "신청일"]
ALIASES = {"전화번호": "연락처"}      # 다른 열 이름 : 표준 열 이름
HEADER_SEARCH_ROWS = 10              # 열 이름을 찾아볼 위쪽 행 수
# ────────────────────────────────────────────────────────

HERE = Path(__file__).resolve().parent
DEFAULT_TARGET = HERE / "신청서"
OUTPUT = HERE / "신청서_취합.xlsx"


def text(value):
    return "" if value is None else unicodedata.normalize("NFC", str(value)).strip()


def clean_phone(value):
    digits = re.sub(r"\D", "", text(value))
    if re.fullmatch(r"010\d{8}", digits):
        return f"{digits[:3]}-{digits[3:7]}-{digits[7:]}"
    return text(value)


def clean_date(value):
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d"):
        try:
            return datetime.strptime(text(value), fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return text(value)


def clean_grade(value):
    grade = re.sub(r"(\.0|학년)$", "", text(value))
    return int(grade) if grade.isdigit() else grade


CLEANERS = {
    "이름": text,
    "학과": lambda v: re.sub(r"\s+", "", text(v)),
    "학년": clean_grade,
    "연락처": clean_phone,
    "신청일": clean_date,
}


def read_form(path):
    """(신청 목록, 값을 통일한 기록)을 반환한다."""
    book = load_workbook(path, data_only=True)
    try:
        rows = list(book.active.iter_rows(values_only=True))
    finally:
        book.close()

    for head, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        names = [ALIASES.get(text(v), text(v)) for v in row]
        if all(c in names for c in COLUMNS):
            break
    else:
        raise ValueError(f"열 이름({', '.join(COLUMNS)})을 찾지 못했습니다")

    records, changes = [], []
    for number, row in enumerate(rows[head + 1:], start=head + 2):
        raw = {c: row[names.index(c)] for c in COLUMNS}
        if not any(text(v) for v in raw.values()):
            continue
        record = {c: CLEANERS[c](raw[c]) for c in COLUMNS}
        record["출처"] = f"{unicodedata.normalize('NFC', path.name)} {number}행"
        records.append(record)
        for c in COLUMNS:
            before = "" if raw[c] is None else str(raw[c])
            if before != str(record[c]):
                changes.append((c, before, record[c], record["출처"]))
    return records, changes


def drop_duplicates(records):
    """(남긴 신청, 제외한 (신청, 남긴 신청) 목록). 신청일이 같으면 뒤쪽 파일을 남긴다."""
    groups = {}
    for i, r in enumerate(records):
        # 이름이나 연락처가 비어 있으면 같은 사람인지 알 수 없으므로 합치지 않는다.
        key = (r["이름"], r["연락처"]) if r["이름"] and r["연락처"] else i
        groups.setdefault(key, []).append((r["신청일"], i, r))
    winners = {key: max(g, key=lambda t: t[:2]) for key, g in groups.items()}
    kept = [w[2] for w in sorted(winners.values(), key=lambda t: t[1])]
    dropped = [(r, winners[key][2]) for key, g in groups.items()
               for _, i, r in g if i != winners[key][1]]
    return kept, dropped


def find_problems(record):
    problems = [f"{c} 없음" for c in COLUMNS if record[c] == ""]
    if record["연락처"] and not re.fullmatch(r"010-\d{4}-\d{4}", record["연락처"]):
        problems.append("연락처 형식 확인")
    if record["신청일"] and not re.fullmatch(r"\d{4}-\d\d-\d\d", record["신청일"]):
        problems.append("신청일 형식 확인")
    if record["학년"] != "" and not isinstance(record["학년"], int):
        problems.append("학년 형식 확인")
    return problems


def free_path(path):
    """덮어쓰기 금지: 이미 있으면 '이름 (1)'처럼 번호를 붙인다."""
    candidate, n = path, 1
    while candidate.exists():
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return candidate


def save(path, kept, dropped, missing):
    book = Workbook()
    main_sheet = book.active
    main_sheet.title = "취합"
    main_sheet.append(["번호", *COLUMNS, "출처"])
    for n, r in enumerate(kept, 1):
        main_sheet.append([n, *(r[c] if r[c] != "" else None for c in COLUMNS), r["출처"]])

    check = book.create_sheet("확인필요")
    check.append(["구분", *COLUMNS, "출처", "내용"])
    for r, problems in missing:
        check.append(["값 확인", *(r[c] for c in COLUMNS), r["출처"], ", ".join(problems)])
    for r, winner in dropped:
        check.append(["중복 제외", *(r[c] for c in COLUMNS), r["출처"],
                      f"{winner['신청일']} 신청을 남김 ({winner['출처']})"])

    for sheet, widths in ((main_sheet, [6, 16, 26, 6, 16, 12, 22]),
                          (check, [11, 16, 26, 6, 16, 12, 22, 46])):
        for cell, width in zip(sheet[1], widths):
            cell.font = Font(bold=True)
            sheet.column_dimensions[cell.column_letter].width = width
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def pad(value, width):
    value = str(value)
    used = sum(2 if unicodedata.east_asian_width(ch) in "WF" else 1 for ch in value)
    return value + " " * max(width - used, 0)


def main():
    parser = argparse.ArgumentParser(description="신청서 엑셀 파일을 하나로 합칩니다.")
    parser.add_argument("target", nargs="?", type=Path, default=DEFAULT_TARGET,
                        help="신청서 폴더 (기본: 신청서)")
    parser.add_argument("--apply", action="store_true", help="결과를 엑셀 파일로 저장")
    args = parser.parse_args()
    if not args.target.is_dir():
        sys.exit(f"폴더를 찾을 수 없습니다: {args.target}")

    files = sorted(p for p in args.target.glob("*.xlsx") if not p.name.startswith(("~$", ".")))
    if not files:
        sys.exit(f"엑셀 파일이 없습니다: {args.target}")

    records, changes, errors = [], [], []
    for path in files:
        try:
            rows, changed = read_form(path)
        except Exception as e:  # 한 파일이 깨져도 나머지 문제까지 한 번에 보여준다
            errors.append(f"{path.name}: {e}")
            continue
        records += rows
        changes += changed
    kept, dropped = drop_duplicates(records)
    missing = [(r, p) for r in kept for p in [find_problems(r)] if p]

    print("[저장]" if args.apply else "[미리보기] 파일을 만들지 않습니다")
    print(f"\n취합 결과 ({len(kept)}명)")
    for n, r in enumerate(kept, 1):
        print(f"  {n:>3}  {pad(r['이름'], 14)}{pad(r['학과'], 24)}{pad(r['학년'] or '-', 4)}"
              f"{pad(r['연락처'], 15)}{pad(r['신청일'], 12)}{r['출처']}")
    print(f"\n중복이어서 제외 ({len(dropped)}건)")
    for r, w in dropped:
        print(f"  {r['이름']}: {r['신청일']} ({r['출처']}) 제외, {w['신청일']} ({w['출처']}) 남김")
    print(f"\n확인 필요 ({len(missing)}건)")
    for r, problems in missing:
        print(f"  {r['이름']}: {', '.join(problems)} ({r['출처']})")
    phones = sum(c == "연락처" for c, *_ in changes)
    print(f"\n형식 통일: 연락처 {phones}건, 그 외 {len(changes) - phones}건")
    for c, before, after, source in changes:
        if c != "연락처":
            print(f"  {c} '{before}' → '{after}' ({source})")

    print(f"\n파일 {len(files)}개, 신청 {len(records)}건 → {len(kept)}명")
    if errors:
        print("\n읽지 못한 파일:")
        for e in errors:
            print(f"  {e}")
        sys.exit("읽지 못한 파일이 있어 저장하지 않습니다.")
    if args.apply:
        path = free_path(OUTPUT)
        save(path, kept, dropped, missing)
        print(f"저장: {path}")
    else:
        print("저장하려면 --apply를 붙여 실행하세요.")


if __name__ == "__main__":
    main()
