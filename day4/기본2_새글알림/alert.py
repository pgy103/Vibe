"""공지 목록에서 지난번에 본 글을 빼고 새 글만 골라 alert.md로 알린다.

사용법
    python3 alert.py             # 새 글을 골라 alert.md 저장, 본 글 목록 갱신
    python3 alert.py --dry-run   # 미리보기만 (파일을 만들거나 바꾸지 않음)

- 공지 목록: 공지샘플/notices_sample.csv, 없으면 공지샘플/notices_sample.xlsx
- 본 글 목록: 공지샘플/seen_links.txt (한 줄에 링크 하나)
  처음 실행할 때 seen_links.txt가 없으면 seen_links.docx의 링크로 시작한다. 원본 docx는 바꾸지 않는다.
- 같은 링크는 한 번만 남기고, 날짜는 YYYY-MM-DD로 맞춘다.
- 새 글이 0건이면 alert.md에 '새 공지 없음'이라고 쓴다.
- alert.md가 이미 있으면 덮어쓰지 않고 시간을 붙인 새 이름으로 저장한다.
- 실행할 때마다 alert_log.txt에 한 줄씩 기록한다.
외부 라이브러리 없이 파이썬 기본 모듈만 사용한다.
"""
import argparse
import csv
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
SAMPLE = os.path.join(HERE, "공지샘플")
NOTICES_CSV = os.path.join(SAMPLE, "notices_sample.csv")
NOTICES_XLSX = os.path.join(SAMPLE, "notices_sample.xlsx")
SEEN_TXT = os.path.join(SAMPLE, "seen_links.txt")
SEEN_DOCX = os.path.join(SAMPLE, "seen_links.docx")
LOG_PATH = os.path.join(HERE, "alert_log.txt")
KEYWORDS = ["장학", "취업", "마감"]

NS_X = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
NS_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ---------- 읽기 ----------
def col_index(ref):
    """'C12' -> 2"""
    n = 0
    for ch in re.match(r"[A-Z]+", ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path):
    """첫 번째 시트를 [ {열이름: 값} ] 으로 읽는다. 숫자는 문자열 그대로 둔다."""
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("x:si", NS_X):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS_X['x']}}}t")))
        sheet = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))
    table = []
    for row in sheet.iter(f"{{{NS_X['x']}}}row"):
        cells = {}
        for c in row.findall("x:c", NS_X):
            kind, v = c.get("t"), c.find("x:v", NS_X)
            if kind == "s" and v is not None:
                val = shared[int(v.text)]
            elif kind == "inlineStr":
                val = "".join(t.text or "" for t in c.iter(f"{{{NS_X['x']}}}t"))
            else:
                val = v.text if v is not None else ""
            cells[col_index(c.get("r"))] = val
        if cells:
            table.append([cells.get(i, "") for i in range(max(cells) + 1)])
    head, *body = table
    return [dict(zip(head, r + [""] * (len(head) - len(r)))) for r in body]


def read_csv(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def read_seen():
    """본 글 링크 집합과, 어디서 읽었는지를 돌려준다."""
    if os.path.exists(SEEN_TXT):
        with open(SEEN_TXT, encoding="utf-8") as f:
            return {l.strip() for l in f if l.strip()}, "seen_links.txt"
    if os.path.exists(SEEN_DOCX):
        with zipfile.ZipFile(SEEN_DOCX) as z:
            doc = ET.fromstring(z.read("word/document.xml"))
        links = set()
        for p in doc.iter(f"{NS_W}p"):
            text = "".join(t.text or "" for t in p.iter(f"{NS_W}t")).strip()
            if text:
                links.add(text)
        return links, "seen_links.docx"
    return set(), "없음(처음 실행)"


# ---------- 정리 ----------
def norm_date(v):
    """엑셀 날짜 숫자, 2026.12.03, 2026/12/03, 2026-12-3 -> 2026-12-03. 못 읽으면 None."""
    v = str(v).strip()
    if re.fullmatch(r"\d{5}(\.0+)?", v):  # 엑셀 날짜 숫자
        return (date(1899, 12, 30) + timedelta(days=int(float(v)))).isoformat()
    m = re.fullmatch(r"(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})\s*[.일]?", v)
    if m:
        try:
            return date(*map(int, m.groups())).isoformat()
        except ValueError:
            return None
    return None


def pick_new(rows, seen):
    """본 글을 빼고, 같은 링크는 처음 한 번만 남긴다."""
    new, dup, odd, done = [], [], [], set()
    for r in rows:
        link = str(r.get("링크", "")).strip()
        if not link:
            odd.append((r, "링크 없음"))
            continue
        if link in seen:
            continue
        if link in done:
            dup.append(r)
            continue
        done.add(link)
        d = norm_date(r.get("등록일", ""))
        if d is None:
            odd.append((r, f"날짜를 읽지 못함: {r.get('등록일', '')!r}"))
        no = str(r.get("번호", "")).strip()
        new.append({
            "번호": no[:-2] if no.endswith(".0") else no,
            "제목": str(r.get("제목", "")).strip(),
            "분류": str(r.get("분류", "")).strip(),
            "날짜": d or str(r.get("등록일", "")),
            "링크": link,
            "키워드": [k for k in KEYWORDS if k in str(r.get("제목", ""))],
        })
    new.sort(key=lambda x: (x["날짜"], x["번호"]))
    return new, dup, odd


# ---------- 쓰기 ----------
def make_md(new, now):
    lines = [f"# 새 공지 알림", "", f"- 생성 시각: {now:%Y-%m-%d %H:%M}"]
    if not new:
        return "\n".join(lines + ["", "**새 공지 없음**", ""])
    by_cat = {}
    for n in new:
        by_cat[n["분류"]] = by_cat.get(n["분류"], 0) + 1
    kw = sum(1 for n in new if n["키워드"])
    lines += [
        f"- 새 공지: **{len(new)}건** ({new[0]['날짜']} ~ {new[-1]['날짜']})",
        "- 분류별: " + ", ".join(f"{c} {k}건" for c, k in sorted(by_cat.items(), key=lambda x: -x[1])),
        f"- 장학·취업·마감 키워드 포함: {kw}건",
        "",
        "| 날짜 | 분류 | 제목 | 키워드 |",
        "|---|---|---|---|",
    ]
    for n in new:
        title = n["제목"].replace("|", "\\|")
        lines.append(f"| {n['날짜']} | {n['분류']} | [{title}]({n['링크']}) | {', '.join(n['키워드'])} |")
    return "\n".join(lines) + "\n"


def out_path():
    path = os.path.join(HERE, "alert.md")
    if os.path.exists(path):
        path = os.path.join(HERE, f"alert_{datetime.now():%Y%m%d_%H%M%S}.md")
    return path


def main():
    ap = argparse.ArgumentParser(description="새 공지만 골라 alert.md로 알린다.")
    ap.add_argument("--dry-run", action="store_true", help="미리보기만 하고 파일은 건드리지 않는다")
    args = ap.parse_args()

    if os.path.exists(NOTICES_CSV):
        rows, src = read_csv(NOTICES_CSV), "notices_sample.csv"
    elif os.path.exists(NOTICES_XLSX):
        rows, src = read_xlsx(NOTICES_XLSX), "notices_sample.xlsx"
    else:
        sys.exit("공지샘플/notices_sample.csv(또는 .xlsx)가 없습니다.")
    seen, seen_src = read_seen()
    new, dup, odd = pick_new(rows, seen)

    print(f"공지 목록: {src} {len(rows)}행 / 본 글: {seen_src} {len(seen)}개")
    print(f"새 공지: {len(new)}건 (같은 링크 중복 {len(dup)}건 제외)")
    for n in new:
        print(f"  {n['날짜']}  [{n['분류']}] {n['제목']}  ({n['링크'].rsplit('/', 1)[-1]})")
    for r, why in odd:
        print(f"  ! 확인 필요: {r.get('제목', '')} - {why}")

    if args.dry_run:
        print("\n(미리보기) 파일을 만들거나 바꾸지 않았습니다.")
        return

    now = datetime.now()
    path = out_path()
    with open(path, "x", encoding="utf-8") as f:
        f.write(make_md(new, now))

    # 본 글 목록 갱신: 처음이면 docx의 링크로 txt를 만들고, 이후에는 새 링크만 덧붙인다.
    if seen_src != "seen_links.txt":
        with open(SEEN_TXT, "x", encoding="utf-8") as f:
            f.writelines(l + "\n" for l in sorted(seen))
    if new:
        with open(SEEN_TXT, "a", encoding="utf-8") as f:
            f.writelines(n["링크"] + "\n" for n in new)

    with open(LOG_PATH, "a", encoding="utf-8") as f:
        f.write(f"{now:%Y-%m-%d %H:%M:%S}\t새 공지 {len(new)}건\t{os.path.basename(path)}\n")
    print(f"\n저장: {os.path.basename(path)} / seen_links.txt에 {len(new)}개 추가 / alert_log.txt 기록")


if __name__ == "__main__":
    main()
