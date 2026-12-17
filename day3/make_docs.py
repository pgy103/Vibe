#!/usr/bin/env python3
"""참가자명단.xlsx의 사람마다 수료증이나 참가확인서를 만듭니다. (필요: pip install openpyxl)

python3 make_docs.py                     수료증 샘플 3장 (일반, 가장 긴 이름, 학년 미기재)
python3 make_docs.py --all               수료증 전체
python3 make_docs.py 참가확인서 --all     템플릿만 바꿔 참가확인서 전체

- 템플릿: templates/문서이름_템플릿.docx
- 결과: output/문서이름/ (Word), output/문서이름_PDF/ (PDF)
- 파일 이름은 '문서이름_이름'이고, 동명이인은 명단 순서대로 _2, _3을 붙입니다.
- 학년이 '미기재'인 사람은 '소속: 학과'까지만 적고 목록으로 알려줍니다.
- 이미 있는 파일은 덮어쓰지 않습니다. PDF 변환에는 Google Chrome을 씁니다.
"""
import argparse
import re
import subprocess
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from html import escape as html_escape
from io import BytesIO
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
TEMPLATES = HERE / "templates"
ROSTER = HERE / "참가자명단.xlsx"
OUTPUT = HERE / "output"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"

# 명단에 없고 모두에게 똑같이 들어가는 값
COMMON = {
    "과정명": "AI 부트캠프 중급과정",
    "행사명": "AI 부트캠프 중급과정",
    "발급일": "2026년 12월 17일",
}
NO_GRADE = "미기재"

BODY = re.compile(r"word/(document|header\d*|footer\d*)\.xml")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


# ── 명단 ────────────────────────────────────────────────
def read_roster(kind):
    """명단의 각 행을 {열 이름: 값}으로 읽고, 동명이인을 반영한 파일 이름을 붙인다."""
    rows = list(load_workbook(ROSTER, data_only=True)["명단"].iter_rows(values_only=True))
    people, seen = [], Counter()
    for row in rows[1:]:
        person = {k: "" if v is None else str(v).strip() for k, v in zip(rows[0], row)}
        if not any(person.values()):
            continue
        name = person["이름"]
        if not name or re.search(r'[/\\:*?"<>|]', name):
            sys.exit(f"중단: 파일 이름으로 쓸 수 없는 이름입니다: {person}")
        seen[name] += 1
        suffix = f"_{seen[name]}" if seen[name] > 1 else ""
        person["파일"] = f"{kind}_{name}{suffix}"
        people.append(person)
    return people


def pick_samples(people):
    """문제가 생기기 쉬운 사례를 고른다: 첫 사람, 가장 긴 이름, 학년 미기재."""
    picks = [people[0], max(people, key=lambda p: len(p["이름"]))]
    picks += [p for p in people if p["학년"] == NO_GRADE][:1]
    return list({p["파일"]: p for p in picks + people[1:3]}.values())[:3]


# ── Word ────────────────────────────────────────────────
def fill(xml, values):
    if values["학년"] == NO_GRADE:
        xml = re.sub(r"\s*\{\{학년\}\}학년", "", xml)
    for key, value in values.items():
        xml = xml.replace("{{%s}}" % key, escape(value))
    if "{{" in xml or "}}" in xml:
        left = re.findall(r"\{\{.*?\}\}", xml) or ["(여러 조각으로 나뉜 자리)"]
        sys.exit(f"중단: 채우지 못한 자리가 있습니다: {', '.join(left)}")
    return xml


def make_docx(template, person):
    """템플릿의 글자만 바꾸고 서식과 나머지 파일은 그대로 복사한다."""
    buffer = BytesIO()
    with zipfile.ZipFile(template) as src, \
            zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item)
            if BODY.fullmatch(item.filename):
                data = fill(data.decode("utf-8"), {**person, **COMMON}).encode("utf-8")
            dst.writestr(item, data)
    return buffer.getvalue()


# ── PDF ─────────────────────────────────────────────────
def docx_to_html(path):
    """문단으로만 된 문서를 HTML로 바꾼다. 표나 그림은 빠뜨리지 않도록 중단한다."""
    with zipfile.ZipFile(path) as z:
        body = ET.fromstring(z.read("word/document.xml")).find(W + "body")
    for tag in ("tbl", "drawing", "pict", "headerReference", "footerReference"):
        if body.find(f".//{W}{tag}") is not None:
            raise ValueError(f"PDF 변환이 지원하지 않는 요소가 있습니다: {tag}")

    def attr(node, tag, name="val", default=None):
        found = node.find(f".//{W}{tag}")
        return default if found is None else found.get(W + name, "true" if name == "val" else default)

    lines = []
    for p in body.findall(W + "p"):
        align = {"both": "justify"}.get(attr(p, "jc", default="left"), attr(p, "jc", default="left"))
        spans = []
        for run in p.iter(W + "r"):
            text = "".join(t.text or "" for t in run.iter(W + "t"))
            if not text:            # 빈 조각만 있는 문단도 빈 줄로 남긴다
                continue
            bold = attr(run, "b", default="0") not in ("0", "false")
            size = int(attr(run, "sz", default="22")) / 2
            spans.append(f'<span style="font-size:{size}pt;font-weight:{700 if bold else 400}">'
                         f"{html_escape(text)}</span>")
        lines.append(f'<p style="text-align:{align}">{"".join(spans) or "&nbsp;"}</p>')

    pt = lambda tag, name: int(attr(body, tag, name)) / 20
    margin = " ".join(f"{pt('pgMar', side)}pt" for side in ("top", "right", "bottom", "left"))
    return f"""<!DOCTYPE html><html lang="ko"><meta charset="utf-8"><style>
@page {{ size: {pt('pgSz', 'w')}pt {pt('pgSz', 'h')}pt; margin: {margin}; }}
body {{ margin: 0; font: 11pt/1.35 "Malgun Gothic", "Apple SD Gothic Neo", sans-serif; }}
p {{ margin: 0 0 10pt; white-space: pre-wrap; word-break: keep-all; }}
</style><body>{"".join(lines)}</body></html>"""


def make_pdf(docx, pdf):
    with tempfile.TemporaryDirectory() as tmp:
        page, result = Path(tmp) / "page.html", Path(tmp) / "page.pdf"
        page.write_text(docx_to_html(docx), encoding="utf-8")
        subprocess.run(
            [CHROME, "--headless=new", "--disable-gpu", "--no-first-run",
             f"--user-data-dir={tmp}/profile", "--no-pdf-header-footer",
             f"--print-to-pdf={result}", page.as_uri()],
            check=True, capture_output=True, timeout=90)
        pdf.write_bytes(result.read_bytes())


# ── 실행 ────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="명단으로 수료증이나 참가확인서를 만듭니다.")
    parser.add_argument("kind", nargs="?", default="수료증", help="문서 이름 (기본: 수료증)")
    parser.add_argument("--all", action="store_true", help="전체 만들기 (기본: 샘플 3장)")
    args = parser.parse_args()

    kind = unicodedata.normalize("NFC", args.kind)
    template = TEMPLATES / f"{kind}_템플릿.docx"
    if not template.exists():
        sys.exit(f"템플릿을 찾을 수 없습니다: {template}")
    if not Path(CHROME).exists():
        sys.exit("PDF 변환에 필요한 Google Chrome을 찾을 수 없습니다.")

    people = read_roster(kind)
    targets = people if args.all else pick_samples(people)
    documents = [(p, make_docx(template, p)) for p in targets]  # 문제가 없을 때만 저장한다

    word_dir, pdf_dir = OUTPUT / kind, OUTPUT / f"{kind}_PDF"
    word_dir.mkdir(parents=True, exist_ok=True)
    pdf_dir.mkdir(parents=True, exist_ok=True)

    made, problems, todo = 0, [], []
    for person, data in documents:
        docx, pdf = word_dir / f"{person['파일']}.docx", pdf_dir / f"{person['파일']}.pdf"
        if not docx.exists():
            docx.write_bytes(data)
            made += 1
        elif docx.read_bytes() != data:
            problems.append(f"{docx.name}: 내용이 다른 파일이 이미 있어 덮어쓰지 않음")
            continue
        if not pdf.exists():
            todo.append((docx, pdf))
        elif pdf.stat().st_mtime < docx.stat().st_mtime:
            problems.append(f"{pdf.name}: Word 파일보다 오래된 PDF가 있어 덮어쓰지 않음")

    def convert(pair):
        try:
            make_pdf(*pair)
        except Exception as e:
            return f"{pair[1].name}: PDF 변환 실패 ({e})"

    with ThreadPoolExecutor(4) as pool:
        failed = [e for e in pool.map(convert, todo) if e]
    problems += failed

    print(f"[{kind}] {'전체' if args.all else '샘플'} {len(targets)}명")
    if not args.all:
        for p in targets:
            print(f"  {p['파일']}  ({p['학과']}, 학년 {p['학년']})")
    print(f"새로 만듦: Word {made}개, PDF {len(todo) - len(failed)}개")
    for p in targets:
        if p["학년"] == NO_GRADE:
            print(f"확인 필요: {p['이름']} - 학년이 없어 '소속: {p['학과']}'까지만 적음")
    for line in problems:
        print(f"확인 필요: {line}")

    if args.all:
        expected = {p["파일"] for p in people}
        print("\n[개수 확인]")
        for label, folder, ext in (("Word", word_dir, ".docx"), ("PDF", pdf_dir, ".pdf")):
            names = {unicodedata.normalize("NFC", f.stem) for f in folder.glob(f"*{ext}")
                     if not f.name.startswith(("~$", "."))}
            ok = names == expected
            print(f"  {'통과' if ok else '실패'}  명단 {len(expected)}명, {label} {len(names)}개")
            if not ok:
                problems.append(label)
                print(f"        빠짐: {sorted(expected - names)}  남음: {sorted(names - expected)}")
    else:
        print("열어서 확인한 뒤 전체를 만들려면 --all을 붙여 실행하세요.")
    print(f"위치: {word_dir}\n      {pdf_dir}")
    sys.exit(1 if problems else 0)


if __name__ == "__main__":
    main()
