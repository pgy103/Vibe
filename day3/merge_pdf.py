#!/usr/bin/env python3
"""폴더 안의 PDF를 이름순으로 합칩니다. (필요: pip install pypdf)

python3 merge_pdf.py              미리보기 (output/수료증_PDF)
python3 merge_pdf.py --apply      합쳐서 저장
python3 merge_pdf.py 다른폴더      다른 폴더를 대상으로 실행

결과는 output/폴더이름_전체.pdf이고, 이미 있으면 번호를 붙여 저장합니다.
"""
import argparse
import sys
import unicodedata
from pathlib import Path

from pypdf import PdfReader, PdfWriter

HERE = Path(__file__).resolve().parent
OUTPUT = HERE / "output"
DEFAULT_TARGET = OUTPUT / "수료증_PDF"


def name_of(path):
    return unicodedata.normalize("NFC", path.stem)


def free_path(path):
    """덮어쓰기 금지: 이미 있으면 '이름 (1)'처럼 번호를 붙인다."""
    candidate, n = path, 1
    while candidate.exists():
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return candidate


def main():
    parser = argparse.ArgumentParser(description="폴더 안의 PDF를 이름순으로 합칩니다.")
    parser.add_argument("target", nargs="?", type=Path, default=DEFAULT_TARGET)
    parser.add_argument("--apply", action="store_true", help="합쳐서 저장")
    args = parser.parse_args()
    target = args.target.resolve()
    if not target.is_dir():
        sys.exit(f"폴더를 찾을 수 없습니다: {target}")

    files = sorted((p for p in target.iterdir()
                    if p.suffix.lower() == ".pdf" and not p.name.startswith(".")), key=name_of)
    if not files:
        sys.exit(f"PDF 파일이 없습니다: {target}")

    pages, problems = [], []
    for path in files:
        try:
            pages.append(len(PdfReader(path).pages))
        except Exception as e:      # 암호가 걸렸거나 손상된 파일
            problems.append(f"{path.name}: 열 수 없습니다 ({e})")
    if problems:
        print("\n".join(problems))
        sys.exit("열 수 없는 파일이 있어 합치지 않습니다.")

    base = unicodedata.normalize("NFC", target.name)
    base = base[:-4] if base.endswith("_PDF") else base
    output = free_path(OUTPUT / f"{base}_전체.pdf")

    if not args.apply:
        print("[미리보기] 저장하지 않습니다. 합칠 순서:")
        start = 1
        for path, count in zip(files, pages):
            end = start + count - 1
            print(f"  {start if count == 1 else f'{start}-{end}'}쪽  {name_of(path)}")
            start = end + 1
        print(f"\nPDF {len(files)}개, 모두 {sum(pages)}쪽 → {output.name}")
        print("실제로 합치려면 --apply를 붙여 실행하세요.")
        return

    writer = PdfWriter()
    for path in files:
        writer.append(path, outline_item=name_of(path))     # 파일 이름을 책갈피로 넣는다
    writer.compress_identical_objects()
    OUTPUT.mkdir(exist_ok=True)
    writer.write(output)

    merged = len(PdfReader(output).pages)
    print(f"저장: {output}")
    print(f"[쪽수 확인] {'통과' if merged == sum(pages) else '실패'}  원본 {sum(pages)}쪽, 합친 파일 {merged}쪽")
    sys.exit(0 if merged == sum(pages) else 1)


if __name__ == "__main__":
    main()
