#!/usr/bin/env python3
"""사진 이름을 '촬영날짜_순번'으로 바꿉니다. 예: 2026-11-03_001.jpg (macOS 전용)

python3 rename_photos.py              미리보기 (이름을 바꾸지 않음)
python3 rename_photos.py --apply      실제로 변경
python3 rename_photos.py 다른폴더      다른 폴더를 대상으로 실행
"""
import argparse
import json
import re
import subprocess
import sys
from datetime import datetime
from pathlib import Path

# ── 설정 ────────────────────────────────────────────────
DATE_FORMAT = "%Y-%m-%d"
DIGITS = 3
PHOTO_EXTS = {".jpg", ".jpeg", ".png", ".heic", ".heif", ".tif", ".tiff",
              ".dng", ".cr2", ".cr3", ".nef", ".arw"}
# ────────────────────────────────────────────────────────

DEFAULT_TARGET = Path(__file__).resolve().parent / "사진"

# macOS ImageIO로 사진 속 촬영 시각(EXIF DateTimeOriginal)을 읽는다.
READ_DATES_JS = """
ObjC.import('Foundation'); ObjC.import('ImageIO');
function run(paths) {
  return JSON.stringify(paths.map(p => {
    const src = $.CGImageSourceCreateWithURL($.NSURL.fileURLWithPath(p), $());
    const props = $.CGImageSourceCopyPropertiesAtIndex(src, 0, $());
    const d = ObjC.deepUnwrap(ObjC.castRefToObject(props)) || {};
    return (d['{Exif}'] || {}).DateTimeOriginal || null;
  }));
}
"""


def read_dates(photos):
    """{사진: 촬영 시각 또는 None}"""
    result = {}
    for i in range(0, len(photos), 200):
        chunk = photos[i:i + 200]
        out = subprocess.run(
            ["osascript", "-l", "JavaScript", "-e", READ_DATES_JS, *map(str, chunk)],
            check=True, capture_output=True, text=True).stdout
        for photo, text in zip(chunk, json.loads(out)):
            try:
                result[photo] = datetime.strptime(text[:19], "%Y:%m:%d %H:%M:%S")
            except (TypeError, ValueError):
                result[photo] = None
    return result


def make_plan(target):
    """(변경할 (원본, 새 경로, 촬영 시각), 이미 바뀐 사진, 날짜 없는 사진, 사진이 아닌 파일)"""
    files = [p for p in sorted(target.iterdir())
             if p.is_file() and not p.is_symlink() and not p.name.startswith(".")]
    photos = [p for p in files if p.suffix.lower() in PHOTO_EXTS]
    others = [p for p in files if p.suffix.lower() not in PHOTO_EXTS]
    dates = read_dates(photos)
    no_date = [p for p in photos if dates[p] is None]

    # 확장자가 달라도 같은 '날짜_순번'은 다시 쓰지 않는다.
    used = {p.stem for p in target.iterdir()}
    moves, done, counters = [], [], {}
    dated = [p for p in photos if dates[p]]
    for src in sorted(dated, key=lambda p: (dates[p], p.name)):
        day = dates[src].strftime(DATE_FORMAT)
        if re.fullmatch(re.escape(day) + r"_\d{%d,}" % DIGITS, src.stem):
            done.append(src)
            continue
        n = counters.get(day, 0) + 1
        while f"{day}_{n:0{DIGITS}d}" in used:
            n += 1
        counters[day] = n
        dest = src.with_name(f"{day}_{n:0{DIGITS}d}{src.suffix.lower()}")
        moves.append((src, dest, dates[src]))
    return moves, done, no_date, others


def main():
    parser = argparse.ArgumentParser(description="사진 이름을 '촬영날짜_순번'으로 바꿉니다.")
    parser.add_argument("target", nargs="?", type=Path, default=DEFAULT_TARGET,
                        help="사진 폴더 (기본: 사진)")
    parser.add_argument("--apply", action="store_true", help="실제로 이름을 변경")
    args = parser.parse_args()

    target = args.target.resolve()
    if not target.is_dir():
        sys.exit(f"폴더를 찾을 수 없습니다: {target}")

    moves, done, no_date, others = make_plan(target)
    print("[실제 변경]" if args.apply else "[미리보기] 이름을 바꾸지 않습니다")
    for src, dest, taken in moves:
        if args.apply:
            if dest.exists():
                sys.exit(f"중단: 이미 있는 이름입니다: {dest.name}")
            src.rename(dest)
        print(f"  {src.name} → {dest.name}  (촬영 {taken:%Y-%m-%d %H:%M:%S})")

    for title, group in (("이미 바뀐 사진", done),
                         ("촬영날짜가 없어 그대로 두는 사진", no_date),
                         ("사진이 아니어서 그대로 두는 파일", others)):
        if group:
            print(f"\n{title}:")
            for p in group:
                print(f"  {p.name}")

    print(f"\n변경 {'완료' if args.apply else '예정'} {len(moves)}개, "
          f"그대로 {len(done) + len(no_date) + len(others)}개")
    if moves and not args.apply:
        print("실제로 바꾸려면 --apply를 붙여 실행하세요.")


if __name__ == "__main__":
    main()
