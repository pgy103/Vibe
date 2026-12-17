#!/usr/bin/env python3
"""이름이 달라도 내용이 완전히 같은 파일을 찾습니다.

python3 find_duplicates.py              미리보기 (내자료 폴더)
python3 find_duplicates.py --apply      하나만 남기고 나머지를 '중복파일' 폴더로 이동
python3 find_duplicates.py 다른폴더      다른 폴더를 대상으로 실행

파일을 지우지 않습니다. 원래 위치는 organize_log.csv에 기록합니다.
"""
import argparse
import hashlib
import os
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

from organize import LOG_FILE, move_and_log, unique_path

HERE = Path(__file__).resolve().parent
DEFAULT_TARGET = HERE / "내자료"
BOX = "중복파일"            # 중복을 모아 둘 폴더. 다음 검사에서는 제외한다.

# 경로에 이런 말이 있으면 사본이거나 자동으로 붙은 이름으로 보고, 다른 파일을 먼저 남긴다.
COPY_MARK = re.compile(r"백업|복사본|사본|backup|copy|\(\d+\)|KakaoTalk|IMG_", re.IGNORECASE)


def name_in(path, target):
    return unicodedata.normalize("NFC", str(path.relative_to(target)))


def keep_order(path, target):
    """앞에 올수록 남길 파일: 사본 표시가 없고, 얕은 폴더에 있는 것."""
    name = name_in(path, target)
    return bool(COPY_MARK.search(name)), name.count(os.sep), name


def list_files(target):
    """하위 폴더까지 살펴본다. 숨김 파일, 심볼릭 링크, 빈 파일은 제외한다."""
    def stop(error):
        sys.exit(f"폴더를 읽을 수 없습니다: {error}")

    for folder, subfolders, names in os.walk(target, onerror=stop):
        subfolders[:] = [d for d in subfolders if not d.startswith(".")
                         and unicodedata.normalize("NFC", d) != BOX]
        for name in names:
            path = Path(folder, name)
            if not name.startswith(".") and not path.is_symlink() and path.is_file() and path.stat().st_size:
                yield path


def digest(path):
    value = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            value.update(block)
    return value.hexdigest()


def make_plan(target):
    """(옮길 (원본, 목적지) 목록, 내용이 같은 파일 묶음)을 반환한다. 묶음의 첫 파일을 남긴다."""
    by_size = defaultdict(list)
    for path in list_files(target):
        by_size[path.stat().st_size].append(path)
    by_content = defaultdict(list)
    for paths in by_size.values():
        if len(paths) > 1:              # 크기가 같은 파일만 내용을 비교한다
            for path in paths:
                by_content[digest(path)].append(path)

    groups = sorted((sorted(g, key=lambda p: keep_order(p, target))
                     for g in by_content.values() if len(g) > 1),
                    key=lambda g: name_in(g[0], target))
    reserved = set()
    moves = [(path, unique_path(target / BOX / path.name, reserved)) for g in groups for path in g[1:]]
    return moves, groups


def main():
    parser = argparse.ArgumentParser(description="내용이 같은 중복 파일을 찾습니다.")
    parser.add_argument("target", nargs="?", type=Path, default=DEFAULT_TARGET)
    parser.add_argument("--apply", action="store_true", help="중복을 '중복파일' 폴더로 이동")
    args = parser.parse_args()
    target = args.target.resolve()
    if not target.is_dir():
        sys.exit(f"폴더를 찾을 수 없습니다: {target}")

    try:
        moves, groups = make_plan(target)
    except OSError as e:
        sys.exit(f"파일을 읽을 수 없습니다: {e}")
    size = sum(src.stat().st_size for src, _ in moves)
    errors = move_and_log(moves) if args.apply and moves else {}

    print("[실제 이동]" if args.apply else "[미리보기] 파일을 옮기지 않습니다")
    dests = dict(moves)
    for number, group in enumerate(groups, 1):
        print(f"\n묶음 {number} (내용이 같은 파일 {len(group)}개)")
        print(f"  남김  {name_in(group[0], target)}")
        for path in group[1:]:
            failed = f"  [실패: {errors[path]}]" if path in errors else ""
            print(f"  이동  {name_in(path, target)} → {name_in(dests[path], target)}{failed}")

    if args.apply:
        print(f"\n이동 {len(moves) - len(errors)}개, 실패 {len(errors)}개")
        if moves:
            print(f"로그: {LOG_FILE}")
        sys.exit(1 if errors else 0)
    print(f"\n중복 {len(groups)}묶음, 이동 예정 {len(moves)}개 ({size / 1024:,.0f}KB)")
    if moves:
        print("실제로 옮기려면 --apply를 붙여 실행하세요.")


if __name__ == "__main__":
    main()
