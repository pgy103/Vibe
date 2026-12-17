#!/usr/bin/env python3
"""다운로드 폴더를 아래 규칙 표대로 정리합니다.

python3 organize.py              미리보기 (파일을 옮기지 않음)
python3 organize.py --apply      실제로 이동하고 organize_log.csv에 기록
python3 organize.py 다른폴더      다른 폴더를 대상으로 실행

python3 organize.py --rename           사진 이름을 '촬영날짜_순번'으로 바꾸기 미리보기
python3 organize.py --rename --apply   실제로 바꾸고 organize_log.csv에 기록
"""
import argparse
import csv
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

import rename_photos

# ── 정리 규칙 표: 여기만 고치면 됩니다 ───────────────────────
# 이동할 폴더 : 확장자 (대소문자 구분 없음)
RULES = {
    "문서":     [".pdf", ".doc", ".docx", ".hwp", ".hwpx", ".txt", ".md", ".ppt", ".pptx"],
    "이미지":   [".jpg", ".jpeg", ".png", ".gif", ".webp", ".heic", ".svg"],
    "데이터":   [".xls", ".xlsx", ".csv", ".json"],
    "영상":     [".mp4", ".mov", ".avi", ".mkv"],
    "음악":     [".mp3", ".wav", ".m4a", ".flac"],
    "압축파일": [".zip", ".tar", ".gz", ".tgz", ".7z", ".rar"],
    "코드":     [".py", ".js", ".ts", ".html", ".css"],
}
# 옮기지 않는 이유 : 확장자
KEEP = {
    "설치파일": [".dmg", ".pkg", ".exe", ".msi"],
    "받는 중인 파일": [".crdownload", ".part", ".download"],
}
# ─────────────────────────────────────────────────────────

HERE = Path(__file__).resolve().parent
DEFAULT_TARGET = HERE / "sample_downloads"
LOG_FILE = HERE / "organize_log.csv"
EXT_TO_FOLDER = {ext: folder for folder, exts in RULES.items() for ext in exts}
EXT_TO_REASON = {ext: reason for reason, exts in KEEP.items() for ext in exts}


def unique_path(dest, reserved):
    """덮어쓰기 금지: 이미 있거나 이번에 쓰일 이름이면 '이름 (1)'처럼 번호를 붙인다."""
    candidate, n = dest, 1
    while candidate.exists() or str(candidate).lower() in reserved:
        candidate = dest.with_name(f"{dest.stem} ({n}){dest.suffix}")
        n += 1
    reserved.add(str(candidate).lower())
    return candidate


def make_plan(target):
    """(이동할 (원본, 목적지) 목록, 그대로 둘 (파일, 이유) 목록)을 반환한다.

    하위 폴더, 숨김 파일, 심볼릭 링크는 건드리지 않는다.
    """
    moves, kept, reserved = [], [], set()
    for src in sorted(target.iterdir()):
        if src.name.startswith(".") or src.is_symlink() or not src.is_file():
            continue
        ext = src.suffix.lower()
        if ext in EXT_TO_REASON:
            kept.append((src, EXT_TO_REASON[ext]))
        elif ext in EXT_TO_FOLDER:
            dest = target / EXT_TO_FOLDER[ext] / src.name
            moves.append((src, unique_path(dest, reserved)))
        else:
            kept.append((src, "규칙에 없음"))
    return moves, kept


def move_and_log(moves, action="이동"):
    """파일을 옮기거나 이름을 바꾸고 한 건마다 로그에 남긴다. {원본: 오류}를 반환한다."""
    errors = {}
    with LOG_FILE.open("a", newline="", encoding="utf-8-sig") as f:
        log = csv.writer(f)
        if f.tell() == 0:
            log.writerow(["시각", "결과", "원래 위치", "옮긴 위치", "비고"])
        for src, dest in moves:
            result, note = action, ""
            if action == "이동" and dest.name != src.name:
                note = "이름 중복, 번호 추가"
            try:
                dest.parent.mkdir(exist_ok=True)
                if dest.exists():
                    raise FileExistsError("같은 이름의 파일이 생겨 옮기지 않음")
                src.rename(dest)
            except OSError as e:
                errors[src] = e
                result, note = "실패", str(e)
            row = [f"{datetime.now():%Y-%m-%d %H:%M:%S}", result, src, dest, note]
            # 자모가 분리된 파일명도 로그에서 검색되도록 일반 한글(NFC)로 적는다.
            log.writerow([unicodedata.normalize("NFC", str(v)) for v in row])
            f.flush()
    return errors


def rename_mode(target, apply):
    """사진 이름을 '촬영날짜_순번'으로 바꾼다. 실패한 건수를 반환한다."""
    plan, done, no_date, others = rename_photos.make_plan(target)
    moves = [(src, dest) for src, dest, _ in plan]
    errors = move_and_log(moves, "이름 변경") if apply and moves else {}

    print("[실제 이름 변경]" if apply else "[미리보기] 이름을 바꾸지 않습니다")
    for src, dest, taken in plan:
        failed = f"  [실패: {errors[src]}]" if src in errors else ""
        print(f"  {src.name} → {dest.name}  (촬영 {taken:%Y-%m-%d %H:%M:%S}){failed}")

    kept = ([(p, "이미 바뀐 이름") for p in done]
            + [(p, "촬영날짜 없음") for p in no_date]
            + [(p, "사진이 아님") for p in others])
    if kept:
        print(f"\n그대로 두는 파일 ({len(kept)}개)")
        for src, reason in kept:
            print(f"  {src.name}  ({reason})")

    if apply:
        print(f"\n변경 {len(moves) - len(errors)}개, 실패 {len(errors)}개, 그대로 {len(kept)}개")
        if moves:
            print(f"로그: {LOG_FILE}")
    else:
        print(f"\n변경 예정 {len(moves)}개, 그대로 {len(kept)}개")
        if moves:
            print("실제로 바꾸려면 --apply를 붙여 실행하세요.")
    return len(errors)


def main():
    parser = argparse.ArgumentParser(description="폴더를 규칙 표대로 정리합니다.")
    parser.add_argument("target", nargs="?", type=Path, help="대상 폴더 (기본: sample_downloads, --rename이면 사진)")
    parser.add_argument("--apply", action="store_true", help="실제로 이동하거나 이름 변경")
    parser.add_argument("--rename", action="store_true",
                        help="정리 대신 사진 이름을 '촬영날짜_순번'으로 변경")
    args = parser.parse_args()

    default = rename_photos.DEFAULT_TARGET if args.rename else DEFAULT_TARGET
    target = (args.target or default).resolve()
    if not target.is_dir():
        sys.exit(f"폴더를 찾을 수 없습니다: {target}")

    if args.rename:
        sys.exit(1 if rename_mode(target, args.apply) else 0)

    moves, kept = make_plan(target)
    errors = move_and_log(moves) if args.apply and moves else {}

    print("[실제 이동]" if args.apply else "[미리보기] 파일을 옮기지 않습니다")
    for folder in RULES:
        group = [(s, d) for s, d in moves if d.parent.name == folder]
        if group:
            print(f"\n{folder}/ ({len(group)}개)")
        for src, dest in group:
            renamed = f" → {dest.name}  (이름 중복, 번호 추가)" if dest.name != src.name else ""
            failed = f"  [실패: {errors[src]}]" if src in errors else ""
            print(f"  {src.name}{renamed}{failed}")

    if kept:
        print(f"\n그대로 두는 파일 ({len(kept)}개)")
        for src, reason in kept:
            print(f"  {src.name}  ({reason})")

    if args.apply:
        print(f"\n이동 {len(moves) - len(errors)}개, 실패 {len(errors)}개, 그대로 {len(kept)}개")
        if moves:
            print(f"로그: {LOG_FILE}")
        sys.exit(1 if errors else 0)
    print(f"\n이동 예정 {len(moves)}개, 그대로 {len(kept)}개")
    if moves:
        print("실제로 옮기려면 --apply를 붙여 실행하세요.")


if __name__ == "__main__":
    main()
