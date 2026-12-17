#!/usr/bin/env python3
"""파일 정리, 신청서 취합, 수료증 만들기를 번호로 골라 실행하는 메뉴입니다.

실행: python3 menu.py

어떤 기능이든 미리보기를 먼저 보여주고, '네'라고 답했을 때만 실제로 실행합니다.
"""
import importlib
import importlib.util
import os
import re
import shlex
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
CHROME = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
LINE = "─" * 56

HOW_TO = """\
  처음이신가요? 이렇게 쓰면 됩니다.
    1. 원하는 기능의 번호를 누르고 Enter를 칩니다.
    2. 미리보기가 나오면 내용을 확인합니다.
    3. 맞으면 y, 아니면 그냥 Enter를 칩니다.

  y를 누르기 전에는 원본 파일이 바뀌지 않습니다.
  중간에 그만두려면 Ctrl+C를 누르세요."""

WELCOME = f"\n{LINE}\n  사무 자동화 메뉴\n{LINE}\n{HOW_TO}"

# 번호마다: 이름, 한 줄 설명, 자세한 안내, 스크립트, 미리보기 인자, 실행 인자,
#          확인 질문, 필요한 것, 폴더를 고를 수 있으면 기본 폴더,
#          (선택) 할 일이 남았는지 알려 주는 모듈
MENU = {
    "1": dict(
        name="다운로드 폴더 정리",
        short="파일을 종류별 폴더로 옮깁니다",
        guide="문서, 이미지, 영상 등 종류별 폴더로 파일을 옮깁니다.\n"
              "설치 파일과 받는 중인 파일은 그대로 두고, 같은 이름이 있으면 번호를 붙입니다.\n"
              "옮긴 기록은 organize_log.csv에 남습니다. 자동 되돌리기는 없습니다.",
        script="organize.py", preview=[], run=["--apply"],
        question="위 목록대로 파일을 옮길까요?",
        needs=[], folder="sample_downloads", planner="organize"),
    "2": dict(
        name="사진 이름 바꾸기",
        short="사진 이름을 '촬영날짜_순번'으로 바꿉니다",
        guide="예: IMG_4821.jpg → 2026-12-10_001.jpg\n"
              "촬영날짜가 없는 사진(카카오톡 사진 등)은 그대로 둡니다.\n"
              "바꾼 기록은 organize_log.csv에 남습니다. 자동 되돌리기는 없습니다.",
        script="organize.py", preview=["--rename"], run=["--rename", "--apply"],
        question="위 목록대로 사진 이름을 바꿀까요?",
        needs=["mac"], folder="사진", planner="rename_photos"),
    "3": dict(
        name="신청서 합치기",
        short="신청서 엑셀을 모아 참가자명단을 만듭니다",
        guide="'신청서' 폴더의 엑셀 파일을 하나로 합치고 중복을 정리합니다.\n"
              "학과별, 학년별 집계와 차트도 만듭니다. 원본 신청서는 바뀌지 않습니다.\n"
              "참가자명단.xlsx가 이미 있으면 덮어쓰지 않고 번호를 붙여 저장합니다.\n"
              "수료증과 참가확인서는 항상 '참가자명단.xlsx'로 만듭니다. 새 명단을 쓰려면 파일 이름을 바꿔 주세요.",
        script="merge.py", preview=["--preview"], run=[],
        question="이 내용으로 참가자명단을 저장할까요?",
        needs=["openpyxl", "신청서"], folder=None),
    "4": dict(
        name="수료증 만들기",
        short="명단의 사람마다 수료증을 만듭니다 (Word, PDF)",
        guide="미리보기로 샘플 3장을 먼저 만듭니다(일반, 긴 이름, 학년 미기재).\n"
              "output/수료증_PDF 폴더에서 샘플을 열어 보고 전체를 만들지 정하세요.\n"
              "이미 만든 파일은 덮어쓰지 않습니다.",
        script="make_docs.py", preview=["수료증"], run=["수료증", "--all"],
        question="샘플을 열어 확인하셨나요? 전체 수료증을 만들까요?",
        needs=["openpyxl", "chrome", "참가자명단.xlsx", "templates/수료증_템플릿.docx"],
        folder=None),
    "5": dict(
        name="참가확인서 만들기",
        short="명단의 사람마다 참가확인서를 만듭니다 (Word, PDF)",
        guide="미리보기로 샘플 3장을 먼저 만듭니다(일반, 긴 이름, 학년 미기재).\n"
              "output/참가확인서_PDF 폴더에서 샘플을 열어 보고 전체를 만들지 정하세요.\n"
              "이미 만든 파일은 덮어쓰지 않습니다.",
        script="make_docs.py", preview=["참가확인서"], run=["참가확인서", "--all"],
        question="샘플을 열어 확인하셨나요? 전체 참가확인서를 만들까요?",
        needs=["openpyxl", "chrome", "참가자명단.xlsx", "templates/참가확인서_템플릿.docx"],
        folder=None),
}


def missing_items(needs):
    """실행에 필요한데 없는 것을 해결 방법과 함께 반환한다."""
    problems = []
    for need in needs:
        if need in ("openpyxl", "pypdf", "pdfplumber"):
            if importlib.util.find_spec(need) is None:
                problems.append("필요한 도구가 없습니다. 터미널에서 실행하세요: "
                                f"python3 -m pip install --user {need}")
        elif need == "claude":
            if shutil.which("claude") is None:
                problems.append("요약하려면 Claude Code를 설치하고 로그인해야 합니다.")
        elif need == "chrome":
            if not CHROME.exists():
                problems.append("PDF를 만들려면 Google Chrome을 설치해야 합니다.")
        elif need == "mac":
            if sys.platform != "darwin":
                problems.append("이 기능은 Mac에서만 쓸 수 있습니다.")
        elif not (HERE / need).exists():
            hint = " 먼저 신청서 합치기를 실행하세요." if need == "참가자명단.xlsx" else ""
            problems.append(f"'{need}'이(가) 없습니다. {HERE} 안에 넣어 주세요.{hint}")
    return problems


def ask_folder(default):
    """대상 폴더를 묻는다. 취소하면 None을 반환한다."""
    print("\n어느 폴더에 할까요?")
    print(f"  - 그냥 Enter: 기본 폴더 '{default}'")
    print("  - 다른 폴더: 폴더를 이 창으로 끌어다 놓고 Enter")
    print("  - 취소: 0")
    while True:
        answer = input("폴더 > ").strip()
        if answer == "0":
            return None
        if not answer:
            path = HERE / default
        else:
            try:                        # 끌어다 놓은 경로의 따옴표와 역슬래시를 푼다
                parts = shlex.split(answer)
            except ValueError:
                parts = []
            path = Path(parts[0] if len(parts) == 1 else answer.strip("'\"")).expanduser()
        if path.is_dir():
            return path.resolve()
        print(f"폴더를 찾을 수 없습니다: {path}\n다시 입력하거나 0을 눌러 취소하세요.")


def confirm(question):
    answer = input(f"\n{question}\n  실행하려면 y, 취소하려면 Enter > ").strip().lower()
    return answer in {"y", "yes", "ㅛ", "네", "예", "응"}


def run_script(script, args):
    """스크립트를 실행하며 출력을 그대로 보여준다. 성공하면 True."""
    env = {**os.environ, "PYTHONUNBUFFERED": "1", "PYTHONUTF8": "1"}
    with subprocess.Popen([sys.executable, str(HERE / script), *args], cwd=HERE, env=env,
                          stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                          text=True, encoding="utf-8") as process:
        for line in process.stdout:
            # '--apply를 붙여 실행하세요' 같은 안내는 메뉴에서는 필요 없다.
            if not re.search(r"--(apply|all)\S* 붙여", line):
                print(line, end="", flush=True)
    return process.returncode == 0


def nothing_to_do(item, folder):
    """옮기거나 바꿀 파일이 하나도 없으면 True."""
    if "planner" not in item:
        return False
    return not importlib.import_module(item["planner"]).make_plan(folder)[0]


def run_item(item):
    print(f"\n{LINE}\n  {item['name']}\n{LINE}\n{item['guide']}")
    problems = missing_items(item["needs"])
    if problems:
        print("\n지금은 실행할 수 없습니다.")
        for problem in problems:
            print(f"  - {problem}")
        return

    folder, target = None, []
    if item["folder"]:
        folder = ask_folder(item["folder"])
        if folder is None:
            print("취소했습니다.")
            return
        target = [str(folder)]

    print("\n▶ 미리보기\n", flush=True)
    if not run_script(item["script"], [*item["preview"], *target]):
        print("\n미리보기에서 문제가 발견되어 여기서 멈춥니다. 위 내용을 확인해 주세요.")
        return
    if nothing_to_do(item, folder):
        print("\n처리할 파일이 없습니다.")
        return
    if not confirm(item["question"]):
        print("취소했습니다. 실제 작업은 하지 않았습니다.")
        return

    print("\n▶ 실행\n", flush=True)
    if run_script(item["script"], [*item["run"], *target]):
        print("\n완료했습니다.")
    else:
        print("\n일부를 처리하지 못했습니다. 위 내용을 확인해 주세요.")


def loop(show, items, prompt):
    """메뉴를 보여주고, 번호를 고르면 해당 기능을 실행한다. 0이면 끝낸다."""
    while True:
        show()
        choice = input(prompt).strip().rstrip(".번")
        if choice == "0":
            break
        if choice not in items:
            problem = f"'{choice}'은(는) 없는 번호입니다." if choice else "번호를 입력하지 않았습니다."
            print(f"{problem} 0부터 {len(items)}까지의 번호를 입력해 주세요.")
            continue
        run_item(items[choice])
        input("\nEnter를 누르면 메뉴로 돌아갑니다. ")
    print("메뉴를 끝냅니다.")


def start(show, items, prompt):
    try:
        loop(show, items, prompt)
    except (KeyboardInterrupt, EOFError):
        print("\n메뉴를 끝냅니다.")


def show_menu():
    print(f"\n{LINE}")
    for number, item in MENU.items():
        print(f"  {number}. {item['name']} - {item['short']}")
    print("  0. 끝내기")


if __name__ == "__main__":
    print(WELCOME)
    start(show_menu, MENU, "\n번호 > ")
