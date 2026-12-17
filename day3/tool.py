#!/usr/bin/env python3
"""업무 자동화 도구: 번호를 고르면 미리보기를 보여주고, 확인을 받은 뒤 실행합니다.

실행: python3 tool.py
"""
import menu

MENU = {
    "1": {**menu.MENU["3"], "name": "신청서 취합 (merge)"},
    "2": {**menu.MENU["4"], "name": "수료증 일괄 생성 (make_docs)"},
    "3": dict(
        name="PDF 합치기",
        guide="폴더 안의 PDF를 이름순으로 합쳐 한 파일로 만듭니다.\n"
              "결과는 output 폴더에 '폴더이름_전체.pdf'로 저장합니다.\n"
              "원본 PDF는 바뀌지 않고, 이미 있는 파일은 덮어쓰지 않습니다.",
        script="merge_pdf.py", preview=[], run=["--apply"],
        question="위 순서대로 PDF를 합칠까요?",
        needs=["pypdf"], folder="output/수료증_PDF"),
    "4": dict(
        name="문서 요약",
        guide="폴더 안의 PDF를 문서마다 3줄로 요약하고 핵심 숫자와 쪽 번호를 정리합니다.\n"
              "실행하면 문서 내용을 Claude(Anthropic)로 보내며, Claude 사용량이 조금 듭니다.\n"
              "개인정보나 비밀 문서가 든 폴더는 고르지 마세요. 결과는 output/요약.md입니다.",
        script="summarize.py", preview=[], run=["--apply"],
        question="위 문서의 내용을 Claude에 보내 요약할까요?",
        needs=["pdfplumber", "pypdf", "claude"], folder="보고서"),
    "5": dict(
        name="중복 파일 찾기",
        guide="이름이 달라도 내용이 완전히 같은 파일을 하위 폴더까지 찾습니다.\n"
              "하나만 남기고 나머지는 그 폴더 안의 '중복파일' 폴더로 옮깁니다. 지우지는 않습니다.\n"
              "어떤 파일을 남길지 미리보기에서 꼭 확인하세요. 원래 위치는 로그에 기록합니다.",
        script="find_duplicates.py", preview=[], run=["--apply"],
        question="위와 같이 중복 파일을 옮길까요?",
        needs=[], folder="내자료", planner="find_duplicates"),
}


def show():
    print("\n업무 자동화 도구")
    for number, item in MENU.items():
        print(f"{number}. {item['name']}")
    print("0. 종료")


if __name__ == "__main__":
    print(menu.HOW_TO)
    menu.start(show, MENU, "번호를 고르세요 > ")
