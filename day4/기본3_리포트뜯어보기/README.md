# 기본 3 · 리포트 HTML 뜯어보기

2교시에 만든 `report.html`이 어떻게 이루어져 있는지 개발자 도구(F12)로 살펴봤다.

## 완료 조건: HTML, CSS, JavaScript는 각각 어디에 있나
- **HTML:** `<body>` 안의 `<main>`. 위에서부터 제목(`h1`), 핵심 숫자, 차트, 요약, 표(`table`), `footer` 순서다.
- **CSS:** `<head>` 안의 `<style>` 태그 하나. 맨 위 `:root`에 CLAUDE.md의 색 8개가 `--main` 같은 변수로 들어 있다.
- **JavaScript:** 없다(`<script>` 0개). 차트에 마우스를 올리면 뜨는 말풍선은 CSS `:hover`와 SVG `<title>`이 대신한다.

## 1. Elements에서 찾은 태그

| 찾을 것 | 태그 | 클래스 |
|---|---|---|
| 핵심 숫자 3개 | `section` > `div` | `.kpis` > `.card.kpi` > `.value` |
| 차트 2개 | `section` > `div` > `svg` | `.charts` > `.card` |
| 상세 표 | `section` > `table` | `.card.table-card` |
| 키워드 배지 | `span` | `.badge` |

## 2. Styles에서 색 바꿔 보기
- `<html>`을 선택하고 `:root`의 `--main: #257de0`을 바꾸면 핵심 숫자 등 주요 색이 한꺼번에 바뀐다. 새로고침하면 원래대로 돌아온다.
- 차트의 선과 점은 SVG에 `stroke="#257de0"`처럼 색이 직접 적혀 있어서 `--main`을 바꿔도 그대로다.
- 바꾼 색을 남기려면 HTML이 아니라 `day4/CLAUDE.md`의 `## 색` 목록을 고치고 `report.py`를 다시 실행한다.

## 3. Console 오류
- 이 파일은 스크립트도, 외부에서 불러오는 파일도 없어서 페이지 때문에 생기는 오류는 없다.
- 빨간 글씨가 보인다면 크롬 확장 프로그램이 원인일 가능성이 크다. 네이버 콘솔에서 본 `403 permission error`가 그런 경우였다. 시크릿 창(확장 꺼짐)에서 비교하면 알 수 있다.

## 4. 차트는 무엇으로 그렸나
- 라이브러리 없이 **SVG**로 그렸다. 좌표는 `report.py`가 계산해서 HTML에 써 넣는다.
- **선 그래프:**
  - `line`: 눈금선
  - `text`: 숫자와 요일
  - `polyline`: 점을 잇는 선
  - `circle`: 각 점
  - 투명한 `rect` + `title`: 마우스를 올리면 말풍선
- **막대 그래프:** `rect` 하나가 막대 하나. 강조할 막대만 main 색이고 나머지는 light 색이다.

## 파일
- `report.html`, `report.pdf` — 2교시에 만든 원본(살펴본 파일)
  - 도전6(검색창), 도전8(인쇄 개선) 이전 버전이다.
  - 새 기능이 들어간 리포트는 도전6·도전8 폴더에 있다.
