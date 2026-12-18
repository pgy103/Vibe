"""notices.csv로 주간 공지 리포트(report.html)를 만든다.

사용법
    python3 report.py                     # 오늘이 속한 주(월~일)
    python3 report.py --week 2026-12-07   # 그 날짜가 속한 주
    python3 report.py --no-pdf            # report.pdf(A4 세로)는 만들지 않음

구성: 핵심 숫자 3개, 요일별 공지 수 선 그래프, 키워드별 막대 그래프, 상세 표, 생성 시각과 출처.
상세 표 위에 제목 검색창과 키워드(장학·취업·마감) 버튼이 있다. 인쇄·PDF에서는 숨긴다.
report.html이 이미 있으면 덮어쓰지 않고 report_날짜_시간.html(.pdf)로 저장한다.
색은 같은 폴더의 CLAUDE.md '## 색' 목록에서 읽는다. 외부 라이브러리를 쓰지 않는다.
"""
import argparse
import csv
import html
import os
import re
import shutil
import subprocess
import sys
from datetime import date, datetime, timedelta

HERE = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(HERE, "notices.csv")
OUT_PATH = os.path.join(HERE, "report.html")
PDF_PATH = os.path.join(HERE, "report.pdf")
CHROME_PATHS = [
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
]
SOURCE_URL = "https://www.cu.ac.kr/plaza/notice/lesson"
KEYWORDS = ["장학", "취업", "마감"]
DAYS = ["월", "화", "수", "목", "금", "토", "일"]
COLOR_KEYS = ["main", "light", "accent", "text", "text2", "grid", "surface", "page"]


def load_colors():
    path = os.path.join(HERE, "CLAUDE.md")
    if not os.path.exists(path):
        sys.exit("CLAUDE.md가 없습니다. '## 색' 목록이 있어야 리포트 색을 정할 수 있습니다.")
    colors = {}
    for m in re.finditer(r"^-\s*(\w+):\s*(#[0-9a-fA-F]{6})\b", open(path, encoding="utf-8").read(), re.M):
        colors.setdefault(m.group(1), m.group(2))
    missing = [k for k in COLOR_KEYS if k not in colors]
    if missing:
        sys.exit(f"CLAUDE.md의 색 목록에 {', '.join(missing)}이(가) 없습니다.")
    return colors


def load_rows():
    with open(CSV_PATH, encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    for r in rows:
        r["d"] = datetime.strptime(r["날짜"], "%Y-%m-%d").date()
        r["kw"] = [k for k in KEYWORDS if k in r["제목"]]
    return rows


def esc(s):
    return html.escape(str(s), quote=True)


def line_chart(counts, c, last):
    """last: 그려 넣을 마지막 요일 번호(아직 오지 않은 날은 점을 찍지 않는다)."""
    w, h, left, right, top, bottom = 400, 210, 30, 14, 26, 30
    pw, ph = w - left - right, h - top - bottom
    ymax = max(max(counts), 1)
    step = max(1, -(-ymax // 4))  # 눈금 4개 안팎, 정수
    ymax = step * -(-ymax // step)
    x = lambda i: left + pw * i / 6
    y = lambda v: top + ph * (1 - v / ymax)
    out = [f'<svg viewBox="0 0 {w} {h}" role="img" aria-label="요일별 공지 수 선 그래프">']
    for v in range(0, ymax + 1, step):
        out.append(f'<line x1="{left}" x2="{w - right}" y1="{y(v):.1f}" y2="{y(v):.1f}" stroke="{c["grid"]}" stroke-width="1"/>')
        out.append(f'<text x="{left - 8}" y="{y(v) + 4:.1f}" text-anchor="end" class="axis">{v}</text>')
    for i, d in enumerate(DAYS):
        out.append(f'<text x="{x(i):.1f}" y="{h - 12}" text-anchor="middle" class="axis">{d}</text>')
    shown = counts[:last + 1]
    pts = " ".join(f"{x(i):.1f},{y(v):.1f}" for i, v in enumerate(shown))
    out.append(f'<polyline points="{pts}" fill="none" stroke="{c["main"]}" stroke-width="2" stroke-linejoin="round"/>')
    for i, v in enumerate(shown):
        out.append(f'<g class="pt"><circle cx="{x(i):.1f}" cy="{y(v):.1f}" r="4.5" fill="{c["main"]}" stroke="{c["surface"]}" stroke-width="2"/>'
                   f'<rect x="{x(i) - pw / 14:.1f}" y="{top}" width="{pw / 7:.1f}" height="{ph}" fill="transparent">'
                   f'<title>{DAYS[i]}요일: {v}건</title></rect></g>')
        if v:
            out.append(f'<text x="{x(i):.1f}" y="{y(v) - 10:.1f}" text-anchor="middle" class="val">{v}건</text>')
    if last < 6:
        out.append(f'<text x="{x(6):.1f}" y="{top + 12}" text-anchor="end" class="axis">{DAYS[last + 1]}요일부터는 아직 지나지 않음</text>')
    out.append("</svg>")
    return "".join(out)


def bar_chart(kw_counts, c):
    items = sorted(kw_counts.items(), key=lambda kv: -kv[1])
    w, row, left, right = 400, 44, 48, 44
    h = row * len(items) + 8
    vmax = max(max(kw_counts.values()), 1)
    top_key = items[0][0] if items[0][1] > 0 else None
    out = [f'<svg viewBox="0 0 {w} {h}" role="img" aria-label="키워드별 공지 수 막대 그래프">']
    out.append(f'<line x1="{left}" x2="{left}" y1="0" y2="{h - 8}" stroke="{c["grid"]}" stroke-width="1"/>')
    for i, (k, v) in enumerate(items):
        cy = i * row + row / 2
        bw = (w - left - right) * v / vmax
        color = c["main"] if k == top_key else c["light"]
        out.append(f'<text x="{left - 10}" y="{cy + 5:.1f}" text-anchor="end" class="lbl">{k}</text>')
        if v:
            out.append(f'<rect x="{left}" y="{cy - 12:.1f}" width="{bw:.1f}" height="24" rx="4" fill="{color}"><title>{k}: {v}건</title></rect>')
        out.append(f'<text x="{left + bw + 8:.1f}" y="{cy + 5:.1f}" class="val">{v}건</text>')
    out.append("</svg>")
    if not any(kw_counts.values()):
        out.append('<p class="note">이 주에는 제목에 장학·취업·마감이 들어간 공지가 없습니다.</p>')
    return "".join(out)


def build(week_start, rows, colors):
    week_end = week_start + timedelta(days=6)
    today = date.today()
    last = 6 if today > week_end else (today - week_start).days
    week = sorted((r for r in rows if week_start <= r["d"] <= week_end), key=lambda r: r["d"], reverse=True)

    total = len(week)
    kw_rows = [r for r in week if r["kw"]]
    pinned = sum(r["구분"] == "공지" for r in week)
    by_day = [sum(r["d"].weekday() == i for r in week) for i in range(7)]
    kw_counts = {k: sum(k in r["kw"] for r in week) for k in KEYWORDS}

    # 완료 조건: 표의 건수와 핵심 숫자가 같아야 한다
    assert total == sum(by_day), "요일별 합계와 전체 건수가 다릅니다"
    table_rows = []
    for i, r in enumerate(week, 1):
        badges = "".join(f'<span class="badge">{k}</span>' for k in r["kw"])
        table_rows.append(  # data-kw: 키워드 버튼 필터가 읽는 값
            f'<tr data-kw="{" ".join(r["kw"])}"><td class="num">{i}</td><td class="nowrap">{r["d"]:%m-%d} ({DAYS[r["d"].weekday()]})</td>'
            f'<td><a href="{esc(r["링크"])}" target="_blank" rel="noopener">{esc(r["제목"])}</a> {badges}</td>'
            f'<td class="nowrap">{esc(r["구분"])}</td></tr>')
    assert len(table_rows) == total, "표의 행 수와 핵심 숫자가 다릅니다"

    csv_time = datetime.fromtimestamp(os.path.getmtime(CSV_PATH))
    # 고정 공지는 오래된 글도 첫 페이지에 남으므로, 일반 글 중 가장 오래된 날짜로 수집 범위를 판단한다
    oldest = min((r["d"] for r in rows if r["구분"] != "공지"), default=min(r["d"] for r in rows))
    covers_week = oldest <= week_start

    # 해석 문장: 데이터로 확인되는 사실만
    facts = [f"{week_start:%Y-%m-%d}~{week_end:%m-%d} 사이 등록된 공지는 {total}건입니다."]
    if total:
        busiest = max(range(7), key=lambda i: by_day[i])
        facts.append(f"가장 많은 요일은 {DAYS[busiest]}요일({by_day[busiest]}건)이고, 이 중 상단 고정 공지는 {pinned}건입니다.")
        facts.append(f"제목에 장학·취업·마감이 들어간 공지는 {len(kw_rows)}건입니다." if kw_rows
                     else "제목에 장학·취업·마감이 들어간 공지는 없습니다.")
    else:
        facts.append("이 주에 해당하는 공지가 notices.csv에 없습니다.")
    if not covers_week:
        facts.append(f"주의: notices.csv의 가장 오래된 공지가 {oldest:%Y-%m-%d}이어서 이 주의 앞부분이 빠졌을 수 있습니다.")

    c = colors
    table_html = ("".join(table_rows) if table_rows
                  else '<tr><td colspan="4" class="empty">이 주에 등록된 공지가 없습니다.</td></tr>')
    # 검색창 + 키워드 버튼 (버튼에 이번 주 건수를 함께 표시)
    kw_buttons = "".join(
        f'<button type="button" data-kw="{k}">{k} <span class="n">{kw_counts[k]}</span></button>' for k in KEYWORDS)
    tools_html = (
        '<div class="tools">'
        '<input type="search" id="q" placeholder="제목 검색 (예: 계절학기)" aria-label="제목 검색">'
        f'<div class="kw-filter"><button type="button" data-kw="" class="active">전체</button>{kw_buttons}</div>'
        '</div>'
        '<p class="shown" id="shown" aria-live="polite"></p>') if table_rows else ""
    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>주간 공지 리포트 {week_start:%Y-%m-%d}</title>
<style>
  :root {{ --main:{c['main']}; --light:{c['light']}; --accent:{c['accent']}; --text:{c['text']};
          --text2:{c['text2']}; --grid:{c['grid']}; --surface:{c['surface']}; --page:{c['page']}; }}
  * {{ box-sizing: border-box; }}
  body {{ margin:0; background:var(--page); color:var(--text);
         font-family:-apple-system,BlinkMacSystemFont,"Apple SD Gothic Neo","Malgun Gothic","Noto Sans KR",sans-serif; }}
  main {{ max-width:960px; margin:0 auto; padding:32px 20px 48px; }}
  h1 {{ font-size:24px; margin:0 0 4px; }}
  .sub {{ color:var(--text2); margin:0 0 24px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:16px; margin-bottom:16px; }}
  .card {{ background:var(--surface); border:1px solid var(--grid); border-radius:12px; padding:20px; }}
  .kpi .label {{ color:var(--text2); font-size:14px; }}
  .kpi .value {{ font-size:36px; font-weight:700; margin-top:6px; color:var(--main); }}
  .kpi .value small {{ font-size:16px; color:var(--text2); font-weight:400; margin-left:2px; }}
  .charts {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:16px; margin-bottom:16px; }}
  h2 {{ font-size:16px; margin:0 0 12px; }}
  svg {{ width:100%; height:auto; display:block; }}
  svg .axis {{ fill:var(--text2); font-size:12px; }}
  svg .lbl {{ fill:var(--text); font-size:14px; }}
  svg .val {{ fill:var(--text); font-size:13px; font-weight:600; }}
  svg .pt:hover circle {{ r:6; }}
  .note {{ color:var(--text2); font-size:13px; margin:12px 0 0; }}
  .facts {{ margin:0; padding-left:18px; line-height:1.7; }}
  table {{ width:100%; border-collapse:collapse; font-size:14px; }}
  th, td {{ text-align:left; padding:10px 8px; border-bottom:1px solid var(--grid); vertical-align:top; }}
  th {{ color:var(--text2); font-weight:600; }}
  td.num {{ color:var(--text2); width:36px; }}
  td.nowrap, th.nowrap {{ white-space:nowrap; }}
  td a {{ color:var(--text); text-decoration:none; }}
  td a:hover {{ color:var(--main); text-decoration:underline; }}
  .badge {{ display:inline-block; margin-left:4px; padding:1px 8px; border-radius:10px; font-size:12px;
            border:1px solid var(--accent); color:var(--text); }}
  .empty {{ color:var(--text2); text-align:center; padding:24px; }}
  /* 검색·키워드 필터 */
  .tools {{ display:flex; flex-wrap:wrap; gap:8px; align-items:center; margin-bottom:8px; }}
  .tools input {{ flex:1 1 220px; padding:8px 12px; font-size:14px; color:var(--text);
                 border:1px solid var(--grid); border-radius:8px; background:var(--surface); }}
  .tools input:focus {{ outline:none; border-color:var(--text2); }}
  .kw-filter {{ display:flex; gap:6px; }}
  .kw-filter button {{ padding:6px 12px; font-size:13px; border-radius:16px; cursor:pointer;
                      border:1px solid var(--grid); background:var(--surface); color:var(--text); }}
  .kw-filter button .n {{ color:var(--text2); margin-left:2px; }}
  .kw-filter button.active {{ background:var(--text); border-color:var(--text); color:var(--surface); }}
  .kw-filter button.active .n {{ color:var(--surface); }}
  .shown {{ color:var(--text2); font-size:13px; margin:0 0 4px; }}
  footer {{ color:var(--text2); font-size:13px; margin-top:24px; line-height:1.7; }}
  footer a {{ color:var(--text2); }}
  @media (max-width:720px) {{ .kpis, .charts {{ grid-template-columns:1fr; }} }}
  /* A4 세로 인쇄: 카드(차트·표 묶음)는 페이지 사이에서 자르지 않는다 */
  @page {{
    size: A4 portrait; margin: 12mm 12mm 14mm;
    @bottom-center {{ content: counter(page) " / " counter(pages); font-size:9pt; color:{c['text2']}; }}  /* 쪽 번호 */
  }}
  @media print {{
    body {{ background:#fff; -webkit-print-color-adjust:exact; print-color-adjust:exact; }}
    main {{ max-width:none; padding:0 3px; }}
    /* 한 장에 더 담기도록 여백과 글자를 조금 줄인다 */
    .sub {{ margin-bottom:14px; }}
    .kpis, .charts {{ gap:10px; margin-bottom:10px; }}
    .card {{ padding:14px; box-shadow:none; }}
    .kpi .value {{ font-size:30px; }}
    th, td {{ padding:6px 8px; font-size:12.5px; }}
    .kpis {{ grid-template-columns:repeat(3,minmax(0,1fr)); }}
    .charts {{ grid-template-columns:repeat(2,minmax(0,1fr)); }}
    /* 잘림 방지: 카드·차트·표의 행은 페이지 사이에서 자르지 않는다 */
    .card, svg, tr {{ break-inside:avoid; page-break-inside:avoid; }}
    .card.table-card {{ break-inside:auto; page-break-inside:auto; }}  /* 긴 표는 행 단위로 넘김 */
    h2 {{ break-after:avoid; page-break-after:avoid; }}
    thead {{ display:table-header-group; }}  /* 표가 넘어가면 다음 장에도 머리글 */
    footer {{ margin-top:12px; break-inside:avoid; }}
    td a {{ text-decoration:none; }}
    /* 화면 전용 요소는 숨긴다: 검색창·키워드 버튼·'N건 중 N건 표시' */
    .tools, .shown {{ display:none; }}
    /* 화면에서 검색해 둔 상태여도 인쇄에는 전체 목록을 넣는다 */
    #rows tr[hidden] {{ display:table-row; }}
    #rows tr.no-match {{ display:none; }}
  }}
</style>
</head>
<body>
<main>
  <h1>주간 공지 리포트</h1>
  <p class="sub">대구가톨릭대학교 학사공지(수업/학적) · {week_start:%Y-%m-%d}(월) ~ {week_end:%Y-%m-%d}(일)</p>

  <section class="kpis">
    <div class="card kpi"><div class="label">이번 주 공지</div><div class="value">{total}<small>건</small></div></div>
    <div class="card kpi"><div class="label">키워드(장학·취업·마감) 포함</div><div class="value">{len(kw_rows)}<small>건</small></div></div>
    <div class="card kpi"><div class="label">그중 상단 고정 공지</div><div class="value">{pinned}<small>건</small></div></div>
  </section>

  <section class="charts">
    <div class="card"><h2>요일별 공지 수</h2>{line_chart(by_day, c, last)}</div>
    <div class="card"><h2>키워드별 공지 수</h2>{bar_chart(kw_counts, c)}</div>
  </section>

  <section class="card" style="margin-bottom:16px">
    <h2>요약</h2>
    <ul class="facts">{''.join(f'<li>{esc(f)}</li>' for f in facts)}</ul>
  </section>

  <section class="card table-card">
    <h2>상세 목록 ({total}건)</h2>
    {tools_html}
    <table>
      <thead><tr><th>#</th><th class="nowrap">날짜</th><th>제목</th><th class="nowrap">구분</th></tr></thead>
      <tbody id="rows">{table_html}</tbody>
    </table>
  </section>

  <footer>
    생성 시각: {datetime.now():%Y-%m-%d %H:%M}<br>
    출처: <a href="{SOURCE_URL}" target="_blank" rel="noopener">대구가톨릭대학교 홈페이지 학사공지(수업/학적)</a>
    목록 첫 페이지 → notices.csv (수집 {csv_time:%Y-%m-%d %H:%M}, collect.py)
  </footer>
</main>
<script>
// 검색어(제목)와 키워드 버튼을 함께 적용해 맞는 행만 보인다.
(() => {{
  const q = document.getElementById("q");
  if (!q) return;  // 공지가 0건인 주에는 검색창이 없다
  const rows = [...document.querySelectorAll("#rows tr[data-kw]")];
  const buttons = [...document.querySelectorAll(".kw-filter button")];
  const shown = document.getElementById("shown");
  const tbody = document.getElementById("rows");
  const none = document.createElement("tr");
  none.className = "no-match";
  none.innerHTML = '<td colspan="4" class="empty">조건에 맞는 공지가 없습니다.</td>';
  let kw = "";

  function apply() {{
    const word = q.value.trim().toLowerCase();
    let n = 0;
    rows.forEach((tr) => {{
      const title = tr.querySelector("td a").textContent.toLowerCase();
      const ok = title.includes(word) && (!kw || tr.dataset.kw.split(" ").includes(kw));
      tr.hidden = !ok;
      if (ok) n += 1;
    }});
    if (n === 0) tbody.appendChild(none); else none.remove();
    shown.textContent = (word || kw) ? `${{rows.length}}건 중 ${{n}}건 표시` : "";
  }}

  q.addEventListener("input", apply);  // 입력할 때마다 바로 거른다
  buttons.forEach((b) => b.addEventListener("click", () => {{
    kw = b.dataset.kw;
    buttons.forEach((x) => x.classList.toggle("active", x === b));
    apply();
  }}));
}})();
</script>
</body>
</html>
""", total, len(kw_rows), pinned


def out_paths():
    """report.html / report.pdf가 이미 있으면 덮어쓰지 않고 시간을 붙인 새 이름을 쓴다."""
    if not (os.path.exists(OUT_PATH) or os.path.exists(PDF_PATH)):
        return OUT_PATH, PDF_PATH
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return (os.path.join(HERE, f"report_{stamp}.html"), os.path.join(HERE, f"report_{stamp}.pdf"))


def save_pdf(html_path, pdf_path):
    """Chrome(또는 Edge) 헤드리스 모드로 리포트 HTML을 A4 세로 PDF로 인쇄한다."""
    browser = next((p for p in CHROME_PATHS if os.path.exists(p)), None) or shutil.which("google-chrome")
    if not browser:
        print("  PDF 건너뜀: Chrome/Edge를 찾지 못했습니다. 브라우저에서 Cmd+P → 'PDF로 저장'을 쓰세요.")
        return False
    cmd = [browser, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
           f"--print-to-pdf={pdf_path}", "file://" + html_path]
    subprocess.run(cmd, capture_output=True, timeout=60)
    ok = os.path.exists(pdf_path) and os.path.getmtime(pdf_path) >= os.path.getmtime(html_path)
    print(f"PDF 저장: {os.path.basename(pdf_path)} (A4 세로)" if ok else "  PDF 저장 실패")
    return ok


def main():
    ap = argparse.ArgumentParser(description="notices.csv로 주간 공지 리포트를 만든다.")
    ap.add_argument("--week", help="이 날짜가 속한 주(월~일)로 만든다. 예: 2026-12-07")
    ap.add_argument("--no-pdf", action="store_true", help="PDF는 만들지 않는다")
    args = ap.parse_args()
    base = datetime.strptime(args.week, "%Y-%m-%d").date() if args.week else date.today()
    week_start = base - timedelta(days=base.weekday())

    page, total, kw, pinned = build(week_start, load_rows(), load_colors())
    html_path, pdf_path = out_paths()
    with open(html_path, "x", encoding="utf-8") as f:  # "x": 이미 있으면 덮어쓰지 않고 멈춘다
        f.write(page)
    print(f"리포트 생성: {os.path.basename(html_path)} ({week_start:%Y-%m-%d} 주)")
    print(f"  이번 주 공지 {total}건 = 표 {total}행 / 키워드 포함 {kw}건 / 고정 공지 {pinned}건")
    if not args.no_pdf:
        save_pdf(html_path, pdf_path)


if __name__ == "__main__":
    main()
