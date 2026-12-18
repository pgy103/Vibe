"""대구가톨릭대 학사공지(수업/학적) 첫 페이지에서 제목·날짜·링크를 모아 notices.csv로 저장한다.

- 시작 전에 robots.txt를 읽어 수집 가능한지 확인한다.
- 요청 사이에는 1초 이상 쉰다.
- 제목에 '장학', '취업', '마감'이 들어 있으면 표시한다.
- 기존 notices.csv는 덮어쓰지 않고 시간을 붙인 새 이름으로 저장한다.
- 실패하면(사이트 접속 실패, robots.txt 차단, 결과 0건, 저장 실패) 웹훅으로 알리고 종료 코드 1로 끝난다.
  웹훅 주소는 같은 폴더 .env의 WEBHOOK_URL=... (또는 환경변수 WEBHOOK_URL)에서 읽는다.
  알림과 기록에는 웹훅 주소와 내 컴퓨터 경로를 넣지 않는다.
- 실행할 때마다 run_log.txt에 성공/실패를 한 줄씩 남긴다.
외부 라이브러리 없이 파이썬 기본 모듈만 사용한다.
"""
import csv
import html
import json
import os
import sys
import re
import time
import urllib.request
import urllib.robotparser
from datetime import datetime
from html.parser import HTMLParser
from urllib.parse import urljoin

BASE = "https://www.cu.ac.kr"
LIST_URL = BASE + "/plaza/notice/lesson"
USER_AGENT = "Mozilla/5.0 (compatible; study-notice-collector)"
DELAY = 1.5  # 요청 사이 대기(초), 1초 이상
KEYWORDS = ["장학", "취업", "마감"]
OUT_NAME = "notices.csv"
DATE_RE = re.compile(r"^\d{4}/\d{2}/\d{2}$")


HERE = os.path.dirname(os.path.abspath(__file__))
RUN_LOG = os.path.join(HERE, "run_log.txt")


class CollectError(Exception):
    """수집 실패. stage는 실패한 단계(사이트 접속 / 결과 0건 / 저장 실패 등)."""

    def __init__(self, stage, detail):
        super().__init__(detail)
        self.stage, self.detail = stage, detail


def load_webhook():
    """웹훅 주소: 환경변수 WEBHOOK_URL, 없으면 같은 폴더 .env의 WEBHOOK_URL=..."""
    if os.environ.get("WEBHOOK_URL"):
        return os.environ["WEBHOOK_URL"].strip()
    path = os.path.join(HERE, ".env")
    if os.path.exists(path):
        for line in open(path, encoding="utf-8"):
            key, _, val = line.strip().partition("=")
            if key.strip() == "WEBHOOK_URL" and val.strip():
                return val.strip().strip('"').strip("'")
    return None


def clean(text):
    """알림·기록에 내 컴퓨터 경로(사용자 이름)가 들어가지 않게 지운다."""
    text = str(text).replace(HERE, "day4").replace(os.path.expanduser("~"), "~")
    return text[:300]


def notify(url, message):
    """웹훅으로 메시지를 보낸다. 디스코드는 content, 그 밖(슬랙 등)은 text 키를 쓴다."""
    key = "content" if "discord" in url else "text"
    data = json.dumps({key: message}).encode("utf-8")
    req = urllib.request.Request(url, data=data, method="POST",
                                 headers={"Content-Type": "application/json", "User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=10) as resp:
        return 200 <= resp.status < 300


def write_log(result):
    with open(RUN_LOG, "a", encoding="utf-8") as f:
        f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S}\t{result}\n")


def fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=20) as resp:
        return resp.read().decode("utf-8", errors="replace")


def check_robots():
    rp = urllib.robotparser.RobotFileParser()
    rp.parse(fetch(BASE + "/robots.txt").splitlines())
    return rp.can_fetch(USER_AGENT, LIST_URL)


class ListParser(HTMLParser):
    """board_list 표의 tbody 행에서 제목, 링크, 날짜, 공지 여부를 뽑는다."""

    def __init__(self):
        super().__init__()
        self.in_tbody = False
        self.row = None
        self.cell = None      # 현재 칸의 텍스트 조각
        self.cells = []
        self.link = None
        self.in_link = False
        self.title_parts = []

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag == "tbody":
            self.in_tbody = True
        elif self.in_tbody and tag == "tr":
            self.row, self.cells, self.link, self.title_parts = True, [], None, []
        elif self.row and tag == "td":
            self.cell = []
        elif self.row and tag == "a" and "mode=view" in (a.get("href") or "") and self.link is None:
            self.link = urljoin(LIST_URL, html.unescape(a["href"]))
            self.in_link = True

    def handle_endtag(self, tag):
        if tag == "a" and self.in_link:
            self.in_link = False
        elif tag == "td" and self.cell is not None:
            self.cells.append(" ".join("".join(self.cell).split()))
            self.cell = None
        elif tag == "tr" and self.row:
            self._finish_row()
            self.row = None
        elif tag == "tbody":
            self.in_tbody = False

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)
        if self.in_link:
            self.title_parts.append(data)

    def _finish_row(self):
        title = " ".join("".join(self.title_parts).split())
        date = next((c for c in self.cells if DATE_RE.match(c)), "")
        if not (title and self.link):
            return
        pinned = bool(self.cells) and "공지" in self.cells[0]
        self.rows.append({"title": title, "date": date.replace("/", "-"),
                          "link": self.link, "pinned": pinned})

    rows = None

    def parse(self, text):
        self.rows = []
        self.feed(text)
        return self.rows


def out_path(folder):
    path = os.path.join(folder, OUT_NAME)
    if os.path.exists(path):
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(folder, f"notices_{stamp}.csv")
    return path


def collect():
    """수집하고 저장한 파일 이름과 건수를 돌려준다. 실패하면 CollectError."""
    print("1) robots.txt 확인 중...")
    try:
        allowed = check_robots()
    except Exception as e:  # 접속 안 됨, 404, 시간 초과 등
        raise CollectError("사이트 접속 실패(robots.txt)", f"{type(e).__name__}: {e}")
    if not allowed:
        raise CollectError("수집 불가", "robots.txt가 이 경로의 수집을 허용하지 않습니다.")
    print("   허용됨: /plaza/notice/lesson 은 막힌 경로가 아닙니다.")

    time.sleep(DELAY)
    print("2) 첫 페이지 수집 중...")
    try:
        page = fetch(LIST_URL)
    except Exception as e:
        raise CollectError("사이트 접속 실패(공지 목록)", f"{type(e).__name__}: {e}")
    rows = ListParser().parse(page)
    if not rows:
        raise CollectError("결과 0건", "목록에서 공지를 하나도 찾지 못했습니다. 페이지 구조가 바뀌었을 수 있습니다.")

    counts = {k: 0 for k in KEYWORDS}
    for r in rows:
        hits = [k for k in KEYWORDS if k in r["title"]]
        for k in hits:
            counts[k] += 1
        r["keywords"] = ",".join(hits)

    path = out_path(HERE)
    try:
        with open(path, "x", newline="", encoding="utf-8-sig") as f:  # 엑셀에서 한글 안 깨지게, 덮어쓰기 금지
            w = csv.writer(f)
            w.writerow(["구분", "제목", "날짜", "링크", "키워드", *KEYWORDS])
            for r in rows:
                w.writerow(["공지" if r["pinned"] else "일반", r["title"], r["date"], r["link"],
                            r["keywords"], *["O" if k in r["title"] else "" for k in KEYWORDS]])
    except OSError as e:
        raise CollectError("저장 실패", f"{type(e).__name__}: {e}")

    pinned = sum(r["pinned"] for r in rows)
    print(f"3) 저장: {os.path.basename(path)}")
    print(f"   수집 건수: {len(rows)}건 (상단 고정 공지 {pinned}건 + 일반 {len(rows) - pinned}건)")
    for k in KEYWORDS:
        print(f"   - {k}: {counts[k]}건")
    for r in rows:
        if r["keywords"]:
            print(f"     [{r['keywords']}] {r['date']} {r['title']}")
    return os.path.basename(path), len(rows)


def main():
    """수집을 실행하고 run_log.txt에 기록한다. 실패하면 웹훅으로 알리고 종료 코드 1."""
    try:
        name, n = collect()
    except Exception as e:
        if not isinstance(e, CollectError):  # 예상하지 못한 오류도 알린다
            e = CollectError("예상하지 못한 오류", f"{type(e).__name__}: {e}")
        detail = clean(e.detail)
        print(f"\n수집 실패 - {e.stage}: {detail}")
        message = (f"[day4 collect.py] 공지 수집 실패\n"
                   f"- 단계: {e.stage}\n- 오류: {detail}\n- 시각: {datetime.now():%Y-%m-%d %H:%M}")
        url = load_webhook()
        if not url:
            sent = "알림 안 보냄(.env에 WEBHOOK_URL 없음)"
        else:
            try:
                sent = "알림 보냄" if notify(url, message) else "알림 전송 실패"
            except Exception as ne:  # 웹훅 주소가 오류 메시지에 섞이지 않게 종류만 남긴다
                sent = f"알림 전송 실패({type(ne).__name__})"
        print(f"   {sent}")
        write_log(f"실패\t{e.stage}\t{detail}\t{sent}")
        sys.exit(1)
    write_log(f"성공\t{n}건\t{name}")


if __name__ == "__main__":
    main()
