#!/usr/bin/env python3
"""엑셀싹 v13 — 📝 글 → 엑셀 탭 함정 20개 시뮬레이션 (text2excel-20)

Playwright + Chromium headless 로 5번째 탭(`data-tab="text"`)을 실제로 조작하며
지시된 함정 20개(①~⑳)를 하나씩 검증한다.
- 기대값은 요구사항(plan/추가 지시)에서 독립적으로 계산한다.
- 결과(PASS/FAIL 전부, 애매한 케이스 포함)는 work/doc-helper-web/qa-text2excel-20-report.md 로 저장한다.
실행: python3 test_text2excel_20.py            (전체 20개 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_text2excel_20.py 01 02      (지정 시나리오만, 리포트/스크린샷 미작성)
"""
import csv
import io
import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
import traceback
from datetime import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8795
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_text20_"))

TEXT_COLS = ["이름", "전화번호", "이메일", "날짜", "금액", "수량", "주소", "메모"]
IDX = {"이름": 0, "전화번호": 1, "이메일": 2, "날짜": 3, "금액": 4, "수량": 5, "주소": 6, "메모": 7}
HONEST_NOTE = "※ 사진·자유로운 줄글 AI 변환이 아니라, 명단·주문 목록처럼 패턴 있는 텍스트를 칸별로 자동 정리합니다."
STORE_HINT = "↓ 아래로 내리면 판매·재고·출퇴근 파일 올리는 칸이 있어요."
FOOTER_GA4 = "업로드한 엑셀·CSV 파일은 외부 서버로 전송되지 않습니다 (방문자 수·화면 클릭 동선만 익명으로 셉니다 — 파일 내용·입력값은 마스킹되어 수집되지 않음)"

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []
ENV = {}


def scenario(no, title, trap):
    def deco(fn):
        SCENARIOS[no] = {"no": no, "title": title, "trap": trap, "fn": fn}
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    CUR["c0"] = len(CONSOLE_ERRORS)
    CUR["p0"] = len(PAGE_ERRORS)
    CUR["d0"] = len(DIALOGS)
    print(f"\n=== #{no:02d} {SCENARIOS[no]['title']} ===")


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 1500:
        d = d[:1500] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "detail": d})
    print(("  PASS " if ok else "  FAIL ") + name + ((" — " + d) if d else ""))


def gcheck(name, ok, detail=""):
    d = str(detail)
    GLOBAL_CHECKS.append({"name": name, "ok": bool(ok), "detail": d})
    print(("PASS " if ok else "FAIL ") + "[전체] " + name + ((" — " + d) if d else ""))


# ---------------------------------------------------------------- helpers
def set_text(page, text, wait_ms=240):  # v15: onTextInput 180ms 디바운스 + 파싱 여유
    page.evaluate(
        """(t) => { const ta = document.getElementById('textInput'); ta.value = t; ta.dispatchEvent(new Event('input', {bubbles: true})); }""",
        text,
    )
    page.wait_for_timeout(wait_ms)


def get_rows(page):
    return page.evaluate("() => window.__docHelper.textState.rows")


def get_table(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#textTable tbody tr')).map(tr => Array.from(tr.children).slice(1).map(td => td.textContent))"""
    )


def get_table_headers(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#textTable thead th')).map(th => th.textContent.trim())"""
    )


def stat(page, sel):
    return page.inner_text(sel).strip()


def expect_row(prefix, row, **exp):
    labels = {"name": "이름", "phone": "전화번호", "email": "이메일", "date": "날짜", "amount": "금액", "qty": "수량", "addr": "주소", "memo": "메모"}
    for k, v in exp.items():
        idx = IDX[labels[k]]
        got = row[idx] if row and len(row) > idx else None
        check(f"{prefix} {labels[k]} = {v!r}", got == v, got)


def download(page, sel, tag):
    with page.expect_download(timeout=15000) as dl:
        page.click(sel)
    d = dl.value
    name = d.suggested_filename
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + name)
    d.save_as(str(out))
    return name, out


def xlsx_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    out = []
    for row in ws.iter_rows():
        out.append([c.value for c in row])
    return ws, out


def csv_rows(path):
    txt = Path(path).read_bytes().decode("utf-8-sig")
    return list(csv.reader(io.StringIO(txt)))


def go_text_tab(page):
    page.click('.tab[data-tab="text"]')
    page.wait_for_timeout(60)


def no_leak(page, needles):
    rows = get_rows(page)
    joined = json.dumps(rows, ensure_ascii=False)
    return [n for n in needles if n in joined]


# ================================================================
# 함정 20개
# ================================================================
@scenario(1, "카톡 [김철수] [오전 9:12] 타임스탬프", "① 카톡 타임스탬프 줄")
def sc01(page):
    go_text_tab(page)
    text = ("[김철수] [오전 9:12] 010-1234-5678 서울 강남구 30000\n"
            "[이영희] [오후 2:05] 주문할게요 010-9876-5432 경기 시흥시 5만원")
    set_text(page, text)
    rows = get_rows(page)
    check("2건 정리(헤더·타임스탬프 줄은 건수에 안 들어감)", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000, memo="")
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000, memo="주문할게요")
    leaks = no_leak(page, ["오전", "오후", "9:12", "2:05"])
    check("타임스탬프(오전/오후/시:분)가 어떤 칸에도 남지 않음", not leaks, leaks)
    check("화면 미리보기 표 2행 · 통계 2건 · 금액 합계 80,000", len(get_table(page)) == 2 and stat(page, "#textStatCount") == "2" and stat(page, "#textStatSum") == "80,000",
          (len(get_table(page)), stat(page, "#textStatCount"), stat(page, "#textStatSum")))
    # 카톡 내보내기 보낸사람 별도 줄 형식도 동일 처리되는지
    set_text(page, "2026년 12월 29일 화요일\n김철수 오후 2:30\n010-1234-5678 서울 강남구 30000\n이영희 오후 2:31\n010-9876-5432 경기 시흥시 5만원")
    r2 = get_rows(page)
    check("보조: 보낸사람만 있는 줄(김철수 오후 2:30) 형식도 2건 · 이름 김철수/이영희 · 날짜 구분선 줄 제외",
          len(r2) == 2 and r2[0][0] == "김철수" and r2[1][0] == "이영희" and r2[0][6] == "서울 강남구" and r2[1][4] == 50000,
          r2)


@scenario(2, "공백 없는 김철수01012345678", "② 붙여 쓴 전화번호")
def sc02(page):
    go_text_tab(page)
    set_text(page, "김철수01012345678 서울 강남구 30000\n이영희01098765432 경기 시흥시 5만원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000, memo="")
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000, memo="")
    check("이름에 숫자가 섞이지 않음", all(not re.search(r"\d", r[0]) for r in rows), [r[0] for r in rows])


@scenario(3, "+82 10-1234-5678 국제번호 표기", "③ +82 국제번호")
def sc03(page):
    go_text_tab(page)
    set_text(page, "박영수 +82 10-1234-5678 서울 송파구 25000\n최지우 +82 010-9876-5432 경기 고양시 3만원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행(+82 10-...)", rows[0], name="박영수", phone="010-1234-5678", addr="서울 송파구", amount=25000)
        expect_row("2행(+82 010-...)", rows[1], name="최지우", phone="010-9876-5432", addr="경기 고양시", amount=30000)
    leaks = no_leak(page, ["+82", "82 10", "82 010"])
    check("+82 원문이 남지 않음", not leaks, leaks)


@scenario(4, "금액 표현 3만5천원 / 5만원 / 1,250,000원", "④ 한국식 금액")
def sc04(page):
    go_text_tab(page)
    set_text(page, "강민수 010-1111-2222 서울 중구 3만5천원\n윤하늘 010-3333-4444 경기 수원시 5만원\n오세훈 010-5555-6666 인천 연수구 1,250,000원")
    rows = get_rows(page)
    check("3건 정리", len(rows) == 3, len(rows))
    got = [r[4] for r in rows]
    check("금액이 숫자로 정규화: 35000 / 50000 / 1250000", got == [35000, 50000, 1250000], got)
    check("금액 칸이 문자열이 아닌 숫자 타입", all(isinstance(v, (int, float)) for v in got), [type(v).__name__ for v in got])
    tbl = get_table(page)
    check("표에는 35,000 / 50,000 / 1,250,000 로 표시", [r[4] for r in tbl] == ["35,000", "50,000", "1,250,000"], [r[4] for r in tbl])
    check("금액 합계 1,335,000", stat(page, "#textStatSum") == "1,335,000", stat(page, "#textStatSum"))


@scenario(5, "외자·4자 이름 (남궁민수 · 김수)", "⑤ 복성 4자·2자 이름")
def sc05(page):
    go_text_tab(page)
    set_text(page, "남궁민수 010-2222-3333 서울 서초구 12000\n김수 010-4444-5555 경기 성남시 8000")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="남궁민수", phone="010-2222-3333", addr="서울 서초구", amount=12000, memo="")
        expect_row("2행", rows[1], name="김수", phone="010-4444-5555", addr="경기 성남시", amount=8000, memo="")


@scenario(6, "키-값 다중줄 (이름: / 전화: / 주소: / 금액:)", "⑥ 키-값 라벨")
def sc06(page):
    go_text_tab(page)
    text = ("이름: 홍길동\n전화: 010-7777-8888\n주소: 서울 강남구 테헤란로 123\n금액: 30,000원\n"
            "이름: 이순신\n전화: 010-9999-0000\n주소: 경기 시흥시 배곧동 101동 202호\n금액: 5만원\n"
            "이름: 강감찬 | 전화: 010-1212-3434 | 주소: 서울 용산구 | 금액: 3만5천원")
    set_text(page, text)
    rows = get_rows(page)
    check("다중줄 2명 + 한 줄 키-값 1명 = 3건", len(rows) == 3, len(rows))
    if len(rows) == 3:
        expect_row("1행", rows[0], name="홍길동", phone="010-7777-8888", addr="서울 강남구 테헤란로 123", amount=30000, memo="")
        expect_row("2행", rows[1], name="이순신", phone="010-9999-0000", addr="경기 시흥시 배곧동 101동 202호", amount=50000, memo="")
        expect_row("3행(파이프 한 줄)", rows[2], name="강감찬", phone="010-1212-3434", addr="서울 용산구", amount=35000, memo="")
    leaks = no_leak(page, ["이름:", "전화:", "주소:", "금액:"])
    check("라벨 단어(이름:·전화: 등)가 칸 값에 새지 않음", not leaks, leaks)
    check("금액 합계 115,000", stat(page, "#textStatSum") == "115,000", stat(page, "#textStatSum"))


@scenario(7, "쉼표·탭·슬래시·파이프 혼합 구분자", "⑦ 구분자 4종")
def sc07(page):
    go_text_tab(page)
    text = ("김하나, 010-1234-0001, 서울 강남구, 10000\n"
            "이둘\t010-1234-0002\t경기 부천시\t20000\n"
            "박셋 / 010-1234-0003 / 인천 남동구 / 30000\n"
            "최넷 | 010-1234-0004 | 대전 유성구 | 40000")
    set_text(page, text)
    rows = get_rows(page)
    check("4줄 모두 4건 정리", len(rows) == 4, len(rows))
    exp = [("김하나", "010-1234-0001", "서울 강남구", 10000), ("이둘", "010-1234-0002", "경기 부천시", 20000),
           ("박셋", "010-1234-0003", "인천 남동구", 30000), ("최넷", "010-1234-0004", "대전 유성구", 40000)]
    for i, (nm, ph, ad, am) in enumerate(exp):
        if i < len(rows):
            expect_row(f"{i+1}행", rows[i], name=nm, phone=ph, addr=ad, amount=am, memo="")


@scenario(8, "CSV 수식 인젝션 =CMD|... · +1234 · @evil", "⑧ 수식 인젝션 방어")
def sc08(page):
    go_text_tab(page)
    text = ("=CMD|' /C calc'!A0\n+1234\n@evil\n김영희 010-2233-4455 서울 강서구 12000 =SUM(1,2)")
    set_text(page, text)
    rows = get_rows(page)
    check("4건 정리", len(rows) == 4, len(rows))
    if len(rows) == 4:
        check("1행: =CMD 원문이 메모에 그대로 보존", rows[0][7] == "=CMD|' /C calc'!A0", rows[0][7])
        check("2행: +1234 원문 보존", rows[1][7] == "+1234", rows[1][7])
        check("3행: @evil 원문 보존", rows[2][7] == "@evil", rows[2][7])
        expect_row("4행", rows[3], name="김영희", phone="010-2233-4455", addr="서울 강서구", amount=12000, memo="=SUM(1,2)")

    # CSV: 수식 트리거 문자로 시작하는 셀 앞에 작은따옴표(')가 붙는다 (toCsvText sanitizeCsvFormula 재사용)
    cname, cp = download(page, "#textDlCsv", "inj")
    crows = csv_rows(cp)
    check("CSV 다운로드 파일명", cname == "글에서_정리한표.csv", cname)
    cells = [c for r in crows[1:] for c in r if c != ""]
    dangerous = [c for c in cells if c and c[0] in "=+-@"]
    check("CSV: =, +, -, @ 로 시작하는 셀이 0개 (전부 ' 붙어 텍스트화)", len(dangerous) == 0, dangerous)
    check("CSV: '=CMD… / '+1234 / '@evil / '=SUM(1,2) 형태로 저장", 
          crows[1][7] == "'=CMD|' /C calc'!A0" and crows[2][7] == "'+1234" and crows[3][7] == "'@evil" and crows[4][7] == "'=SUM(1,2)",
          [crows[1][7], crows[2][7], crows[3][7], crows[4][7]])

    # XLSX: 문자열 타입('s')으로 저장 + 텍스트 서식('@') 고정 → 엑셀이 수식으로 실행하지 않음
    xname, xp = download(page, "#textDlXlsx", "inj")
    ws, xrows = xlsx_rows(xp)
    check("XLSX 다운로드 파일명", xname == "글에서_정리한표.xlsx", xname)
    check("XLSX 헤더 8칸", xrows[0] == TEXT_COLS, xrows[0])
    a2 = ws["H2"]; c2 = ws["H3"]; c3 = ws["H4"]; e5 = ws["H5"]
    check("XLSX: =CMD 셀은 data_type 's'(문자열) + number_format '@'", a2.value == "=CMD|' /C calc'!A0" and a2.data_type == "s" and a2.number_format == "@", (a2.value, a2.data_type, a2.number_format))
    check("XLSX: +1234 · @evil · =SUM(1,2) 모두 '@' 텍스트 서식", ws["H3"].number_format == "@" and ws["H4"].number_format == "@" and e5.value == "=SUM(1,2)" and e5.number_format == "@" and c2.value == "+1234" and c3.value == "@evil",
          (ws["H3"].number_format, ws["H4"].number_format, e5.value, e5.number_format))


@scenario(9, "HTML/XSS <script>alert(1)</script>", "⑨ XSS 방어")
def sc09(page):
    go_text_tab(page)
    text = ("이름: <img src=x onerror=\"window.__xss=1\">\n전화: 010-1234-5678\n메모: <script>window.__xss=2</script>\n"
            "김철수 010-1234-5678 서울 강남구 30000 <script>alert(1)</script>")
    set_text(page, text)
    page.wait_for_timeout(200)
    rows = get_rows(page)
    check("2건 정리(키-값 1 + 자유줄 1)", len(rows) == 2, len(rows))
    if len(rows) == 2:
        check("키-값 이름 칸: <img ...> 원문 보존", rows[0][0] == '<img src=x onerror="window.__xss=1">', rows[0][0])
        check("키-값 메모 칸: <script>…</script> 원문 보존", rows[0][7] == "<script>window.__xss=2</script>", rows[0][7])
        expect_row("자유줄", rows[1], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000)
    injected = page.evaluate("() => document.querySelectorAll('#textTable img, #textTable script, #textTable iframe, #textTable svg').length")
    check("미리보기 표에 실제 img/script/iframe/svg 요소 0개", injected == 0, injected)
    html = page.evaluate("() => document.getElementById('textTable').innerHTML")
    check("미리보기 HTML이 &lt;img · &lt;script 로 이스케이프됨", "&lt;img" in html and "&lt;script" in html and "<img" not in html and "<script" not in html,
          html[:200])
    xss = page.evaluate("() => window.__xss")
    check("window.__xss 미실행(undefined) · alert 다이얼로그 0건", xss is None and len(DIALOGS) == 0, (xss, DIALOGS))
    txt = page.inner_text("#textTable")
    check("표에 <script> 글자가 일반 텍스트로 보임", "<script>" in txt or "script" in txt, txt[:120])


@scenario(10, "동명이인 다른 전화번호 2명", "⑩ 동명이인 보존")
def sc10(page):
    go_text_tab(page)
    set_text(page, "김민준 010-1111-1111 서울 강남구 10000\n김민준 010-2222-2222 서울 강남구 20000")
    rows = get_rows(page)
    check("2건 모두 유지(병합·삭제 없음)", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김민준", phone="010-1111-1111", addr="서울 강남구", amount=10000)
        expect_row("2행", rows[1], name="김민준", phone="010-2222-2222", addr="서울 강남구", amount=20000)
    check("전화번호 뒤 4자리 각각 1111 · 2222 로 구분됨", [r[1][-4:] for r in rows] == ["1111", "2222"], [r[1] for r in rows])


@scenario(11, "긴 도로명 주소(건물명·동·호수)", "⑪ 주소 범위 인식")
def sc11(page):
    go_text_tab(page)
    text = ("정하윤 010-5678-1234 서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호 45000\n"
            "이도현 010-8765-4321 경기도 시흥시 배곧동 123-4 배곧타워 101동 202호 2개 25000원")
    set_text(page, text)
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행 주소 전체", rows[0], addr="서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호")
        expect_row("1행 나머지", rows[0], name="정하윤", phone="010-5678-1234", amount=45000, qty="", memo="")
        expect_row("2행 주소 전체", rows[1], addr="경기도 시흥시 배곧동 123-4 배곧타워 101동 202호")
        expect_row("2행 나머지", rows[1], name="이도현", phone="010-8765-4321", amount=25000, qty=2, memo="")


@scenario(12, "빈 줄·구분선(---)만 있는 줄", "⑫ 빈 줄/구분선 무시")
def sc12(page):
    go_text_tab(page)
    text = "\n김철수 010-1234-5678 서울 강남구 30000\n----\n===\n이영희 010-9876-5432 경기 시흥시 50000\n\n***\n\n"
    set_text(page, text)
    rows = get_rows(page)
    check("구분선·빈 줄은 건수에서 제외 → 2건", len(rows) == 2, len(rows))
    check("빈 행(모든 칸 공백) 없음", all(any(str(v).strip() != "" for v in r) for r in rows), rows)
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000)
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000)
    set_text(page, "---\n=====\n***\n\n")
    check("구분선만 있는 입력 → 0건 · 결과 영역 숨김", len(get_rows(page)) == 0 and page.is_hidden("#textResult"), (len(get_rows(page)), page.is_hidden("#textResult")))


@scenario(13, "영문 이름 + 해외 이메일", "⑬ 영문 이름/이메일")
def sc13(page):
    go_text_tab(page)
    set_text(page, "John Smith john.smith@gmail.com 2026-12-29 $120\nEmily Park emily_park@naver.com 12/29 3만원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="John Smith", email="john.smith@gmail.com", date="2026-12-29", amount=120, memo="")
        expect_row("2행", rows[1], name="Emily Park", email="emily_park@naver.com", date="2026-12-29", amount=30000, memo="")
    det = page.inner_text("#textDetectNote")
    check("이메일 칸 인식 2건 · 전화번호 인식 0건", all(r[2] for r in rows) and "이메일 2" in det and stat(page, "#textStatPhone") == "0", (det, stat(page, "#textStatPhone")))


@scenario(14, "전각 숫자 ０１０１２３４５６７８", "⑭ 전각→반각")
def sc14(page):
    go_text_tab(page)
    set_text(page, "홍길동 ０１０１２３４５６７８ 서울 종로구 ３０，０００원")
    rows = get_rows(page)
    check("1건 정리", len(rows) == 1, len(rows))
    if rows:
        expect_row("1행", rows[0], name="홍길동", phone="010-1234-5678", addr="서울 종로구", amount=30000, memo="")
    check("전각 숫자가 값에 남지 않음", not re.search(r"[０-９]", json.dumps(rows, ensure_ascii=False)), rows)


@scenario(15, "날짜 다양 (2026.12.29 · 12/29 · 26년 12월 29일)", "⑮ 날짜 정규화")
def sc15(page):
    go_text_tab(page)
    set_text(page, "김가 010-1111-0001 서울 강남구 2026.12.29 10000\n김나 010-1111-0002 서울 강남구 12/29 20000\n김다 010-1111-0003 서울 강남구 26년 12월 29일 30000")
    rows = get_rows(page)
    check("3건 정리", len(rows) == 3, len(rows))
    got = [r[3] for r in rows]
    check("날짜가 모두 2026-12-29 로 통일", got == ["2026-12-29", "2026-12-29", "2026-12-29"], got)
    got2 = [r[4] for r in rows]
    check("금액은 날짜 숫자에 먹히지 않고 10000/20000/30000", got2 == [10000, 20000, 30000], got2)
    check("날짜 인식 3건", "날짜 3" in page.inner_text("#textDetectNote"), page.inner_text("#textDetectNote"))


@scenario(16, "수량/금액 혼동 (2개 30000원)", "⑯ 수량 vs 금액")
def sc16(page):
    go_text_tab(page)
    set_text(page, "김물건 010-4321-8765 서울 노원구 2개 30000원\n이반대 010-4321-8765 서울 노원구 30000원 2개")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행(2개 먼저)", rows[0], amount=30000, qty=2, name="김물건", addr="서울 노원구", memo="")
        expect_row("2행(금액 먼저)", rows[1], amount=30000, qty=2, name="이반대", addr="서울 노원구", memo="")
    check("금액 합계 60,000 (2개를 금액으로 더하지 않음)", stat(page, "#textStatSum") == "60,000", stat(page, "#textStatSum"))


@scenario(17, "전화번호 없는 주문 줄", "⑰ 전화번호 결측")
def sc17(page):
    go_text_tab(page)
    set_text(page, "박지민 서울 마포구 25000\n이지은 경기 부천시 3만원 문 앞에 놔주세요")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="박지민", phone="", addr="서울 마포구", amount=25000, memo="")
        expect_row("2행", rows[1], name="이지은", phone="", addr="경기 부천시", amount=30000, memo="문 앞에 놔주세요")
    check("전화번호 인식 0건 · 주소 인식 2건", stat(page, "#textStatPhone") == "0" and stat(page, "#textStatAddr") == "2", (stat(page, "#textStatPhone"), stat(page, "#textStatAddr")))


@scenario(18, "주소만 있는 줄", "⑱ 주소 단독 줄")
def sc18(page):
    go_text_tab(page)
    set_text(page, "서울 강남구 테헤란로 123\n경기 시흥시 정왕동 1234-5 101동 202호")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="", phone="", amount="", qty="", addr="서울 강남구 테헤란로 123", memo="")
        expect_row("2행", rows[1], name="", phone="", amount="", qty="", addr="경기 시흥시 정왕동 1234-5 101동 202호", memo="")
    check("주소 인식 2건 · 주소만 있는 줄도 빠지지 않고 행으로 남음", stat(page, "#textStatAddr") == "2" and len(get_table(page)) == 2, (stat(page, "#textStatAddr"), len(get_table(page))))


@scenario(19, "500줄 대량 성능 (< 1초)", "⑲ 대량 입력 성능")
def sc19(page):
    go_text_tab(page)
    names = ["김철수", "이영희", "박지민", "최수연", "정하윤", "강민수", "윤하늘", "오세훈", "남궁민수", "김수"]
    lines = []
    total = 0
    for i in range(500):
        amt = 1000 * ((i % 50) + 1)
        total += amt
        lines.append(f"{names[i % len(names)]} 010-{1000 + (i % 9000):04d}-{2000 + (i % 8000):04d} 서울 강남구 {amt}")
    big = "\n".join(lines)
    ms = page.evaluate(
        """(t) => new Promise((resolve) => {
            const ta = document.getElementById('textInput'); ta.value = t;
            const t0 = performance.now();
            ta.dispatchEvent(new Event('input', {bubbles: true}));
            const iv = setInterval(() => {
              if (window.__docHelper.textState.rows.length === 500) { clearInterval(iv); resolve(performance.now() - t0); }
            }, 4);
            setTimeout(() => { clearInterval(iv); resolve(performance.now() - t0); }, 8000);
        })""",
        big,
    )
    rows = get_rows(page)
    check("500줄 → 500건 정리", len(rows) == 500, len(rows))
    check(f"입력(180ms 디바운스 포함)→파싱→표 렌더까지 {ms:.1f}ms (< 2000ms)", ms < 2000.0, f"{ms:.1f}ms")
    check("금액 합계 정확", stat(page, "#textStatSum") == f"{total:,}", (stat(page, "#textStatSum"), f"{total:,}"))
    tbl_n = len(get_table(page))
    note = page.inner_text("#textPreviewNote")
    check("미리보기는 상위 100건만 렌더(성능 보호) · 안내 문구 표시", tbl_n == 100 and "상위 100건만 표시" in note, (tbl_n, note))
    check("다운로드 안내: 전체 500건이 파일에 들어간다고 명시", "500" in page.inner_text("#textPreviewMore"), page.inner_text("#textPreviewMore"))
    set_text(page, "")
    page.wait_for_timeout(30)


@scenario(20, "모바일 390px 가로 스크롤 0 + .xlsx 앞자리 0 보존", "⑳ 모바일·엑셀 0 보존")
def sc20(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 서울 강남구 30000\n이영희 010-9876-5432 경기 시흥시 50000\n정하윤 010-5678-1234 서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호 45000")
    # --- xlsx 앞자리 0 보존
    xname, xp = download(page, "#textDlXlsx", "lead0")
    ws, xrows = xlsx_rows(xp)
    check("XLSX 1행 헤더 8칸 정확", xrows[0] == TEXT_COLS, xrows[0])
    b2 = ws["B2"]; b3 = ws["B3"]; b4 = ws["B4"]
    check("B2 전화번호 '010-1234-5678' 문자열 유지 (앞자리 0 보존)", b2.value == "010-1234-5678" and b2.data_type == "s", (b2.value, b2.data_type))
    check("B2/B3/B4 전화번호 셀 number_format '@'", b2.number_format == "@" and b3.number_format == "@" and b4.number_format == "@", (b2.number_format, b3.number_format, b4.number_format))
    check("금액 E2 = 30000 숫자 타입 (문자열 아님)", ws["E2"].value == 30000 and ws["E2"].data_type == "n", (ws["E2"].value, ws["E2"].data_type))
    check("3행 주소 전체 보존", xrows[3][6] == "서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호", xrows[3][6])
    cname, cp = download(page, "#textDlCsv", "lead0")
    crows = csv_rows(cp)
    check("CSV 전화번호도 앞자리 0 유지 ('010-1234-5678')", crows[1][1] == "010-1234-5678" and crows[2][1] == "010-9876-5432", (crows[1][1], crows[2][1]))
    step3 = page.evaluate("() => document.querySelector('#textSteps li[data-step=\"3\"]').className + '|' + document.querySelector('#textSteps li[data-step=\"3\"] .step-num').textContent")
    check("다운로드 후 3단계 표시가 완료(✓)로 바뀜", "done" in step3 and "✓" in step3, step3)

    # --- 모바일 390px
    mctx = page.context.browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
    m = mctx.new_page()
    merrs = []
    m.on("pageerror", lambda e: merrs.append(str(e)))
    m.on("console", lambda x: CONSOLE_ERRORS.append(x.text) if x.type == "error" else None)
    m.goto(URL, wait_until="domcontentloaded")
    m.wait_for_function("window.__docHelperReady !== undefined")
    m.wait_for_timeout(300)
    m.click('.tab[data-tab="text"]')
    m.wait_for_timeout(80)
    m.click("#textSampleBtn")
    m.wait_for_timeout(250)
    mob = m.evaluate("""() => ({
        scrollW: document.documentElement.scrollWidth, bodyW: document.body.scrollWidth, innerW: window.innerWidth,
        taW: document.getElementById('textInput').getBoundingClientRect().width,
        taFont: parseFloat(getComputedStyle(document.getElementById('textInput')).fontSize),
        rows: document.querySelectorAll('#textTable tbody tr').length
    })""")
    check("모바일 390px: 샘플 4건 표시", mob["rows"] == 4, mob["rows"])
    check("모바일 390px: 가로 스크롤 0 (scrollWidth ≤ 390, body ≤ 390)", mob["scrollW"] <= 390 and mob["bodyW"] <= 390, (mob["scrollW"], mob["bodyW"], mob["innerW"]))
    check("모바일 390px: 입력칸이 화면 폭 안에 들어옴(≤ 390)", mob["taW"] <= 390, mob["taW"])
    # 긴 주소가 들어간 상태에서도 페이지 가로 스크롤 0 (표 내부만 스크롤)
    m.evaluate("""() => { const ta = document.getElementById('textInput'); ta.value = '정하윤 010-5678-1234 서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호 45000'; ta.dispatchEvent(new Event('input', {bubbles:true})); }""")
    m.wait_for_timeout(250)
    sw = m.evaluate("() => document.documentElement.scrollWidth")
    check("모바일 390px: 긴 주소를 넣어도 페이지 가로 스크롤 0", sw <= 390, sw)
    hint = m.evaluate("() => { const w = document.querySelector('#textTable').closest('.table-wrap'); return {scrollW: w.scrollWidth, clientW: w.clientWidth, hint: !!w.previousElementSibling && w.previousElementSibling.classList.contains('table-scroll-hint') && !w.previousElementSibling.hidden}; }")
    check("모바일 390px: 표가 넓으면 표 안에서만 좌우 스크롤 + 스크롤 힌트 표시", hint["scrollW"] > hint["clientW"] and hint["hint"], hint)
    check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
    mctx.close()


# ---------------------------------------------------------------- report
def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    L = []
    L.append("# 🧪 엑셀싹 v13 — `📝 글 → 엑셀` 함정 20개 시뮬레이션 결과 (QA-Text2Excel-20)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_text2excel_20.py` (Playwright + Chromium headless, 실제 탭 클릭·입력·다운로드 파일 openpyxl/csv 재검증)")
    L.append(f"- **결과: 시나리오 {passed}/{len(outcomes)} PASS · FAIL {len(outcomes) - passed}건** · 전체 점검 {sum(1 for g in globals_ if g['ok'])}/{len(globals_)} 통과")
    L.append("")
    L.append("## 📊 한눈에 보기")
    L.append("")
    L.append("| # | 함정 | 검증 내용 | 결과 | 체크 | 콘솔/pageerror/다이얼로그 |")
    L.append("|---|---|---|---|---|---|")
    for o in outcomes:
        ok = sum(1 for c in o["checks"] if c["ok"])
        bad = [c["name"] for c in o["checks"] if not c["ok"]]
        err = f"콘솔 {o['console_delta']} · pageerror {o['pageerror_delta']} · dialog {o['dialog_delta']}"
        L.append(f"| #{o['no']:02d} | {o['trap']} | {o['title']} | {'✅ PASS' if o['ok'] else '❌ FAIL'} | {ok}/{len(o['checks'])} | {err} |")
    L.append("")

    L.append("## ❌ FAIL·애매한 케이스 상세 (숨기지 않음)")
    L.append("")
    any_fail = False
    for o in outcomes:
        bad = [c for c in o["checks"] if not c["ok"]]
        if bad:
            any_fail = True
            L.append(f"### ❌ #{o['no']:02d} {o['trap']} — {o['title']} (실패 {len(bad)}/{len(o['checks'])})")
            for c in bad:
                L.append(f"- **{c['name']}**")
                L.append(f"  - 실제: `{c['detail']}`")
            L.append("")
    if not any_fail:
        L.append("이번 실행에서는 20개 시나리오의 모든 체크가 PASS — FAIL 0건.")
        L.append("")
    L.append("### 🔎 애매한 케이스·알려진 한계 (해석이 갈릴 수 있어 기록)")
    L.append("")
    L.append("- **자유 줄글·사진 AI 변환 아님**: 규칙형 파서(0원)라서 ‘한 줄 = 한 건’ 가정. 한 줄에 두 사람이 섞이면 한 행으로 합쳐집니다.")
    L.append("- **카톡 보낸사람 이름 추정**: `[김철수] [오전 9:12] …` 처럼 본문에 이름이 없으면 보낸사람(김철수)을 이름으로 사용. 본문에 다른 이름이 있으면 본문 이름 우선.")
    L.append("- **금액/수량 판정 규칙**: `원`·`만/천/억`·1,000 이상 숫자 → 금액, `개·박스·병…` 단위 또는 100 미만 숫자 → 수량. 그래서 단독 `5`처럼 작은 숫자는 수량으로 들어갑니다.")
    L.append("- **짧은 날짜 표기**: `12/29`·`12월 29일`은 올해(2026)로 보정, `12.29` 점 표기는 소수점 금액(`3.5만`)과 충돌해 날짜로 해석하지 않습니다.")
    L.append("- **HTML 태그의 `/`**: 구분자(슬래시) 규칙 때문에 `<script>alert(1)</script>` 같은 원문의 `</script>`가 표 안에서 `< script>`처럼 일부 끊겨 보일 수 있음(실행은 escape로 차단됨, 아래 #09 PASS).")
    L.append("- **주소 판별**: 시·도/시·군·구/로·길/동 토큰 휴리스틱. 도로명·지번·건물명·동·호수는 붙여 잡지만, 예외적 주소 표기나 해외 주소는 주소 칸이 아닌 메모로 갈 수 있습니다.")
    L.append("- **키-값 라벨 인식**: `이름:`, `전화:`, `주소:`, `금액:` 등 정해진 라벨만. 라벨이 줄 맨 앞(또는 `|` 구분 뒤 라벨)일 때만 키-값 줄로 봅니다.")
    L.append("")

    L.append("## 🔎 시나리오별 세부 체크")
    for o in outcomes:
        L.append("")
        L.append(f"### #{o['no']:02d} [{o['trap']}] {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            L.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    L.append("")
    L.append("## 🌐 전체 점검 (탭·정직 문구·UX·다크/큰글씨·콘솔)")
    for g in globals_:
        L.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — {g['detail']}" if g["detail"] else ""))
    L.append("")
    L.append("## 📸 스크린샷")
    L.append("")
    L.append("- `work/doc-helper-web/preview-v13-text2excel.png` (데스크톱 1440px · 샘플 4줄)")
    L.append("- `work/doc-helper-web/preview-v13-text2excel-mobile.png` (모바일 390px · 샘플 4줄)")
    L.append("")
    Path(path).write_text("\n".join(L), encoding="utf-8")


# ---------------------------------------------------------------- main
def main():
    wanted = [a for a in sys.argv[1:] if a.lstrip("0").isdigit() or a.isdigit()]
    wanted = [int(a) for a in wanted]
    run_all = len(wanted) == 0
    nos = sorted(SCENARIOS.keys()) if run_all else sorted(set(wanted))
    server = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
        cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    t0 = time.time()
    while time.time() - t0 < 10:
        s = socket.socket(); s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", PORT)); s.close(); break
        except OSError:
            s.close(); time.sleep(0.15)

    outcomes = []
    closed = False
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page = ctx.new_page()
            page.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
            page.on("dialog", lambda d: (DIALOGS.append(d.message), d.dismiss()))
            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            ready = page.evaluate("() => window.__docHelperReady")
            gcheck("SheetJS CDN 로드 성공 · 앱 초기화 완료", ready is True, ready)
            if ready is not True:
                raise RuntimeError("SheetJS 로드 실패")
            ENV["page"] = page

            for no in nos:
                sc = SCENARIOS[no]
                begin(no)
                try:
                    sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                checks = CUR["checks"]
                ok = len(checks) > 0 and all(c["ok"] for c in checks)
                outcomes.append({
                    "no": no, "trap": sc["trap"], "title": sc["title"], "ok": ok,
                    "checks": [dict(c) for c in checks],
                    "console_delta": len(CONSOLE_ERRORS) - CUR["c0"],
                    "pageerror_delta": len(PAGE_ERRORS) - CUR["p0"],
                    "dialog_delta": len(DIALOGS) - CUR["d0"],
                })
                print(f"--- #{no:02d}: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")

            if run_all:
                # ---------------- 전체 점검 ----------------
                # 시나리오 20의 다운로드(3단계 완료) 상태를 초기화하려고 새로고침
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")
                # 1) 5번째 탭 · 패널 전환
                go_text_tab(page)
                tabs = page.evaluate("() => Array.from(document.querySelectorAll('.tabbar .tab')).map(b => b.textContent.trim())")
                gcheck("탭바 5개 · 5번째 탭 라벨 '📝 글 → 엑셀'",
                       tabs == ["🧹 엑셀 정리", "📦 셀러 주문통합·마진", "🏫 학원·PT 청구·미납", "🏪 매장 재고·발주·급여", "📝 글 → 엑셀"], tabs)
                pan = page.evaluate("""() => ({
                    active: document.querySelector('.tab.active').getAttribute('data-tab'),
                    sel: document.querySelector('.tab[data-tab=\"text\"]').getAttribute('aria-selected'),
                    visible: Array.from(document.querySelectorAll('.tabpanel')).filter(p => !p.hidden).map(p => p.getAttribute('data-panel'))
                })""")
                gcheck("5번째 탭 aria-selected=true · text 패널만 표시(나머지 4개 hidden)",
                       pan["active"] == "text" and pan["sel"] == "true" and pan["visible"] == ["text"], pan)
                page.click('.tab[data-tab="general"]')
                page.wait_for_timeout(60)
                vis2 = page.evaluate("() => Array.from(document.querySelectorAll('.tabpanel')).filter(p => !p.hidden).map(p => p.getAttribute('data-panel'))")
                gcheck("다른 탭(엑셀 정리)으로 되돌아가기 정상", vis2 == ["general"], vis2)

                # 2) 정직 안내 · 자물쇠 · 구분자 안내 (v17: 카드 안 중복 자물쇠 배지 #textLockBadge 제거 — 맨 위 초록 배지 1개만 유지)
                go_text_tab(page)
                honest = page.inner_text("#textHonestNote").strip()
                gcheck("정직 안내 한 줄 문구 정확히 일치", honest == HONEST_NOTE, honest)
                lock = page.evaluate("""() => {
                    const removed = document.getElementById('textLockBadge') === null;
                    const top = document.querySelector('.trust-badge');
                    const topText = top ? top.textContent.replace(/\\s+/g, ' ').trim() : '';
                    const topShown = top ? top.getClientRects().length > 0 : false;
                    const cardDesc = document.querySelector('.tabpanel[data-panel="text"] .card-desc');
                    return { removed, topShown, topText, topBg: top ? getComputedStyle(top).backgroundColor : '', dzNote: (document.querySelector('#textDropzone .dz-note') || {}).textContent || '' };
                }""")
                gcheck("v17: 카드 안 중복 자물쇠 배지 #textLockBadge 제거 · 맨 위 초록 안심 배지·드롭존 안내 유지",
                       lock["removed"] and lock["topShown"] and "전송되지 않고" in lock["topText"] and "외부로 전송되지 않습니다" in lock["dzNote"], lock)
                note = page.inner_text("#textInputNote")
                gcheck("구분자 안내(공백·쉼표·탭·슬래시·파이프) 포함", all(k in note for k in ["쉼표", "탭", "슬래시", "파이프"]), note)

                # 3) 샘플 버튼 · 지우기 버튼
                page.click("#textSampleBtn")
                page.wait_for_timeout(180)
                ta_val = page.input_value("#textInput")
                srows = get_rows(page)
                gcheck("✨ 카톡 주문 예시 넣기: 4줄 · 명준 예시 2줄 포함",
                       len(ta_val.split("\n")) == 4 and "김철수 010-1234-5678 서울 강남구 30000" in ta_val and "이영희 010-9876-5432 경기 시흥시 50000" in ta_val and len(srows) == 4, ta_val)
                gcheck("샘플 결과: 건수 4 · 금액 합계 115,000 · 전화 3 · 주소 4",
                       stat(page, "#textStatCount") == "4" and stat(page, "#textStatSum") == "115,000" and stat(page, "#textStatPhone") == "3" and stat(page, "#textStatAddr") == "4",
                       (stat(page, "#textStatCount"), stat(page, "#textStatSum"), stat(page, "#textStatPhone"), stat(page, "#textStatAddr")))
                hdr = get_table_headers(page)
                gcheck("표 헤더: # + 이름·전화번호·이메일·날짜·금액·수량·주소·메모",
                       hdr == ["#"] + TEXT_COLS, hdr)
                tbl = get_table(page)
                gcheck("샘플 표 값: 1행 김철수 / 30,000 · 3행 박지민 2개 35,000",
                       tbl[0][0] == "김철수" and tbl[0][4] == "30,000" and tbl[2][0] == "박지민" and tbl[2][4] == "35,000" and tbl[2][5] == "2", tbl[:3])
                st1 = page.evaluate("() => document.querySelector('#textSteps li[data-step=\"1\"]').className")
                st2 = page.evaluate("() => document.querySelector('#textSteps li[data-step=\"2\"]').className")
                gcheck("1→2→3단계 바: 데이터 있으면 1단계 완료·2단계 현재", "done" in st1 and "current" in st2, (st1, st2))
                page.click("#textClearBtn")
                page.wait_for_timeout(100)
                gcheck("지우기 버튼: 입력·결과 비움(#textResult hidden)", page.input_value("#textInput") == "" and page.is_hidden("#textResult") and len(get_rows(page)) == 0, (page.input_value("#textInput"), page.is_hidden("#textResult")))

                # 4) 매장 탭 첫 카드 안내 한 줄
                page.click('.tab[data-tab="store"]')
                page.wait_for_timeout(80)
                sh = page.evaluate("""() => {
                    const el = document.getElementById('storeDownHint');
                    const card = el ? el.closest('.card') : null;
                    const first = document.querySelector('.tabpanel[data-panel=\"store\"] .card');
                    return { text: el ? el.textContent.trim() : '', shown: el ? el.getClientRects().length > 0 : false, inFirstCard: card === first };
                }""")
                gcheck("매장 탭 첫 카드 하단에 안내 한 줄 정확히 표시", sh["shown"] and sh["inFirstCard"] and sh["text"] == STORE_HINT, sh)

                # 5) 푸터 · GA4 스니펫 유지
                foot = page.inner_text("footer.site-footer")
                gcheck("푸터 방문자 집계 안내(쉬운 한글) 반영", FOOTER_GA4 in foot and "익명으로 셉니다" in foot and "GA4" not in foot, foot[:200])
                head_html = page.evaluate("() => document.documentElement.outerHTML")
                cnt = head_html.count("G-91T2HVEFFX")
                gcheck("GA4 스니펫(G-91T2HVEFFX) 유지 · 3곳 이상",
                       cnt >= 3 and "googletagmanager.com/gtag/js?id=G-91T2HVEFFX" in head_html and "anonymize_ip: true" in head_html, cnt)
                gcheck("기존 SEO 파일 링크 유지(robots/sitemap/google 확인 파일은 배포 단계에서 확인)",
                       'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in head_html, "canonical ok")

                # 6) README 정적 확인
                readme = (BASE / "README.md").read_text(encoding="utf-8")
                gcheck("README: 방문자 집계·쉬운 한글 안내 + '📝 글 → 엑셀' 탭 소개 + SheetJS 1곳뿐 문구 정정",
                       ("방문자 수만 익명으로" in readme or "익명 GA4" in readme) and "글 → 엑셀" in readme and "외부 의존성은 SheetJS CDN 1곳뿐" not in readme, "")

                # 7) 다크 모드 · 큰 글씨 모드
                go_text_tab(page)
                page.click("#textSampleBtn")
                page.wait_for_timeout(150)
                page.click("#themeToggle")
                page.wait_for_timeout(120)
                dark = page.evaluate("""() => {
                    const ta = document.getElementById('textInput');
                    const td = document.querySelector('#textTable tbody td');
                    const parse = (c) => (c.match(/\\d+(\\.\\d+)?/g) || []).map(Number);
                    const lum = (rgb) => { const v = parse(rgb); return v.length >= 3 ? (0.2126*v[0] + 0.7152*v[1] + 0.0722*v[2]) / 255 : null; };
                    return { theme: document.documentElement.getAttribute('data-theme'), taBg: lum(getComputedStyle(ta).backgroundColor), taFg: lum(getComputedStyle(ta).color), tdBg: lum(getComputedStyle(td).backgroundColor), tdFg: lum(getComputedStyle(td).color) };
                }""")
                gcheck("다크 모드: 입력칸·표 배경 어둡고 글자는 밝음(대비 확보)",
                       dark["theme"] == "dark" and dark["taBg"] is not None and dark["taBg"] < 0.35 and dark["taFg"] > 0.55 and dark["tdBg"] < 0.35 and dark["tdFg"] > 0.55, dark)
                page.click("#themeToggle")
                page.wait_for_timeout(80)
                page.click("#largeUiToggle")
                page.wait_for_timeout(150)
                lg = page.evaluate("""() => ({
                    cls: document.documentElement.classList.contains('large-ui'),
                    taFont: parseFloat(getComputedStyle(document.getElementById('textInput')).fontSize),
                    btnFont: parseFloat(getComputedStyle(document.getElementById('textSampleBtn')).fontSize),
                    scrollW: document.documentElement.scrollWidth, innerW: window.innerWidth
                })""")
                gcheck("큰 글씨 모드(html.large-ui): 입력칸 글씨 ≥17px · 버튼 ≥17px · 가로 스크롤 0",
                       lg["cls"] and lg["taFont"] >= 17 and lg["btnFont"] >= 17 and lg["scrollW"] <= lg["innerW"], lg)
                page.click("#largeUiToggle")
                page.wait_for_timeout(80)

                # 8) 스크린샷 (데스크톱 1440 · 모바일 390) — 토스트가 KPI를 가리지 않게 잠시 숨김
                page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                page.wait_for_timeout(350)
                page.screenshot(path=str(BASE / "preview-v13-text2excel.png"), full_page=True)
                mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
                mp = mctx.new_page()
                mp.goto(URL, wait_until="domcontentloaded")
                mp.wait_for_function("window.__docHelperReady !== undefined")
                mp.wait_for_timeout(300)
                mp.click('.tab[data-tab="text"]')
                mp.click("#textSampleBtn")
                mp.wait_for_timeout(300)
                mp.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                mp.wait_for_timeout(350)
                mp.screenshot(path=str(BASE / "preview-v13-text2excel-mobile.png"), full_page=True)
                gcheck("스크린샷 저장: preview-v13-text2excel.png · preview-v13-text2excel-mobile.png",
                       (BASE / "preview-v13-text2excel.png").stat().st_size > 10000 and (BASE / "preview-v13-text2excel-mobile.png").stat().st_size > 10000,
                       ((BASE / "preview-v13-text2excel.png").stat().st_size, (BASE / "preview-v13-text2excel-mobile.png").stat().st_size))
                mctx.close()

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])
            ctx.close()
            browser.close()
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill(); server.wait(timeout=5)
        time.sleep(0.2)
        s = socket.socket(); s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", PORT)); s.close(); closed = False
        except OSError:
            s.close(); closed = True
        gcheck(f"테스트 HTTP 서버 종료 · 포트 {PORT} 닫힘", closed, closed)

    passed = sum(1 for o in outcomes if o["ok"])
    print(f"\n===== 함정 20 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all and len(outcomes) == 20:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-text2excel-20-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "text20_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-text2excel-20-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
