#!/usr/bin/env python3
"""엑셀싹 v14 — 📝 글 → 엑셀 통합패치(P1~P7 + 4자 복성 + 6자리 날짜) + .txt 파일 올리기 검증 (text2excel-v14)

Playwright + Chromium headless 로 실제 탭을 조작하며 검증한다.
- 클로드 v13 심사 새 함정 9개 (#1~#9)
- 제미나이 v13 패치 부작용 케이스 (15,000,000원 · 1.5kg · -서울 강남구 · +포장 · 12.5)
- 4자 복성 주소 뒤 인명 (남궁민수 · 황보지민 · 제갈영수)
- .txt 파일 업로드 (UTF-8 / BOM / EUC-KR / 카톡 대화 내용 내보내기 샘플 / 드래그&드롭 / 5MB 초과·빈 파일·확장자 거부)
- 네트워크 감시: 업로드·파싱·다운로드 동안 허용 목록(GA4 · SheetJS CDN) 밖 외부 전송 0건
- 결과: work/doc-helper-web/qa-text2excel-v14-report.md · 스크린샷 preview-v14-text2excel*.png
실행: python3 test_text2excel_v14.py           (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_text2excel_v14.py 1 3 14    (지정 시나리오만)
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
PORT = 8798
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_text14_"))

TEXT_COLS = ["이름", "전화번호", "이메일", "날짜", "금액", "수량", "주소", "메모"]
IDX = {"이름": 0, "전화번호": 1, "이메일": 2, "날짜": 3, "금액": 4, "수량": 5, "주소": 6, "메모": 7}
HINT_GENERIC = "↔ 표를 옆으로 밀면 나머지 칸이 보여요."
ALLOWED_EXTERNAL = ("googletagmanager.com", "google-analytics.com", "analytics.google.com",
                    "cdn.sheetjs.com", "cdnjs.cloudflare.com", "unpkg.com")

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []
REQUESTS = []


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
    if len(d) > 1500:
        d = d[:1500] + "…"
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


def stat(page, sel):
    return page.inner_text(sel).strip()


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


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


def upload_txt(page, path, wait_ms=280):
    page.set_input_files("#textFileInput", str(path))
    page.wait_for_timeout(wait_ms)


def no_leak(page, needles):
    rows = get_rows(page)
    joined = json.dumps(rows, ensure_ascii=False)
    return [n for n in needles if n in joined]


# ================================================================
# 클로드 v13 새 함정 9개 + 패치 검증
# ================================================================
@scenario(1, "주소 뒤 3자 이름 끊기 (클로드 #1 · P1)", "주소→이름 흡수")
def sc01(page):
    go_text_tab(page)
    set_text(page, "010-5555-1234 부산 해운대구 우동 123-4 박지민 35000원")
    rows = get_rows(page)
    check("1건 정리", len(rows) == 1, len(rows))
    if rows:
        expect_row("1행", rows[0], name="박지민", phone="010-5555-1234", addr="부산 해운대구 우동 123-4", amount=35000, memo="")
    check("주소 칸에 이름(박지민)이 섞이지 않음", rows and "박지민" not in rows[0][6], rows[0][6] if rows else None)


@scenario(2, "계좌번호는 금액으로 안 잡힘 (클로드 #2 · P2)", "계좌번호→금액")
def sc02(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 국민 123456-01-234567 30000원\n이영희 010-9876-5432 우리 110-123-456789 50000원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", amount=30000)
        check("1행 메모에 계좌번호·은행 보존", "123456-01-234567" in rows[0][7] and "국민" in rows[0][7], rows[0][7])
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", amount=50000)
        check("2행 메모에 계좌번호 보존", "110-123-456789" in rows[1][7], rows[1][7])
    check("금액 합계 80,000 (계좌번호 숫자를 더하지 않음)", stat(page, "#textStatSum") == "80,000", stat(page, "#textStatSum"))


@scenario(3, "분수 1/2박스는 날짜가 아님 (클로드 #3 · P2+P3)", "분수→날짜")
def sc03(page):
    go_text_tab(page)
    set_text(page, "김영수 010-1111-2222 사과 1/2박스 15000원\n이영희 010-9876-5432 배 2/3박스 22000원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김영수", date="", amount=15000, qty="", memo="사과 1/2박스")
        expect_row("2행", rows[1], name="이영희", date="", amount=22000, qty="", memo="배 2/3박스")
    check("'1/2' · '2/3' 이 날짜 칸에 전혀 들어가지 않음", all(r[3] == "" for r in rows), [r[3] for r in rows])


@scenario(4, "+포장 뒤 주소·금액 유지 (클로드 #4 · P4)", "+ 뒤 삼킴")
def sc04(page):
    go_text_tab(page)
    set_text(page, "박지민 010-5555-1234 +포장 부산 해운대구 35000원\n최수연 010-2222-3333 +빠른배송 경기 시흥시 42000원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="박지민", phone="010-5555-1234", addr="부산 해운대구", amount=35000, memo="+포장")
        expect_row("2행", rows[1], name="최수연", phone="010-2222-3333", addr="경기 시흥시", amount=42000, memo="+빠른배송")


@scenario(5, "소수 중량 1.5근은 수량이 아님 (클로드 #5 · P2)", "소수→수량")
def sc05(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 삼겹살 1.5근 27000원\n이영희 010-9876-5432 목살 2.5근 40000원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="김철수", qty="", amount=27000, memo="삼겹살 1.5근")
        expect_row("2행", rows[1], name="이영희", qty="", amount=40000, memo="목살 2.5근")
    check("수량 칸이 비어 있음(반올림 수량 2·3 안 생김)", all(r[5] == "" for r in rows), [r[5] for r in rows])


@scenario(6, "시각 14:30은 수량이 아님 (클로드 #6 · P2)", "시각→수량")
def sc06(page):
    go_text_tab(page)
    set_text(page, "이영희 010-9876-5432 14:30 픽업 30000원\n박지민 010-5555-1234 09:05 배달 25000원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행", rows[0], name="이영희", qty="", amount=30000, memo="14:30 픽업")
        expect_row("2행", rows[1], name="박지민", qty="", amount=25000, memo="09:05 배달")
    check("수량 칸이 비어 있음(14·9 안 생김)", all(r[5] == "" for r in rows), [r[5] for r in rows])


@scenario(7, "키-값 금액 줄의 원문 메모 보존 (클로드 #7 · P5)", "배송비 메모 삭제")
def sc07(page):
    go_text_tab(page)
    set_text(page, "이름: 김철수\n금액: 30000원 배송비 3000원")
    rows = get_rows(page)
    check("1건 정리", len(rows) == 1, len(rows))
    if rows:
        expect_row("1행", rows[0], name="김철수", amount=30000, memo="금액원문: 30000원 배송비 3000원")
    # 일반 키-값 금액 줄은 메모가 붙지 않아야 한다
    set_text(page, "이름: 이순신\n전화: 010-9999-0000\n주소: 서울 용산구\n금액: 30,000원")
    rows2 = get_rows(page)
    check("일반 키-값 금액 줄(금액: 30,000원)은 메모 없음", len(rows2) == 1 and rows2[0][7] == "" and rows2[0][4] == 30000, rows2)
    set_text(page, "이름: 강감찬\n금액: 5만원")
    rows3 = get_rows(page)
    check("한글 금액(금액: 5만원)도 메모 없이 50000", len(rows3) == 1 and rows3[0][7] == "" and rows3[0][4] == 50000, rows3)


@scenario(8, "6자리 압축 날짜 261229 (클로드 #8)", "6자리 날짜→금액")
def sc08(page):
    go_text_tab(page)
    set_text(page, "최수연 010-3333-4444 261229 30000원\n박영수 010-1111-2222 261229원")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, len(rows))
    if len(rows) == 2:
        expect_row("1행(261229 + 30000원)", rows[0], name="최수연", date="2026-12-29", amount=30000, memo="")
        expect_row("2행(261229원 → 금액)", rows[1], name="박영수", date="", amount=261229)


@scenario(9, "4자 복성 주소 뒤 인명 (남궁·황보·제갈 · P1 확장)", "4자 복성")
def sc09(page):
    go_text_tab(page)
    set_text(page,
             "010-5555-1234 부산 해운대구 우동 123-4 남궁민수 35000원\n"
             "010-6666-1234 경기 시흥시 배곧동 123-4 황보지민 42000원\n"
             "010-7777-1234 서울 강남구 역삼동 5 제갈영수 30000원")
    rows = get_rows(page)
    check("3건 정리", len(rows) == 3, len(rows))
    if len(rows) == 3:
        expect_row("1행(남궁민수)", rows[0], name="남궁민수", phone="010-5555-1234", addr="부산 해운대구 우동 123-4", amount=35000, memo="")
        expect_row("2행(황보지민)", rows[1], name="황보지민", phone="010-6666-1234", addr="경기 시흥시 배곧동 123-4", amount=42000, memo="")
        expect_row("3행(제갈영수)", rows[2], name="제갈영수", phone="010-7777-1234", addr="서울 강남구 역삼동 5", amount=30000, memo="")
    # 정상 주소(지역명·건물명)는 P1 때문에 끊기면 안 된다
    set_text(page, "정하윤 010-5678-1234 서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호 45000\n"
                   "이도현 010-8765-4321 경기도 시흥시 배곧동 123-4 배곧타워 101동 202호 2개 25000원")
    r2 = get_rows(page)
    check("정상 주소 2건 유지", len(r2) == 2, len(r2))
    if len(r2) == 2:
        expect_row("정상 1행 주소", r2[0], addr="서울시 강남구 테헤란로 152 강남파이낸스센터 101동 1203호", name="정하윤", memo="")
        expect_row("정상 2행 주소", r2[1], addr="경기도 시흥시 배곧동 123-4 배곧타워 101동 202호", name="이도현", memo="", qty=2)


@scenario(10, "제미나이 패치 부작용 케이스 6종", "부작용 교정")
def sc10(page):
    go_text_tab(page)
    set_text(page,
             "김철수 15,000,000원\n"
             "김철수 010-1234-5678 1.5kg 사과 30000원\n"
             "김철수 -서울 강남구 30000원\n"
             "김철수 010-1234-5678 12.29 3.5만 서울 강남구\n"
             "김철수 12.5 30000원\n"
             "김철수 010-1234-5678 2.5% 할인 30000원")
    rows = get_rows(page)
    check("6건 정리", len(rows) == 6, len(rows))
    if len(rows) == 6:
        expect_row("1행 15,000,000원", rows[0], name="김철수", phone="", amount=15000000, memo="")
        expect_row("2행 1.5kg", rows[1], name="김철수", date="", amount=30000, qty="", memo="1.5kg 사과")
        expect_row("3행 -서울 강남구", rows[2], name="김철수", amount=30000, addr="강남구", memo="-서울")
        expect_row("4행 12.29 3.5만", rows[3], name="김철수", date="2026-12-29", amount=35000, qty="", addr="서울 강남구", memo="")
        expect_row("5행 12.5", rows[4], name="김철수", date="", amount=30000, qty="", memo="12.5")
        expect_row("6행 2.5%", rows[5], name="김철수", date="", amount=30000, qty="", memo="2.5% 할인")
    check("금액 합계 15,155,000원 (15,000,000 + 30,000×4 + 35,000)", stat(page, "#textStatSum") == "15,155,000", stat(page, "#textStatSum"))


@scenario(11, "대표번호 1588 · 1544 · 1600 · 1800 (P6)", "대표번호")
def sc11(page):
    go_text_tab(page)
    set_text(page,
             "에이스택배 고객센터 1588-1234\n"
             "김철수 1544-5678 주문\n"
             "이영희 1600-1234\n"
             "박민수 1800-8899\n"
             "최지우 1899-1234")
    rows = get_rows(page)
    check("5건 정리", len(rows) == 5, len(rows))
    if len(rows) == 5:
        expect_row("1행 1588", rows[0], phone="1588-1234", amount="")
        expect_row("2행 1544", rows[1], name="김철수", phone="1544-5678", amount="", memo="주문")
        expect_row("3행 1600", rows[2], name="이영희", phone="1600-1234", amount="")
        expect_row("4행 1800", rows[3], name="박민수", phone="1800-8899", amount="")
        expect_row("5행 1899", rows[4], name="최지우", phone="1899-1234", amount="")
    check("전화번호 인식 5건 · 금액 합계 0", stat(page, "#textStatPhone") == "5" and stat(page, "#textStatSum") == "0", (stat(page, "#textStatPhone"), stat(page, "#textStatSum")))
    # 하이픈 없는 1588 1234 / 일반 8자리 숫자 금액은 전화로 먹지 않는다
    set_text(page, "김철수 15,000,000원\n박영수 010-1111-2222 1500만원")
    r2 = get_rows(page)
    check("15,000,000원 · 1500만원은 금액(전화번호 아님)", len(r2) == 2 and r2[0][4] == 15000000 and r2[0][1] == "" and r2[1][4] == 15000000, r2)


@scenario(12, "카톡 잡음 스킵 — [사진]·사진 N장·[동영상]·입장 알림 (P7)", "카톡 잡음")
def sc12(page):
    go_text_tab(page)
    set_text(page,
             "[김철수] [오전 9:12] [사진]\n"
             "[김철수] [오전 9:12] 사진 3장\n"
             "[김철수] [오전 9:12] [동영상]\n"
             "[김철수] [오전 9:12] [이모티콘]\n"
             "[김철수] [오전 9:12] ㅋㅋㅋ\n"
             "[김철수] [오전 9:12] 김철수님이 들어왔습니다.\n"
             "[김철수] [오전 9:12] 이영희님이 나갔습니다.\n"
             "[김철수] [오전 9:12] 삭제된 메시지입니다.\n"
             "[이영희] [오전 9:13] 010-2222-3333 서울 강남구 3만원")
    rows = get_rows(page)
    check("잡음 8줄은 건수에서 제외 → 1건", len(rows) == 1, (len(rows), rows))
    if rows:
        expect_row("정상 1행", rows[0], name="이영희", phone="010-2222-3333", addr="서울 강남구", amount=30000, memo="")
    set_text(page, "[김철수] [오전 9:12] [사진]\n[김철수] [오전 9:12] 사진 3장")
    check("[사진]·사진 3장만 있으면 0건 · 결과 영역 숨김", len(get_rows(page)) == 0 and page.is_hidden("#textResult"), (len(get_rows(page)), page.is_hidden("#textResult")))
    set_text(page, "[김철수] [오전 9:12] 사진 3장")
    check("사진 3장 단독 → 0건 (이름 '사진'·수량 3 안 생김)", len(get_rows(page)) == 0, get_rows(page))


@scenario(13, "제어문자 \\u0000 제거 + 수식 꼬리만 보존 (P4)", "\\u0000 · 수식 인젝션")
def sc13(page):
    go_text_tab(page)
    set_text(page, "김철수\u0000010-1234-5678 서울 강남구 30000원")
    rows = get_rows(page)
    check("\\u0000 이 섞여도 1건 정리", len(rows) == 1, rows)
    if rows:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000, memo="")
    check("값에 \\u0000 잔류 없음", "\u0000" not in json.dumps(rows, ensure_ascii=False), rows)

    set_text(page, "김철수 -CMD|' /C calc'!A0")
    rows2 = get_rows(page)
    check("붙여 쓴 -CMD|… 수식 꼬리는 메모 원문 보존", len(rows2) == 1 and rows2[0][7] == "-CMD|' /C calc'!A0" and rows2[0][0] == "김철수", rows2)

    set_text(page, "김철수 010-1234-5678 서울 강남구 30000 =SUM(1,2)\n@evil\n+1234")
    rows3 = get_rows(page)
    check("=SUM(1,2) · @evil · +1234 메모 보존(3건)", len(rows3) == 3 and rows3[0][7] == "=SUM(1,2)" and rows3[1][7] == "@evil" and rows3[2][7] == "+1234", rows3)
    check("기존 수식 방어 회귀 없음(이름·금액 정상)", rows3 and rows3[0][0] == "김철수" and rows3[0][4] == 30000 and rows3[0][6] == "서울 강남구", rows3[0] if rows3 else None)

    # CSV · XLSX 저장 시 수식 셀 텍스트화
    set_text(page, "김철수 -CMD|' /C calc'!A0")
    cname, cp = download(page, "#textDlCsv", "v14inj")
    crows = csv_rows(cp)
    check("CSV: -CMD 셀에 ' 접두사", crows[1][7] == "'-CMD|' /C calc'!A0", crows[1][7])
    xname, xp = download(page, "#textDlXlsx", "v14inj")
    ws, xrows = xlsx_rows(xp)
    h2 = ws["H2"]
    check("XLSX: -CMD 셀 문자열('s') + 텍스트 서식('@')", h2.value == "-CMD|' /C calc'!A0" and h2.data_type == "s" and h2.number_format == "@", (h2.value, h2.data_type, h2.number_format))


@scenario(14, ".txt 파일 올리기 — UTF-8 (BOM 포함)", ".txt 업로드 UTF-8")
def sc14(page):
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(60)
    text = ("김철수 010-1234-5678 서울 강남구 30000\n"
            "이영희 010-9876-5432 경기 시흥시 50000\n"
            "박지민 010-5555-1234 부산 해운대구 3만5천원 2개")
    f1 = TMP / "orders_utf8.txt"
    f1.write_bytes(text.encode("utf-8"))
    upload_txt(page, f1)
    rows = get_rows(page)
    check("UTF-8 .txt: textarea 에 파일 내용이 그대로 들어감", page.input_value("#textInput") == text, page.input_value("#textInput")[:60])
    check("UTF-8 .txt: 3건 정리", len(rows) == 3, len(rows))
    if len(rows) == 3:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000)
        expect_row("3행", rows[2], name="박지민", phone="010-5555-1234", addr="부산 해운대구", amount=35000, qty=2)
    note = page.inner_text("#textFileNote")
    check("파일 안내 줄: 파일명 · UTF-8 · 3줄 → 3건", ("orders_utf8.txt" in note and "UTF-8" in note and "3줄" in note and "3건" in note) and not page.is_hidden("#textFileNote"), note)
    check("토스트: 파일을 불러왔어요 안내", "orders_utf8.txt" in toast_text(page) and "불러왔어요" in toast_text(page), toast_text(page))
    check("금액 합계 115,000", stat(page, "#textStatSum") == "115,000", stat(page, "#textStatSum"))

    # BOM 있는 UTF-8
    f2 = TMP / "bom_utf8.txt"
    f2.write_bytes(b"\xef\xbb\xbf" + "홍길동 010-1111-2222 서울 종로구 40000".encode("utf-8"))
    upload_txt(page, f2)
    r2 = get_rows(page)
    val = page.input_value("#textInput")
    check("UTF-8 BOM: BOM(\\uFEFF) 제거 후 파싱 · 1건 · 이름 홍길동", len(r2) == 1 and r2[0][0] == "홍길동" and not val.startswith("\ufeff") and "\ufeff" not in val, (len(r2), val[:20]))
    check("BOM 파일 안내: UTF-8", "UTF-8" in page.inner_text("#textFileNote"), page.inner_text("#textFileNote"))

    # 지우기 버튼이 파일 안내도 지운다
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    check("지우기: 입력·결과·파일 안내 모두 비움", page.input_value("#textInput") == "" and page.is_hidden("#textResult") and page.is_hidden("#textFileNote"), (page.input_value("#textInput"), page.is_hidden("#textResult"), page.is_hidden("#textFileNote")))


@scenario(15, ".txt 파일 올리기 — EUC-KR 자동 인식", ".txt 업로드 EUC-KR")
def sc15(page):
    go_text_tab(page)
    text = ("김철수 010-1234-5678 서울 강남구 30000\n"
            "이영희 010-9876-5432 경기 시흥시 50000\n"
            "박지민 010-5555-1234 부산 해운대구 3만5천원 2개")
    f = TMP / "orders_euckr.txt"
    f.write_bytes(text.encode("euc-kr"))
    upload_txt(page, f)
    rows = get_rows(page)
    val = page.input_value("#textInput")
    check("EUC-KR 파일이 깨지지 않고 디코드(\\uFFFD 0개)", "\ufffd" not in val and "김철수" in val and "이영희" in val, val[:80])
    check("EUC-KR .txt: 3건 정리", len(rows) == 3, len(rows))
    if len(rows) == 3:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000)
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000)
        expect_row("3행", rows[2], name="박지민", phone="010-5555-1234", addr="부산 해운대구", amount=35000, qty=2)
    note = page.inner_text("#textFileNote")
    check("파일 안내 줄에 EUC-KR 표시", "orders_euckr.txt" in note and "EUC-KR" in note and "3건" in note, note)
    check("금액 합계 115,000", stat(page, "#textStatSum") == "115,000", stat(page, "#textStatSum"))


@scenario(16, "카톡 '대화 내용 내보내기' .txt 샘플 + 드래그&드롭", "카톡 내보내기 샘플")
def sc16(page):
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(60)
    kakao = ("저장한 날짜 : 2026-12-29 18:00:00\n"
             "---------------- 2026년 12월 29일 화요일 ----------------\n"
             "[김철수] [오전 9:12] 010-1234-5678 서울 강남구 30000\n"
             "[김철수] [오전 9:13] [사진]\n"
             "[이영희] [오후 2:05] 010-9876-5432 경기 시흥시 5만원\n"
             "[박지민] [오후 2:10] 010-5555-1234 부산 해운대구 3만5천원 2개\n"
             "김철수님이 들어왔습니다.\n")
    f = TMP / "kakao_export_utf8.txt"
    f.write_bytes(kakao.encode("utf-8"))
    upload_txt(page, f)
    rows = get_rows(page)
    check("카톡 내보내기 샘플: 머리말(저장한 날짜)·날짜 구분선·[사진]·입장 알림 제외 → 3건", len(rows) == 3, (len(rows), rows))
    if len(rows) == 3:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000)
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000)
        expect_row("3행", rows[2], name="박지민", phone="010-5555-1234", addr="부산 해운대구", amount=35000, qty=2)
    leaks = no_leak(page, ["저장한 날짜", "2026년 12월 29일", "사진", "들어왔습니다"])
    check("머리말·구분선·시스템 메시지가 어떤 칸에도 새지 않음", not leaks, leaks)
    check("금액 합계 115,000", stat(page, "#textStatSum") == "115,000", stat(page, "#textStatSum"))

    # 드래그 & 드롭 (DataTransfer + File 로 실제 drop 이벤트 디스패치)
    drop_text = "이름: 최수연\n전화: 010-3333-4444\n주소: 서울 마포구 홍익로 12\n금액: 4만원"
    page.evaluate(
        """(text) => {
          const dt = new DataTransfer();
          dt.items.add(new File([text], 'memo_list.txt', {type: 'text/plain'}));
          const dz = document.getElementById('textDropzone');
          dz.dispatchEvent(new DragEvent('dragenter', {bubbles: true, cancelable: true, dataTransfer: dt}));
          dz.dispatchEvent(new DragEvent('drop', {bubbles: true, cancelable: true, dataTransfer: dt}));
        }""",
        drop_text,
    )
    page.wait_for_timeout(350)
    r2 = get_rows(page)
    check("드래그&드롭: textarea 값이 새 파일 내용으로 교체", "최수연" in page.input_value("#textInput") and "김철수" not in page.input_value("#textInput"), page.input_value("#textInput")[:60])
    check("드래그&드롭: 1건 정리(키-값 4줄이 한 행)", len(r2) == 1, (len(r2), r2))
    if r2:
        expect_row("드롭 1행", r2[0], name="최수연", phone="010-3333-4444", addr="서울 마포구 홍익로 12", amount=40000, memo="")
    note = page.inner_text("#textFileNote")
    check("드롭 안내 줄: memo_list.txt · 1건", "memo_list.txt" in note and "1건" in note, note)
    drag_cls = page.evaluate("() => document.getElementById('textDropzone').classList.contains('dragover')")
    check("드롭 후 dragover 강조 클래스 제거", drag_cls is False, drag_cls)


@scenario(17, ".txt 안전 가드 — 5MB 초과 · 빈 파일 · 확장자 거부", ".txt 안전 제한")
def sc17(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 서울 강남구 30000")
    base_rows = get_rows(page)
    base_val = page.input_value("#textInput")
    check("기준 상태 1건", len(base_rows) == 1, len(base_rows))

    # 1) 확장자 거부 (.csv)
    bad_ext = TMP / "orders.csv"
    bad_ext.write_bytes("이영희 010-9876-5432 경기 시흥시 50000".encode("utf-8"))
    upload_txt(page, bad_ext)
    t1 = toast_text(page)
    check(".csv 파일 거부: 토스트 오류 + 입력·결과 그대로", "txt 파일만" in t1 and page.input_value("#textInput") == base_val and len(get_rows(page)) == 1, (t1, len(get_rows(page))))
    check(".csv 거부 시 오류 토스트 스타일(toast-error)", page.evaluate("() => document.getElementById('toast').classList.contains('toast-error')"), page.evaluate("() => document.getElementById('toast').className"))

    # 2) 빈 파일 (0 byte)
    empty = TMP / "empty.txt"
    empty.write_bytes(b"")
    page.wait_for_timeout(50)
    upload_txt(page, empty)
    t2 = toast_text(page)
    check("0바이트 .txt 거부: '빈 파일' 토스트 + 입력 그대로", "빈 파일" in t2 and page.input_value("#textInput") == base_val and len(get_rows(page)) == 1, (t2, page.input_value("#textInput")[:30]))

    # 3) 공백만 있는 파일
    blank = TMP / "blank.txt"
    blank.write_bytes("   \n\n  \n".encode("utf-8"))
    page.wait_for_timeout(50)
    upload_txt(page, blank)
    t3 = toast_text(page)
    check("공백만 있는 .txt 거부: '빈 파일' 토스트 + 입력 그대로", "빈 파일" in t3 and page.input_value("#textInput") == base_val and len(get_rows(page)) == 1, (t3, page.input_value("#textInput")[:30]))

    # 4) 5MB 초과
    big = TMP / "too_big_6mb.txt"
    big.write_bytes(b"a" * (5 * 1024 * 1024 + 1))
    page.wait_for_timeout(50)
    upload_txt(page, big, wait_ms=400)
    t4 = toast_text(page)
    check("5MB 초과 .txt 거부: '5MB' 토스트 + 입력·결과 그대로", "5MB" in t4 and page.input_value("#textInput") == base_val and len(get_rows(page)) == 1, (t4, len(get_rows(page))))
    check("거부된 파일은 파일 안내 줄을 바꾸지 않음", page.inner_text("#textFileNote").strip() == "" or "too_big" not in page.inner_text("#textFileNote"), page.inner_text("#textFileNote"))


@scenario(18, "모바일 390px — 스크롤 힌트 범용 문구(클로드 #9) + .txt 드롭존 · 다크 · 큰글씨", "없는 '상태' 열 안내")
def sc18(page):
    browser = page.context.browser
    mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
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
    m.wait_for_timeout(300)

    hint = m.evaluate("""() => {
      const w = document.querySelector('#textTable').closest('.table-wrap');
      const h = w.previousElementSibling;
      return { present: !!(h && h.classList.contains('table-scroll-hint')), hidden: h ? h.hidden : null, text: h ? h.textContent.trim() : '', scrollW: w.scrollWidth, clientW: w.clientWidth };
    }""")
    check("모바일 390px: 글→엑셀 표가 넘칠 때 스크롤 힌트 표시", hint["present"] and hint["hidden"] is False and hint["scrollW"] > hint["clientW"], hint)
    check("힌트 문구가 범용 '↔ 표를 옆으로 밀면 나머지 칸이 보여요.' (없는 '상태' 열 언급 없음)",
          hint["text"] == HINT_GENERIC and "상태" not in hint["text"], hint["text"])

    mob = m.evaluate("""() => ({
      scrollW: document.documentElement.scrollWidth, bodyW: document.body.scrollWidth, innerW: window.innerWidth,
      dzVisible: document.getElementById('textDropzone').getClientRects().length > 0,
      dzW: document.getElementById('textDropzone').getBoundingClientRect().width,
      btnVisible: document.getElementById('textFileBtn').getClientRects().length > 0,
      btnText: document.getElementById('textFileBtn').textContent.trim(),
      btnW: document.getElementById('textFileBtn').getBoundingClientRect().width,
      hasInput: !!document.getElementById('textFileInput'),
      accept: document.getElementById('textFileInput').getAttribute('accept'),
      dzText: document.getElementById('textDropzone').innerText
    })""")
    check("모바일 390px: .txt 드롭존·버튼 표시 · 문구에 .txt / 카톡 대화 내용 내보내기 / 5MB 안내", mob["dzVisible"] and mob["btnVisible"] and mob["btnText"] == "📂 .txt 파일 올리기" and ".txt" in mob["dzText"] and "대화 내용 내보내기" in mob["dzText"] and "5MB" in mob["dzText"], (mob["dzVisible"], mob["btnText"], mob["dzText"][:90]))
    check("모바일 390px: 페이지 가로 스크롤 0 · 드롭존·버튼이 화면 폭 안", mob["scrollW"] <= 390 and mob["bodyW"] <= 390 and mob["dzW"] <= 390 and mob["btnW"] <= 390, (mob["scrollW"], mob["bodyW"], mob["dzW"], mob["btnW"]))
    check(".txt 파일 입력칸 accept 에 .txt,.text 포함", mob["hasInput"] and ".txt" in (mob["accept"] or "") and ".text" in (mob["accept"] or ""), mob["accept"])

    # 다크 모드
    m.click("#themeToggle")
    m.wait_for_timeout(150)
    dark = m.evaluate("""() => {
      const parse = (c) => (c.match(/\\d+(\\.\\d+)?/g) || []).map(Number);
      const lum = (rgb) => { const v = parse(rgb); return v.length >= 3 ? (0.2126*v[0] + 0.7152*v[1] + 0.0722*v[2]) / 255 : null; };
      const dz = document.getElementById('textDropzone');
      return { theme: document.documentElement.getAttribute('data-theme'), bg: lum(getComputedStyle(dz).backgroundColor), fg: lum(getComputedStyle(dz).color) };
    }""")
    check("다크 모드: 드롭존 배경 어둡고 글자는 밝음", dark["theme"] == "dark" and dark["bg"] is not None and dark["bg"] < 0.35 and dark["fg"] > 0.55, dark)
    m.click("#themeToggle")
    m.wait_for_timeout(100)

    # 큰 글씨 모드
    m.click("#largeUiToggle")
    m.wait_for_timeout(200)
    lg = m.evaluate("""() => ({
      cls: document.documentElement.classList.contains('large-ui'),
      title: parseFloat(getComputedStyle(document.querySelector('#textDropzone .dz-title')).fontSize),
      note: parseFloat(getComputedStyle(document.querySelector('#textDropzone .dz-note')).fontSize),
      btn: parseFloat(getComputedStyle(document.getElementById('textFileBtn')).fontSize),
      scrollW: document.documentElement.scrollWidth, innerW: window.innerWidth
    })""")
    check("큰 글씨 모드: 드롭존 제목 ≥17px · 안내문 ≥14.5px · 버튼 ≥17px · 가로 스크롤 0", lg["cls"] and lg["title"] >= 17 and lg["note"] >= 14.5 and lg["btn"] >= 17 and lg["scrollW"] <= 390, lg)
    m.click("#largeUiToggle")
    m.wait_for_timeout(100)

    # 모바일에서 .txt 파일 업로드도 동작
    f = TMP / "mobile_utf8.txt"
    f.write_bytes("김철수 010-1234-5678 서울 강남구 30000\n이영희 010-9876-5432 경기 시흥시 50000".encode("utf-8"))
    upload_txt(m, f)
    check("모바일 390px: .txt 업로드 → 2건 정리 · 안내 줄 표시", len(get_rows(m)) == 2 and "mobile_utf8.txt" in m.inner_text("#textFileNote"), (len(get_rows(m)), m.inner_text("#textFileNote")))
    check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
    mctx.close()


@scenario(19, "네트워크 감시 — 업로드·파싱·.xlsx 다운로드 동안 외부 전송 0건", "외부 전송 0 실측")
def sc19(page):
    # 리스너가 실제 요청을 잡는지 확인하려고 감시를 켠 채로 새로고침 1회 → 그 다음 업로드·파싱·다운로드 구간을 측정
    REQUESTS.clear()
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.wait_for_timeout(500)
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    base = f"http://127.0.0.1:{PORT}"
    boot = list(REQUESTS)
    boot_local = [r for r in boot if r["url"].startswith(base)]
    check("감시 리스너 작동 확인: 새로고침 중 로컬 index.html 요청을 캡처", len(boot_local) >= 1 and any("/index.html" in r["url"] for r in boot_local), [r["url"][:70] for r in boot_local][:3])
    mark = len(REQUESTS)

    secret = "네트워크테스트9900"
    body = f"{secret} 010-7777-8888 서울 강남구 33000\n이영희 010-9876-5432 경기 시흥시 55000"
    f = TMP / "net_guard.txt"
    f.write_bytes(body.encode("utf-8"))
    upload_txt(page, f, wait_ms=350)
    rows = get_rows(page)
    xname, xp = download(page, "#textDlXlsx", "netmon")
    cname, cp = download(page, "#textDlCsv", "netmon")
    page.wait_for_timeout(500)
    ws, xrows = xlsx_rows(xp)
    crows = csv_rows(cp)
    check("감시 중 작업 결과 정상: 2건 · .xlsx/.csv 다운로드", len(rows) == 2 and len(xrows) == 3 and len(crows) == 3, (len(rows), len(xrows), len(crows)))

    reqs = list(REQUESTS)
    phase = reqs[mark:]
    local = [r for r in reqs if r["url"].startswith(base)]
    non_http = [r for r in phase if r["url"].startswith(("blob:", "data:", "about:"))]
    phase_ext = [r for r in phase if not r["url"].startswith(base) and not r["url"].startswith(("blob:", "data:", "about:"))]
    phase_bad = [r for r in phase_ext if not any(h in r["url"] for h in ALLOWED_EXTERNAL)]
    phase_ok_ext = [r for r in phase_ext if any(h in r["url"] for h in ALLOWED_EXTERNAL)]
    all_ext = [r for r in reqs if not r["url"].startswith(base) and not r["url"].startswith(("blob:", "data:", "about:"))]
    bad = [r for r in all_ext if not any(h in r["url"] for h in ALLOWED_EXTERNAL)]
    check("업로드·파싱·.xlsx/.csv 다운로드 구간 허용 목록(GA4·SheetJS CDN) 밖 외부 요청 0건", len(phase_bad) == 0, f"구간 요청 {len(phase)}건 (허용 GA4/CDN {len(phase_ok_ext)}건 · 불허 {len(phase_bad)}건) {[(r['method'], r['url'][:70]) for r in phase_bad][:3]}")
    check("허용 목록(GA4 · SheetJS CDN) 밖 외부 요청 0건 (새로고침 포함 전체 구간)", len(bad) == 0, [r["url"][:90] for r in bad][:3])
    non_ga = [r for r in all_ext if "google-analytics.com" not in r["url"] and "googletagmanager.com" not in r["url"]]
    check("GA4 제외한 외부 요청은 모두 GET · 본문 없음(SheetJS CDN 등)", all(r["method"] == "GET" and not r["has_body"] for r in non_ga), [(r["method"], r["url"][:80], r["has_body"]) for r in non_ga][:5])
    ga_post = [r for r in all_ext if "google-analytics.com" in r["url"] and r["method"] != "GET"]
    check("GA4 로 POST 가 있더라도 본문에 업로드한 글·이름/전화가 없음",
          all(secret not in (r.get("post_sample") or "") and "010-7777-8888" not in (r.get("post_sample") or "") for r in ga_post),
          f"GA4 POST {len(ga_post)}건 · 외부 전체 {len(all_ext)}건")
    upload_leak = [r["url"][:100] for r in reqs if secret in (r.get("post_sample") or "") or "010-7777-8888" in (r.get("post_sample") or "") or "%EB%84%A4%ED%8A%B8" in r["url"]]
    check("어떤 요청 URL·본문에도 업로드한 파일 내용(이름·전화) 없음", len(upload_leak) == 0, upload_leak[:3])
    print(f"  [net] 전체 {len(reqs)} · 로컬 {len(local)} · 감시 구간 {len(phase)}(허용 GA4/CDN {len(phase_ok_ext)} · 불허 {len(phase_bad)} · blob/data {len(non_http)}) · 외부 전체 {len(all_ext)}(불허 {len(bad)})")
    CUR["net"] = {"total": len(reqs), "local": len(local), "phase": len(phase), "phase_ok": len(phase_ok_ext), "phase_bad": len(phase_bad), "non_http": len(non_http), "ext": len(all_ext), "allowed": len(all_ext) - len(bad), "bad": len(bad), "ext_urls": [r["url"][:120] for r in all_ext][:10]}


# ---------------------------------------------------------------- report
def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🧪 엑셀싹 v14 — `📝 글 → 엑셀` 통합패치(P1~P7 + 4자 복성 + 6자리 날짜) + `.txt` 파일 올리기 검증 (QA-Text2Excel-v14)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_text2excel_v14.py` (Playwright + Chromium headless, 실제 탭 클릭·`.txt` 업로드·드래그&드롭·다운로드 파일 openpyxl/csv 재검증, `page.on('request')` 네트워크 캡처)")
    L.append(f"- **결과: 시나리오 {passed}/{len(outcomes)} PASS · 세부 체크 {passed_checks}/{total_checks} · 전체 점검 {sum(1 for g in globals_ if g['ok'])}/{len(globals_)} 통과**")
    L.append("")
    L.append("## 📊 한눈에 보기")
    L.append("")
    L.append("| # | 구분 | 검증 내용 | 결과 | 체크 | 콘솔/pageerror/다이얼로그 |")
    L.append("|---|---|---|---|---|---|")
    for o in outcomes:
        ok = sum(1 for c in o["checks"] if c["ok"])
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
        L.append("이번 실행에서는 모든 체크가 PASS — FAIL 0건.")
        L.append("")
    L.append("### 🔎 알려진 한계 (v14 기준)")
    L.append("")
    L.append("- **6자리 압축 날짜(`261229`)**: 연도 20~39만 · 바로 뒤에 `원`이 붙으면 금액으로 봅니다. `123456`처럼 월이 13 이상이면 날짜로 보지 않습니다.")
    L.append("- **하이픈 없는 계좌번호**(`12345601234567`)는 여전히 금액 후보가 될 수 있습니다(하이픈 있는 `123456-01-234567`는 제외).")
    L.append("- **대표번호**: `1588-1234`처럼 하이픈이 있는 대표번호만 인식합니다(목록: 1522·1533·1544·1566·1577·1588·1599 · 1600·1644·1661·1666·1670·1688 · 1800·1811·1833·1855·1877·1899).")
    L.append("- **주소 뒤 이름**: 3자 이름·4자 복성(남궁·황보·제갈·선우·독고·사공·서문·동방 등)만 주소에서 끊습니다. 이름 뒤에 다른 단어가 더 오면 주소로 흡수될 수 있습니다.")
    L.append("- **카톡 잡음**: `[사진]`·`사진 N장`·`[동영상]`·`[이모티콘]`·`[음성메시지]`·`삭제된 메시지입니다`·`파일: …`·`OO님이 들어왔습니다/나갔습니다`만 건너뜁니다.")
    L.append("- **`.txt` 업로드**: `.txt`/`.text` · 최대 5MB · UTF-8(BOM 제거) 우선, UTF-8 로 읽다 깨지면 EUC-KR 폴백 · UTF-16 BOM도 인식. 파일 내용은 textarea에 채워 기존 붙여넣기와 같은 흐름으로 파싱하며 서버로 보내지 않습니다.")
    L.append("")

    L.append("## 🔎 시나리오별 세부 체크")
    for o in outcomes:
        L.append("")
        L.append(f"### #{o['no']:02d} [{o['trap']}] {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            L.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    L.append("")
    L.append("## 🌐 전체 점검")
    for g in globals_:
        L.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — {g['detail']}" if g["detail"] else ""))
    L.append("")
    L.append("## 🌐 네트워크 감시 요약 (시나리오 #19)")
    L.append("")
    nm = meta.get("net")
    if nm:
        L.append(f"- 전체 요청 {nm['total']} · 로컬(127.0.0.1) {nm['local']} · 업로드·파싱·다운로드 감시 구간 {nm.get('phase', 0)}건 (허용 GA4/CDN {nm.get('phase_ok', 0)}건 · 불허 {nm.get('phase_bad', 0)}건) · 외부 전체 {nm['ext']} (허용 {nm['allowed']} · 불허 {nm['bad']})")
        for u in nm.get("ext_urls", []):
            L.append(f"- 외부 요청: `{u}`")
    L.append("")
    L.append("## 📸 스크린샷")
    L.append("")
    L.append("- `work/doc-helper-web/preview-v14-text2excel.png` (데스크톱 1440px · 카톡 내보내기 .txt 업로드 화면)")
    L.append("- `work/doc-helper-web/preview-v14-text2excel-mobile.png` (모바일 390px · .txt 드롭존 + 미리보기)")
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

            def on_request(r):
                pd = None
                try:
                    pd = r.post_data
                except Exception:
                    pd = None
                REQUESTS.append({
                    "url": r.url, "method": r.method, "resource": r.resource_type,
                    "has_body": bool(pd), "post_sample": (pd or "")[:600],
                })
            page.on("request", on_request)

            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            ready = page.evaluate("() => window.__docHelperReady")
            gcheck("SheetJS CDN 로드 성공 · 앱 초기화 완료", ready is True, ready)
            if ready is not True:
                raise RuntimeError("SheetJS 로드 실패")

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
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")
                go_text_tab(page)

                dom = page.evaluate("""() => {
                  const dz = document.getElementById('textDropzone');
                  const fi = document.getElementById('textFileInput');
                  const btn = document.getElementById('textFileBtn');
                  const panel = document.querySelector('.tabpanel[data-panel="text"]');
                  return {
                    dz: !!dz, inPanel: !!(dz && dz.closest('.tabpanel[data-panel="text"]')),
                    role: dz ? dz.getAttribute('role') : null, tabindex: dz ? dz.getAttribute('tabindex') : null,
                    btn: btn ? btn.textContent.trim() : '', accept: fi ? fi.getAttribute('accept') : null,
                    hidden: fi ? fi.hidden : null,
                    noteHidden: document.getElementById('textFileNote').hidden,
                    order: Array.from(panel.querySelectorAll('textarea, #textDropzone, #textHonestNote')).map(e => e.id)
                  };
                }""")
                gcheck("`.txt` 드롭존이 글→엑셀 패널 안에 있음 · role=button · tabindex=0 · 파일 입력 hidden + accept(.txt,.text)",
                       dom["dz"] and dom["inPanel"] and dom["role"] == "button" and dom["tabindex"] == "0" and dom["hidden"] is True and ".txt" in (dom["accept"] or "") and ".text" in (dom["accept"] or ""), dom)
                gcheck("버튼 라벨 '📂 .txt 파일 올리기' · 처음엔 파일 안내 줄 숨김", dom["btn"] == "📂 .txt 파일 올리기" and dom["noteHidden"] is True, dom["btn"])
                gcheck("배치 순서: 입력칸(textInput) → .txt 드롭존 → 정직 안내", dom["order"] == ["textInput", "textDropzone", "textHonestNote"], dom["order"])

                # 데스크톱 스크린샷: 카톡 내보내기 .txt 업로드 화면
                page.click("#textClearBtn")
                page.wait_for_timeout(80)
                shot_file = TMP / "kakao_export_sample.txt"
                shot_file.write_bytes(
                    ("저장한 날짜 : 2026-12-29 18:00:00\n"
                     "---------------- 2026년 12월 29일 화요일 ----------------\n"
                     "[김철수] [오전 9:12] 010-1234-5678 서울 강남구 30000\n"
                     "[김철수] [오전 9:13] [사진]\n"
                     "[이영희] [오후 2:05] 010-9876-5432 경기 시흥시 5만원\n"
                     "[박지민] [오후 2:10] 010-5555-1234 부산 해운대구 3만5천원 2개\n"
                     "[최수연] [오후 2:20] csy@example.com 2026-12-29 서울 마포구 홍익로 12 3층\n").encode("utf-8")
                )
                upload_txt(page, shot_file, wait_ms=350)
                page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                page.wait_for_timeout(350)
                page.screenshot(path=str(BASE / "preview-v14-text2excel.png"), full_page=True)

                mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
                mp = mctx.new_page()
                mp.goto(URL, wait_until="domcontentloaded")
                mp.wait_for_function("window.__docHelperReady !== undefined")
                mp.wait_for_timeout(300)
                mp.click('.tab[data-tab="text"]')
                upload_txt(mp, shot_file, wait_ms=350)
                mp.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                mp.wait_for_timeout(350)
                mp.screenshot(path=str(BASE / "preview-v14-text2excel-mobile.png"), full_page=True)
                mctx.close()
                gcheck("스크린샷 저장: preview-v14-text2excel.png · preview-v14-text2excel-mobile.png",
                       (BASE / "preview-v14-text2excel.png").stat().st_size > 10000 and (BASE / "preview-v14-text2excel-mobile.png").stat().st_size > 10000,
                       ((BASE / "preview-v14-text2excel.png").stat().st_size, (BASE / "preview-v14-text2excel-mobile.png").stat().st_size))

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])

                # qa.yml 에 text2excel 테스트가 들어갔는지 정적 확인
                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                gcheck("qa.yml 에 test_text2excel_20.py · test_text2excel_v14.py 실행 스텝 포함",
                       "python test_text2excel_20.py" in yml and "python test_text2excel_v14.py" in yml, "")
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
    print(f"\n===== v14 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        net = None
        for o in outcomes:
            if o["no"] == 19:
                net = CUR.get("net")
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size, "net": net}
        write_report(BASE / "qa-text2excel-v14-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "text14_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-text2excel-v14-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
