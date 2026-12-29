#!/usr/bin/env python3
"""엑셀싹 v15 — 🔥 진짜 극악 함정 시뮬레이션 (text2excel-extreme)

Playwright + Chromium headless 로 「📝 글 → 엑셀」 탭을 실제로 조작하며 검증한다.
- 클로드 2차 마무리 패치 P1~P6 (휴대폰 카톡 내보내기 · 답장 제외 · 우편번호 · +1개 · 덮어쓰기 confirm · 단위 분수)
- 제미나이 2차 검증 통과 3개 (180ms 디바운스 + 다운로드 flush · 바이너리 위장 .txt 거부 · .xlsx 드롭 오분기 방지)
- 보너스 실전 보강 (단가×수량=총액 · 취소 주문 표기 · 뒷번호)
- XSS·CSV·XLSX 보안 · 3.8MB 대용량 · 모바일 390px 가로 스크롤 0
- 결과: work/doc-helper-web/qa-text2excel-extreme-report.md · 스크린샷 preview-v15-text2excel*.png
실행: python3 test_text2excel_extreme.py           (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_text2excel_extreme.py 1 3 12    (지정 시나리오만)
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
PORT = 8799
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_text_ex_"))

TEXT_COLS = ["이름", "전화번호", "이메일", "날짜", "금액", "수량", "주소", "메모"]
IDX = {"이름": 0, "전화번호": 1, "이메일": 2, "날짜": 3, "금액": 4, "수량": 5, "주소": 6, "메모": 7}
ALLOWED_EXTERNAL = ("googletagmanager.com", "google-analytics.com", "analytics.google.com",
                    "cdn.sheetjs.com", "cdnjs.cloudflare.com", "unpkg.com")

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []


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
def set_text(page, text, wait_ms=240):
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


def upload_txt(page, path, wait_ms=300):
    page.set_input_files("#textFileInput", str(path))
    page.wait_for_timeout(wait_ms)


def no_leak(page, needles):
    rows = get_rows(page)
    joined = json.dumps(rows, ensure_ascii=False)
    return [n for n in needles if n in joined]


# ================================================================
# 🔥 극악 함정 15
# ================================================================
@scenario(1, "카톡 휴대폰 내보내기 형식 + '네'·'감사합니다' 답장 제외 (P1·P2)", "휴대폰 내보내기·답장 가짜 행")
def sc01(page):
    go_text_tab(page)
    text = ("김철수 님과 카카오톡 대화\n"
            "2026년 12월 29일 오전 9:00\n"
            "2026년 12월 29일 오전 9:12, 김철수 : 이영희 010-9876-5432 서울 강남구 30000\n"
            "2026년 12월 29일 오전 9:13, 이영희 : 네\n"
            "2026년 12월 29일 오전 9:14, 이영희 : 감사합니다\n"
            "2026년 12월 29일 오전 9:15, 김철수 : 010-1111-2222 경기 시흥시 50000원")
    set_text(page, text)
    rows = get_rows(page)
    check("머리말 2줄·답장 2줄 제외 → 주문 2건만", len(rows) == 2, (len(rows), rows))
    if len(rows) == 2:
        expect_row("1행(본문 이름 우선)", rows[0], name="이영희", phone="010-9876-5432", addr="서울 강남구", amount=30000, memo="")
        expect_row("2행(보낸사람 이름)", rows[1], name="김철수", phone="010-1111-2222", addr="경기 시흥시", amount=50000, memo="")
    leaks = no_leak(page, ["감사합니다", "카카오톡 대화", "9:00", "오전"])
    check("답장·머리말 글자가 어떤 칸에도 새지 않음", not leaks, leaks)
    check("금액 합계 80,000 (답장이 금액을 만들지 않음)", stat(page, "#textStatSum") == "80,000", stat(page, "#textStatSum"))

    # [이름] [시간] 형식의 답장도 0건
    set_text(page, "[김철수] [오전 9:13] 네\n[김철수] [오전 9:14] 감사합니다")
    check("[이름] [시간] 답장만 2줄 → 0건 · 결과 영역 숨김", len(get_rows(page)) == 0 and page.is_hidden("#textResult"), (len(get_rows(page)), page.is_hidden("#textResult")))

    # 직접 적은 이름 명단(카톡 아님)은 그대로 유지돼야 한다
    set_text(page, "김철수\n이영희")
    rows2 = get_rows(page)
    check("직접 적은 이름 명단 2줄은 그대로 2건(답장 제외는 카톡 줄에만)", len(rows2) == 2 and rows2[0][0] == "김철수" and rows2[1][0] == "이영희", rows2)


@scenario(2, "우편번호 06236 금액 오탐 차단 + 뒷번호 5678 + 5자리 12345 (P3)", "우편번호→금액")
def sc02(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 06236 서울 강남구 테헤란로 152 30000원")
    rows = get_rows(page)
    check("1건 정리", len(rows) == 1, rows)
    if rows:
        expect_row("우편번호 줄", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구 테헤란로 152", amount=30000)
        check("우편번호 06236은 메모에 보존(금액 아님)", "06236" in rows[0][7] and rows[0][4] == 30000, rows[0])
    check("금액 합계 30,000 (6,236을 더하지 않음)", stat(page, "#textStatSum") == "30,000", stat(page, "#textStatSum"))

    # 0으로 시작하지 않는 5자리 12345는 (우편번호가 아니므로) 기존처럼 금액 후보로 남되, 06236만 막는다
    set_text(page, "박영수 010-2222-3333 12345 서울 강남구 30000원")
    r2 = get_rows(page)
    check("0으로 시작하지 않는 12345 · 0으로 시작하는 06236만 금액에서 제외", len(r2) == 1 and r2[0][4] == 12345 and "30000원" in r2[0][7], r2)

    # 뒷번호 5678은 금액이 아니다
    set_text(page, "김철수 뒷번호 5678 30000원")
    r3 = get_rows(page)
    check("'뒷번호 5678 30000원' → 금액 30000 · 메모에 뒷번호 5678 보존", len(r3) == 1 and r3[0][4] == 30000 and "5678" in r3[0][7] and r3[0][0] == "김철수", r3)


@scenario(3, "+1개 뒤 주소·금액 유지 (P4) + 수식 꼬리 보안 회귀", "+1개 삼킴")
def sc03(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 콜라 2개 +1개 서울 강남구 30000원")
    rows = get_rows(page)
    check("1건 정리", len(rows) == 1, rows)
    if rows:
        expect_row("+1개 줄", rows[0], name="김철수", phone="010-1234-5678", amount=30000, qty=2, addr="서울 강남구")
        check("메모에 콜라 +1개 보존", "콜라" in rows[0][7] and "+1개" in rows[0][7], rows[0][7])
    check("금액 합계 30,000 (주소·금액을 삼키지 않음)", stat(page, "#textStatSum") == "30,000", stat(page, "#textStatSum"))

    # +포장·+빠른배송 회귀 없음
    set_text(page, "박지민 010-5555-1234 +포장 부산 해운대구 35000원\n최수연 010-2222-3333 +빠른배송 경기 시흥시 42000원")
    r2 = get_rows(page)
    check("+포장 · +빠른배송 회귀 없음 (2건 · 주소·금액 유지)", len(r2) == 2 and r2[0][6] == "부산 해운대구" and r2[0][4] == 35000 and r2[1][6] == "경기 시흥시" and r2[1][4] == 42000, r2)

    # 수식 꼬리 방어는 그대로
    set_text(page, "김철수 +1234\n김철수 -CMD|' /C calc'!A0\n@evil\n이영희 010-1234-5678 서울 강남구 30000 =SUM(1,2)")
    r3 = get_rows(page)
    check("+1234 · -CMD|… · @evil · =SUM(1,2) 수식 꼬리 메모 보존(4건)", len(r3) == 4, r3)
    if len(r3) == 4:
        check("수식 꼬리 4건 메모 값", r3[0][7] == "+1234" and r3[1][7] == "-CMD|' /C calc'!A0" and r3[2][7] == "@evil" and r3[3][7] == "=SUM(1,2)",
              [r[7] for r in r3])
    cname, cp = download(page, "#textDlCsv", "exinj")
    crows = csv_rows(cp)
    dangerous = [c for r in crows[1:] for c in r if c and c[0] in "=+-@"]
    check("CSV: =, +, -, @ 로 시작하는 셀 0개 (전부 ' 접두)", len(dangerous) == 0, dangerous[:5])


@scenario(4, "단위 붙은 분수 1/2팩 · 1/2병 · 1/2장 날짜 오탐 차단 (P6)", "1/2팩→날짜")
def sc04(page):
    go_text_tab(page)
    set_text(page,
             "김철수 010-1234-5678 딸기 1/2팩 8000원\n"
             "이영희 010-9876-5432 배 1/2병 4000원\n"
             "박지민 010-5555-1234 두부 1/2장 2000원\n"
             "최수연 010-3333-4444 사과 1/2박스 15000원\n"
             "정하윤 12/29 30000원")
    rows = get_rows(page)
    check("5건 정리", len(rows) == 5, (len(rows), rows))
    if len(rows) == 5:
        expect_row("1행 딸기 1/2팩", rows[0], name="김철수", date="", amount=8000, qty="", memo="딸기 1/2팩")
        expect_row("2행 배 1/2병", rows[1], name="이영희", date="", amount=4000, qty="", memo="배 1/2병")
        expect_row("3행 두부 1/2장", rows[2], name="박지민", date="", amount=2000, qty="", memo="두부 1/2장")
        expect_row("4행 사과 1/2박스(회귀)", rows[3], name="최수연", date="", amount=15000, qty="", memo="사과 1/2박스")
        expect_row("5행 진짜 날짜 12/29", rows[4], name="정하윤", date="2026-12-29", amount=30000, qty="", memo="")
    check("단위 분수 4건 모두 날짜 칸 빈칸", all(r[3] == "" for r in rows[:4]), [r[3] for r in rows[:4]])


@scenario(5, "단가 × 수량 = 총액 → 총액을 금액으로 (보너스)", "단가×수량=총액")
def sc05(page):
    go_text_tab(page)
    set_text(page, "김철수 사과 3000원 ×5 =15000원\n박지민 배 2000원 x 3 = 6000원\n이영희 포도 4000원 X 2 = 8000원")
    rows = get_rows(page)
    check("3건 정리", len(rows) == 3, (len(rows), rows))
    if len(rows) == 3:
        expect_row("×5", rows[0], name="김철수", amount=15000, qty=5)
        expect_row("x 3", rows[1], name="박지민", amount=6000, qty=3)
        expect_row("X 2", rows[2], name="이영희", amount=8000, qty=2)
        check("원문 수식 보존(사과 3000원 ×5 =15000원)", "3000원 ×5 =15000원" in rows[0][7], rows[0][7])
        check("원문 수식 보존(배 2000원 x 3 = 6000원)", "2000원 x 3 = 6000원" in rows[1][7], rows[1][7])
    check("금액 합계 29,000 (단가 3000·2000·4000을 더하지 않음)", stat(page, "#textStatSum") == "29,000", stat(page, "#textStatSum"))
    # 총액에 '원'이 없으면 기존 규칙 유지 (회귀 확인)
    set_text(page, "김철수 사과 3000원 × 5 = 15000")
    r2 = get_rows(page)
    check("총액에 '원'이 없으면 기존처럼 단가(3000)가 금액 — 한계 문서화", len(r2) == 1 and r2[0][4] == 3000, r2)


@scenario(6, "취소 주문 표기 [취소] + 합계에서 제외 (원본 보존)", "주문 후 취소")
def sc06(page):
    go_text_tab(page)
    set_text(page,
             "[이영희] [오전 9:12] 010-9876-5432 서울 강남구 30000원\n"
             "[이영희] [오전 9:20] 30000원 주문 취소할게요")
    rows = get_rows(page)
    check("취소 줄도 지우지 않고 2건 모두 보존", len(rows) == 2, (len(rows), rows))
    if len(rows) == 2:
        expect_row("정상 1행", rows[0], name="이영희", phone="010-9876-5432", addr="서울 강남구", amount=30000, memo="")
        check("취소 2행 메모가 '[취소] '로 시작", rows[1][7].startswith("[취소]") and "취소" in rows[1][7], rows[1][7])
    check("KPI 건수는 2건 그대로", stat(page, "#textStatCount") == "2", stat(page, "#textStatCount"))
    check("KPI 금액 합계는 30,000 (취소 30,000 제외 · 60,000 아님)", stat(page, "#textStatSum") == "30,000", stat(page, "#textStatSum"))
    det = page.inner_text("#textDetectNote")
    check("안내: '취소 1건은 합계에서 뺐습니다' 표시", "취소 1건은 합계에서 뺐습니다" in det, det)
    tbl = get_table(page)
    check("미리보기 표 2행 · 취소 표시가 메모 칸에 보임", len(tbl) == 2 and "[취소]" in tbl[1][7], tbl[1] if len(tbl) > 1 else None)
    # 다운로드 파일에도 두 행 모두 들어간다(원본 데이터 임의 삭제 금지)
    cname, cp = download(page, "#textDlCsv", "cancel")
    crows = csv_rows(cp)
    check("CSV에 취소 행까지 2행 모두 포함", len(crows) == 3 and "취소" in crows[2][7], crows)


@scenario(7, "주문자/받는분 긴 텍스트 — 데이터 손실 없이 보존", "주문자·받는분 분리")
def sc07(page):
    go_text_tab(page)
    set_text(page,
             "주문자: 김철수\n"
             "받는분: 이영희\n"
             "전화: 010-3333-4444\n"
             "주소: 서울 강남구 테헤란로 152 강남파이낸스센터 101동 1203호\n"
             "메모: 사과 1박스 외 3건 선물 포장 부탁드립니다")
    rows = get_rows(page)
    joined = json.dumps(rows, ensure_ascii=False)
    check("주문자·받는분이 모두 원문 보존(2행으로 나뉨)", len(rows) == 2, (len(rows), rows))
    if len(rows) == 2:
        expect_row("1행 주문자", rows[0], name="김철수")
        expect_row("2행 받는분", rows[1], name="이영희", phone="010-3333-4444", addr="서울 강남구 테헤란로 152 강남파이낸스센터 101동 1203호", memo="사과 1박스 외 3건 선물 포장 부탁드립니다")
    check("긴 주소·긴 메모가 잘리지 않음", "테헤란로 152 강남파이낸스센터 101동 1203호" in joined and "사과 1박스 외 3건 선물 포장 부탁드립니다" in joined, joined[:200])


@scenario(8, "PNG·ZIP 바이너리 위장 .txt 거부 + UTF-16 BOM 예외", "바이너리 .txt")
def sc08(page):
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(80)

    png = TMP / "fake_png.txt"
    png.write_bytes(b"\x89PNG\r\n\x1a\n" + bytes([0, 1, 2, 3, 4, 5, 6, 7, 8, 11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 127]) * 130)
    upload_txt(page, png, 400)
    t = toast_text(page)
    check("PNG 위장 .txt: 거부 오류 토스트", "글자 파일이 아닌 것 같아요" in t, t)
    check("PNG 위장 .txt: textarea 비어 있고 0건", page.input_value("#textInput") == "" and len(get_rows(page)) == 0, (page.input_value("#textInput")[:30], len(get_rows(page))))

    zipf = TMP / "fake_zip.txt"
    zipf.write_bytes(b"PK\x03\x04" + bytes([0, 1, 2, 3, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31]) * 200)
    upload_txt(page, zipf, 400)
    t2 = toast_text(page)
    check("ZIP 위장 .txt도 거부", "글자 파일이 아닌 것 같아요" in t2, t2)

    # UTF-16 BOM 은 예외 → 정상 통과
    u16 = TMP / "utf16_orders.txt"
    u16.write_bytes("김철수 010-1234-5678 서울 강남구 30000".encode("utf-16"))
    upload_txt(page, u16, 400)
    rows = get_rows(page)
    check("UTF-16 BOM .txt 은 막히지 않고 1건 정리", len(rows) == 1 and rows[0][0] == "김철수" and rows[0][4] == 30000, rows)
    note = page.inner_text("#textFileNote")
    check("UTF-16 파일 안내 줄: 파일명 · UTF-16 · 1건", "utf16_orders.txt" in note and "UTF-16" in note and "1건" in note, note)

    # EUC-KR 한글 파일도 통과 (제어문자 사실상 0)
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    euckr = TMP / "euckr_orders.txt"
    euckr.write_bytes("이영희 010-9876-5432 경기 시흥시 50000".encode("euc-kr"))
    upload_txt(page, euckr, 400)
    r2 = get_rows(page)
    check("EUC-KR .txt 정상 통과 · 1건 · 이름 이영희", len(r2) == 1 and r2[0][0] == "이영희" and r2[0][4] == 50000, r2)


@scenario(9, "글→엑셀 탭에 .xlsx/.csv 드롭 → 오분기 없이 안내만", ".xlsx 드롭 오분기")
def sc09(page):
    go_text_tab(page)
    page.evaluate("() => { window.__docHelper.xl.fileName = ''; }")
    page.evaluate("""() => {
        const dt = new DataTransfer();
        dt.items.add(new File([new Uint8Array([80, 75, 3, 4, 1, 2, 3])], 'orders.xlsx', {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
        document.body.dispatchEvent(new DragEvent('drop', {bubbles: true, cancelable: true, dataTransfer: dt}));
    }""")
    page.wait_for_timeout(200)
    t = toast_text(page)
    check(".xlsx 드롭: '.txt 파일만' + '[엑셀 정리] 탭' 안내 토스트", ".txt 파일만" in t and "엑셀 정리" in t, t)
    check(".xlsx 드롭: handleExcelFile 오분기 없음 (xl.fileName 비어 있음)", page.evaluate("() => window.__docHelper.xl.fileName") == "", page.evaluate("() => window.__docHelper.xl.fileName"))
    vis = page.evaluate("() => Array.from(document.querySelectorAll('.tabpanel')).filter(p => !p.hidden).map(p => p.getAttribute('data-panel'))")
    check("글→엑셀 탭 그대로 유지", vis == ["text"], vis)

    page.evaluate("""() => {
        const dt = new DataTransfer();
        dt.items.add(new File(['이영희 010-9876-5432 50000'], 'orders.csv', {type: 'text/csv'}));
        document.body.dispatchEvent(new DragEvent('drop', {bubbles: true, cancelable: true, dataTransfer: dt}));
    }""")
    page.wait_for_timeout(200)
    t2 = toast_text(page)
    check(".csv 드롭도 같은 안내(오분기 없음)", ".txt 파일만" in t2 and "엑셀 정리" in t2 and page.evaluate("() => window.__docHelper.xl.fileName") == "", t2)


@scenario(10, ".txt 덮어쓰기 confirm — 취소하면 유지 · 확인하면 교체 (P5)", "덮어쓰기 확인")
def sc10(page):
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    lines20 = "\n".join([f"김철수 010-{1000 + i:04d}-{2000 + i:04d} 서울 강남구 {10000 + i * 1000}" for i in range(20)])
    set_text(page, lines20)
    check("기준: 직접 입력 20줄 → 20건", len(get_rows(page)) == 20, len(get_rows(page)))

    # window.confirm 을 가로채 호출 횟수·메시지·응답을 제어 (네이티브 다이얼로그 0건 유지)
    page.evaluate("""() => {
        window.__confirmCalls = [];
        window.__confirmAnswer = false;
        window.confirm = (m) => { window.__confirmCalls.push(String(m)); return window.__confirmAnswer; };
    }""")
    one = TMP / "one_line.txt"
    one.write_bytes("박지민 010-5555-1234 부산 해운대구 42000원".encode("utf-8"))

    upload_txt(page, one, 400)
    calls = page.evaluate("() => window.__confirmCalls")
    check("직접 입력 후 업로드 → confirm 1회 호출 · 문구에 '바꿀까요'", len(calls) == 1 and "바꿀까요" in calls[0], calls)
    check("취소(confirm=false)하면 20줄·20건 그대로 유지", len(get_rows(page)) == 20 and page.input_value("#textInput") == lines20, (len(get_rows(page)), page.input_value("#textInput")[:40]))

    page.evaluate("() => { window.__confirmAnswer = true; }")
    upload_txt(page, one, 400)
    check("확인(confirm=true)하면 파일 내용 1줄로 교체 · 1건", page.input_value("#textInput") == "박지민 010-5555-1234 부산 해운대구 42000원" and len(get_rows(page)) == 1, (page.input_value("#textInput")[:40], len(get_rows(page))))
    check("교체된 1건: 이름 박지민 · 금액 42000", len(get_rows(page)) == 1 and get_rows(page)[0][0] == "박지민" and get_rows(page)[0][4] == 42000, get_rows(page))

    # 같은 파일 내용을 다시 올렸을 때는 미리 보던 내용 그대로라 confirm 없음
    upload_txt(page, one, 400)
    calls2 = page.evaluate("() => window.__confirmCalls")
    check("같은 내용 재업로드 → confirm 추가 호출 없음", len(calls2) == 2, calls2)

    # 샘플 버튼 상태(TEXT_SAMPLE)에서 업로드 → 확인 없이 교체
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    page.click("#textSampleBtn")
    page.wait_for_timeout(250)
    upload_txt(page, one, 400)
    calls3 = page.evaluate("() => window.__confirmCalls")
    check("샘플 예시 상태에서 업로드 → confirm 없이 파일 내용으로 교체", len(calls3) == 2 and len(get_rows(page)) == 1 and get_rows(page)[0][0] == "박지민", (calls3, get_rows(page)))


@scenario(11, "180ms 디바운스 + 디바운스 대기 중 다운로드 즉시 flush", "디바운스·flush")
def sc11(page):
    go_text_tab(page)
    set_text(page, "김철수 010-1234-5678 서울 강남구 30000")
    sync = page.evaluate("""(t) => {
        const ta = document.getElementById('textInput');
        ta.value = t;
        ta.dispatchEvent(new Event('input', {bubbles: true}));
        return { rowsRightAfter: window.__docHelper.textState.rows.length };
    }""", "김철수 010-1234-5678 서울 강남구 30000\n이영희 010-9876-5432 경기 시흥시 50000")
    check("입력 직후(같은 틱)에는 이전 결과 1건 유지 — 180ms 디바운스 대기", sync["rowsRightAfter"] == 1, sync)
    page.wait_for_timeout(320)
    rows = get_rows(page)
    check("약 320ms 뒤에는 2건으로 갱신", len(rows) == 2, (len(rows), rows))

    # 디바운스 대기 중(같은 evaluate 안에서) CSV 다운로드 클릭 → 즉시 flush 후 최신 내용 저장
    with page.expect_download(timeout=15000) as dl:
        page.evaluate("""(t) => {
            const ta = document.getElementById('textInput');
            ta.value = t;
            ta.dispatchEvent(new Event('input', {bubbles: true}));
            document.getElementById('textDlCsv').click();
        }""", "박지민 010-5555-1234 부산 해운대구 42000원")
    d = dl.value
    outp = TMP / ("dl_flush_" + d.suggested_filename)
    d.save_as(str(outp))
    crows = csv_rows(outp)
    check("디바운스 대기 중 다운로드해도 새 입력 1건이 CSV에 들어감", len(crows) == 2 and crows[1][0] == "박지민" and str(crows[1][4]).replace(",", "") == "42000", crows)
    check("flush 직후 화면 건수·합계도 1건·42,000으로 갱신", len(get_rows(page)) == 1 and stat(page, "#textStatSum") == "42,000", (len(get_rows(page)), stat(page, "#textStatSum")))

    # 3.8MB급 큰 글이어도 입력 이벤트 자체는 즉시 반환(디바운스)되는지 = sc12 에서 실측
    set_text(page, "")


@scenario(12, "3.8MB .txt 업로드 성능 + 대용량 입력 안전 (textarea 우회 · 디바운스)", "3.8MB 성능")
def sc12(page):
    go_text_tab(page)
    page.click("#textClearBtn")
    page.wait_for_timeout(80)
    line = "김철수 010-1234-5678 서울 강남구 30000"
    N = 80000
    f = TMP / "big_3_8mb.txt"
    f.write_bytes("\n".join([line] * N).encode("utf-8"))
    size_mb = f.stat().st_size / (1024 * 1024)
    check("테스트 파일 ≈ 3.8MB 생성", 3.5 < size_mb < 4.1, f"{size_mb:.2f}MB")
    t0 = time.time()
    page.set_input_files("#textFileInput", str(f))
    page.wait_for_function("(n) => window.__docHelper.textState.rows.length === n", arg=N, timeout=60000)
    up_s = time.time() - t0
    check(f"3.8MB .txt → {N:,}건 파싱 · 화면 응답까지 {up_s:.2f}s (< 20s)", up_s < 20.0, f"{up_s:.2f}s")
    check("대용량은 textarea에 싣지 않아 브라우저 레이아웃 멈춤 없음 (입력칸 비움)", page.input_value("#textInput") == "", page.input_value("#textInput")[:40])
    note = page.inner_text("#textFileNote")
    check("파일 안내: 80000건 + 입력칸 미표시 안내", "80000건" in note and "입력칸에는 표시하지 않았어요" in note, note)
    check("KPI 건수 80000 · 금액 합계 2,400,000,000", stat(page, "#textStatCount") == "80000" and stat(page, "#textStatSum") == "2,400,000,000", (stat(page, "#textStatCount"), stat(page, "#textStatSum")))
    t2 = time.time(); page.evaluate("() => 1"); ping = time.time() - t2
    check(f"업로드 직후 페이지 응답 {ping:.2f}s (< 1s)", ping < 1.0, f"{ping:.2f}s")

    # 중간 크기(500줄)는 textarea에 그대로 들어가고 180ms 디바운스
    mid = "\n".join([f"김철수 010-1234-5678 서울 강남구 {1000 + i}" for i in range(500)])
    ms = page.evaluate("""(t) => { const ta = document.getElementById('textInput'); ta.value = t; const t0 = performance.now(); ta.dispatchEvent(new Event('input', {bubbles: true})); return performance.now() - t0; }""", mid)
    check(f"500줄 입력 이벤트 처리 {ms:.1f}ms (< 200ms, 디바운스)", ms < 200.0, f"{ms:.1f}ms")
    page.wait_for_function("() => window.__docHelper.textState.rows.length === 500", timeout=15000)
    check("500줄 → 500건 정리 · textarea에 그대로 표시", len(get_rows(page)) == 500 and page.input_value("#textInput")[:20] == mid[:20], len(get_rows(page)))
    page.click("#textClearBtn")
    page.wait_for_timeout(150)


@scenario(13, "XSS · CSV 수식 · XLSX 텍스트 서식 보안 (극악 입력)", "XSS·CSV·XLSX 보안")
def sc13(page):
    go_text_tab(page)
    set_text(page,
             '이름: <img src=x onerror="window.__xss=1">\n'
             '전화: 010-1234-5678\n'
             '메모: <script>window.__xss=2</script>\n'
             "김철수 010-1234-5678 서울 강남구 30000 =CMD|' /C calc'!A0")
    rows = get_rows(page)
    check("2건 정리", len(rows) == 2, (len(rows), rows))
    page.wait_for_timeout(100)
    check("window.__xss 미실행(undefined)", page.evaluate("() => window.__xss") is None, page.evaluate("() => window.__xss"))
    injected = page.evaluate("() => document.querySelectorAll('#textTable img, #textTable script, #textTable iframe, #textTable svg').length")
    check("미리보기 표에 실제 img/script/iframe/svg 요소 0개", injected == 0, injected)
    html = page.evaluate("() => document.getElementById('textTable').innerHTML")
    check("HTML이 &lt;img · &lt;script 로 이스케이프", "&lt;img" in html and "&lt;script" in html and "<img" not in html and "<script" not in html, html[:160])

    cname, cp = download(page, "#textDlCsv", "exinj")
    crows = csv_rows(cp)
    check("CSV: =CMD 셀에 ' 접두사", crows[2][7] == "'=CMD|' /C calc'!A0", crows[2][7] if len(crows) > 2 else crows)
    dangerous = [c for r in crows[1:] for c in r if c and c[0] in "=+-@"]
    check("CSV: =, +, -, @ 로 시작하는 셀 0개", len(dangerous) == 0, dangerous[:5])

    xname, xp = download(page, "#textDlXlsx", "exinj")
    ws, xrows = xlsx_rows(xp)
    h3 = ws["H3"]
    check("XLSX: =CMD 셀 문자열('s') + 텍스트 서식('@')", h3.value == "=CMD|' /C calc'!A0" and h3.data_type == "s" and h3.number_format == "@", (h3.value, h3.data_type, h3.number_format))
    a2 = ws["A2"]
    check("XLSX: <img …> 이름 셀도 문자열로만 저장", a2.value == '<img src=x onerror="window.__xss=1">' and a2.data_type == "s", (a2.value, a2.data_type))


@scenario(14, "모바일 390px — 가로 스크롤 0 · 미리보기 표시", "모바일 390px")
def sc14(page):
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
    mob = m.evaluate("""() => ({
        scrollW: document.documentElement.scrollWidth, bodyW: document.body.scrollWidth, innerW: window.innerWidth,
        taW: document.getElementById('textInput').getBoundingClientRect().width,
        rows: document.querySelectorAll('#textTable tbody tr').length,
        dzW: document.getElementById('textDropzone').getBoundingClientRect().width
    })""")
    check("모바일 390px: 샘플 4건 표시", mob["rows"] == 4, mob["rows"])
    check("모바일 390px: 페이지 가로 스크롤 0 (scrollWidth ≤ 390 · body ≤ 390)", mob["scrollW"] <= 390 and mob["bodyW"] <= 390 and mob["innerW"] == 390, (mob["scrollW"], mob["bodyW"], mob["innerW"]))
    check("모바일 390px: 입력칸·드롭존이 화면 폭 안", mob["taW"] <= 390 and mob["dzW"] <= 390, (mob["taW"], mob["dzW"]))

    # 극악 입력(긴 주소 + 1/2팩 + ×5=총액 + 취소)을 모바일에서도 넣어 스크롤 0 확인
    m.evaluate("""() => {
        const ta = document.getElementById('textInput');
        ta.value = '김철수 010-1234-5678 딸기 1/2팩 8000원 ×5 =40000원 서울 강남구 테헤란로 152 강남파이낸스센터 101동 1203호\\n이영희 010-9876-5432 06236 서울 강남구 30000원 주문 취소할게요';
        ta.dispatchEvent(new Event('input', {bubbles: true}));
    }""")
    m.wait_for_timeout(350)
    sw = m.evaluate("() => document.documentElement.scrollWidth")
    mrows = m.evaluate("() => window.__docHelper.textState.rows.length")
    check("모바일 390px: 극악 입력 2건 정리 · 가로 스크롤 0", mrows == 2 and sw <= 390, (mrows, sw))
    check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
    mctx.close()


@scenario(15, "P1 회귀 — 머리말·PC 형식·[이름] 형식 모두 정상", "카톡 형식 회귀")
def sc15(page):
    go_text_tab(page)
    set_text(page, "김철수 님과 카카오톡 대화\n2026년 12월 29일 오전 9:00")
    check("머리말만 2줄 → 0건 · 결과 영역 숨김", len(get_rows(page)) == 0 and page.is_hidden("#textResult"), (len(get_rows(page)), page.is_hidden("#textResult")))

    set_text(page, "2026. 12. 29. 오후 2:30, 김철수 : 이영희 010-9876-5432 서울 강남구 30000")
    r1 = get_rows(page)
    check("PC 복사 형식(2026. 12. 29. 오후 2:30, 이름 : 내용) 유지 · 본문 이름 이영희", len(r1) == 1 and r1[0][0] == "이영희" and r1[0][4] == 30000 and r1[0][6] == "서울 강남구", r1)

    set_text(page, "[김철수] [오전 9:12] 010-1234-5678 서울 강남구 30000\n[이영희] [오후 2:05] 주문할게요 010-9876-5432 경기 시흥시 5만원")
    r2 = get_rows(page)
    check("[이름] [시간] 형식 유지 · 2건 · 이름 김철수/이영희", len(r2) == 2 and r2[0][0] == "김철수" and r2[1][0] == "이영희" and r2[1][4] == 50000, r2)

    set_text(page, "김철수 오후 2:30\n010-1234-5678 서울 강남구 30000\n이영희 오후 2:31\n010-9876-5432 경기 시흥시 5만원")
    r3 = get_rows(page)
    check("보낸사람만 있는 줄 형식도 유지 · 2건", len(r3) == 2 and r3[0][0] == "김철수" and r3[1][0] == "이영희", r3)


# ---------------------------------------------------------------- report
def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🔥 엑셀싹 v15 — `📝 글 → 엑셀` 진짜 극악 함정 시뮬레이션 결과 (QA-Text2Excel-Extreme)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_text2excel_extreme.py` (Playwright + Chromium headless, 실제 탭 클릭·입력·`.txt` 업로드·드래그&드롭·다운로드 파일 openpyxl/csv 재검증)")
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
    L.append("### 🔎 알려진 한계 (v15 기준 · 해석이 갈릴 수 있어 기록)")
    L.append("")
    L.append("- **단가×수량=총액**: 총액에 `원`이 붙어 있어야 총액으로 인식합니다(`3000원 ×5 =15000원` OK · `=15000`은 기존처럼 단가 3000이 금액). `×`·`x`·`X`·`✕`·`*` 모두 허용.")
    L.append("- **취소 주문**: 메모에 `취소`가 있으면 `[취소]` 표시 + KPI 금액 합계에서 제외(건수·CSV/XLSX 행은 그대로 보존 — 원본 데이터 임의 삭제 금지).")
    L.append("- **주문자/받는분**: 둘 다 이름이면 각각 다른 사람으로 보고 2행으로 나눕니다(원문은 손실 없이 보존).")
    L.append("- **5자리 숫자**: `0`으로 시작하는 5자리(`06236` 우편번호)만 금액에서 제외합니다. `12345`처럼 0으로 시작하지 않으면 첫 금액 후보가 그대로 금액이 됩니다.")
    L.append("- **뒷번호/뒷자리/끝번호/끝자리 + 숫자**는 금액 후보에서 제외하고 메모에 보존합니다.")
    L.append("- **바이너리 위장 `.txt`**: 앞 4096바이트의 제어문자(0~8, 14~31) 비율이 2%를 넘으면 거부합니다. UTF-16 BOM 파일은 예외로 통과하며, BOM 없는 UTF-16은 v14와 같이 EUC-KR 폴백으로 깨질 수 있습니다.")
    L.append("- **덮어쓰기 확인**: 입력칸에 글이 있고 그 내용이 마지막으로 불러온 `.txt` 내용·샘플 예시와 다를 때만 `confirm()`을 띄웁니다. 같은 파일 재업로드는 묻지 않습니다.")
    L.append("- **디바운스**: 입력 이벤트는 180ms 디바운스 뒤 파싱합니다. 샘플·지우기·`.txt` 올리기·다운로드 클릭은 즉시 파싱(flush)합니다.")
    L.append("- **초대용량 `.txt`**: 150,000자를 넘으면 textarea에 싣지 않고 메모리에서 바로 파싱합니다(입력칸 비움 + 파일 안내 줄에 표시). 이 환경 Chromium은 2.4M자 textarea 레이아웃에 40초 이상 멈춰서, 이를 피하기 위한 v15 보호책입니다. 그런 다음 직접 타이핑하면 입력칸 내용 기준으로 파싱합니다.")
    L.append("- **`.xlsx/.csv` 드롭**: 글→엑셀 탭에서는 `.txt`만 받고, 엑셀·CSV 파일은 `[엑셀 정리]` 탭으로 안내만 띄웁니다.")
    L.append("")

    L.append("## 🔎 시나리오별 세부 체크")
    for o in outcomes:
        L.append("")
        L.append(f"### #{o['no']:02d} [{o['trap']}] {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            L.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    L.append("")
    L.append("## 🧭 전체 점검 (전체 실행 시)")
    for g in globals_:
        L.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — `{g['detail']}`" if g["detail"] else ""))
    L.append("")
    L.append("## 📸 스크린샷")
    L.append("- `work/doc-helper-web/preview-v15-text2excel.png` (데스크톱 1440px)")
    L.append("- `work/doc-helper-web/preview-v15-text2excel-mobile.png` (모바일 390px)")
    L.append("")
    path.write_text("\n".join(L) + "\n", encoding="utf-8")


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
                # ---------------- 전체 점검 + 스크린샷 ----------------
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")
                go_text_tab(page)

                shot_file = TMP / "v15_sample.txt"
                shot_file.write_bytes(
                    ("저장한 날짜 : 2026-12-29 18:00:00\n"
                     "---------------- 2026년 12월 29일 화요일 ----------------\n"
                     "2026년 12월 29일 오전 9:12, 김철수 : 이영희 010-9876-5432 06236 서울 강남구 30000원\n"
                     "2026년 12월 29일 오전 9:13, 이영희 : 네\n"
                     "2026년 12월 29일 오전 9:15, 김철수 : 딸기 1/2팩 8000원 ×5 =40000원 경기 시흥시\n"
                     "2026년 12월 29일 오전 9:20, 이영희 : 30000원 주문 취소할게요\n"
                     "[박지민] [오후 2:10] 010-5555-1234 +1개 부산 해운대구 3만5천원 2개\n").encode("utf-8")
                )
                upload_txt(page, shot_file, wait_ms=400)
                rows = get_rows(page)
                gcheck("v15 샘플 .txt: 답장 제외 · 우편번호 · 1/2팩 · ×5=총액 · 취소 · +1개 모두 정리(4건)", len(rows) == 4, (len(rows), rows))
                gcheck("v15 샘플 합계: 30,000(취소 제외) + 40,000 + 35,000 = 105,000", stat(page, "#textStatSum") == "105,000", stat(page, "#textStatSum"))
                page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                page.wait_for_timeout(350)
                page.screenshot(path=str(BASE / "preview-v15-text2excel.png"), full_page=True)

                mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
                mp = mctx.new_page()
                mp.goto(URL, wait_until="domcontentloaded")
                mp.wait_for_function("window.__docHelperReady !== undefined")
                mp.wait_for_timeout(300)
                mp.click('.tab[data-tab="text"]')
                upload_txt(mp, shot_file, wait_ms=400)
                mp.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); window.scrollTo(0, 0); }")
                mp.wait_for_timeout(350)
                mp.screenshot(path=str(BASE / "preview-v15-text2excel-mobile.png"), full_page=True)
                mctx.close()
                gcheck("스크린샷 저장: preview-v15-text2excel.png · preview-v15-text2excel-mobile.png",
                       (BASE / "preview-v15-text2excel.png").stat().st_size > 10000 and (BASE / "preview-v15-text2excel-mobile.png").stat().st_size > 10000,
                       ((BASE / "preview-v15-text2excel.png").stat().st_size, (BASE / "preview-v15-text2excel-mobile.png").stat().st_size))

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 네이티브 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])

                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                gcheck("qa.yml 에 test_text2excel_extreme.py 실행 스텝 포함",
                       "python test_text2excel_extreme.py" in yml, "")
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
    print(f"\n===== extreme 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-text2excel-extreme-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "text15_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-text2excel-extreme-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
