#!/usr/bin/env python3
"""엑셀싹 v16 — 실전 사용자 버그 2건 + 사용자 지시 2건 검증 (test_v16_user_bugs)

Playwright + Chromium headless 로 실제 화면을 조작하며 검증한다.
1) 엑셀 정리 탭 — 가로(행별) 평균·합계 열 추가
   · 숫자 열 자동 체크(텍스트 열·0만 있는 열 제외), 평균 기본 ON / 합계 선택
   · 빈 ‘평균’·‘합계’ 헤더 열 자동 채우기 vs 새 열 추가, 소수점 자리, 빈칸·0 처리
   · 미리보기·.xlsx/.csv 다운로드 즉시 반영, 실행 취소 버튼 + Ctrl+Z
2) 글 → 엑셀 탭 — 한 줄에 여러 명 붙여 쓴 글 자동 분리 (사용자 실제 입력 IMG_5536)
   · 카톡 형식·연락처 1개 줄·같은 사람 연락처 2개는 건드리지 않음(회귀)
   · #textDetectNote 안내 1줄
3) 푸터 연락처 교체(mydb75@gmail.com · GitHub Issues) + FAQ 3번·JSON-LD FAQPage 갱신
결과: work/doc-helper-web/qa-v16-user-bugs-report.md · 스크린샷 preview-v16-row-avg.png / preview-v16-multiline.png
실행: python3 test_v16_user_bugs.py            (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_v16_user_bugs.py 1 3 4      (지정 시나리오만)
"""
import csv
import io
import json
import os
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
PORT = 8801
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_v16_"))

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []

USER_MULTILINE_TEXT = (
    "김철수 010-1234-5678 서울 강남구 30000 이영희 010-9876-5432 경기 시흥시 50000박지민 010-5555-1234 부산 해운대구 3만5천원 2개\n"
    "최수연 csy@example.com 2026-12-29 서울 마포구 홍익로 12 3층"
)
PHOTO_SHEET = [
    ["A열", "어제 입장", "오늘 입장객", "D열", "평균"],
    ["기린", 32, 50, 0, ""],
    ["가", 22, 43, 0, ""],
    ["나", 11, 32, 0, ""],
    ["다", 33, 22, 0, ""],
    ["라", 44, 32, 0, ""],
]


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


# ---------------- 파일 · 페이지 헬퍼 ----------------
def write_xlsx(name, rows, sheet="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for row in rows:
        ws.append(row)
    p = TMP / name
    wb.save(p)
    return p


def xlsx_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    return ws, [[c.value for c in r] for r in ws.iter_rows()]


def csv_rows(path):
    txt = Path(path).read_bytes().decode("utf-8-sig")
    return list(csv.reader(io.StringIO(txt)))


def wait_text_in(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def go_general(page):
    page.click('.tab[data-tab="general"]')
    page.wait_for_timeout(60)


def accept_reset(page):
    # v17: 작업 내용이 있으면 ‘다른 파일’ 클릭 시 confirm이 뜬다 — 테스트에서는 확인을 자동 수락
    page.evaluate("() => { window.__origConfirm = window.confirm; window.confirm = () => true; }")
    page.click("#xlResetBtn")
    page.evaluate("() => { if (window.__origConfirm) window.confirm = window.__origConfirm; }")
    page.wait_for_timeout(80)


def reset_general(page):
    go_general(page)
    if page.is_visible("#workView"):
        accept_reset(page)
    page.wait_for_timeout(40)


def open_rc_more(page):
    # v17: 소수점·0 처리·결과 위치는 ‘자세히 설정’ 접이식 안에 있다
    page.evaluate("() => { const d = document.getElementById('rowCalcMore'); if (d && !d.open) d.open = true; }")
    page.wait_for_timeout(40)


def upload_xlsx(page, rows, name):
    reset_general(page)
    f = write_xlsx(name, rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", name)
    page.wait_for_timeout(260)
    return f


def preview_rows(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable tbody tr')].map(tr => [...tr.children].slice(1).map(td => td.textContent))"
    )


def preview_headers(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(th => th.textContent)"
    )


def rc_checked(page):
    return page.evaluate("() => [...document.querySelectorAll('#rowCalcCols input[data-rowcalc-col]')].map(i => i.checked)")


def rc_note(page):
    return page.inner_text("#rowCalcNote").strip()


def stat(page, sel):
    return page.inner_text(sel).strip()


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def hide_toast(page):
    page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); }")


def download(page, sel, tag):
    with page.expect_download(timeout=15000) as dl:
        page.click(sel)
    d = dl.value
    name = d.suggested_filename
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + name)
    d.save_as(str(out))
    return name, out


def go_text_tab(page):
    page.click('.tab[data-tab="text"]')
    page.wait_for_timeout(60)


def set_text(page, text, wait_ms=340):
    go_text_tab(page)
    page.evaluate("() => { const ta = document.getElementById('textInput'); ta.value = ''; ta.dispatchEvent(new Event('input', {bubbles:true})); }")
    page.wait_for_timeout(200)
    ta = page.query_selector("#textInput")
    ta.fill(text)
    ta.dispatch_event("input")
    page.wait_for_timeout(wait_ms)


def get_rows(page):
    return page.evaluate("() => window.__docHelper.textState.rows")


def expect_row(prefix, row, **exp):
    labels = {"name": "이름", "phone": "전화번호", "email": "이메일", "date": "날짜", "amount": "금액", "qty": "수량", "addr": "주소", "memo": "메모"}
    idx = {"이름": 0, "전화번호": 1, "이메일": 2, "날짜": 3, "금액": 4, "수량": 5, "주소": 6, "메모": 7}
    for k, v in exp.items():
        got = row[idx[labels[k]]] if row and len(row) > idx[labels[k]] else None
        check(f"{prefix} {labels[k]} = {v!r}", got == v, got)


# ================================================================
# v16 시나리오
# ================================================================
@scenario(1, "사용자 실제 입력(IMG_5536) — 한 줄에 3명 붙여 쓴 줄 자동 분리 → 4건", "한 줄 다중 인원 분리")
def sc01(page):
    set_text(page, USER_MULTILINE_TEXT)
    rows = get_rows(page)
    check("정확히 4건으로 분리", len(rows) == 4, (len(rows), rows))
    if len(rows) == 4:
        expect_row("1행", rows[0], name="김철수", phone="010-1234-5678", addr="서울 강남구", amount=30000, qty="", memo="")
        expect_row("2행", rows[1], name="이영희", phone="010-9876-5432", addr="경기 시흥시", amount=50000, qty="", memo="")
        expect_row("3행", rows[2], name="박지민", phone="010-5555-1234", addr="부산 해운대구", amount=35000, qty=2, memo="")
        expect_row("4행", rows[3], name="최수연", email="csy@example.com", date="2026-12-29", addr="서울 마포구 홍익로 12 3층", amount="", memo="")
        check("50000박지민 → 50000은 2행에 남고 박지민부터 3행으로 깨끗이 분리", "50000" not in json.dumps(rows[2], ensure_ascii=False) and "박지민" not in json.dumps(rows[1], ensure_ascii=False), (rows[1], rows[2]))
    note = page.inner_text("#textDetectNote")
    check("안내 문구: 한 줄에 붙은 명단을 3명으로 자동 분리했습니다. 아래 표를 확인하세요.", "한 줄에 붙은 명단을 3명으로 자동 분리했습니다. 아래 표를 확인하세요." in note, note)
    check("정리된 건수 4 · 금액 합계 115,000", stat(page, "#textStatCount") == "4" and stat(page, "#textStatSum") == "115,000", (stat(page, "#textStatCount"), stat(page, "#textStatSum")))
    check("전화번호 인식 3건 · 주소 인식 4건", stat(page, "#textStatPhone") == "3" and stat(page, "#textStatAddr") == "4", (stat(page, "#textStatPhone"), stat(page, "#textStatAddr")))

    _, xp = download(page, "#textDlXlsx", "v16textxlsx")
    _, xr = xlsx_rows(xp)
    check("XLSX 다운로드: 머리글 + 4행 = 5줄", len(xr) == 5, len(xr))
    if len(xr) == 5:
        check("XLSX 1행(김철수) · 4행(최수연) 값 반영", xr[1][0] == "김철수" and xr[1][1] == "010-1234-5678" and xr[1][4] == 30000 and xr[4][0] == "최수연" and xr[4][2] == "csy@example.com" and xr[4][3] == "2026-12-29" and "홍익로 12 3층" in str(xr[4][6]), xr)
    _, cp = download(page, "#textDlCsv", "v16textcsv")
    cr = csv_rows(cp)
    check("CSV 다운로드: 5줄 · 3행 수량 2 · 4행 날짜 2026-12-29", len(cr) == 5 and cr[3][5] == "2" and cr[4][3] == "2026-12-29" and cr[3][4] == "35000", cr)


@scenario(2, "부작용 방어 — 카톡 형식·연락처 1개 줄·같은 사람 연락처 2개는 건드리지 않음", "자동 분리 회귀")
def sc02(page):
    # 카톡 [이름] [시간] 형식
    set_text(page, "[김철수] [오전 9:12] 010-1234-5678 서울 강남구 30000\n[이영희] [오후 2:05] 주문할게요 010-9876-5432 경기 시흥시 5만원")
    rows = get_rows(page)
    check("카톡 [이름] [시간] 형식 2줄 → 2건 그대로", len(rows) == 2, (len(rows), rows))
    if len(rows) == 2:
        check("카톡 1행 김철수 · 2행 이영희 그대로", rows[0][0] == "김철수" and rows[0][1] == "010-1234-5678" and rows[0][4] == 30000 and rows[1][0] == "이영희" and rows[1][1] == "010-9876-5432" and rows[1][4] == 50000, rows)
    check("카톡 형식에는 분리 안내가 없음", "자동 분리했습니다" not in page.inner_text("#textDetectNote"), page.inner_text("#textDetectNote"))

    # 휴대폰 카톡 내보내기 형식 (1줄 1건)
    set_text(page, "2026년 12월 29일 오전 9:12, 김철수 : 이영희 010-9876-5432 서울 강남구 30000")
    rows = get_rows(page)
    check("휴대폰 카톡 내보내기 1줄(연락처 1개) → 1건 · 이름 이영희", len(rows) == 1 and rows[0][0] == "이영희" and rows[0][1] == "010-9876-5432", rows)
    check("연락처 1개 줄은 분리 안내 없음", "자동 분리했습니다" not in page.inner_text("#textDetectNote"), page.inner_text("#textDetectNote"))

    # 같은 사람 전화번호 2개 (이름 없이 연락처만 2개)
    set_text(page, "김철수 010-1111-2222 010-3333-4444 서울 강남구 30000")
    rows = get_rows(page)
    check("같은 사람 연락처 2개 → 분리하지 않고 1건", len(rows) == 1 and rows[0][0] == "김철수" and rows[0][1] == "010-1111-2222" and rows[0][4] == 30000, rows)
    if rows:
        check("두 번째 번호 010-3333-4444는 메모에 보존", "010-3333-4444" in str(rows[0][7]), rows[0][7])

    # 주소 바로 뒤 다른 번호 (이름이 아닌 '강남구' 앞에서 자르지 않음)
    set_text(page, "김철수 010-1111-2222 서울 강남구 010-3333-4444")
    rows = get_rows(page)
    check("'강남구'처럼 주소 토큰은 이름으로 오인하지 않음 → 1건", len(rows) == 1, rows)

    # 키-값 주문자/받는분 (기존 v15 회귀)
    set_text(page, "주문자: 김철수\n받는분: 이영희\n전화: 010-3333-4444\n주소: 서울 강남구 테헤란로 152\n메모: 선물 포장")
    rows = get_rows(page)
    check("키-값 주문자/받는분 → 2건 그대로 (분리 로직 미개입)", len(rows) == 2 and rows[0][0] == "김철수" and rows[1][0] == "이영희" and rows[1][1] == "010-3333-4444", rows)

    # 평범한 여러 줄 명단 (기존 방식)
    set_text(page, "박지민 서울 마포구 25000\n이지은 경기 부천시 3만원 문 앞에 놔주세요")
    rows = get_rows(page)
    check("연락처 없는 평범한 2줄 → 2건 그대로", len(rows) == 2 and rows[0][0] == "박지민" and rows[0][4] == 25000 and rows[1][0] == "이지은" and rows[1][4] == 30000, rows)


@scenario(3, "분리 경계 변형 — 4명 한 줄 · 이메일+전화 · 단위 붙은 이름 · 이름 없는 연락처 2개", "분리 경계")
def sc03(page):
    # 4명 한 줄
    set_text(page, "김철수 010-1111-1111 서울 강남구 10000 이영희 010-2222-2222 경기 시흥시 20000 박지민 010-3333-3333 부산 해운대구 30000 최수연 010-4444-4444 대구 수성구 40000")
    rows = get_rows(page)
    check("한 줄 4명 → 4건", len(rows) == 4, (len(rows), rows))
    if len(rows) == 4:
        check("4건 이름·전화·주소·금액 순서대로", [r[0] for r in rows] == ["김철수", "이영희", "박지민", "최수연"] and [r[1] for r in rows] == ["010-1111-1111", "010-2222-2222", "010-3333-3333", "010-4444-4444"] and [r[4] for r in rows] == [10000, 20000, 30000, 40000] and [r[6] for r in rows] == ["서울 강남구", "경기 시흥시", "부산 해운대구", "대구 수성구"], rows)
    check("안내 문구 4명", "한 줄에 붙은 명단을 4명으로 자동 분리했습니다." in page.inner_text("#textDetectNote"), page.inner_text("#textDetectNote"))

    # 금액+원 뒤에 공백 없이 이름이 붙은 경우
    set_text(page, "김철수 010-1111-1111 서울 10000원이영희 010-2222-2222 경기 20000원")
    rows = get_rows(page)
    check("'10000원이영희' → 10000원은 앞사람, 이영희부터 분리", len(rows) == 2 and rows[0][4] == 10000 and rows[1][0] == "이영희" and rows[1][4] == 20000, rows)
    if len(rows) == 2:
        check("앞사람 메모에 '원'·'이영희'가 새지 않음", "이영희" not in str(rows[0][7]) and rows[0][0] == "김철수", rows[0])

    # 이메일 + 전화 섞인 한 줄
    set_text(page, "김철수 a@b.com 서울 10000 이영희 010-2222-3333 경기 20000")
    rows = get_rows(page)
    check("이메일·전화 섞인 한 줄 → 2건", len(rows) == 2 and rows[0][2] == "a@b.com" and rows[0][4] == 10000 and rows[1][0] == "이영희" and rows[1][1] == "010-2222-3333" and rows[1][4] == 20000, rows)

    # 이름 없는 연락처 2개만 있는 줄
    set_text(page, "010-1111-1111 010-2222-2222")
    rows = get_rows(page)
    check("이름 없는 연락처 2개 → 분리하지 않음(1건)", len(rows) == 1, rows)

    # 이름 뒤 마침표·쉼표가 붙은 경우
    set_text(page, "김철수, 010-1111-1111, 서울, 10000, 이영희, 010-2222-2222, 경기, 20000")
    rows = get_rows(page)
    check("쉼표로 구분된 한 줄 2명 → 2건", len(rows) == 2 and rows[0][0] == "김철수" and rows[1][0] == "이영희" and rows[1][4] == 20000, rows)


@scenario(4, "가로 평균 — 사용자 사진 시트: 자동 체크(텍스트·0만 있는 열 제외) + 빈 ‘평균’ 열에 자동 채우기", "가로 평균·빈 열 자동 타깃")
def sc04(page):
    upload_xlsx(page, PHOTO_SHEET, "photo_avg.xlsx")
    chk = rc_checked(page)
    check("기본 체크: A열(텍스트)·D열(0만)·평균(빈칸) 미체크, 어제 입장·오늘 입장객만 체크", chk == [False, True, True, False, False], chk)
    check("평균 기본 ON · 합계 기본 OFF", page.is_checked("#rowCalcAvgChk") and not page.is_checked("#rowCalcSumChk"), (page.is_checked("#rowCalcAvgChk"), page.is_checked("#rowCalcSumChk")))
    check("소수점 기본 auto · 위치 기본 auto", page.input_value("#rowCalcDecSel") == "auto" and page.input_value("#rowCalcTargetSel") == "auto", (page.input_value("#rowCalcDecSel"), page.input_value("#rowCalcTargetSel")))
    note = rc_note(page)
    check("자동 안내: 빈 ‘평균’ 열(E열)에 바로 채운다는 안내", "평균" in note and "E열" in note and ("비어 있는" in note or "바로 채" in note), note)
    check("빈칸·0 처리 안내 표시", "빈칸" in note and "0" in note, note)

    before = preview_rows(page)
    check("적용 전 미리보기 E열은 빈칸", all(r[4] == "" for r in before) and len(before) == 5, before)

    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(260)
    hdr = preview_headers(page)
    rows = preview_rows(page)
    check("헤더는 그대로 5열(새 열 추가 없이 빈 ‘평균’ 열 채움)", hdr == PHOTO_SHEET[0], hdr)
    check("평균값: 41 · 32.5 · 21.5 · 27.5 · 38", [r[4] for r in rows] == ["41", "32.5", "21.5", "27.5", "38"], rows)
    check("원본 열(어제 입장·오늘 입장객·D열) 값 유지", [r[1] for r in rows] == ["32", "22", "11", "33", "44"] and [r[2] for r in rows] == ["50", "43", "32", "22", "32"] and [r[3] for r in rows] == ["0", "0", "0", "0", "0"], rows)
    check("열 수 통계 5열 그대로", stat(page, "#xlStatCols") == "5", stat(page, "#xlStatCols"))
    check("토스트: 평균 → E열 5행", "평균 → E열" in toast_text(page) and "5행" in toast_text(page), toast_text(page))
    check("실행 취소 버튼 활성화(상단 1곳으로 통일 · 하단 xlUndoBtn 없음)", not page.is_disabled("#xlUndoTopBtn") and page.query_selector("#xlUndoBtn") is None, (page.is_disabled("#xlUndoTopBtn"), page.query_selector("#xlUndoBtn") is not None))

    # 다운로드 반영
    _, xp = download(page, "#xlDlXlsxBtn", "v16avgxlsx")
    ws, xr = xlsx_rows(xp)
    _wv = openpyxl.load_workbook(xp, data_only=True)  # v22: 가로 계산이 진짜 수식 → 캐시 값으로 검증
    _xv = [[c.value for c in r] for r in _wv[_wv.sheetnames[0]].iter_rows()]
    check("XLSX 헤더 5열 그대로", xr[0] == PHOTO_SHEET[0], xr[0])
    check("XLSX E2:E6 = 41, 32.5, 21.5, 27.5, 38 (v22: 진짜 수식 =AVERAGE(B2,C2)… + 캐시 값)",
          [xr[i][4] for i in range(1, 6)] == ["=AVERAGE(B%d,C%d)" % (i + 1, i + 1) for i in range(1, 6)]
          and [_xv[i][4] for i in range(1, 6)] == [41, 32.5, 21.5, 27.5, 38], xr)
    _, cp = download(page, "#xlDlCsvBtn", "v16avgcsv")
    cr = csv_rows(cp)
    check("CSV E열 = 41, 32.5, 21.5, 27.5, 38", [r[4] for r in cr[1:]] == ["41", "32.5", "21.5", "27.5", "38"], cr)

    # 적용 후 새 결과 열이 원본으로 다시 자동 체크되지 않음
    check("적용 후 평균 열(E)은 체크 해제 상태 유지", rc_checked(page)[4] is False, rc_checked(page))


@scenario(5, "가로 합계 — 기본 미체크 합계 체크 → 새 열 추가 · 소수점 자리(자동/정수/1자리/2자리) · 다운로드", "가로 합계·소수점")
def sc05(page):
    upload_xlsx(page, PHOTO_SHEET, "photo_sum.xlsx")
    page.check("#rowCalcSumChk")
    page.wait_for_timeout(80)
    note = rc_note(page)
    check("합계 체크 시 안내: 새 열(F열)로 추가", "합계" in note and "F열" in note and "추가" in note, note)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(260)
    hdr = preview_headers(page)
    rows = preview_rows(page)
    check("헤더 6열: 합계 열(F열) 추가", hdr == PHOTO_SHEET[0] + ["합계"], hdr)
    check("평균(E열) 41·32.5·21.5·27.5·38 · 합계(F열) 82·65·43·55·76", [r[4] for r in rows] == ["41", "32.5", "21.5", "27.5", "38"] and [r[5] for r in rows] == ["82", "65", "43", "55", "76"], rows)
    _, xp = download(page, "#xlDlXlsxBtn", "v16sumxlsx")
    ws, xr = xlsx_rows(xp)
    _wv = openpyxl.load_workbook(xp, data_only=True)  # v22: 가로 계산이 진짜 수식 → 캐시 값으로 검증
    _xv = [[c.value for c in r] for r in _wv[_wv.sheetnames[0]].iter_rows()]
    check("XLSX에 합계 열까지 6열 저장 (F열 =SUM(B2,C2)… + 캐시 값 82·65·43·55·76)",
          xr[0] == PHOTO_SHEET[0] + ["합계"]
          and [xr[i][5] for i in range(1, 6)] == ["=SUM(B%d,C%d)" % (i + 1, i + 1) for i in range(1, 6)]
          and [_xv[i][5] for i in range(1, 6)] == [82, 65, 43, 55, 76], xr)

    # 실행 취소 후 소수점 옵션별 평균
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(200)
    check("실행 취소 → 5열·평균 빈칸 원복", preview_headers(page) == PHOTO_SHEET[0] and all(r[4] == "" for r in preview_rows(page)), preview_headers(page))
    page.uncheck("#rowCalcSumChk")

    dec_sheet = [
        ["이름", "A", "B", "C"],
        ["x", 10, 10, 11],
    ]
    upload_xlsx(page, dec_sheet, "dec_sheet.xlsx")
    chk = rc_checked(page)
    check("소수점 시트: 숫자 열 3개(A·B·C) 기본 체크", chk == [False, True, True, True], chk)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("자동 → (10+10+11)/3 = 10.33", preview_rows(page)[0][4] == "10.33", preview_rows(page)[0])
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)

    open_rc_more(page)
    page.select_option("#rowCalcDecSel", "1")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("1자리 → 10.3", preview_rows(page)[0][4] == "10.3", preview_rows(page)[0])
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)

    page.select_option("#rowCalcDecSel", "0")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("정수(0자리) → 10", preview_rows(page)[0][4] == "10", preview_rows(page)[0])
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)

    page.select_option("#rowCalcDecSel", "2")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("2자리 → 10.33 (숫자로 저장)", preview_rows(page)[0][4] == "10.33", preview_rows(page)[0])


@scenario(6, "빈칸·0 처리 — 빈칸은 평균 분모 제외, 0은 기본 포함(체크 끄면 제외)", "빈칸·0 처리")
def sc06(page):
    rows_in = [
        ["이름", "A", "B", "평균"],
        ["r1", 0, 50, ""],
        ["r2", "", 50, ""],
        ["r3", "", "", ""],
        ["r4", 20, "", ""],
    ]
    upload_xlsx(page, rows_in, "zero_blank.xlsx")
    chk = rc_checked(page)
    check("0만 섞인 열 A·B는 숫자 열로 체크(빈 평균 열은 미체크)", chk == [False, True, True, False], chk)
    check("0 포함 체크 기본 ON", page.is_checked("#rowCalcZeroChk"), page.is_checked("#rowCalcZeroChk"))
    check("기본 안내: 빈칸은 빼고 0도 숫자로(v18 통합 문구)", "빈칸은 빼고" in rc_note(page) and "0도 숫자로" in rc_note(page), rc_note(page))

    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    rows = preview_rows(page)
    check("0 포함: r1=(0+50)/2=25", rows[0][3] == "25", rows[0])
    check("빈칸 제외: r2=(빈칸+50) → 50 · r4=(20+빈칸) → 20", rows[1][3] == "50" and rows[3][3] == "20", (rows[1], rows[3]))
    check("숫자가 하나도 없는 r3는 빈칸", rows[2][3] == "", rows[2])
    check("토스트에 숫자 없는 1행 안내", "숫자가 없는 1행" in toast_text(page), toast_text(page))
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)

    open_rc_more(page)
    page.uncheck("#rowCalcZeroChk")
    page.wait_for_timeout(80)
    check("0 제외 안내로 바뀜", "0은 빼고" in rc_note(page), rc_note(page))
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    rows = preview_rows(page)
    check("0 제외: r1=(빈칸+50) → 50", rows[0][3] == "50", rows[0])
    check("r2=50 · r3 빈칸 · r4=20 유지", rows[1][3] == "50" and rows[2][3] == "" and rows[3][3] == "20", rows)
    page.check("#rowCalcZeroChk")


@scenario(7, "기존 빈 ‘합계’ 헤더 열 자동 채우기 vs ‘항상 새 열로 추가’", "빈 합계 열 타깃")
def sc07(page):
    rows_in = [
        ["품목", "수량", "단가", "합계"],
        ["사과", 2, 1000, ""],
        ["배", 3, 2000, ""],
        ["감", 1, 500, ""],
    ]
    upload_xlsx(page, rows_in, "empty_sum_col.xlsx")
    # v20: ROWCALC_EXCLUDE_RE — 단가·수량처럼 평균에 섞이면 틀리는 열은 기본 체크에서 제외
    check("v20 기본 체크: '수량'·'단가'·빈 '합계' 모두 기본 미체크", rc_checked(page) == [False, False, False, False], rc_checked(page))
    page.check('#rowCalcCols input[data-rowcalc-col="1"]')
    page.check('#rowCalcCols input[data-rowcalc-col="2"]')
    page.wait_for_timeout(80)
    check("'수량'·'단가'를 직접 체크하면 계산 대상에 포함", rc_checked(page) == [False, True, True, False], rc_checked(page))
    page.check("#rowCalcSumChk")
    page.wait_for_timeout(80)
    note = rc_note(page)
    check("자동 안내: 합계 → 빈 ‘합계’ 열(D열)에 채움 · 평균 → 새 열(E열)", "합계" in note and "D열" in note and "평균" in note and "E열" in note and "추가" in note, note)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(240)
    hdr = preview_headers(page)
    rows = preview_rows(page)
    check("헤더 5열: 빈 합계(D) 그대로 + 새 평균(E)", hdr == ["품목", "수량", "단가", "합계", "평균"], hdr)
    check("D열 합계 = 1002 · 2003 · 501 (2+1000 등 체크한 숫자 열 가로합)", [r[3] for r in rows] == ["1002", "2003", "501"], rows)
    check("E열 평균 = 501 · 1001.5 · 250.5", [r[4] for r in rows] == ["501", "1001.5", "250.5"], rows)

    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)
    check("실행 취소 → 4열 · 합계 빈칸 원복", preview_headers(page) == ["품목", "수량", "단가", "합계"] and all(r[3] == "" for r in preview_rows(page)), preview_headers(page))

    open_rc_more(page)
    page.select_option("#rowCalcTargetSel", "new")
    page.wait_for_timeout(80)
    note2 = rc_note(page)
    check("위치 ‘항상 새 열로 추가’ 안내: 평균 E열 · 합계 F열", "평균" in note2 and "E열" in note2 and "합계" in note2 and "F열" in note2 and "추가" in note2, note2)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(240)
    hdr2 = preview_headers(page)
    rows2 = preview_rows(page)
    check("새 열로 추가: 헤더 6열 ['품목','수량','단가','합계','평균','합계']", hdr2 == ["품목", "수량", "단가", "합계", "평균", "합계"], hdr2)
    check("기존 빈 합계(D)는 그대로 두고 E=평균 · F=합계", all(r[3] == "" for r in rows2) and [r[4] for r in rows2] == ["501", "1001.5", "250.5"] and [r[5] for r in rows2] == ["1002", "2003", "501"], rows2)
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(180)
    page.select_option("#rowCalcTargetSel", "auto")


@scenario(8, "실행 취소 — 버튼 + Ctrl+Z(입력칸 타이핑 중에는 미개입) · 헤더·데이터·미리보기 원복", "Ctrl+Z 실행 취소")
def sc08(page):
    upload_xlsx(page, PHOTO_SHEET, "undo_sheet.xlsx")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("적용 후 평균 채워짐", preview_rows(page)[0][4] == "41", preview_rows(page)[0])
    undo_note = page.inner_text("#xlUndoNote")
    check("실행 취소 안내 문구에 ‘가로 평균·합계 열 추가’ 표시", "가로 평균·합계 열 추가" in undo_note, undo_note)

    # Ctrl+Z — 본문 포커스에서 실행
    page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(220)
    rows = preview_rows(page)
    hdr = preview_headers(page)
    check("Ctrl+Z → 평균 E열 빈칸 원복 · 헤더 5열 유지", hdr == PHOTO_SHEET[0] and all(r[4] == "" for r in rows) and len(rows) == 5, rows)
    check("Ctrl+Z 토스트: 작업을 취소했습니다", "취소했습니다" in toast_text(page), toast_text(page))

    # 다시 적용 → 버튼 실행 취소
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("재적용 → 41 복원", preview_rows(page)[0][4] == "41", preview_rows(page)[0])
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(220)
    check("상단 실행 취소 버튼 → 원복", all(r[4] == "" for r in preview_rows(page)), preview_rows(page))

    # 입력칸에 포커스가 있을 때 Ctrl+Z는 앱 실행 취소를 부르지 않는다
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    page.click("#xlFindInput")
    page.fill("#xlFindInput", "기린")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(200)
    check("입력칸 타이핑 중 Ctrl+Z는 앱 되돌리기를 실행하지 않음(41 유지)", preview_rows(page)[0][4] == "41", preview_rows(page)[0])
    page.fill("#xlFindInput", "")
    page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(200)
    check("입력칸 밖에서 다시 Ctrl+Z → 원복", all(r[4] == "" for r in preview_rows(page)), preview_rows(page))


@scenario(9, "푸터 연락처(mydb75@gmail.com · GitHub Issues) + FAQ 3번·JSON-LD FAQPage 동시 갱신", "사용자 지시 2건")
def sc09(page):
    info = page.evaluate("""() => {
      const ft = document.querySelector('footer.site-footer');
      const links = Array.from(ft.querySelectorAll('a')).map(a => ({text: a.textContent.trim(), href: a.getAttribute('href'), target: a.getAttribute('target') || '', rel: a.getAttribute('rel') || ''}));
      const faqItems = Array.from(document.querySelectorAll('#faq details.faq-item'));
      const faq3 = faqItems.length >= 3 ? faqItems[2].querySelector('p').textContent.trim() : '';
      const ld = Array.from(document.querySelectorAll('script[type="application/ld+json"]')).map(s => { try { return JSON.parse(s.textContent); } catch (e) { return null; } }).filter(Boolean);
      const faqLd = ld.find(x => x['@type'] === 'FAQPage');
      const ldTexts = faqLd ? faqLd.mainEntity.map(q => q.acceptedAnswer && q.acceptedAnswer.text) : [];
      return {footer: ft.textContent.replace(/\\s+/g, ' ').trim(), links, faq3, ldTexts, ga4: (document.documentElement.innerHTML.match(/G-91T2HVEFFX/g) || []).length};
    }""")
    check("푸터에서 '개발자 연락처 추후 안내 (참고용 데모)' 삭제", "개발자 연락처 추후 안내" not in info["footer"] and "참고용 데모" not in info["footer"], info["footer"])
    mail = [l for l in info["links"] if l["href"] == "mailto:mydb75@gmail.com"]
    check("푸터 mailto:mydb75@gmail.com 링크 + 표시 글자", bool(mail) and mail[0]["text"] == "mydb75@gmail.com", info["links"])
    gh = [l for l in info["links"] if l["href"] == "https://github.com/kimmyeongjun175/excelssak/issues"]
    check("푸터 오류 신고 링크(라벨만 순화 · 새 창 · noopener)", bool(gh) and gh[0]["text"] == "오류 신고" and gh[0]["target"] == "_blank" and "noopener" in gh[0]["rel"], info["links"])
    check("푸터 문의 문구에 두 연락처가 나란히", "문의: mydb75@gmail.com · 오류 신고" in info["footer"], info["footer"])
    check("푸터에 개발자 용어(GA4·GitHub Issues·localStorage) 없음", all(t not in info["footer"] for t in ["GA4", "GitHub Issues", "localStorage"]), info["footer"])
    expected_faq = "빈 행·중복 주소 제거, 전화번호·날짜 통일, 셀러 마진 정산, 학원 출석부 청구서, 알바 급여·발주 계산, 카톡·메모 글 엑셀 변환(.txt 포함)을 지원합니다."
    check("화면 FAQ 3번에 '카톡·메모 글 엑셀 변환(.txt 포함)' 추가", info["faq3"] == expected_faq, info["faq3"])
    check("JSON-LD FAQPage 3번(answer)이 화면 FAQ와 똑같음", len(info["ldTexts"]) == 3 and info["ldTexts"][2] == expected_faq, info["ldTexts"])
    check("GA4 G-91T2HVEFFX 보존", info["ga4"] >= 1, info["ga4"])


@scenario(10, "모바일 390px — 가로 스크롤 0 · 새 섹션·분리 결과 정상 표시", "모바일·반응형")
def sc10(page):
    browser = page.context.browser
    mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
    mp = mctx.new_page()
    mp.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
    mp.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
    mp.goto(URL, wait_until="domcontentloaded")
    mp.wait_for_function("window.__docHelperReady !== undefined")
    mp.wait_for_timeout(300)

    mp.click('.tab[data-tab="general"]')
    f = write_xlsx("mobile_photo.xlsx", PHOTO_SHEET)
    mp.set_input_files("#xlFileInput", str(f))
    wait_text_in(mp, "#xlFileName", "mobile_photo.xlsx")
    mp.wait_for_timeout(300)
    vis = mp.evaluate("() => { const el = document.getElementById('rowCalcSection'); const r = el.getBoundingClientRect(); return {shown: el.getClientRects().length > 0, w: Math.round(r.width)}; }")
    check("모바일에서 가로 계산 섹션 표시", vis["shown"] and vis["w"] > 200, vis)
    sw0 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("모바일 업로드 직후 가로 스크롤 0 (scrollWidth 390)", sw0[0] <= 390 and sw0[1] <= 390, sw0)
    mp.click("#rowCalcApplyBtn")
    mp.wait_for_timeout(260)
    row0 = mp.evaluate("() => [...document.querySelectorAll('#xlPreviewTable tbody tr')][0].children[5].textContent")
    check("모바일에서 가로 평균 적용 → 41 표시", row0 == "41", row0)
    sw1 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("모바일 적용 후에도 가로 스크롤 0", sw1[0] <= 390 and sw1[1] <= 390, sw1)

    mp.click('.tab[data-tab="text"]')
    mp.fill("#textInput", USER_MULTILINE_TEXT)
    mp.query_selector("#textInput").dispatch_event("input")
    mp.wait_for_timeout(400)
    mrows = mp.evaluate("() => window.__docHelper.textState.rows")
    check("모바일 글→엑셀: 사용자 입력 → 4건 분리", len(mrows) == 4, len(mrows))
    sw2 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("모바일 글→엑셀 결과에서도 가로 스크롤 0", sw2[0] <= 390 and sw2[1] <= 390, sw2)
    mp.evaluate("() => window.scrollTo(0, 0)")
    mp.wait_for_timeout(150)
    mp.screenshot(path=str(BASE / "preview-v16-multiline-mobile.png"), full_page=True)
    mctx.close()


def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🧹 엑셀싹 v16 — 실전 사용자 버그 2건 + 지시 2건 검증 결과 (QA-v16)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_v16_user_bugs.py` (Playwright + Chromium headless, 실제 탭 클릭·입력·.xlsx 업로드·다운로드 파일 openpyxl/csv 재검증)")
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
    L.append("## ❌ FAIL 상세 (숨기지 않음)")
    L.append("")
    any_fail = False
    for o in outcomes:
        bad = [c for c in o["checks"] if not c["ok"]]
        if bad:
            any_fail = True
            L.append(f"### ❌ #{o['no']:02d} {o['trap']} — {o['title']} (실패 {len(bad)}/{len(o['checks'])})")
            for c in bad:
                L.append(f"- **{c['name']}** — 실제: `{c['detail']}`")
            L.append("")
    if not any_fail:
        L.append("이번 실행에서는 모든 체크가 PASS — FAIL 0건.")
        L.append("")
    L.append("### 🔎 설계 메모 · 알려진 한계 (v16)")
    L.append("")
    L.append("- **가로(행별) 평균·합계**: 체크한 숫자 열만 가로로 계산합니다. 기본 체크는 ‘숫자로 읽히는 칸이 비어 있지 않은 칸의 60% 이상 + 0이 아닌 값 존재 + 헤더가 평균/합계류가 아닌 열’입니다. 텍스트 열·0만 있는 열은 기본 미체크(클릭으로 토글 가능).")
    L.append("- **타깃 열**: ‘자동’이면 헤더가 `평균`(평균값·행평균·가로평균·평균(원)) 또는 `합계`(총합·총계·합·합계액·행합계·가로합계·합계(원))이고 모든 데이터 칸이 비어 있는 첫 열(체크한 원본 열 제외)에 채웁니다. 없으면 `평균`·`합계` 새 열을 오른쪽 끝에 추가합니다. ‘항상 새 열로 추가’로 바꿀 수 있습니다.")
    L.append("- **빈칸·0**: 빈칸은 평균에서 제외, 0은 기본적으로 숫자 0으로 포함(‘0도 실제 값 0으로 계산’ 체크 해제 시 0을 빈칸처럼 제외). 숫자가 하나도 없는 행은 빈칸으로 두고 토스트에 행 수를 알립니다.")
    L.append("- **소수점**: 자동 = 소수 둘째 자리에서 반올림(정수면 정수), 정수 = 반올림, 1자리·2자리 = 해당 자리 반올림. 결과는 숫자로 저장됩니다.")
    L.append("- **되돌리기**: 기존 실행 취소 스택에 1단계로 쌓입니다(v17부터 상단 실행 취소 버튼 1곳 + 엑셀 정리 화면에서 Ctrl+Z/Cmd+Z). 글 입력칸에 타이핑 중일 때는 브라우저 기본 되돌리기에 맡기고 앱 되돌리기를 실행하지 않습니다.")
    L.append("- **한 줄 다중 분리**: 줄 안에 휴대폰·이메일이 2개 이상일 때만 동작하며, 두 번째 이후 연락처 바로 앞의 이름 토큰(‘이영희’, ‘50000박지민’, ‘10000원이영희’, 쉼표 구분 포함) 앞에서 자릅니다. 카톡 형식(`[이름] [시간]`, `날짜, 이름 : 내용`)과 키-값 줄은 기존 흐름 그대로입니다. 이름 토큰을 못 찾거나 주소·단위로 끝나는 말(강남구·시흥시 등)이면 자르지 않고 원본 1건으로 둡니다.")
    L.append("- **한계**: 한 줄에 연락처가 아닌 기준(예: 이메일도 전화도 없는 이름 여러 명)으로만 여러 명이 적힌 줄은 분리하지 않습니다. `3만5천원박지민`처럼 한글 단위 뒤에 공백 없이 이름이 붙은 형태는 이름 앞에서 자르지 못합니다(공백이 있거나 `50000박지민`·`50000원박지민`은 분리).")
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
    L.append("- `work/doc-helper-web/preview-v16-row-avg.png` (데스크톱 1440px · 가로 평균·합계 적용 후)")
    L.append("- `work/doc-helper-web/preview-v16-multiline.png` (데스크톱 1440px · 한 줄 다중 분리 후)")
    L.append("- `work/doc-helper-web/preview-v16-multiline-mobile.png` (모바일 390px)")
    L.append("")
    path.write_text("\n".join(L) + "\n", encoding="utf-8")


def main():
    wanted = [a for a in sys.argv[1:] if a.isdigit()]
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

                # 1) 가로 평균·합계 화면
                upload_xlsx(page, PHOTO_SHEET, "shot_photo.xlsx")
                page.check("#rowCalcSumChk")
                page.click("#rowCalcApplyBtn")
                page.wait_for_timeout(300)
                hide_toast(page)
                page.evaluate("() => window.scrollTo(0, 0)")
                page.wait_for_timeout(200)
                page.screenshot(path=str(BASE / "preview-v16-row-avg.png"), full_page=True)

                # 2) 한 줄 다중 분리 화면
                set_text(page, USER_MULTILINE_TEXT)
                hide_toast(page)
                page.evaluate("() => window.scrollTo(0, 0)")
                page.wait_for_timeout(200)
                page.screenshot(path=str(BASE / "preview-v16-multiline.png"), full_page=True)

                gcheck("스크린샷 preview-v16-row-avg.png 저장", (BASE / "preview-v16-row-avg.png").stat().st_size > 10000, (BASE / "preview-v16-row-avg.png").stat().st_size)
                gcheck("스크린샷 preview-v16-multiline.png 저장", (BASE / "preview-v16-multiline.png").stat().st_size > 10000, (BASE / "preview-v16-multiline.png").stat().st_size)
                gcheck("스크린샷 preview-v16-multiline-mobile.png 저장", (BASE / "preview-v16-multiline-mobile.png").stat().st_size > 10000, (BASE / "preview-v16-multiline-mobile.png").stat().st_size)

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 네이티브 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])

                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                gcheck("qa.yml 에 test_v16_user_bugs.py 실행 스텝 포함", "python test_v16_user_bugs.py" in yml, "")
                html = (BASE / "index.html").read_text(encoding="utf-8")
                gcheck("SEO/GA4 보존: G-91T2HVEFFX · canonical · robots/sitemap/구글 인증 파일 존재",
                       "G-91T2HVEFFX" in html and (BASE / "robots.txt").exists() and (BASE / "sitemap.xml").exists() and (BASE / "google8d2df456c59f2125.html").exists(), "")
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
    print(f"\n===== v16 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-v16-user-bugs-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "v16_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-v16-user-bugs-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
