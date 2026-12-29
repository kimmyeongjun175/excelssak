#!/usr/bin/env python3
"""엑셀 정리 도우미 v6 검증 (Playwright + Chromium headless + openpyxl)

v6 신규 기능 (그록 추천 1·2·3) + 40~60대 사장님 UI/UX 3개 검증:
A. 40~60대 UI/UX
   1) 큰 글씨 모드(노안 배려) 토글 — html.large-ui · 폰트/버튼/입력칸/표 패딩 확대 · localStorage 유지
   2) 초록 자물쇠 안심 배지 7곳(업로드 바로 위)
   3) 쉬운 한글 용어 + 1→2→3단계 번호 바(4탭) · 완료 단계 초록 체크
B. 셀러 — 합배송 예상 절약 배송비(2묶음 4건 → 5,000원) · 추가 합배송 후보(주소 유사도 + 전화 뒷4자리)
C. 학원 — 은행 거래내역 머리글 자동 인식(신한·국민·우리·카카오) · ±허용 오차 근사 금액 매칭 ·
   2글자 오타 옵션(기본 꺼짐) · 유사매칭(확인 권장) 주황 배지 + 툴팁 · 미수금 문자 명단 다운로드
D. 순수 Canvas 업무 리포트 카드 PNG(2x) — 4탭 실제 생성·PNG 헤더/크기 검증 · 인쇄(PDF) · 다크 테마 반영
- 콘솔 오류 0 / pageerror 0 / 모바일 390px 가로 스크롤 0 / 테스트 서버 종료 확인
"""
import csv
import json
import os
import re
import shutil
import socket
import struct
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

# 헤드리스 Chromium이 요구하는 시스템 라이브러리(NSS 등) 경로
_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8768
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v6test_"))

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + str(detail)) if detail != "" else ""))


def wait_port(port, want_open=True, timeout=10):
    t0 = time.time()
    while time.time() - t0 < timeout:
        s = socket.socket()
        s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", port))
            s.close()
            if want_open:
                return True
        except OSError:
            s.close()
            if not want_open:
                return True
        time.sleep(0.15)
    return False


def write_csv(path, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(r)
    return path


def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(val)
    el.dispatch_event("input")


def png_info(path):
    data = Path(path).read_bytes()
    sig = data[:8] == b"\x89PNG\r\n\x1a\n"
    w = h = 0
    if sig and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
    return sig, len(data), w, h


def acad_row_info(page, student):
    return page.evaluate("""(name) => {
      const tr = Array.from(document.querySelectorAll('#acadTable tbody tr'))
        .find((tr) => tr.children[1] && tr.children[1].textContent.trim().startsWith(name));
      if (!tr) return null;
      const badges = Array.from(tr.querySelectorAll('.badge')).map((b) => ({ text: b.textContent.trim(), cls: b.className, title: b.title }));
      return { cells: Array.from(tr.children).map((td) => td.textContent.trim().replace(/\\s+/g, ' ')), badges: badges };
    }""", student)


def acad_approve(page, student):
    page.evaluate("""(name) => {
      const tr = Array.from(document.querySelectorAll('#acadTable tbody tr'))
        .find((tr) => tr.children[1] && tr.children[1].textContent.trim().startsWith(name));
      const b = tr && tr.querySelector('.acad-approve-btn');
      if (b) b.click();
    }""", student)


def step_states(page, steps_id):
    return page.eval_on_selector_all(f"#{steps_id} li", "els => els.map((e) => ({ cls: e.className, num: e.querySelector('.step-num').textContent.trim(), txt: e.querySelector('.step-text').textContent.trim() }))")


def main():
    server = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
        cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    ok_up = wait_port(PORT, True)
    check("테스트 HTTP 서버 기동(127.0.0.1:%d)" % PORT, ok_up)
    if not ok_up:
        server.terminate()
        return 1

    console_errors = []
    page_errors = []

    # ---------- 테스트용 입력 파일 ----------
    acad_students = write_csv(TMP / "acad_students.csv", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-2222-1111", "300000", "0"],
        ["박지훈", "박미경", "010-3333-4444", "300000", "0"],
        ["최유진", "최수진", "010-4444-5555", "350000", "0"],
        ["강도윤", "강현주", "010-6666-7777", "300000", "0"],
    ])
    # 신한형: 찾으신금액(출금) / 맡기신금액(입금) / 기재내용(입금자명)
    bank_shinhan = write_csv(TMP / "bank_shinhan.csv", [
        ["거래일", "적요", "찾으신금액", "맡기신금액", "잔액", "기재내용"],
        ["2026-12-26", "타행IB", "0", "300000", "1000000", "이정은"],
    ])
    # 국민형: 보낸분/받는분 + 입금(원) / 출금(원)
    bank_kb = write_csv(TMP / "bank_kb.csv", [
        ["거래일시", "적요", "보낸분/받는분", "입금(원)", "출금(원)", "잔액"],
        ["2026-12-26 10:00", "이체", "박미경", "300000", "0", "1000000"],
    ])
    # 우리형: 입금액 / 출금액 / 기재내용
    bank_woori = write_csv(TMP / "bank_woori.csv", [
        ["거래일시", "적요", "입금액", "출금액", "잔액", "기재내용"],
        ["2026-12-27 09:00", "수강료", "350000", "0", "2000000", "최수진"],
    ])
    # 카카오형: 구분(입금/출금) + 거래금액 + 메모
    bank_kakao = write_csv(TMP / "bank_kakao.csv", [
        ["거래일시", "구분", "거래금액", "잔액", "메모"],
        ["2026-12-28 12:00", "입금", "300000", "500000", "강현주"],
        ["2026-12-28 13:00", "출금", "-50000", "450000", "강현주"],
        ["2026-12-28 14:00", "출금", "20000", "430000", "홍길동"],
    ])
    acad2 = write_csv(TMP / "acad2.csv", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["윤서아", "윤정아", "010-7777-8888", "320000", "0"],
        ["김서연", "이정은", "010-2222-1111", "300000", "0"],
    ])
    bank_near = write_csv(TMP / "bank_near.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "윤정아", "319500", "수강료"],
    ])
    bank_exact = write_csv(TMP / "bank_exact.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "윤정아", "320000", "수강료"],
    ])
    bank_typo1 = write_csv(TMP / "bank_typo1.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "윤서야", "320000", "수강료"],
    ])
    bank_typo2 = write_csv(TMP / "bank_typo2.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "김소현", "300000", "수강료"],
    ])
    seller_similar = write_csv(TMP / "seller_similar.csv", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["S-1", "김민수", "010-1234-5678", "경기도 시흥시 배곧동 123-4 101호", "무선마우스", "1", "38000"],
        ["S-2", "김민수(가족)", "010-9876-5678", "경기도 시흥시 배곧동 123-4 101호", "USB허브", "1", "21000"],
        ["S-3", "박영희", "010-2222-3333", "서울시 강남구 테헤란로 152 8층", "웹캠", "1", "32000"],
        ["S-4", "박영희", "010-4444-3333", "서울시 강남구 테헤란로 152 9층", "마우스패드", "1", "12000"],
        ["S-5", "이철수", "010-5555-0000", "부산광역시 해운대구 센텀중앙로 79 5층", "키보드", "1", "45000"],
        ["S-6", "최영미", "010-6666-0000", "대구광역시 수성구 동대구로 100 3층", "거치대", "1", "18000"],
    ])

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page = ctx.new_page()
            page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: page_errors.append(str(e)))

            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            check("SheetJS CDN 로드 성공", page.evaluate("() => window.__docHelperReady") is True)

            # =========================================================
            # A. 40~60대 사장님 UI/UX 3개
            # =========================================================
            # A-1) 큰 글씨 모드 토글
            check("큰 글씨 버튼(#largeUiToggle) 헤더에 존재 · 기본은 꺼짐",
                  page.query_selector("#largeUiToggle") is not None
                  and page.evaluate("document.documentElement.classList.contains('large-ui')") is False
                  and page.inner_text("#largeUiToggle").strip() == "🔎 글씨 크게",
                  page.inner_text("#largeUiToggle"))
            root_before = page.evaluate("getComputedStyle(document.documentElement).fontSize")
            btn_fs_before = page.evaluate("getComputedStyle(document.querySelector('.btn')).fontSize")
            tab_h_before = page.evaluate("document.querySelector('.tab').getBoundingClientRect().height")
            # 파일 로드 전 초기 상태(단계 바 · 업로드 화면 문구)를 미리 읽어 둔다
            steps_ids = page.eval_on_selector_all(".steps", "els => els.map((e) => e.id)")
            st_xl_before = step_states(page, "xlSteps")
            general_txt_fresh = page.inner_text('[data-panel="general"]')
            page.click("#largeUiToggle")
            page.wait_for_timeout(200)
            root_after = page.evaluate("getComputedStyle(document.documentElement).fontSize")
            btn_fs_after = page.evaluate("getComputedStyle(document.querySelector('.btn')).fontSize")
            btn_h_after = page.evaluate("document.querySelector('.btn').getBoundingClientRect().height")
            tab_h_after = page.evaluate("document.querySelector('.tab').getBoundingClientRect().height")
            check("큰 글씨 모드 ON: html.large-ui · 기본 18px · 버튼 17px",
                  page.evaluate("document.documentElement.classList.contains('large-ui')") is True
                  and root_after == "18px" and btn_fs_after == "17px",
                  (root_before, root_after, btn_fs_before, btn_fs_after))
            check("큰 글씨 모드 ON: 버튼·탭 높이 확대 (버튼 ≥48 · 탭 ≥52)",
                  btn_h_after >= 48 and tab_h_after >= 52 and tab_h_after > tab_h_before,
                  (btn_h_after, tab_h_after, tab_h_before))
            check("큰 글씨 모드: 버튼 문구 '🔎 기본 글씨' · aria-pressed=true · localStorage '1'",
                  page.inner_text("#largeUiToggle").strip() == "🔎 기본 글씨"
                  and page.get_attribute("#largeUiToggle", "aria-pressed") == "true"
                  and page.evaluate("localStorage.getItem('doc-helper-large-ui')") == "1",
                  (page.inner_text("#largeUiToggle"), page.evaluate("localStorage.getItem('doc-helper-large-ui')")))
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            check("새로고침 후에도 큰 글씨 모드 유지", page.evaluate("document.documentElement.classList.contains('large-ui')") is True)
            page.click("#largeUiToggle")
            page.wait_for_timeout(150)
            check("큰 글씨 모드 OFF: 클래스 제거 · localStorage '0' · 문구 복귀",
                  page.evaluate("document.documentElement.classList.contains('large-ui')") is False
                  and page.evaluate("localStorage.getItem('doc-helper-large-ui')") == "0"
                  and page.inner_text("#largeUiToggle").strip() == "🔎 글씨 크게")
            # 표 셀 패딩·입력칸 높이 비교(샘플 로드 후)
            page.click("#xlSampleBtn")
            page.wait_for_selector("#workView:not([hidden])")
            page.wait_for_timeout(150)
            input_h_before = page.evaluate("document.querySelector('#xlFindInput').getBoundingClientRect().height")
            td_pad_before = page.evaluate("getComputedStyle(document.querySelector('#xlPreviewTable tbody td')).paddingTop")
            page.click("#largeUiToggle")
            page.wait_for_timeout(150)
            input_h_after = page.evaluate("document.querySelector('#xlFindInput').getBoundingClientRect().height")
            td_pad_after = page.evaluate("getComputedStyle(document.querySelector('#xlPreviewTable tbody td')).paddingTop")
            check("큰 글씨 모드: 표 셀 패딩 확대 (8px → 12px)", td_pad_before == "8px" and td_pad_after == "12px", (td_pad_before, td_pad_after))
            check("큰 글씨 모드: 입력칸 높이 확대 (38px → 50px 이상)", input_h_after >= 50 and input_h_after > input_h_before, (input_h_before, input_h_after))
            page.click("#largeUiToggle")
            page.wait_for_timeout(150)

            # A-2) 초록 자물쇠 안심 배지
            lock_text = "올리신 파일은 외부로 전송되지 않고, 이 컴퓨터 안에서만 처리됩니다."
            locks = page.eval_on_selector_all(".lock-badge", "els => els.map((e) => ({ id: e.id, text: e.textContent.trim(), bg: getComputedStyle(e).backgroundColor, color: getComputedStyle(e).color }))")
            check("초록 자물쇠 안심 배지 7곳(일반·셀러·학원2·매장3)", len(locks) == 7, [l["id"] for l in locks])
            check("모든 안심 배지 문구 일치 + 🔒 아이콘",
                  all(lock_text in l["text"] and "🔒" in l["text"] for l in locks), locks[0]["text"] if locks else None)
            check("안심 배지 초록 배경(trust 색) · 초록 글자",
                  all(l["bg"] not in ("rgba(0, 0, 0, 0)", "transparent") for l in locks) and "rgb(11, 90, 58)" == locks[0]["color"],
                  (locks[0]["bg"], locks[0]["color"]) if locks else None)
            order_ok = page.evaluate("""() => {
              const before = (a, b) => !!(document.querySelector(a).compareDocumentPosition(document.querySelector(b)) & Node.DOCUMENT_POSITION_FOLLOWING);
              return before('#xlLockBadge', '#xlDropzone') && before('#sellerLockBadge', '#sellerFileBtn')
                && before('#acadLockBadge', '#acadFileBtn') && before('#acadBankLockBadge', '#acadBankBtn')
                && before('#storeLockBadge', '#storeSampleBtn') && before('#storeInvLockBadge', '#storeSalesBtn')
                && before('#storePayLockBadge', '#storeAttBtn');
            }""")
            check("안심 배지는 각 업로드/드롭존 바로 위(DOM 선행)", order_ok is True)

            # A-3) 1→2→3단계 번호 바 + 쉬운 한글 용어
            check("1→2→3단계 바 4개 탭에 존재", steps_ids == ["xlSteps", "sellerSteps", "acadSteps", "storeSteps"], steps_ids)
            check("단계 바 3단계 · 파일 로드 전 1단계 강조(current)", len(st_xl_before) == 3 and "current" in st_xl_before[0]["cls"] and st_xl_before[0]["num"] == "1" and st_xl_before[1]["cls"] == "" and "todo" not in st_xl_before[1]["cls"], st_xl_before)
            check("엑셀 정리: 파일 로드 후 1단계 ✓(초록 done) · 2단계 current",
                  page.evaluate("document.querySelector('#xlSteps li[data-step=\"1\"]').classList.contains('done')")
                  and page.inner_text("#xlSteps li[data-step=\"1\"] .step-num").strip() == "✓"
                  and "current" in page.get_attribute("#xlSteps li[data-step=\"2\"]", "class"),
                  step_states(page, "xlSteps"))
            general_txt = page.inner_text('[data-panel="general"]')
            check("쉬운 용어(일반): 제목 '엑셀 · 엑셀표 파일 올리기' · 'CSV' 표시문구 없음",
                  "엑셀 · 엑셀표 파일 올리기" in general_txt_fresh and "CSV" not in general_txt_fresh, general_txt_fresh[:60].replace("\n", " "))
            check("쉬운 용어(일반): 피벗→'표로 한눈에' · VLOOKUP→'두 표 맞춰 보기' · Undo 문구 없음",
                  "표로 한눈에" in general_txt and "두 표 맞춰 보기" in general_txt and "피벗" not in general_txt and "VLOOKUP" not in general_txt and "Undo" not in general_txt)

            # =========================================================
            # B. 셀러 — 합배송 절약액 + 추가 합배송 후보
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(200)
            check("셀러 샘플: 합배송 예상 절약 배송비 5,000원 (2묶음 4건 → 2건 절약 × 2,500원)",
                  page.inner_text("#sellerStatSave") == "5,000" and page.inner_text("#sellerStatSaveSub") == "2건 절약"
                  and "합배송 예상 절약 배송비 5,000원" in page.inner_text("#sellerShipSaving")
                  and "(합배송 2묶음 · 4건 → 2건 절약 × 건당 2,500원)" in page.inner_text("#sellerShipSaving"),
                  page.inner_text("#sellerShipSaving"))
            check("셀러 샘플: 합배송·중복 4건 그대로 · 추가 합배송 후보 없음",
                  page.inner_text("#sellerStatDup") == "4" and page.inner_text("#sellerSimilarGroups").strip() == ""
                  and page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.length") == 0)
            fill(page, "#sellerShipCost", "3000")
            page.wait_for_timeout(150)
            check("배송비 3,000원으로 바꾸면 절약액 6,000원으로 재계산", page.inner_text("#sellerStatSave") == "6,000", page.inner_text("#sellerStatSave"))
            fill(page, "#sellerShipCost", "2500")
            page.wait_for_timeout(150)
            check("배송비 2,500원 복귀 → 절약액 5,000원", page.inner_text("#sellerStatSave") == "5,000")
            seller_txt = page.inner_text('[data-panel="seller"]')
            check("쉬운 용어(셀러): '칸 연결 결과' · '내 설정 파일로 저장' 안내 · SKU 없음 · 열 자동 인식 결과 제목 교체",
                  "칸 연결 결과" in seller_txt and "내 설정 파일로 저장" in seller_txt and "SKU" not in seller_txt
                  and "열 자동 인식 결과" not in seller_txt)
            check("셀러 단계 바: 1 ✓ done · 2 current · 3 대기",
                  step_states(page, "sellerSteps")[0]["num"] == "✓" and "done" in step_states(page, "sellerSteps")[0]["cls"]
                  and "current" in step_states(page, "sellerSteps")[1]["cls"] and step_states(page, "sellerSteps")[2]["cls"] == "",
                  step_states(page, "sellerSteps"))

            # 유사 합배송 후보 CSV (샘플 초기화 후 이 파일만)
            page.click("#sellerResetBtn")
            page.wait_for_timeout(150)
            page.set_input_files("#sellerFileInput", str(seller_similar))
            page.wait_for_function("document.getElementById('sellerFileNote').textContent.includes('6건')", timeout=6000)
            page.wait_for_timeout(200)
            sim_rows = page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.map((e) => e.textContent.replace(/\\s+/g, ' ').trim())")
            check("추가 합배송 후보 2묶음 (전화 뒷4자리+주소 유사 0.85 이상) · 다른 주소 1묶음은 제외",
                  len(sim_rows) == 2, sim_rows)
            check("후보 1: 김민수·김민수(가족) — 전화 끝 5678 · 주소 유사 100% · 2건 59,000원",
                  len(sim_rows) == 2 and "김민수" in sim_rows[0] and "전화 끝 5678" in sim_rows[0] and "주소 유사 100%" in sim_rows[0] and "2건 · 59,000원" in sim_rows[0], sim_rows[0] if sim_rows else None)
            check("후보 2: 박영희 — 전화 끝 3333 · 주소 유사 93%(8층↔9층 1글자 차이) · 2건 44,000원",
                  len(sim_rows) == 2 and "박영희" in sim_rows[1] and "전화 끝 3333" in sim_rows[1] and "주소 유사 93%" in sim_rows[1] and "2건 · 44,000원" in sim_rows[1], sim_rows[1] if len(sim_rows) == 2 else None)
            check("추가 후보 안내문: 추가 합배송 후보 2묶음(4건) 확정 시 최대 5,000원 더 절약",
                  "추가 합배송 후보 2묶음(4건) 확정 시 최대 5,000원 더 절약" in page.inner_text("#sellerSimilarSaveNote"), page.inner_text("#sellerSimilarSaveNote"))
            check("정확 합배송 묶음 0 → 합배송·중복 0 · 절약 배송비 0원(추가 후보와 분리)",
                  page.inner_text("#sellerStatDup") == "0" and page.inner_text("#sellerStatSave") == "0"
                  and "합배송 예상 절약 배송비 0원" in page.inner_text("#sellerShipSaving") and "합배송 묶음 없음" in page.inner_text("#sellerShipSaving"),
                  (page.inner_text("#sellerStatDup"), page.inner_text("#sellerShipSaving")))
            state_badges = page.eval_on_selector_all("#sellerOrderTable tbody tr td:last-child", "els => els.map((e) => e.textContent.trim())")
            check("통합 주문 목록 상태: '추가 합배송 후보' 4건 · '합배송 후보' 0건",
                  state_badges.count("추가 합배송 후보") == 4 and state_badges.count("합배송 후보") == 0, state_badges)
            check("주소 자동 변환 불가 안내 문구 표시",
                  "도로명↔지번 자동 변환·우편번호 자동 보완은 외부 주소 DB/API 없이 불가능해 지원하지 않습니다" in page.inner_text("#sellerAddrNote"))

            # =========================================================
            # C. 학원 — 은행 머리글 인식 · 근사 금액 · 2글자 오타 · 미수금 문자
            # =========================================================
            page.click('.tab[data-tab="academy"]')
            check("허용 오차 기본값 1,000원 (0~10,000 조정) · 2글자 오타 기본 꺼짐 명시",
                  page.input_value("#acadAmountTol") == "1000"
                  and page.get_attribute("#acadAmountTol", "min") == "0" and page.get_attribute("#acadAmountTol", "max") == "10000"
                  and page.is_checked("#acadTypo2Chk") is False
                  and "기본: 꺼짐" in page.inner_text('[data-panel="academy"]'),
                  (page.input_value("#acadAmountTol"), page.is_checked("#acadTypo2Chk")))
            page.set_input_files("#acadFileInput", str(acad_students))
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            check("학원 단계 바: 1 ✓ done · 2 current",
                  "done" in step_states(page, "acadSteps")[0]["cls"] and "current" in step_states(page, "acadSteps")[1]["cls"], step_states(page, "acadSteps"))

            # 신한형
            page.set_input_files("#acadBankInput", str(bank_shinhan))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_shinhan.csv')", timeout=6000)
            page.wait_for_timeout(150)
            check("신한형(맡기신금액·기재내용): 입금 1건 · 기재내용→김서연 300,000 완납",
                  page.inner_text("#acadBankNote") == "bank_shinhan.csv · 입금 1건"
                  and page.inner_text("#acadStatPaid") == "300,000" and page.inner_text("#acadStatUnpaid") == "950,000"
                  and acad_row_info(page, "김서연")["cells"][10].startswith("완납"),
                  (page.inner_text("#acadBankNote"), page.inner_text("#acadStatPaid"), acad_row_info(page, "김서연")["cells"][10]))
            map_txt = page.inner_text("#acadBankMapNote")
            check("신한형 자동 인식 안내: 입금액 ← 맡기신금액 · 입금자명 ← 기재내용 (찾으신금액 제외)",
                  "입금자명 ← 기재내용" in map_txt and "입금액 ← 맡기신금액" in map_txt and "입금일시 ← 거래일" in map_txt, map_txt)

            # 국민형
            page.set_input_files("#acadBankInput", str(bank_kb))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_kb.csv')", timeout=6000)
            page.wait_for_timeout(150)
            map_txt = page.inner_text("#acadBankMapNote")
            check("국민형(보낸분/받는분·입금(원)): 박미경→박지훈 300,000 완납 · 열 인식",
                  page.inner_text("#acadStatPaid") == "300,000" and "입금자명 ← 보낸분/받는분" in map_txt and "입금액 ← 입금(원)" in map_txt,
                  (page.inner_text("#acadStatPaid"), map_txt))

            # 우리형
            page.set_input_files("#acadBankInput", str(bank_woori))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_woori.csv')", timeout=6000)
            page.wait_for_timeout(150)
            map_txt = page.inner_text("#acadBankMapNote")
            check("우리형(입금액·출금액·기재내용): 최수진→최유진 350,000 완납 · 입금액 ← 입금액",
                  page.inner_text("#acadStatPaid") == "350,000" and "입금액 ← 입금액" in map_txt and "입금자명 ← 기재내용" in map_txt,
                  (page.inner_text("#acadStatPaid"), map_txt))

            # 카카오형
            page.set_input_files("#acadBankInput", str(bank_kakao))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_kakao.csv')", timeout=6000)
            page.wait_for_timeout(150)
            map_txt = page.inner_text("#acadBankMapNote")
            check("카카오형(구분·거래금액·메모): 출금 행 2건 제외 → 입금 1건·강현주 300,000 완납",
                  page.inner_text("#acadBankNote") == "bank_kakao.csv · 입금 1건" and page.inner_text("#acadStatPaid") == "300,000"
                  and "입금자명 ← 메모" in map_txt and "입금액 ← 거래금액" in map_txt,
                  (page.inner_text("#acadBankNote"), page.inner_text("#acadStatPaid"), map_txt))

            # ---- 허용 오차 ±1,000원 근사 금액 매칭 ----
            page.set_input_files("#acadFileInput", str(acad2))
            page.wait_for_function("document.getElementById('acadFileNote').textContent.includes('acad2.csv')", timeout=6000)
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(bank_near))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_near.csv')", timeout=6000)
            page.wait_for_timeout(150)
            row = acad_row_info(page, "윤서아")
            check("±1,000원 근사 금액(319,500 vs 320,000) v8: 자동 완납 안 함 — 확인 대기 · 입금 0 · 입금 확인 0 · 미납 1명",
                  page.inner_text("#acadStatPaid") == "0" and page.inner_text("#acadStatUnpaid") == "620,000"
                  and page.inner_text("#acadStatMiss") == "1" and row["cells"][9] == "0" and "확인 대기" in row["cells"][10],
                  (page.inner_text("#acadStatPaid"), page.inner_text("#acadStatUnpaid"), row["cells"][9:11] if row else None))
            pend_badge = next((b for b in row["badges"] if b["text"] == "확인 대기"), None) if row else None
            check("확인 대기 배지(warn) + 툴팁(실제 입금자명 윤정아 · 319,500원 · 차이 -500원 · ±500원 이내)",
                  pend_badge is not None and "badge warn" in pend_badge["cls"]
                  and "실제 입금자명: 윤정아" in pend_badge["title"] and "입금액: 319,500원" in pend_badge["title"]
                  and "차이: -500원" in pend_badge["title"] and "금액 차이 ±500원 이내" in pend_badge["title"], pend_badge)
            check("청구 명세 행에 [승인→완납] 버튼 + 요약에 '확인 대기 1건' 안내",
                  "승인→완납" in row["cells"][10] and "확인 대기 1건" in page.inner_text("#acadMatchSummary"),
                  (row["cells"][10], page.inner_text("#acadMatchSummary")))
            acad_approve(page, "윤서아")
            page.wait_for_timeout(200)
            row = acad_row_info(page, "윤서아")
            fuzzy_badge = next((b for b in row["badges"] if "유사매칭" in b["text"]), None) if row else None
            check("승인 후: 입금 319,500 · 미수금 300,500 · 부분납 319,500원 + '유사매칭(확인 권장)' 주황 배지",
                  page.inner_text("#acadStatPaid") == "319,500" and page.inner_text("#acadStatUnpaid") == "300,500"
                  and "부분납 319,500원" in row["cells"][10] and fuzzy_badge is not None
                  and fuzzy_badge["text"] == "유사매칭(확인 권장)" and "badge warn" in fuzzy_badge["cls"],
                  (page.inner_text("#acadStatPaid"), row["cells"][10], fuzzy_badge))
            tt = fuzzy_badge["title"] if fuzzy_badge else ""
            check("툴팁에 실제 입금자명·입금액·차이 표시 (윤정아 · 319,500원 · -500원 · ±500원 이내)",
                  "실제 입금자명: 윤정아" in tt and "입금액: 319,500원" in tt and "차이: -500원" in tt and "금액 차이 ±500원 이내" in tt, tt)
            fill(page, "#acadAmountTol", "300")
            page.wait_for_timeout(200)
            row = acad_row_info(page, "윤서아")
            check("허용 오차 300원으로 줄이면 ±500 차이는 유사매칭 아님(부분납 유지)",
                  not any("유사매칭" in b["text"] for b in row["badges"]) and "부분납" in row["cells"][10], [b["text"] for b in row["badges"]])
            fill(page, "#acadAmountTol", "1000")
            page.wait_for_timeout(200)
            row = acad_row_info(page, "윤서아")
            check("허용 오차 1,000원 복귀 → 유사매칭 배지 다시 표시", any("유사매칭" in b["text"] for b in row["badges"]))
            page.set_input_files("#acadBankInput", str(bank_exact))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_exact.csv')", timeout=6000)
            page.wait_for_timeout(150)
            row = acad_row_info(page, "윤서아")
            check("정확 입금(320,000)은 완납 · 유사매칭 배지 없음",
                  page.inner_text("#acadStatPaid") == "320,000" and "완납" in row["cells"][10] and not any("유사매칭" in b["text"] for b in row["badges"]),
                  (page.inner_text("#acadStatPaid"), row["cells"][10]))

            # ---- 2글자 오타 옵션 ----
            fill(page, "#acadAmountTol", "0")
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(bank_typo2))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_typo2.csv')", timeout=6000)
            page.wait_for_timeout(150)
            row = acad_row_info(page, "김서연")
            check("2글자 오타 옵션 OFF(기본)·허용오차 0: 김소현↔김서연 매칭 안 됨 (입금 0 · 미납 2명)",
                  page.inner_text("#acadStatPaid") == "0" and page.inner_text("#acadStatUnpaid") == "620,000"
                  and page.inner_text("#acadStatMiss") == "2" and not any("유사매칭" in b["text"] for b in row["badges"]),
                  (page.inner_text("#acadStatPaid"), row["cells"][10]))
            page.check("#acadTypo2Chk")
            page.wait_for_timeout(250)
            row = acad_row_info(page, "김서연")
            pb = next((b for b in row["badges"] if b["text"] == "확인 대기"), None) if row else None
            check("2글자 오타 옵션 ON: 김소현→김서연(편집거리 2) 확인 대기 — 자동 완납 안 함(입금 0) · 툴팁",
                  page.inner_text("#acadStatPaid") == "0" and "확인 대기" in row["cells"][10]
                  and pb is not None and "실제 입금자명: 김소현" in pb["title"] and "입금액: 300,000원" in pb["title"] and "이름 2글자 차이" in pb["title"],
                  (page.inner_text("#acadStatPaid"), row["cells"][10], pb))
            acad_approve(page, "김서연")
            page.wait_for_timeout(200)
            row = acad_row_info(page, "김서연")
            fb = next((b for b in row["badges"] if "유사매칭" in b["text"]), None) if row else None
            check("2글자 오타 승인 후: 김서연 완납 300,000 · 미수금 320,000 · 배지 툴팁(김소현 · 300,000원 · 이름 2글자 차이)",
                  page.inner_text("#acadStatPaid") == "300,000" and page.inner_text("#acadStatUnpaid") == "320,000"
                  and "완납" in row["cells"][10] and fb is not None
                  and "실제 입금자명: 김소현" in fb["title"] and "입금액: 300,000원" in fb["title"] and "이름 2글자 차이" in fb["title"],
                  (page.inner_text("#acadStatPaid"), row["cells"][10], fb))
            page.uncheck("#acadTypo2Chk")
            page.wait_for_timeout(250)
            check("2글자 오타 옵션 OFF로 되돌리면 다시 매칭 안 됨", page.inner_text("#acadStatPaid") == "0", page.inner_text("#acadStatPaid"))
            # 1글자 오타(v5) — v8 확인 대기 → 승인
            fill(page, "#acadAmountTol", "1000")
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(bank_typo1))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('bank_typo1.csv')", timeout=6000)
            page.wait_for_timeout(150)
            row = acad_row_info(page, "윤서아")
            pb = next((b for b in row["badges"] if b["text"] == "확인 대기"), None) if row else None
            check("1글자 오타(윤서야→윤서아) v8: 확인 대기 — 자동 완납 안 함 + 툴팁(실제 입금자명·입금액·차이 0원·1글자 차이)",
                  page.inner_text("#acadStatPaid") == "0" and "확인 대기" in row["cells"][10] and "승인→완납" in row["cells"][10]
                  and pb is not None and "badge warn" in pb["cls"]
                  and "실제 입금자명: 윤서야" in pb["title"] and "입금액: 320,000원" in pb["title"]
                  and "차이: 0원" in pb["title"] and "이름 1글자 차이" in pb["title"],
                  (row["cells"][9:11] if row else None, pb))
            acad_approve(page, "윤서아")
            page.wait_for_timeout(200)
            row = acad_row_info(page, "윤서아")
            fb = next((b for b in row["badges"] if "유사매칭" in b["text"]), None) if row else None
            check("1글자 오타 승인 후: 윤서아 완납 320,000 · '유사매칭(확인 권장)' 배지 + 툴팁",
                  page.inner_text("#acadStatPaid") == "320,000" and "완납" in row["cells"][10] and fb is not None and "badge warn" in fb["cls"]
                  and "실제 입금자명: 윤서야" in fb["title"] and "입금액: 320,000원" in fb["title"]
                  and "차이: 0원" in fb["title"] and "이름 1글자 차이" in fb["title"],
                  (page.inner_text("#acadStatPaid"), row["cells"][10], fb))

            # ---- 설정 저장·백업 ----
            fill(page, "#acadAmountTol", "500")
            page.check("#acadTypo2Chk")
            page.wait_for_timeout(200)
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("localStorage에 academy.amountTol='500' · typo2=true 저장",
                  stored["academy"].get("amountTol") == "500" and stored["academy"].get("typo2") is True, stored["academy"])
            with page.expect_download() as dl:
                page.click("#acadSettingsExport")
            backup_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(backup_path))
            backup_obj = json.loads(backup_path.read_text(encoding="utf-8"))
            check("설정 백업 JSON에 amountTol·typo2 포함", backup_obj["academy"].get("amountTol") == "500" and backup_obj["academy"].get("typo2") is True)
            page.click("#acadSettingsReset")
            page.wait_for_timeout(200)
            check("학원 설정 초기화 → 허용 오차 1,000원 · 2글자 오타 꺼짐 복귀",
                  page.input_value("#acadAmountTol") == "1000" and page.is_checked("#acadTypo2Chk") is False,
                  (page.input_value("#acadAmountTol"), page.is_checked("#acadTypo2Chk")))
            fill(page, "#acadAmountTol", "750")
            page.check("#acadTypo2Chk")
            page.wait_for_timeout(200)
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            check("새로고침 후 허용 오차 750원 · 2글자 오타 켜짐 유지",
                  page.input_value("#acadAmountTol") == "750" and page.is_checked("#acadTypo2Chk") is True,
                  (page.input_value("#acadAmountTol"), page.is_checked("#acadTypo2Chk")))
            page.click('.tab[data-tab="academy"]')
            page.click("#acadSettingsReset")
            page.wait_for_timeout(150)

            # ---- 미수금 문자 명단 (알리고/뿌리오 양식) ----
            page.click("#acadSampleBtn")
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            check("은행 거래내역 전: 미수금 문자 안내 문구",
                  "은행 거래내역을 올리면 미납·부분납만 뽑아" in page.inner_text("#acadUnpaidSmsNote"), page.inner_text("#acadUnpaidSmsNote"))
            page.evaluate("document.getElementById('toast').textContent = ''")
            page.click("#acadDlUnpaidSmsXlsx")
            page.wait_for_timeout(300)
            check("입금내역 없이 미수금 문자 버튼 → 오류 안내(다운로드 안 함)",
                  "먼저 은행 거래내역을 올려" in page.inner_text("#toast") and "toast-error" in (page.get_attribute("#toast", "class") or ""),
                  page.inner_text("#toast"))
            page.click("#acadBankSampleBtn")
            page.wait_for_timeout(250)
            check("샘플 입금내역: 미수금 2명(윤서아 20,000·한지민 350,000) · 미수금 문자 안내",
                  page.inner_text("#acadStatUnpaid") == "370,000" and "미수금 2명 · 2통" in page.inner_text("#acadUnpaidSmsNote")
                  and "대진PT_미수금_알리고_문자발송.xlsx" in page.inner_text("#acadUnpaidSmsNote"),
                  (page.inner_text("#acadStatUnpaid"), page.inner_text("#acadUnpaidSmsNote")))
            check("미수금 문자 문구 안내(미납 금액 치환 문구)", "미수금 문자 문구:" in page.inner_text("#acadUnpaidSmsTpl") and "{미납}" in page.inner_text("#acadUnpaidSmsTpl"), page.inner_text("#acadUnpaidSmsTpl"))
            with page.expect_download() as dl:
                page.click("#acadDlUnpaidSmsXlsx")
            unpaid_x = TMP / dl.value.suggested_filename
            dl.value.save_as(str(unpaid_x))
            check("미수금 문자 파일명: 대진PT_미수금_알리고_문자발송.xlsx", unpaid_x.name == "대진PT_미수금_알리고_문자발송.xlsx", unpaid_x.name)
            wb = openpyxl.load_workbook(unpaid_x)
            ws = wb[wb.sheetnames[0]]
            urows = [[c.value for c in row] for row in ws.iter_rows()]
            check("미수금 문자 xlsx: 알리고 헤더 ['수신번호','이름','문자내용'] · 2통만(미납·부분납)",
                  urows[0] == ["수신번호", "이름", "문자내용"] and len(urows) == 3
                  and urows[1][1] == "윤정아" and urows[2][1] == "한소영",
                  (urows[0], [r[1] for r in urows[1:]]))
            check("미수금 문자 내용: 부분납 20,000원(윤서아) · 미납 350,000원(한지민) · 수신번호 텍스트 서식",
                  "윤서아" in (urows[1][2] or "") and "20,000" in (urows[1][2] or "")
                  and "한지민" in (urows[2][2] or "") and "350,000" in (urows[2][2] or "")
                  and urows[1][0] == "010-7777-8888" and ws.cell(row=2, column=1).number_format == "@",
                  (urows[1][2], urows[2][2]))
            page.select_option("#acadSmsFormatSel", "ppurio")
            page.wait_for_timeout(200)
            check("발송 양식 뿌리오로 바꾸면 미수금 안내 파일명도 뿌리오 양식",
                  "대진PT_미수금_뿌리오_문자발송.xlsx" in page.inner_text("#acadUnpaidSmsNote"), page.inner_text("#acadUnpaidSmsNote"))
            with page.expect_download() as dl:
                page.click("#acadDlUnpaidSmsXlsx")
            unpaid_p = TMP / dl.value.suggested_filename
            dl.value.save_as(str(unpaid_p))
            wb2 = openpyxl.load_workbook(unpaid_p)
            ws2 = wb2[wb2.sheetnames[0]]
            prows = [[c.value for c in row] for row in ws2.iter_rows()]
            check("미수금 문자 xlsx(뿌리오): 파일명·헤더 ['이름','휴대폰번호','문자내용'] · 2통",
                  unpaid_p.name == "대진PT_미수금_뿌리오_문자발송.xlsx" and prows[0] == ["이름", "휴대폰번호", "문자내용"] and len(prows) == 3,
                  (unpaid_p.name, prows[0]))
            with page.expect_download() as dl:
                page.click("#acadDlUnpaidSmsCsv")
            unpaid_c = TMP / dl.value.suggested_filename
            dl.value.save_as(str(unpaid_c))
            csv_lines = unpaid_c.read_text(encoding="utf-8-sig").strip().splitlines()
            check("미수금 문자 csv: 대진PT_미수금_뿌리오_문자발송.csv · 헤더+2행",
                  unpaid_c.name == "대진PT_미수금_뿌리오_문자발송.csv" and len(csv_lines) == 3 and csv_lines[0].startswith("이름,휴대폰번호,문자내용"),
                  (unpaid_c.name, csv_lines[:1]))
            page.select_option("#acadSmsFormatSel", "aligo")
            page.wait_for_timeout(100)
            check("학원 단계 바: 산출물 다운로드 후 3단계 모두 ✓ done",
                  all("done" in s["cls"] and s["num"] == "✓" for s in step_states(page, "acadSteps")), step_states(page, "acadSteps"))

            # =========================================================
            # D. 순수 Canvas 업무 리포트 카드 PNG + 인쇄(PDF)
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(200)
            model = page.evaluate("() => { const m = window.__docHelper.reportModel('seller'); return m ? { title: m.title, watermark: m.watermark, date: m.date, labels: m.stats.map(s => s.label), sections: m.sections.map(s => ({ title: s.title, rows: s.rows.length })) } : null; }")
            check("리포트 모델(셀러): 주문 건수·합배송 묶음·절약 배송비·매출·순수익·마진율 포함 · 마진 TOP 5 · 워터마크",
                  model is not None and model["watermark"] == "엑셀싹 · 내 기기 로컬 처리"
                  and all(any(k in l for l in model["labels"]) for k in ["주문 건수", "합배송 묶음", "절약 배송비", "매출", "예상 순이익 (세무 정산 아님)", "마진율"])
                  and any("TOP 5" in s["title"] and s["rows"] == 5 for s in model["sections"]),
                  model)
            today_js = page.evaluate("(() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); })()")
            with page.expect_download() as dl:
                page.click("#sellerReportPng")
            card_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(card_path))
            sig, size, w, h = png_info(card_path)
            check("리포트 카드 PNG 파일명 report-card-YYYY-MM-DD.png · PNG 헤더 · 10KB 초과",
                  dl.value.suggested_filename == f"report-card-{today_js}.png" and sig and size > 10240,
                  (dl.value.suggested_filename, sig, size))
            check("리포트 카드 고해상도 2x (폭 1600px · 높이 1200px 초과)", w == 1600 and h > 1200, (w, h))
            shutil.copyfile(card_path, BASE / "preview-v6-report-card.png")
            check("생성된 리포트 카드 PNG를 preview-v6-report-card.png로 저장",
                  (BASE / "preview-v6-report-card.png").exists() and (BASE / "preview-v6-report-card.png").stat().st_size == size)
            check("셀러 단계 바: 리포트 카드 저장 후 3단계 모두 ✓ done",
                  all("done" in s["cls"] for s in step_states(page, "sellerSteps")), step_states(page, "sellerSteps"))

            # 다크/라이트 테마 자동 반영
            light_bg = page.evaluate("window.__docHelper.reportColors().bg")
            page.click("#themeToggle")
            page.wait_for_timeout(200)
            dark_bg = page.evaluate("window.__docHelper.reportColors().bg")
            check("리포트 카드 색: 라이트/다크 테마에 따라 배경색이 달라짐", light_bg != dark_bg and light_bg == "#f3f6fb" and dark_bg == "#0b1120", (light_bg, dark_bg))
            with page.expect_download() as dl:
                page.click("#sellerReportPng")
            dark_card = TMP / ("dark_" + dl.value.suggested_filename)
            dl.value.save_as(str(dark_card))
            sig2, size2, w2, h2 = png_info(dark_card)
            check("다크 테마 리포트 카드도 PNG 정상 생성(>10KB · 1600px)", sig2 and size2 > 10240 and w2 == 1600, (size2, w2, h2))
            page.click("#themeToggle")
            page.wait_for_timeout(200)

            # 인쇄용 PDF 버튼 (window.print 호출 + #printArea 이미지)
            page.evaluate("() => { window.__printCalled = 0; window.print = () => { window.__printCalled++; }; }")
            page.click('.tab[data-tab="academy"]')
            page.wait_for_timeout(150)
            page.click("#acadReportPrint")
            page.wait_for_timeout(300)
            pr = page.evaluate("() => { const img = document.querySelector('#printArea img'); return img ? { ok: img.src.startsWith('data:image/png;base64,'), len: img.src.length } : null; }")
            check("인쇄용 PDF 버튼: #printArea에 PNG data URL 이미지 + window.print() 호출",
                  pr is not None and pr["ok"] is True and pr["len"] > 50000 and page.evaluate("window.__printCalled") == 1,
                  (pr["len"] if pr else None, page.evaluate("window.__printCalled")))
            check("인쇄 안내 토스트(‘PDF로 저장’)", "PDF로 저장" in page.inner_text("#toast"), page.inner_text("#toast"))

            # 학원/매장/정리 탭 리포트 카드 생성
            with page.expect_download() as dl:
                page.click("#acadReportPng")
            acad_card = TMP / ("acad_" + dl.value.suggested_filename)
            dl.value.save_as(str(acad_card))
            sig3, size3, w3, h3 = png_info(acad_card)
            amodel = page.evaluate("() => { const m = window.__docHelper.reportModel('academy'); return m ? { labels: m.stats.map(s => s.label), values: m.stats.map(s => s.value), sections: m.sections.map(s => s.rows.map(r => r.label + ' ' + r.value)) } : null; }")
            check("학원 리포트 카드: PNG 정상 + 전체 수강생·청구 총액·입금 완료·미수금 총액·미납자 명단",
                  sig3 and size3 > 10240 and amodel is not None
                  and all(any(k in l for l in amodel["labels"]) for k in ["전체 수강생", "청구 총액", "입금 완료", "미수금 총액"])
                  and "9명" in amodel["values"] and "2,752,000원" in amodel["values"] and "2,382,000원" in amodel["values"] and "370,000원" in amodel["values"]
                  and any("윤서아" in x and "20,000원" in x for x in (amodel["sections"][0] if amodel["sections"] else [])),
                  (size3, amodel["values"] if amodel else None))

            page.click('.tab[data-tab="store"]')
            page.click("#storeSampleBtn")
            page.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(200)
            with page.expect_download() as dl:
                page.click("#storeReportPng")
            store_card = TMP / ("store_" + dl.value.suggested_filename)
            dl.value.save_as(str(store_card))
            sig4, size4, w4, h4 = png_info(store_card)
            smodel = page.evaluate("() => { const m = window.__docHelper.reportModel('store'); return m ? { labels: m.stats.map(s => s.label), values: m.stats.map(s => s.value), sections: m.sections.map(s => s.title) } : null; }")
            check("매장 리포트 카드: PNG 정상 + 상품·옵션·품절임박·악성 재고·추천 발주·알바 급여 총액·실지급 합계",
                  sig4 and size4 > 10240 and smodel is not None
                  and all(any(k in l for l in smodel["labels"]) for k in ["상품·옵션", "품절임박 · 품절", "악성 재고", "추천 발주", "알바 급여 총액", "실지급 합계"])
                  and "8개" in smodel["values"] and "1,223,010원" in smodel["values"] and "1,100,833원" in smodel["values"]
                  and "SKU" not in " ".join(smodel["labels"]),
                  (size4, smodel["labels"] if smodel else None))
            store_txt = page.inner_text('[data-panel="store"]')
            check("쉬운 용어(매장): '상품·옵션' · SKU 없음 · '발주 후 입고까지' · '여유 재고'",
                  "상품·옵션" in store_txt and "SKU" not in store_txt and "발주 후 입고까지" in store_txt and "여유 재고" in store_txt)

            page.click('.tab[data-tab="general"]')
            page.click("#xlSampleBtn")
            page.wait_for_selector("#workView:not([hidden])", timeout=6000)
            page.wait_for_timeout(200)
            page.click("#dupFindBtn")
            page.wait_for_timeout(200)
            with page.expect_download() as dl:
                page.click("#xlReportPng")
            xl_card = TMP / ("xl_" + dl.value.suggested_filename)
            dl.value.save_as(str(xl_card))
            sig5, size5, w5, h5 = png_info(xl_card)
            xmodel = page.evaluate("() => { const m = window.__docHelper.reportModel('general'); return m ? { labels: m.stats.map(s => s.label), values: m.stats.map(s => s.value), subtitle: m.subtitle } : null; }")
            check("정리 리포트 카드: PNG 정상 + 행×열·중복 건수·계산 열 합계·평균",
                  sig5 and size5 > 10240 and xmodel is not None
                  and all(any(k in l for l in xmodel["labels"]) for k in ["전체 행", "열", "중복 건수", "합계", "평균"])
                  and "14행" in xmodel["values"] and "10열" in xmodel["values"] and "4건" in xmodel["values"]
                  and "597,000" in xmodel["values"] and "59,700" in xmodel["values"],
                  (size5, xmodel["values"] if xmodel else None))

            # =========================================================
            # E. 스크린샷
            # =========================================================
            page.evaluate("localStorage.removeItem('doc-helper-large-ui')")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(3300)
            page.evaluate("window.scrollTo(0, 0)")
            page.screenshot(path=str(BASE / "preview-v6-seller.png"), full_page=True)
            check("스크린샷 preview-v6-seller.png 저장", (BASE / "preview-v6-seller.png").exists() and (BASE / "preview-v6-seller.png").stat().st_size > 50000)
            page.click("#largeUiToggle")
            page.wait_for_timeout(250)
            page.screenshot(path=str(BASE / "preview-v6-large-ui.png"), full_page=True)
            check("스크린샷 preview-v6-large-ui.png(큰 글씨 모드) 저장", (BASE / "preview-v6-large-ui.png").exists() and (BASE / "preview-v6-large-ui.png").stat().st_size > 50000)
            page.click("#largeUiToggle")
            page.wait_for_timeout(150)
            page.click('.tab[data-tab="academy"]')
            page.click("#acadSampleBtn")
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.click("#acadBankSampleBtn")
            page.wait_for_timeout(3300)
            page.evaluate("window.scrollTo(0, 0)")
            page.screenshot(path=str(BASE / "preview-v6-academy.png"), full_page=True)
            check("스크린샷 preview-v6-academy.png 저장", (BASE / "preview-v6-academy.png").exists() and (BASE / "preview-v6-academy.png").stat().st_size > 50000)

            # =========================================================
            # F. 모바일 390px 가로 스크롤 없음 (기본 모드 + 큰 글씨 모드)
            # =========================================================
            mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR")
            mpage = mctx.new_page()
            merrs = []
            mpage.on("pageerror", lambda e: merrs.append(str(e)))
            mpage.goto(URL, wait_until="domcontentloaded")
            mpage.evaluate("localStorage.removeItem('doc-helper-large-ui')")
            mpage.reload(wait_until="domcontentloaded")
            mpage.wait_for_function("window.__docHelperReady !== undefined")
            mpage.evaluate("() => window.__docHelperReady")
            overflow = {}
            mpage.click("#xlSampleBtn")
            mpage.wait_for_selector("#workView:not([hidden])", timeout=6000)
            overflow["general"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="seller"]')
            mpage.click("#sellerSampleBtn")
            mpage.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            overflow["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]')
            mpage.click("#acadSampleBtn")
            mpage.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            overflow["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]')
            mpage.click("#storeSampleBtn")
            mpage.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
            overflow["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            check("모바일 390px: 가로 스크롤 없음 (4탭 · 단계 바·안심 배지 포함)", all(v <= 0 for v in overflow.values()), overflow)
            # 큰 글씨 모드에서도
            mpage.click("#largeUiToggle")
            mpage.wait_for_timeout(200)
            overflow2 = {}
            overflow2["general"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="seller"]')
            mpage.wait_for_timeout(100)
            overflow2["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]')
            mpage.wait_for_timeout(100)
            overflow2["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]')
            mpage.wait_for_timeout(100)
            overflow2["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            check("모바일 390px 큰 글씨 모드: 가로 스크롤 없음 (4탭)", all(v <= 0 for v in overflow2.values()), overflow2)
            check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
            mctx.close()

            check("콘솔 오류 0건", len(console_errors) == 0, console_errors[:3])
            check("pageerror 0건", len(page_errors) == 0, page_errors[:3])
            ctx.close()
            browser.close()
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()
            server.wait(timeout=5)
        time.sleep(0.2)
        closed = wait_port(PORT, False, timeout=5)

    check("테스트 서버 종료 · 포트 %d 닫힘" % PORT, closed)

    passed = sum(1 for _, ok, _ in results if ok)
    failed = [(n, d) for n, ok, d in results if not ok]
    print(f"\n결과: {passed}/{len(results)} 통과")
    if failed:
        print("실패 항목:")
        for n, d in failed:
            print(" -", n, "|", d)
    (TMP / "results.json").write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
    print("임시 다운로드 폴더:", TMP)
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
