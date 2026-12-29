#!/usr/bin/env python3
"""엑셀싹 v8 검증 (Playwright + Chromium headless + openpyxl)

v8 = 클로드 v7 최종검사 지적 전체 수리:
1) 2027년 공식 수치: 최저임금 10,700원(고용노동부 고시 제2026-60호) · 4대보험 근로자 9.99%(9.9947%) 기본값 · 기준 연도 배지 · 요율 구성 안내 · 시급 미달 경고 · 옛 저장값 이전
2) 급여 안전장치: 3.3% 기본값 제거(기본 4대보험) · 3.3% 선택 시 프리랜서 경고 · 5인 이상/5인 미만 선택(5인 미만 야간가산 자동 OFF) · 연장·휴일 가산수당 미계산 + 주휴 개근 조건 안내(화면·다운로드 파일)
3) 입금 매칭 안전장치: 정확 일치만 자동 완납 · 유사매칭(1글자 오타·±허용오차·이름 불일치·2글자 오타·동명이인)은 '확인 대기' → 행별 [승인→완납] 버튼
4) 표기: 원가(건당)→원가(1개당), 진짜 순수익→예상 순이익 (세무 정산 아님) + 세무 안내, GitHub Issues → 참고용 데모
5) 큰 글씨 모드 표 잘림 수정(금액·상태 열)·칸 연결 드롭다운 글자 잘림 0·스크롤 힌트·SheetJS 0.20.3 + SRI(sha384)·LICENSE·README(CDN 메모·포트폴리오)
- 콘솔 오류 0 / pageerror 0 / 모바일 390px 가로 스크롤 0 / 테스트 서버 종료 확인
"""
import csv
import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8769
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v8test_"))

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


def write_xlsx(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for ri, row in enumerate(rows, 1):
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            c.value = v
            if isinstance(v, str):
                c.data_type = "s"
    wb.save(path)
    return path


def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(str(val))
    el.dispatch_event("input")


def acad_row(page, student):
    return page.evaluate("""(name) => {
      const tr = Array.from(document.querySelectorAll('#acadTable tbody tr'))
        .find((tr) => tr.children[1] && tr.children[1].textContent.trim().startsWith(name));
      if (!tr) return null;
      return {
        cells: Array.from(tr.children).map((td) => td.innerText.trim().replace(/\\s+/g, ' ')),
        badges: Array.from(tr.querySelectorAll('.badge')).map((b) => ({ text: b.textContent.trim(), cls: b.className, title: b.title }))
      };
    }""", student)


def acad_approve(page, student):
    return page.evaluate("""(name) => {
      const tr = Array.from(document.querySelectorAll('#acadTable tbody tr'))
        .find((tr) => tr.children[1] && tr.children[1].textContent.trim().startsWith(name));
      const b = tr && tr.querySelector('.acad-approve-btn');
      if (!b) return false;
      b.click();
      return true;
    }""", student)


def main():
    # ---------- 정적 파일 검사 (README · LICENSE) ----------
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    license_txt = (BASE / "LICENSE").read_text(encoding="utf-8") if (BASE / "LICENSE").exists() else ""
    check("LICENSE 파일 존재 · 브랜드명 포함", (BASE / "LICENSE").exists() and "엑셀싹" in license_txt, len(license_txt))
    check("README: 2027년 출처(최저임금 고시 제2026-60호·최저임금위원회·정책브리핑·복지부·입법예고) 명시",
          "제2026-60호" in readme and "minimumwage.go.kr" in readme and "korea.kr" in readme and "입법예고" in readme and "10,700" in readme)
    check("README: CDN 출처·보안 메모 + SRI 실제 확인 해시 표기", "CDN 출처 · 보안 메모" in readme and "sha384" in readme and "0.20.3" in readme)
    check("README: 포트폴리오 섹션(문제 정의·아키텍처·40~60대 UX·리스크 통제·본인 기여·테스트 지표)",
          "포트폴리오" in readme and "문제 정의" in readme and "아키텍처 선택 이유" in readme and "40~60대" in readme
          and "리스크 통제 설계" in readme and "본인 기여" in readme and "테스트 지표" in readme)
    check("README: 배포 명령에 LICENSE 포함", "git add index.html README.md LICENSE preview*.png" in readme)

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
    att_night_under5 = write_xlsx(TMP / "att_night.xlsx", [
        ["이름", "날짜", "출근", "퇴근", "휴게(분)"],
        ["야간알바", "2027-01-04", "22:00", "04:00", 60],
    ])
    acad_students = write_csv(TMP / "v8_students.csv", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["윤서아", "윤정아", "010-3000-0001", "320000", "0"],
        ["김서연", "이정은", "010-3000-0002", "310000", "0"],
        ["박지훈", "박미경", "010-3000-0003", "300000", "0"],
    ])
    acad_bank_typo = write_csv(TMP / "v8_bank_typo.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2027-01-03 09:00", "윤서야", "320000", "수강료"],   # 1글자 오타 → 확인 대기
        ["2027-01-03 09:10", "이정은", "310000", "수강료"],   # 정확 일치 → 자동 완납
        ["2027-01-03 09:20", "홍길동", "300000", "수강료"],   # 이름 불일치 + 금액 유일 후보 → 확인 대기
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
            page.wait_for_timeout(300)
            check("SheetJS CDN 로드 성공", page.evaluate("() => window.__docHelperReady") is True)

            # ---------- SheetJS 0.20.3 + SRI ----------
            sheets = page.evaluate("""() => Array.from(document.querySelectorAll('script[src*="xlsx"]')).map((s) => ({ src: s.src, integrity: s.integrity, cross: s.crossOrigin }))""")
            check("SheetJS 0.20.3(공식 CDN) 1순위 · sha384 SRI + crossOrigin=anonymous 적용",
                  len(sheets) >= 1 and "cdn.sheetjs.com/xlsx-0.20.3" in sheets[0]["src"]
                  and sheets[0]["integrity"].startswith("sha384-") and len(sheets[0]["integrity"]) > 30 and sheets[0]["cross"] == "anonymous",
                  sheets)

            # ---------- 1) 2027년 공식 수치 ----------
            page.click('.tab[data-tab="store"]')
            page.click("#storeSampleBtn")
            page.wait_for_selector("#storePayResult:not([hidden])")
            page.wait_for_timeout(250)
            check("기본 시급 10,700원 (2027년 최저임금) · 4대보험 9.99% · 기본 급여형태 4ins · 기본 5인 이상",
                  page.input_value("#storeWage") == "10700" and page.input_value("#storeInsRate") == "9.99"
                  and page.input_value("#storePayType") == "4ins" and page.input_value("#storeSizeSel") == "5plus",
                  (page.input_value("#storeWage"), page.input_value("#storeInsRate"), page.input_value("#storePayType"), page.input_value("#storeSizeSel")))
            check("2027 기준 배지: '2027년 최저임금 기준 · 시급 10,700원 (고용노동부 고시 제2026-60호)'",
                  "2027년 최저임금 기준" in page.inner_text("#storeWageYearBadge") and "10,700" in page.inner_text("#storeWageYearBadge")
                  and "제2026-60호" in page.inner_text("#storeWageYearBadge"), page.inner_text("#storeWageYearBadge"))
            check("2027 4대보험 배지 + 요율 구성 안내(국민연금 5.0·건강보험 3.595·장기요양 0.4997·고용보험 0.9 = 9.9947%, 고용보험 인상안 미확정 명시)",
                  "2027년 4대보험 근로자 요율 기준" in page.inner_text("#storeInsYearBadge")
                  and "국민연금 5.0%" in page.inner_text("#storeInsBreakdown") and "건강보험 3.595%" in page.inner_text("#storeInsBreakdown")
                  and "장기요양 0.4997%" in page.inner_text("#storeInsBreakdown") and "고용보험 0.9%" in page.inner_text("#storeInsBreakdown")
                  and "9.9947%" in page.inner_text("#storeInsBreakdown") and "인상안" in page.inner_text("#storeInsBreakdown")
                  and "미확정" in page.inner_text("#storeInsBreakdown"), page.inner_text("#storeInsBreakdown"))
            check("샘플 급여 2027 기준: 지급 1,223,010 · 실지급 1,100,833 (4대보험 9.99% 기본)",
                  page.inner_text("#storeStatGross") == "1,223,010" and page.inner_text("#storeStatNet") == "1,100,833",
                  (page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet")))
            # 시급을 10,320원(2026년)으로 바꾸면 경고 + 직접 수정 가능
            fill(page, "#storeWage", "10320")
            page.wait_for_timeout(150)
            check("시급을 10,320원(2026년 기준)으로 직접 수정 가능 + 2027년 최저임금 미달 경고 표시",
                  page.input_value("#storeWage") == "10320" and page.is_visible("#storeWageWarn")
                  and "10,700" in page.inner_text("#storeWageWarn"), page.inner_text("#storeWageWarn"))
            fill(page, "#storeWage", "10700")
            page.wait_for_timeout(150)
            check("시급 10,700원 복귀 → 경고 숨김", page.is_hidden("#storeWageWarn"))

            # ---------- 2) 3.3% 기본값 제거 + 프리랜서 경고 ----------
            opts = page.eval_on_selector("#storePayType", "el => Array.from(el.options).map(o => o.value + ':' + o.textContent.trim())")
            check("급여 형태 옵션 순서: 4대보험(기본) → 3.3%(프리랜서 계약 전용) → 공제 없음",
                  len(opts) == 3 and opts[0].startswith("4ins:") and opts[1].startswith("33:") and opts[2].startswith("none:")
                  and "프리랜서 계약 전용" in opts[1], opts)
            check("기본(4대보험): 3.3% 경고 숨김 · 요율 칸 표시", page.is_hidden("#storePay33Warn") and page.is_visible("#storeInsField"))
            page.select_option("#storePayType", "33")
            page.wait_for_timeout(150)
            check("3.3% 선택 시 경고 문구 표시: '※ 일반 아르바이트·근로자는 3.3% 적용 시 법적 분쟁 소지가 있습니다. (프리랜서 계약 전용)'",
                  page.is_visible("#storePay33Warn")
                  and "일반 아르바이트·근로자는 3.3% 적용 시 법적 분쟁 소지가 있습니다. (프리랜서 계약 전용)" in page.inner_text("#storePay33Warn")
                  and page.is_hidden("#storeInsField") and page.is_disabled("#storeInsRate"), page.inner_text("#storePay33Warn")[:120])
            page.select_option("#storePayType", "4ins")
            page.wait_for_timeout(150)

            # ---------- 5인 이상/5인 미만 ----------
            notice5 = page.inner_text("#storeSizeNotice")
            check("기본 5인 이상: 눈에 띄는 안내 배지 — '연장·휴일 가산수당을 계산하지 않습니다' + '주휴수당 개근 조건 별도 확인'",
                  "5인 이상 사업장" in notice5 and "연장·휴일 가산수당을 계산하지 않습니다" in notice5
                  and "주휴수당 개근 조건 별도 확인" in notice5 and "notice-alert" in (page.get_attribute("#storeSizeNotice", "class") or ""), notice5[:120])
            page.select_option("#storeSizeSel", "under5")
            page.wait_for_timeout(200)
            check("5인 미만 선택: 야간 1.5배 체크박스 자동 OFF·비활성화 + 안내 표시",
                  page.eval_on_selector("#storeNightChk", "e => e.disabled === true && e.checked === false")
                  and "5인 미만" in page.inner_text("#storeSizeNotice") and "야간 1.5배 가산을 자동으로 껐습니다" in page.inner_text("#storeSizeNotice"),
                  (page.eval_on_selector("#storeNightChk", "e => [e.disabled, e.checked]"), page.inner_text("#storeSizeNotice")[:100]))
            check("5인 미만: 요약이 '5인 미만'·'야간 가산 없음'으로 바뀌고 지급 총액에서 야간가산 제외(1,213,380원)",
                  "5인 미만" in page.inner_text("#storePayNote") and "야간 가산 없음" in page.inner_text("#storePayNote")
                  and page.inner_text("#storeStatGross") == "1,213,380" and page.inner_text("#storeStatNet") == "1,092,165",
                  (page.inner_text("#storePayNote"), page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet")))
            page.select_option("#storeSizeSel", "5plus")
            page.wait_for_timeout(200)
            check("5인 이상으로 복귀: 야간 체크박스 재활성화·이전 상태 복원 · 지급 1,223,010원 복귀",
                  page.eval_on_selector("#storeNightChk", "e => e.disabled === false && e.checked === true")
                  and page.inner_text("#storeStatGross") == "1,223,010", page.eval_on_selector("#storeNightChk", "e => [e.disabled, e.checked]"))

            # 다운로드 파일에 주의 표시
            with page.expect_download() as dl:
                page.click("#storeDlPayXlsx")
            pay_x = TMP / dl.value.suggested_filename
            dl.value.save_as(str(pay_x))
            wb = openpyxl.load_workbook(pay_x)
            cond = [[c.value for c in row] for row in wb["계산조건"].iter_rows() if any(c.value is not None for c in row)]
            sum_rows = [[c.value for c in row] for row in wb["급여요약"].iter_rows() if any(c.value is not None for c in row)]
            cond_map = {r[0]: r[1] for r in cond if r and r[0]}
            check("급여대장 .xlsx 계산조건: 기준 연도 2027 · 시급 10,700 · 4대보험 9.99 · 사업장 규모 5인 이상 · 주의(연장·휴일 가산수당 미계산)",
                  "2027년 기준" in str(cond_map.get("기준 연도")) and cond_map.get("시급") == 10700 and cond_map.get("4대보험 요율(%)") == 9.99
                  and cond_map.get("사업장 규모") == "5인 이상" and "연장·휴일 가산수당 미계산" in str(cond_map.get("주의")),
                  cond_map)
            check("급여대장 .xlsx 급여요약 맨 아래 '주의' 행(연장·휴일 가산수당 미계산 · 주휴수당 개근 조건 별도 확인)",
                  sum_rows[-1][0] == "주의" and "연장·휴일 가산수당 미계산" in str(sum_rows[-1][1]) and "개근 조건" in str(sum_rows[-1][1]),
                  sum_rows[-1])

            # 야간 근무 1건으로 5인 미만 계산 차이 확인
            page.set_input_files("#storeAttInput", str(att_night_under5))
            page.wait_for_timeout(300)
            rows_5plus = page.evaluate("() => Array.from(document.querySelectorAll('#storePayTable tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))")
            check("5인 이상 야간 22:00~04:00(휴게 60분): 근무 5.0h · 야간가산 26,750 · 지급 80,250 · 공제 8,016 · 실지급 72,234",
                  len(rows_5plus) == 1 and rows_5plus[0][2:] == ["5.0", "53,500", "0", "26,750", "80,250", "8,016", "72,234"], rows_5plus)
            page.select_option("#storeSizeSel", "under5")
            page.wait_for_timeout(200)
            rows_under5 = page.evaluate("() => Array.from(document.querySelectorAll('#storePayTable tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))")
            check("5인 미만 선택 시 같은 기록: 야간가산 0 · 지급 53,500 · 공제 5,344 · 실지급 48,156",
                  len(rows_under5) == 1 and rows_under5[0][2:] == ["5.0", "53,500", "0", "0", "53,500", "5,344", "48,156"], rows_under5)
            page.select_option("#storeSizeSel", "5plus")
            page.wait_for_timeout(150)

            # ---------- 옛 저장값 이전 (v7 → v8) ----------
            old_settings = {
                "seller": {"feeRate": "5", "vatRate": "10", "vatMode": "included", "shipCost": "2500", "unitCost": "12000", "carrier": "cj", "costMap": {}},
                "academy": {"name": "대진PT", "sessions": "8", "absentMode": "carry", "discount": "10", "tpl": "x", "keywords": "어머님", "smsFormat": "aligo", "amountTol": "1000", "typo2": False},
                "store": {"days": "30", "wage": "10320", "lead": "10", "safety": "7", "payType": "33", "insRate": "9.4", "night": True, "holiday": True},
            }
            page.evaluate("(s) => localStorage.setItem('doc-helper-settings-v1', JSON.stringify(s))", old_settings)
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.wait_for_timeout(250)
            check("v7 옛 기본값(10,320·9.4·3.3%) 저장 → v8 로드 시 2027 기본값(10,700·9.99·4ins·5plus)으로 자동 이전",
                  page.input_value("#storeWage") == "10700" and page.input_value("#storeInsRate") == "9.99"
                  and page.input_value("#storePayType") == "4ins" and page.input_value("#storeSizeSel") == "5plus",
                  (page.input_value("#storeWage"), page.input_value("#storeInsRate"), page.input_value("#storePayType"), page.input_value("#storeSizeSel")))
            # 사용자가 직접 바꾼 값은 유지
            page.evaluate("(s) => localStorage.setItem('doc-helper-settings-v1', JSON.stringify(s))", {
                **old_settings, "store": {**old_settings["store"], "wage": "11500", "rateYear": "2027", "storeSize": "under5"}
            })
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.wait_for_timeout(200)
            check("사용자가 직접 바꾼 시급(11,500원)·5인 미만 설정은 유지",
                  page.input_value("#storeWage") == "11500" and page.input_value("#storeSizeSel") == "under5",
                  (page.input_value("#storeWage"), page.input_value("#storeSizeSel")))
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.wait_for_timeout(250)

            # ---------- 3) 입금 매칭 안전장치 ----------
            page.click('.tab[data-tab="academy"]')
            page.set_input_files("#acadFileInput", str(acad_students))
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(acad_bank_typo))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('입금 3건')", timeout=6000)
            page.wait_for_timeout(200)
            r_yoon = acad_row(page, "윤서아")
            r_kim = acad_row(page, "김서연")
            r_park = acad_row(page, "박지훈")
            check("정확 일치(이정은→김서연 310,000)만 자동 완납 — 입금 확인 310,000 · 미수금 620,000",
                  r_kim is not None and "완납" in r_kim["cells"][10] and page.inner_text("#acadStatPaid") == "310,000"
                  and page.inner_text("#acadStatUnpaid") == "620,000",
                  (r_kim["cells"][9:11] if r_kim else None, page.inner_text("#acadStatPaid"), page.inner_text("#acadStatUnpaid")))
            check("1글자 오타(윤서야→윤서아): 자동 완납 안 함 — '확인 대기' 상태 · 입금 0 · '승인→완납' 버튼",
                  r_yoon is not None and "확인 대기" in r_yoon["cells"][10] and "승인→완납" in r_yoon["cells"][10] and r_yoon["cells"][9] == "0",
                  r_yoon["cells"][9:11] if r_yoon else None)
            check("이름 불일치 + 금액 유일 후보(홍길동 300,000→박지훈): 확인 대기 · 자동 완납 안 함 · 툴팁 '이름 불일치 · 금액 근사 일치'",
                  r_park is not None and "확인 대기" in r_park["cells"][10] and r_park["cells"][9] == "0"
                  and any("이름 불일치 · 금액 근사 일치" in b["title"] for b in r_park["badges"]),
                  (r_park["cells"][9:11] if r_park else None, [b["title"] for b in r_park["badges"]] if r_park else None))
            summary = page.inner_text("#acadMatchSummary")
            check("요약: '입금 3건 중 1건 매칭 · 미납·부분납 0명 · 확인 대기 2건' + 승인 안내",
                  "입금 3건 중 1건 매칭" in summary and "미납·부분납 0명" in summary and "확인 대기 2건" in summary and "승인→완납" in summary, summary)
            check("확인 대기 2건이 미납·부분납(미수금 문자 명단)에서 제외됨 — 미납·부분납 0명",
                  page.inner_text("#acadStatMiss") == "0", page.inner_text("#acadStatMiss"))
            pending_list = page.inner_text("#acadPendingList")
            check("은행 카드 확인 대기 목록에 윤서야 320,000 · 홍길동 300,000 + [승인→완납] 버튼 2개",
                  "윤서야" in pending_list and "홍길동" in pending_list and page.eval_on_selector_all("#acadPendingList .acad-approve-btn", "els => els.length") == 2,
                  pending_list[:120])
            # 미수금 문자 명단은 승인 전 확인 대기자를 빼고 미납·부분납만 → 현재 0명
            check("미수금 문자 안내: 승인 전 확인 대기 2명은 미수금 명단에 없음(미수금 0명)",
                  "미수금(미납·부분납) 없음" in page.inner_text("#acadUnpaidSmsNote"), page.inner_text("#acadUnpaidSmsNote"))

            ok1 = acad_approve(page, "윤서아")
            page.wait_for_timeout(200)
            r_yoon = acad_row(page, "윤서아")
            check("윤서아 행 [승인→완납] 클릭 → 완납 320,000 반영 · 입금 630,000 · '유사매칭(확인 권장)' 배지 + 툴팁",
                  ok1 and "완납" in r_yoon["cells"][10] and r_yoon["cells"][9] == "320,000"
                  and page.inner_text("#acadStatPaid") == "630,000"
                  and any(b["text"] == "유사매칭(확인 권장)" and "실제 입금자명: 윤서야" in b["title"] and "이름 1글자 차이" in b["title"] for b in r_yoon["badges"]),
                  (r_yoon["cells"][9:11], page.inner_text("#acadStatPaid"), [b["text"] for b in r_yoon["badges"]]))
            check("윤서아 승인 후 요약: 확인 대기 1건 · 유사매칭(확인 권장) 1명",
                  "확인 대기 1건" in page.inner_text("#acadMatchSummary") and "유사매칭(확인 권장) 1명" in page.inner_text("#acadMatchSummary"),
                  page.inner_text("#acadMatchSummary"))
            ok2 = acad_approve(page, "박지훈")
            page.wait_for_timeout(200)
            r_park = acad_row(page, "박지훈")
            check("박지훈 행 [승인→완납] 클릭 → 완납 300,000 · 입금 930,000 · 미수금 0 · 확인 대기 0건",
                  ok2 and "완납" in r_park["cells"][10] and page.inner_text("#acadStatPaid") == "930,000"
                  and page.inner_text("#acadStatUnpaid") == "0" and "확인 대기" not in page.inner_text("#acadMatchSummary"),
                  (r_park["cells"][9:11], page.inner_text("#acadStatPaid"), page.inner_text("#acadMatchSummary")))
            check("승인 후 확인 대기 목록 비고 [승인→완납] 버튼 0개",
                  page.eval_on_selector_all(".acad-approve-btn", "els => els.length") == 0)

            # ---------- 4) 표기 오해 제거 ----------
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(200)
            seller_txt = page.inner_text('[data-panel="seller"]')
            seller_html = page.evaluate("document.querySelector('[data-panel=\"seller\"]').innerHTML")
            check("셀러 라벨 '원가 (1개당 · 원)' · '원가(건당)' 문자열 0건", "원가 (1개당 · 원)" in seller_txt and "원가(건당)" not in seller_txt, "원가(건당)" in seller_txt)
            stat_label = page.evaluate("document.querySelector('#sellerStatProfit').closest('.stat').querySelector('.stat-label').textContent.trim()")
            check("'진짜 순수익' 문자열 0건 · 통계 라벨 '예상 순이익 (세무 정산 아님)' 표시",
                  "진짜 순수익" not in seller_txt and "예상 순이익 (세무 정산 아님)" in seller_txt and stat_label == "예상 순이익 (세무 정산 아님)", stat_label)
            check("세무 안내: 매입세액 공제·소득세·간이과세 제외 안내 표시",
                  "세무 정산이 아닙니다" in page.inner_text("#sellerTaxNote") and "매입세액 공제" in page.inner_text("#sellerTaxNote")
                  and "소득세" in page.inner_text("#sellerTaxNote") and "간이과세" in page.inner_text("#sellerTaxNote"), page.inner_text("#sellerTaxNote"))
            with page.expect_download() as dl:
                page.click("#sellerDlSettleXlsx")
            settle_x = TMP / dl.value.suggested_filename
            dl.value.save_as(str(settle_x))
            swb = openpyxl.load_workbook(settle_x)
            smap = {r[0]: r[1] for r in swb["정산요약"].iter_rows(values_only=True) if r and r[0]}
            check("정산요약 .xlsx 행 이름 '예상 순이익 (세무 정산 아님)' · '진짜 순수익' 없음 · 값 208,459",
                  smap.get("예상 순이익 (세무 정산 아님)") == 208459 and "진짜 순수익" not in smap, list(smap.keys())[:10])
            footer = page.inner_text("footer.site-footer")
            check("푸터: GitHub Issues 링크 삭제 · '참고용 데모' 안내 · 외부 링크 없음",
                  "GitHub Issues" not in footer and "참고용 데모" in footer and page.query_selector("footer.site-footer a") is None, footer[:120])

            # ---------- 5) 큰 글씨 모드 표 잘림 수정 + 스크롤 힌트 ----------
            page.click("#largeUiToggle")
            page.wait_for_timeout(500)
            info = page.evaluate("""() => {
              const out = {};
              const t = document.getElementById('sellerOrderTable');
              const w = t.closest('.table-wrap');
              out.order = { tableW: t.scrollWidth, wrapW: w.clientWidth, overflow: w.scrollWidth - w.clientWidth };
              out.tdPad = getComputedStyle(t.querySelector('td')).paddingTop;
              out.tdFont = getComputedStyle(t.querySelector('td')).fontSize;
              const sels = Array.from(document.querySelectorAll('#sellerMapList select'));
              out.selClipped = sels.filter((s) => s.scrollWidth > s.clientWidth + 1).length;
              out.selFont = sels.length ? getComputedStyle(sels[0]).fontSize : '';
              out.mapCols = getComputedStyle(document.querySelector('#sellerMapList .map-grid')).gridTemplateColumns;
              const lastTh = t.querySelector('thead th:last-child');
              const wrapRect = w.getBoundingClientRect();
              const thRect = lastTh.getBoundingClientRect();
              out.statusHeaderVisible = thRect.right <= wrapRect.right + 1 && thRect.width > 0;
              return out;
            }""")
            check("큰 글씨 모드: 통합 주문 목록 10열(금액·상태 열 포함)이 잘리지 않고 표 폭이 컨테이너 안에 들어옴(overflow ≤ 0)",
                  info["order"]["overflow"] <= 0 and info["statusHeaderVisible"] is True, info["order"])
            check("큰 글씨 모드 표 균형: compact 셀 패딩 9px · 글씨 15px (잘림 수정)",
                  info["tdPad"] == "9px" and info["tdFont"] == "15px", (info["tdPad"], info["tdFont"]))
            check("큰 글씨 모드: 칸 연결 결과 드롭다운 글자 잘림 0건 · select 15.5px",
                  info["selClipped"] == 0 and info["selFont"] == "15.5px", info)
            check("칸 연결 결과: large-ui에서 4열(각 열 ≥ 200px) 배치",
                  len(info["mapCols"].split()) == 4 and all(float(x.replace("px", "")) >= 200 for x in info["mapCols"].split()), info["mapCols"])

            # 좁은 화면(900px)에서 표가 실제로 넘칠 때 스크롤 힌트·그림자 표시
            page.set_viewport_size({"width": 900, "height": 900})
            page.wait_for_timeout(400)
            hint = page.evaluate("""() => {
              const w = document.getElementById('sellerOrderTable').closest('.table-wrap');
              const h = w.previousElementSibling; // v11: 힌트가 표 위(beforebegin)로 이동
              return { overflow: w.scrollWidth - w.clientWidth, hasHint: !!(h && h.classList.contains('table-scroll-hint')), hidden: h ? h.hidden : null, text: h ? h.textContent : '', scrollableCls: w.classList.contains('is-scrollable'), shadow: getComputedStyle(w).boxShadow };
            }""")
            check("좁은 화면에서 표가 넘칠 때: '↔ 표가 화면보다 넓어요 — 좌우로 밀어 오른쪽 금액·상태 열까지 보세요' 힌트 + is-scrollable 그림자",
                  hint["overflow"] > 0 and hint["hasHint"] is True and hint["hidden"] is False and "좌우로 밀어" in hint["text"]
                  and hint["scrollableCls"] is True and "inset" in hint["shadow"], hint)
            page.set_viewport_size({"width": 1440, "height": 900})
            page.wait_for_timeout(400)
            hint2 = page.evaluate("""() => { const w = document.getElementById('sellerOrderTable').closest('.table-wrap'); const h = w.previousElementSibling; return { overflow: w.scrollWidth - w.clientWidth, hidden: h && h.classList.contains('table-scroll-hint') ? h.hidden : null }; }""")
            check("1440px에서 표가 다 들어가면 스크롤 힌트 숨김", hint2["overflow"] <= 0 and hint2["hidden"] in (True, None), hint2)

            page.wait_for_timeout(3200)  # 토스트 사라진 뒤
            page.evaluate("window.scrollTo(0, 0)")
            page.screenshot(path=str(BASE / "preview-v8-large-ui.png"), full_page=True)
            sh = (BASE / "preview-v8-large-ui.png")
            check("스크린샷 preview-v8-large-ui.png(큰 글씨 모드) 저장 · 50KB 초과", sh.exists() and sh.stat().st_size > 50000, sh.stat().st_size if sh.exists() else None)
            page.click("#largeUiToggle")
            page.wait_for_timeout(200)

            # ---------- 모바일 390px 가로 스크롤 0 ----------
            mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR")
            mpage = mctx.new_page()
            merrs = []
            mpage.on("pageerror", lambda e: merrs.append(str(e)))
            mpage.goto(URL, wait_until="domcontentloaded")
            mpage.wait_for_function("window.__docHelperReady !== undefined")
            mpage.wait_for_timeout(600)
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
            check("모바일 390px(기본): 가로 스크롤 없음 (4탭)", all(v <= 0 for v in overflow.values()), overflow)
            mpage.click("#largeUiToggle")
            mpage.wait_for_timeout(300)
            overflow2 = {"general": mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")}
            mpage.click('.tab[data-tab="seller"]'); mpage.wait_for_timeout(150)
            overflow2["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]'); mpage.wait_for_timeout(150)
            overflow2["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]'); mpage.wait_for_timeout(150)
            overflow2["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            check("모바일 390px(큰 글씨): 가로 스크롤 없음 (4탭 · 2027 배지 줄바꿈 포함)", all(v <= 0 for v in overflow2.values()), overflow2)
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
