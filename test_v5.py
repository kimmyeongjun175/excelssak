#!/usr/bin/env python3
"""엑셀 정리 도우미 v5 검증 (Playwright + Chromium headless)

v5 신규 정확도·보안 패치 6개 검증:
1) [보안·신뢰도] CSV 수식 인젝션 방어(sanitizeCsvFormula → toCsvText) + 엑셀 에러 문자열 정제(normalizeCellValue)
2) [급여 정확도] storeBuildPay 야간(22~06) 휴게시간 비례 차감 — 22:00~04:00·휴게 60분 → 야간 5.0h
3) [셀러] sellerVatMode(포함가/별도가) 드롭다운 + sellerCalc 분기 + 저장/복원 + 이벤트 연결
4) [학원] isEditDist1 + acadMatchPayments 3차 패스 — 1글자 오타 입금자명 자동 매칭 + 유사매칭 안내
5) [주소] normalizeAddress 선두 5자리 우편번호 제거
6) [UX] sellerCostSearch 원가표 검색 필터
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

# 헤드리스 Chromium이 요구하는 시스템 라이브러리(NSS 등) 경로
_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8767
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v5test_"))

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


def visible_cost_rows(page):
    return page.evaluate("""() => Array.from(document.querySelectorAll('#sellerCostTable tbody tr'))
      .filter((tr) => !tr.hidden)
      .map((tr) => tr.children[0].textContent.trim() + (tr.children[1].textContent.trim() !== '—' ? ' | ' + tr.children[1].textContent.trim() : ''))""")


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
    # 1) CSV 수식 인젝션·엑셀 에러 문자열 혼합 CSV
    formula_csv = TMP / "formula_errors.csv"
    with open(formula_csv, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["값", "비고"])
        w.writerow(["=1+1", "수식등호"])
        w.writerow(["+010-1234-5678", "플러스"])
        w.writerow(["-2+3", "마이너스"])
        w.writerow(["@SUM(1+1)", "골뱅이"])
        w.writerow(["\t=1+1", "탭시작"])
        w.writerow(["#N/A", "에러"])
        w.writerow(["#REF!", "에러"])
        w.writerow(["#DIV/0!", "에러"])
        w.writerow(["#VALUE!", "에러"])
        w.writerow(["#NAME?", "에러"])
        w.writerow(["#NUM!", "에러"])
        w.writerow(["#NULL!", "에러"])
        w.writerow(["정상", "값"])

    # 2) 야간 근무 22:00~04:00 · 휴게 60분
    night_att = write_csv(TMP / "night_att.csv", [
        ["이름", "날짜", "출근", "퇴근", "휴게(분)"],
        ["야간알바", "2026-12-01", "22:00", "04:00", "60"],
    ])

    # 3) 셀러 부가세 110,000원 1건
    vat_order = write_csv(TMP / "vat_order.csv", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["A-1", "김민수", "01012345678", "서울시 강남구 테헤란로 1", "무선마우스", "1", "110000"],
    ])

    # 4) 학원 수강생 2명 + 1글자 오타 입금
    acad_students = write_csv(TMP / "acad_students.csv", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-2222-1111", "300000", "0"],
        ["윤서아", "윤정아", "010-7777-8888", "320000", "0"],
    ])
    acad_bank = write_csv(TMP / "acad_bank_typo.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-26 10:12", "이정은", "300000", "12월 수강료"],
        ["2026-12-27 09:15", "윤서야", "320000", "수강료"],
    ])

    # 5) 우편번호가 붙은 같은 주소 3표기
    addr_csv = write_csv(TMP / "addr_postcode.csv", [
        ["주문번호", "주소"],
        ["A-1", "06236 서울특별시 강남구 테헤란로 152"],
        ["A-2", "서울 강남구 테헤란로 152"],
        ["A-3", "[06236] 서울 강남구 테헤란로 152"],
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
            # 1) CSV 수식 인젝션 방어 + 엑셀 에러 문자열 정제
            # =========================================================
            page.set_input_files("#xlFileInput", str(formula_csv))
            page.wait_for_selector("#workView:not([hidden])", timeout=8000)
            page.wait_for_timeout(200)
            xl_data = page.evaluate("() => window.__docHelper.xl.data")
            check("업로드: 데이터 13행 로드", len(xl_data) == 13, len(xl_data))
            check("normalizeCellValue: '=1+1'·'+010…'·'-2+3'·'@SUM…'·탭시작 값은 그대로 유지(엑셀 에러 아님)",
                  xl_data[0][0] == "=1+1" and xl_data[1][0] == "+010-1234-5678" and xl_data[2][0] == "-2+3"
                  and xl_data[3][0] == "@SUM(1+1)" and xl_data[4][0] == "\t=1+1",
                  xl_data[:5])
            errs = ["#N/A", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#NULL!"]
            check("normalizeCellValue: 엑셀 에러 문자열 7종 모두 빈칸('')으로 정제",
                  all(xl_data[5 + i][0] == "" for i in range(7)), [xl_data[5 + i][0] for i in range(7)])
            check("normalizeCellValue: 정상 값('정상')은 유지",
                  xl_data[12][0] == "정상", xl_data[12])
            leftover = page.evaluate("""() => window.__docHelper.xl.data.flat().filter((c) => ['#N/A','#REF!','#DIV/0!','#VALUE!','#NAME?','#NUM!','#NULL!'].includes(String(c).trim().toUpperCase())).length""")
            check("업로드 데이터 전체에 엑셀 에러 문자열 0건", leftover == 0, leftover)

            with page.expect_download() as dl:
                page.click("#xlDlCsvBtn")
            csv_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(csv_path))
            with open(csv_path, encoding="utf-8-sig", newline="") as f:
                csv_text = f.read()
            csv_lines = csv_text.split("\r\n")
            check("CSV 다운로드: '=1+1' → \"'=1+1\" (앞 작은따옴표)", csv_lines[1].startswith("'=1+1"), csv_lines[1])
            check("CSV 다운로드: '+010-1234-5678' → \"'+010-1234-5678\"", csv_lines[2].startswith("'+010-1234-5678"), csv_lines[2])
            check("CSV 다운로드: '-2+3' → \"'-2+3\"", csv_lines[3].startswith("'-2+3"), csv_lines[3])
            check("CSV 다운로드: '@SUM(1+1)' → \"'@SUM(1+1)\"", csv_lines[4].startswith("'@SUM(1+1)"), csv_lines[4])
            check("CSV 다운로드: 탭으로 시작하는 셀 → \"'\\t=1+1\"", csv_lines[5].startswith("'\t=1+1"), repr(csv_lines[5]))
            check("CSV 다운로드: 엑셀 에러 셀은 빈칸으로 저장(7행)", all(csv_lines[6 + i] == ",에러" for i in range(7)),
                  csv_lines[6:13])
            check("CSV 다운로드: 정상 행은 그대로", csv_lines[13] == "정상,값", csv_lines[13])

            # =========================================================
            # 2) 야간시간 휴게 비례 차감 — 22:00~04:00·휴게 60분 → 야간 5.0h
            # =========================================================
            page.click('.tab[data-tab="store"]')
            page.set_input_files("#storeAttInput", str(night_att))
            page.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            day_rows = page.evaluate("""() => Array.from(document.querySelectorAll('#storeDayTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            check("야간 근무 1건 일별 상세: 근무 5.0h", len(day_rows) == 1 and day_rows[0][2] == "5.0h", day_rows)
            check("v5 핵심: 22:00~04:00·휴게 60분 → 야간 5.0h (기존 6.0h 버그 수정)", len(day_rows) == 1 and day_rows[0][3] == "5.0h", day_rows)
            check("급여 요약 총 근무시간 5.0h", page.inner_text("#storeStatHours") == "5.0", page.inner_text("#storeStatHours"))
            # v8 2027 기본값: 기본급 5h×10,700=53,500 + 야간가산 5h×10,700×0.5=26,750 = 80,250 (주휴 없음: 주 5h<15h)
            check("v8 지급 총액 80,250 (기본급 53,500 + 야간가산 26,750)", page.inner_text("#storeStatGross") == "80,250", page.inner_text("#storeStatGross"))
            pay_rows = page.evaluate("""() => Array.from(document.querySelectorAll('#storePayTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            check("v8 급여대장: 근무시간 5.0 · 기본급 53,500 · 야간가산 26,750 · 공제 8,016 · 실지급 72,234",
                  len(pay_rows) == 1 and pay_rows[0][2] == "5.0" and pay_rows[0][3] == "53,500" and pay_rows[0][5] == "26,750" and pay_rows[0][7] == "8,016" and pay_rows[0][8] == "72,234", pay_rows)

            # =========================================================
            # 3) 셀러 부가세 기준(포함가/별도가)
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.set_input_files("#sellerFileInput", str(vat_order))
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            check("부가세 기준 드롭다운 존재 · 기본값 included", page.query_selector("#sellerVatMode") is not None
                  and page.input_value("#sellerVatMode") == "included", page.input_value("#sellerVatMode") if page.query_selector("#sellerVatMode") else None)
            check("옵션 라벨: 포함가/별도가", page.eval_on_selector("#sellerVatMode", "e => Array.from(e.options).map(o => o.value + ':' + o.textContent.trim())")
                  == ["included:판매가에 포함", "excluded:별도 계산 (추가)"],
                  page.eval_on_selector("#sellerVatMode", "e => Array.from(e.options).map(o => o.textContent.trim())"))
            check("매출 110,000 · 포함가: 부가세 10,000 · 순수익 80,000",
                  page.inner_text("#sellerCalcVat") == "10,000" and page.inner_text("#sellerCalcProfit") == "80,000",
                  (page.inner_text("#sellerCalcVat"), page.inner_text("#sellerCalcProfit")))
            page.select_option("#sellerVatMode", "excluded")
            page.wait_for_timeout(150)
            check("매출 110,000 · 별도가: 부가세 11,000 · 순수익 79,000",
                  page.inner_text("#sellerCalcVat") == "11,000" and page.inner_text("#sellerCalcProfit") == "79,000",
                  (page.inner_text("#sellerCalcVat"), page.inner_text("#sellerCalcProfit")))
            prod_rows = page.evaluate("""() => Array.from(document.querySelectorAll('#sellerProductTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            check("상품별 요약도 별도가 부가세 11,000 반영", len(prod_rows) == 1 and prod_rows[0][6] == "11,000", prod_rows)
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("localStorage seller.vatMode = 'excluded' 저장", stored["seller"].get("vatMode") == "excluded", stored["seller"].get("vatMode"))

            # 설정 백업 → 초기화 → 복원으로 vatMode 유지 확인
            with page.expect_download() as dl:
                page.click("#sellerSettingsExport")
            backup_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(backup_path))
            backup_obj = json.loads(backup_path.read_text(encoding="utf-8"))
            check("설정 백업 JSON에 vatMode 포함", backup_obj["seller"].get("vatMode") == "excluded", backup_obj["seller"].get("vatMode"))
            page.click("#sellerSettingsReset")
            page.wait_for_timeout(150)
            check("셀러 설정 초기화 → vatMode 'included' 복귀", page.input_value("#sellerVatMode") == "included")
            page.set_input_files("#settingsImportInput", str(backup_path))
            page.wait_for_function("document.getElementById('toast').textContent.includes('복원했습니다')", timeout=5000)
            page.wait_for_timeout(150)
            check("설정 복원 → vatMode 'excluded' · 별도가 부가세 11,000 재계산",
                  page.input_value("#sellerVatMode") == "excluded" and page.inner_text("#sellerCalcVat") == "11,000",
                  (page.input_value("#sellerVatMode"), page.inner_text("#sellerCalcVat")))

            # 새로고침 후에도 드롭다운 값 유지
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.click('.tab[data-tab="seller"]')
            page.wait_for_timeout(100)
            check("새로고침 후 vatMode 'excluded' 유지", page.input_value("#sellerVatMode") == "excluded", page.input_value("#sellerVatMode"))
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(150)
            check("샘플(529,000) 별도가: 부가세 52,900 · 순수익 203,650",
                  page.inner_text("#sellerCalcVat") == "52,900" and page.inner_text("#sellerStatProfit") == "203,650",
                  (page.inner_text("#sellerCalcVat"), page.inner_text("#sellerStatProfit")))
            page.select_option("#sellerVatMode", "included")
            page.wait_for_timeout(150)
            check("샘플(529,000) 포함가 복귀: 부가세 48,091 · 순수익 208,459",
                  page.inner_text("#sellerCalcVat") == "48,091" and page.inner_text("#sellerStatProfit") == "208,459",
                  (page.inner_text("#sellerCalcVat"), page.inner_text("#sellerStatProfit")))

            # =========================================================
            # 4) 학원 1글자 오타 입금자명 자동 매칭 (3차 패스) + 유사매칭 안내
            # =========================================================
            page.click('.tab[data-tab="academy"]')
            page.set_input_files("#acadFileInput", str(acad_students))
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(acad_bank))
            page.wait_for_function("document.getElementById('acadBankNote').textContent.includes('입금 2건')", timeout=6000)
            page.wait_for_timeout(150)
            check("v8: 정확 일치 1건(김서연 300,000) 자동 반영 · 오타 1건(윤서야)은 확인 대기 — 입금 300,000 · 미수금 320,000 · 미납 0명",
                  page.inner_text("#acadStatPaid") == "300,000" and page.inner_text("#acadStatUnpaid") == "320,000"
                  and page.inner_text("#acadStatMiss") == "0",
                  (page.inner_text("#acadStatPaid"), page.inner_text("#acadStatUnpaid"), page.inner_text("#acadStatMiss")))
            arows = page.evaluate("""() => Array.from(document.querySelectorAll('#acadTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            by_name = {r[1].replace("형제", "").strip(): r for r in arows}
            check("정확 일치(이정은→김서연): 완납 · 유사매칭 배지 없음",
                  "완납" in by_name.get("김서연", [""] * 11)[10] and "유사매칭" not in by_name.get("김서연", [""] * 11)[10],
                  by_name.get("김서연"))
            check("1글자 오타(윤서야→윤서아) v8: 자동 완납 안 함 — '확인 대기' + [승인→완납] 버튼 · 입금 0",
                  "확인 대기" in by_name.get("윤서아", [""] * 11)[10] and "승인→완납" in by_name.get("윤서아", [""] * 11)[10]
                  and by_name.get("윤서아", [""] * 11)[9] == "0",
                  by_name.get("윤서아"))
            summary = page.inner_text("#acadMatchSummary")
            check("매칭 요약에 확인 대기 1건 안내", "확인 대기 1건" in summary and "유사매칭은 자동 완납하지 않습니다" in summary, summary)
            ok_btn = page.evaluate("""() => {
              const tr = Array.from(document.querySelectorAll('#acadTable tbody tr')).find((tr) => tr.children[1].textContent.trim().startsWith('윤서아'));
              const b = tr && tr.querySelector('.acad-approve-btn'); if (!b) return false; b.click(); return true;
            }""")
            page.wait_for_timeout(200)
            arows = page.evaluate("""() => Array.from(document.querySelectorAll('#acadTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            by_name = {r[1].replace("형제", "").strip(): r for r in arows}
            check("윤서아 [승인→완납] 후: 입금 620,000 · 미수금 0 · 완납 + '유사매칭(확인 권장)' 배지",
                  ok_btn and page.inner_text("#acadStatPaid") == "620,000" and page.inner_text("#acadStatUnpaid") == "0"
                  and "완납" in by_name.get("윤서아", [""] * 11)[10] and "유사매칭" in by_name.get("윤서아", [""] * 11)[10]
                  and by_name.get("윤서아", [""] * 11)[9] == "320,000",
                  (ok_btn, page.inner_text("#acadStatPaid"), by_name.get("윤서아")))

            # =========================================================
            # 5) 주소 정규화 — 선두 5자리 우편번호 제거
            # =========================================================
            page.click('.tab[data-tab="general"]') if page.query_selector('.tab[data-tab="general"]') else None
            page.set_input_files("#xlFileInput", str(addr_csv))
            page.wait_for_selector("#workView:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            page.select_option("#dupModeSel", "addr")
            page.wait_for_timeout(100)
            page.select_option("#dupColSel", "1")
            page.click("#dupFindBtn")
            page.wait_for_timeout(150)
            dup_text = page.inner_text("#dupResult")
            check("우편번호 3표기가 같은 주소로 묶임 → 중복 2건 · 1묶음 · 3회",
                  "중복 2건 · 1묶음" in dup_text and "3회" in dup_text, dup_text.replace("\n", " ")[:140])
            check("주소 열 스마트 주소 기준 표시", "스마트 주소 정규화 기준: 주소" in dup_text, dup_text[:100])

            # =========================================================
            # 6) 원가표 검색 필터
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(150)
            check("원가표 검색 입력칸 존재", page.query_selector("#sellerCostSearch") is not None)
            all_rows = visible_cost_rows(page)
            check("검색 전 원가표 9행 표시", len(all_rows) == 9, len(all_rows))
            fill(page, "#sellerCostSearch", "무선")
            page.wait_for_timeout(120)
            vis = visible_cost_rows(page)
            check("'무선' 검색 → 무선마우스 관련 3행만 표시",
                  len(vis) == 3 and all("무선" in v for v in vis), vis)
            fill(page, "#sellerCostSearch", "화이트")
            page.wait_for_timeout(120)
            vis = visible_cost_rows(page)
            check("'화이트' 검색 → 1행(무선마우스 | 화이트)", vis == ["무선마우스 | 화이트"], vis)
            fill(page, "#sellerCostSearch", "없는상품")
            page.wait_for_timeout(120)
            check("없는 검색어 → 표시 행 0", len(visible_cost_rows(page)) == 0, visible_cost_rows(page))
            fill(page, "#sellerCostSearch", "")
            page.wait_for_timeout(120)
            check("검색어 지우면 9행 복귀", len(visible_cost_rows(page)) == 9, len(visible_cost_rows(page)))
            # 검색 중 원가 입력 → 재렌더 후에도 필터 유지
            fill(page, "#sellerCostSearch", "무선")
            page.wait_for_timeout(120)
            page.evaluate("""() => {
              const inp = Array.from(document.querySelectorAll('#sellerCostTable input[data-cost-product]'))
                .find((i) => i.getAttribute('data-cost-product') === '무선마우스 | 블랙');
              inp.value = '4000';
              inp.dispatchEvent(new Event('input', { bubbles: true }));
            }""")
            page.wait_for_timeout(150)
            vis = visible_cost_rows(page)
            check("검색 중 원가 입력 → 재렌더 후에도 '무선' 필터 유지(3행) · 원가 4,000 저장",
                  len(vis) == 3 and all("무선" in v for v in vis)
                  and page.evaluate("window.__docHelper.settings.seller.costMap['무선마우스 | 블랙']") == 4000, vis)
            fill(page, "#sellerCostSearch", "")
            page.wait_for_timeout(100)

            page.wait_for_timeout(3300)  # 토스트 사라진 뒤
            page.evaluate("window.scrollTo(0, 0)")
            page.screenshot(path=str(BASE / "preview-v5-seller.png"), full_page=True)

            # ---------- 모바일 390px 가로 스크롤 없음 ----------
            mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR")
            mpage = mctx.new_page()
            merrs = []
            mpage.on("pageerror", lambda e: merrs.append(str(e)))
            mpage.goto(URL, wait_until="domcontentloaded")
            mpage.wait_for_function("window.__docHelperReady !== undefined")
            mpage.evaluate("() => window.__docHelperReady")
            overflow = {}
            mpage.click('.tab[data-tab="seller"]')
            mpage.click("#sellerSampleBtn")
            mpage.wait_for_selector("#sellerResult:not([hidden])")
            overflow["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]')
            mpage.click("#storeSampleBtn")
            mpage.wait_for_selector("#storePayResult:not([hidden])")
            overflow["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]')
            mpage.click("#acadSampleBtn")
            mpage.wait_for_selector("#acadResult:not([hidden])")
            overflow["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            check("모바일 390px: 가로 스크롤 없음 (부가세 기준 드롭다운·원가표 검색칸 포함)",
                  all(v <= 0 for v in overflow.values()), overflow)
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
