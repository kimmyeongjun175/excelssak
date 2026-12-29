#!/usr/bin/env python3
"""엑셀 정리 도우미 v4 검증 (Playwright + Chromium headless + openpyxl)

v4 신규 5개 패치 + 회귀 확인:
1) 상품별 원가표 → '상품명 | 옵션' 단위 입력·저장·계산(optKey 우선, 상품명 폴백)
2) 설정 JSON 백업(exportSettingsJson) → 초기화 → 복원(importSettingsJson) + 잘못된 JSON 거부
3) parseIntLike 확장 — "320,000원" · "2회" · "5개" · "1명" · "30분" · "3일" 파싱
4) downloadAoaXlsx 앞자리 0 보존 — openpyxl number_format == '@' 확인
5) readTableFile 다중 행 머리글 자동 감지 — 상단 제목 행이 있는 은행/POS xlsx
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

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8766
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v4test_"))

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


def write_xlsx(path, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def write_csv(path, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(r)
    return path


def read_sheet(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    return wb, ws


def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(val)
    el.dispatch_event("input")


def cost_state(page):
    return page.evaluate("""() => {
      const out = {};
      document.querySelectorAll('#sellerCostTable input[data-cost-product]').forEach((inp) => {
        const tr = inp.closest('tr');
        const badge = tr.querySelector('.js-cost-state');
        out[inp.getAttribute('data-cost-product')] = {
          value: inp.value,
          placeholder: inp.placeholder,
          badge: badge ? badge.textContent : '',
          option: tr.children[1] ? tr.children[1].textContent : ''
        };
      });
      return out;
    }""")


def fill_cost(page, key, val):
    page.evaluate("""([k, v]) => {
      const inp = Array.from(document.querySelectorAll('#sellerCostTable input[data-cost-product]'))
        .find((i) => i.getAttribute('data-cost-product') === k);
      if (!inp) throw new Error('cost input not found: ' + k);
      inp.value = v;
      inp.dispatchEvent(new Event('input', { bubbles: true }));
    }""", [key, val])
    page.wait_for_timeout(100)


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

    # ---------- 테스트용 입력 파일 만들기 ----------
    units_csv = write_csv(TMP / "units.csv", [
        ["항목", "금액"],
        ["수강료", "320,000원"],
        ["횟수", "2회"],
        ["수량", "5개"],
        ["인원", "1명"],
        ["시간", "30분"],
        ["기간", "3일"],
        ["일반", "1,234"],
        ["소수", "1.5"],
        ["제외", "3일전"],
        ["제외공백", "3원 4개"],
    ])

    # 상단 2줄 제목 + 빈 줄이 붙은 은행 거래내역 xlsx
    bank_titled = write_xlsx(TMP / "bank_titled.xlsx", [
        ["OO은행 계좌 거래내역"],
        ["조회기간", "2026-12-01 ~ 2026-12-31"],
        [],
        ["거래일시", "입금자명", "입금액", "적요"],
        ["2026-12-26 10:12", "이정은", "572,000원", "12월 수강료"],
        ["2026-12-26 11:05", "박미경", "300,000원", "12월"],
    ])
    flat_bank = write_xlsx(TMP / "flat_bank.xlsx", [
        ["거래일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:31", "최수진", "350,000원", "수강료"],
    ])
    # 상단 2줄 제목이 붙은 POS 판매 xlsx
    pos_titled = write_xlsx(TMP / "pos_titled.xlsx", [
        ["포스 매출 집계"],
        ["매장", "시흥점", "기간", "2026-12-01~2026-12-28"],
        ["판매일", "상품명", "옵션", "수량", "판매가"],
        ["2026-12-20", "에어포스 1", "250", "2개", 129000],
        ["2026-12-21", "에어포스 1", "250", "3개", 129000],
        ["2026-12-22", "볼캡", "FREE", "1개", 19000],
    ])
    # 앞자리 0이 있는 주문번호·전화번호 CSV (셀러)
    zero_order_csv = write_csv(TMP / "zero_order.csv", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션정보", "수량", "결제금액"],
        ["00123", "홍길동", "01012345678", "경기도 시흥시 배곧동 1-1", "무선마우스", "블랙", "2", "38,000원"],
    ])

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])

            # =========================================================
            # 본 테스트 페이지 (데스크톱 1440)
            # =========================================================
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page = ctx.new_page()
            page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: page_errors.append(str(e)))

            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            check("SheetJS CDN 로드 성공", page.evaluate("() => window.__docHelperReady") is True)

            # ---------- v4-2: 설정 백업/복원 버튼 존재 ----------
            for tab, panel in [("seller", "seller"), ("acad", "academy"), ("store", "store")]:
                ebtn = page.query_selector(f"#{tab}SettingsExport")
                ibtn = page.query_selector(f"#{tab}SettingsImport")
                ok = ebtn is not None and ibtn is not None
                check(f"설정 백업/복원 버튼({tab} 탭)", ok and ebtn.inner_text().strip() == "설정 백업" and ibtn.inner_text().strip() == "설정 복원",
                      (ebtn.inner_text() if ebtn else None, ibtn.inner_text() if ibtn else None))
            check("설정 복원용 JSON 파일 입력칸 존재", page.query_selector("#settingsImportInput") is not None
                  and "json" in (page.get_attribute("#settingsImportInput", "accept") or ""))

            # =========================================================
            # 1) parseIntLike 확장 (엑셀 정리 탭 계산)
            # =========================================================
            page.set_input_files("#xlFileInput", str(units_csv))
            page.wait_for_selector("#workView:not([hidden])", timeout=8000)
            page.wait_for_timeout(200)
            # 320000 + 2 + 5 + 1 + 30 + 3 + 1234 + 1.5 = 321,276.5  ("3일전"·"3원 4개"는 제외)
            check("parseIntLike: '320,000원'·'2회'·'5개'·'1명'·'30분'·'3일' 합산 321,276.5",
                  page.inner_text("#calcSum") == "321,276.5", page.inner_text("#calcSum"))
            check("parseIntLike: 숫자 인식 개수 8개 (3일전·3원 4개 제외)",
                  page.inner_text("#calcCount") == "8개", page.inner_text("#calcCount"))

            # =========================================================
            # 2) 셀러 원가표 — '상품명 | 옵션' 단위
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(150)

            head_txt = page.inner_text("#sellerCostTable thead")
            check("원가표 헤더: 상품명·옵션 열 포함", "상품명" in head_txt and "옵션" in head_txt and "원가" in head_txt, head_txt.replace("\n", " "))
            st = cost_state(page)
            expect_keys = {"무선마우스 | 블랙", "기계식키보드 | 청축", "모니터받침대 | 월넛", "무선마우스 | 화이트",
                           "노트북거치대 | 실버", "기계식키보드", "웹캠", "USB허브", "무선마우스"}
            check("원가표: 상품명|옵션 9행 자동 생성", set(st.keys()) == expect_keys, sorted(st.keys()))
            check("원가표: 옵션 칸 표시 (무선마우스 | 블랙 → '블랙', 무선마우스 → '—')",
                  st.get("무선마우스 | 블랙", {}).get("option") == "블랙" and st.get("무선마우스", {}).get("option") == "—",
                  (st.get("무선마우스 | 블랙"), st.get("무선마우스")))
            check("원가표: 초기 상태 배지 '1개당 원가'(v8 명칭)", st["무선마우스 | 블랙"]["badge"] == "1개당 원가" and st["무선마우스 | 화이트"]["badge"] == "1개당 원가")
            check("셀러 기본: 원가 221,000 · 순수익 208,459",
                  page.inner_text("#sellerCalcCost") == "221,000" and page.inner_text("#sellerStatProfit") == "208,459",
                  (page.inner_text("#sellerCalcCost"), page.inner_text("#sellerStatProfit")))

            # 옵션별로 다른 원가 입력
            fill_cost(page, "무선마우스 | 블랙", "4000")
            check("옵션 원가(블랙 4000): 원가 205,000", page.inner_text("#sellerCalcCost") == "205,000", page.inner_text("#sellerCalcCost"))
            fill_cost(page, "무선마우스 | 화이트", "6000")
            check("옵션 원가(화이트 6000): 원가 187,000 · 순수익 242,459",
                  page.inner_text("#sellerCalcCost") == "187,000" and page.inner_text("#sellerStatProfit") == "242,459",
                  (page.inner_text("#sellerCalcCost"), page.inner_text("#sellerStatProfit")))
            st = cost_state(page)
            check("옵션 원가 배지: 두 옵션 모두 '원가표 적용'",
                  st["무선마우스 | 블랙"]["badge"] == "원가표 적용" and st["무선마우스 | 화이트"]["badge"] == "원가표 적용")
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            cm = stored["seller"]["costMap"]
            check("옵션 원가 localStorage 저장: '무선마우스 | 블랙'=4000, '무선마우스 | 화이트'=6000",
                  cm.get("무선마우스 | 블랙") == 4000 and cm.get("무선마우스 | 화이트") == 6000, cm)

            # 새로고침 후에도 유지
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.evaluate("() => window.__docHelperReady")
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(150)
            st2 = cost_state(page)
            check("새로고침 후: 옵션 원가 입력칸 4000/6000 유지",
                  st2["무선마우스 | 블랙"]["value"] == "4000" and st2["무선마우스 | 화이트"]["value"] == "6000",
                  (st2["무선마우스 | 블랙"]["value"], st2["무선마우스 | 화이트"]["value"]))
            check("새로고침 후: 원가 187,000 재계산", page.inner_text("#sellerCalcCost") == "187,000", page.inner_text("#sellerCalcCost"))

            # 옵션 키 비우고 → 상품명(옵션 공통) 폴백
            fill_cost(page, "무선마우스 | 블랙", "")
            fill_cost(page, "무선마우스 | 화이트", "")
            check("옵션 원가 비우면 원가 221,000 복귀", page.inner_text("#sellerCalcCost") == "221,000", page.inner_text("#sellerCalcCost"))
            fill_cost(page, "무선마우스", "5000")
            check("상품명 폴백(무선마우스 5000): 옵션 주문에도 적용 → 원가 186,000 · 순수익 243,459",
                  page.inner_text("#sellerCalcCost") == "186,000" and page.inner_text("#sellerStatProfit") == "243,459",
                  (page.inner_text("#sellerCalcCost"), page.inner_text("#sellerStatProfit")))
            st3 = cost_state(page)
            check("폴백 배지: 무선마우스 | 블랙·화이트 → '공통 원가 적용', placeholder '공통 5,000원'",
                  st3["무선마우스 | 블랙"]["badge"] == "공통 원가 적용" and st3["무선마우스 | 화이트"]["badge"] == "공통 원가 적용"
                  and st3["무선마우스 | 블랙"]["placeholder"] == "공통 5,000원" and st3["무선마우스"]["badge"] == "원가표 적용",
                  (st3["무선마우스 | 블랙"], st3["무선마우스"]))
            cm = page.evaluate("window.__docHelper.settings.seller.costMap")
            check("폴백: costMap에는 상품명 키만 저장", "무선마우스" in cm and "무선마우스 | 블랙" not in cm and "무선마우스 | 화이트" not in cm, cm)

            # 옵션 키 > 상품명 키 우선순위
            fill_cost(page, "무선마우스 | 블랙", "4000")
            check("우선순위: 블랙 4000 + 상품 공통 5000 → 블랙은 4000 적용(원가 184,000 · 순수익 245,459)",
                  page.inner_text("#sellerCalcCost") == "184,000" and page.inner_text("#sellerStatProfit") == "245,459",
                  (page.inner_text("#sellerCalcCost"), page.inner_text("#sellerStatProfit")))
            st4 = cost_state(page)
            check("우선순위 배지: 블랙 '원가표 적용' · 화이트 '공통 원가 적용'",
                  st4["무선마우스 | 블랙"]["badge"] == "원가표 적용" and st4["무선마우스 | 화이트"]["badge"] == "공통 원가 적용",
                  (st4["무선마우스 | 블랙"]["badge"], st4["무선마우스 | 화이트"]["badge"]))

            # =========================================================
            # 3) 설정 JSON 백업 → 초기화 → 복원
            # =========================================================
            fill(page, "#sellerFeeRate", "7.5")
            fill(page, "#sellerVatRate", "12")
            fill(page, "#sellerShipCost", "3000")
            fill(page, "#sellerUnitCost", "13000")
            page.select_option("#sellerCarrierSel", "logen")
            page.click('.tab[data-tab="academy"]')
            page.click("#acadSampleBtn")  # 문자 템플릿 textarea(#acadTpl)는 결과 영역 안에 있어 샘플을 먼저 불러온다
            page.wait_for_selector("#acadResult:not([hidden])")
            fill(page, "#acadName", "테스트학원")
            fill(page, "#acadSessions", "10")
            page.select_option("#acadAbsentMode", "deduct")
            fill(page, "#acadDiscount", "15")
            fill(page, "#acadTpl", "안녕하세요 {학생} 학부모님, {금액}원입니다.")
            fill(page, "#acadKeywords", "님, 엄마")
            page.select_option("#acadSmsFormatSel", "ppurio")
            page.click('.tab[data-tab="store"]')
            page.click("#storeSampleBtn")  # 급여 입력칸(#storeWage 등)은 결과 영역 안에 있어 샘플을 먼저 불러온다
            page.wait_for_selector("#storePayResult:not([hidden])")
            fill(page, "#storeWage", "11000")
            fill(page, "#storeLead", "12")
            fill(page, "#storeSafety", "5")
            page.select_option("#storePayType", "4ins")
            fill(page, "#storeInsRate", "8.8")
            page.wait_for_timeout(150)

            with page.expect_download() as dl:
                page.click("#storeSettingsExport")
            backup_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(backup_path))
            check("설정 백업 파일명: excel-helper-settings-YYYY-MM-DD.json",
                  bool(re.match(r"^excel-helper-settings-\d{4}-\d{2}-\d{2}\.json$", backup_path.name)), backup_path.name)
            backup_obj = json.loads(backup_path.read_text(encoding="utf-8"))
            check("백업 JSON 내용: 셀러·학원·매장 설정 + 옵션별 원가표",
                  backup_obj["seller"]["feeRate"] == "7.5" and backup_obj["seller"]["carrier"] == "logen"
                  and backup_obj["seller"]["costMap"].get("무선마우스 | 블랙") == 4000
                  and backup_obj["seller"]["costMap"].get("무선마우스") == 5000
                  and backup_obj["academy"]["name"] == "테스트학원" and backup_obj["academy"]["smsFormat"] == "ppurio"
                  and backup_obj["store"]["wage"] == "11000" and backup_obj["store"]["payType"] == "4ins"
                  and backup_obj["store"]["insRate"] == "8.8", backup_obj["seller"])

            # 초기화 (3탭)
            page.click("#storeSettingsReset")
            page.click('.tab[data-tab="academy"]')
            page.click("#acadSettingsReset")
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSettingsReset")
            page.wait_for_timeout(150)
            check("백업 후 초기화: 셀러 기본값·원가표 비움",
                  page.input_value("#sellerFeeRate") == "5" and page.input_value("#sellerUnitCost") == "12000"
                  and page.evaluate("Object.keys(window.__docHelper.settings.seller.costMap).length") == 0
                  and page.inner_text("#sellerCalcCost") == "221,000",
                  (page.input_value("#sellerFeeRate"), page.inner_text("#sellerCalcCost")))
            check("백업 후 초기화: 학원·매장 기본값 (v8: 시급 10,700 · 4대보험 기본)",
                  page.input_value("#acadName") == "대진PT" and page.input_value("#storeWage") == "10700"
                  and page.input_value("#storePayType") == "4ins" and page.input_value("#storeInsRate") == "9.99", page.input_value("#acadName"))

            # 파일 선택 대화상자로 복원 (학원 탭 버튼 → 공용 input 으로 연결)
            page.click('.tab[data-tab="academy"]')
            with page.expect_file_chooser() as fc:
                page.click("#acadSettingsImport")
            fc.value.set_files(str(backup_path))
            page.wait_for_function("document.getElementById('toast').textContent.includes('복원했습니다')", timeout=5000)
            page.wait_for_timeout(150)
            check("복원: 셀러 입력값 (수수료율·부가세율·배송비·원가·택배사)",
                  page.input_value("#sellerFeeRate") == "7.5" and page.input_value("#sellerVatRate") == "12"
                  and page.input_value("#sellerShipCost") == "3000" and page.input_value("#sellerUnitCost") == "13000"
                  and page.input_value("#sellerCarrierSel") == "logen",
                  (page.input_value("#sellerFeeRate"), page.input_value("#sellerCarrierSel")))
            check("복원: 학원 입력값 (이름·회차·결석·할인·템플릿·키워드·문자양식)",
                  page.input_value("#acadName") == "테스트학원" and page.input_value("#acadSessions") == "10"
                  and page.input_value("#acadAbsentMode") == "deduct" and page.input_value("#acadDiscount") == "15"
                  and page.input_value("#acadTpl").startswith("안녕하세요") and page.input_value("#acadKeywords") == "님, 엄마"
                  and page.input_value("#acadSmsFormatSel") == "ppurio", page.input_value("#acadName"))
            check("복원: 매장 입력값 (시급·리드타임·안전재고·공제방식·요율)",
                  page.input_value("#storeWage") == "11000" and page.input_value("#storeLead") == "12"
                  and page.input_value("#storeSafety") == "5" and page.input_value("#storePayType") == "4ins"
                  and page.input_value("#storeInsRate") == "8.8", page.input_value("#storeWage"))
            check("복원: 학원 문자 양식 안내 갱신(뿌리오)",
                  page.inner_text("#acadSmsNote").startswith("열 구성: 이름 · 휴대폰번호 · 문자내용"), page.inner_text("#acadSmsNote")[:40])
            page.click('.tab[data-tab="store"]')
            page.wait_for_timeout(100)
            check("복원: 4대보험 선택에 맞춰 요율 칸 표시·활성화",
                  page.is_visible("#storeInsField") and page.eval_on_selector("#storeInsRate", "e => e.disabled") is False)
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("복원: localStorage에 저장된 값 갱신",
                  stored["seller"]["feeRate"] == "7.5" and stored["seller"]["costMap"].get("무선마우스 | 블랙") == 4000
                  and stored["academy"]["name"] == "테스트학원" and stored["store"]["wage"] == "11000", stored["seller"]["costMap"])

            # 복원 후 이미 불러온 셀러 샘플도 새 설정·원가표로 다시 계산
            page.click('.tab[data-tab="seller"]')
            page.wait_for_timeout(100)
            st5 = cost_state(page)
            check("복원 후 원가표: 블랙 4000(자체) · 화이트 공통 5000 · 상품명 행 5000",
                  st5["무선마우스 | 블랙"]["value"] == "4000" and st5["무선마우스 | 블랙"]["badge"] == "원가표 적용"
                  and st5["무선마우스 | 화이트"]["value"] == "" and st5["무선마우스 | 화이트"]["placeholder"] == "공통 5,000원"
                  and st5["무선마우스"]["value"] == "5000", (st5["무선마우스 | 블랙"], st5["무선마우스 | 화이트"], st5["무선마우스"]))
            # 단가 13,000(나머지 5개)·옵션 4000/5000·원가열 101,000 → 원가 189,000
            check("복원 후 재계산: 원가 189,000 · 순수익 213,646 (수수료 7.5%·부가세 12%·배송비 3000)",
                  page.inner_text("#sellerCalcCost") == "189,000" and page.inner_text("#sellerStatProfit") == "213,646",
                  (page.inner_text("#sellerCalcCost"), page.inner_text("#sellerStatProfit")))

            # 잘못된 JSON 3종 → 거부 + 설정 유지
            bad_files = {
                "깨진 JSON": "{ not valid json",
                "설정 섹션 없음": json.dumps({"hello": "world"}),
                "배열 JSON": json.dumps([1, 2, 3]),
            }
            for label, text in bad_files.items():
                bp = TMP / ("bad_" + str(len(label)) + "_" + label + ".json")
                bp.write_text(text, encoding="utf-8")
                page.evaluate("document.getElementById('toast').textContent = ''")
                page.set_input_files("#settingsImportInput", str(bp))
                page.wait_for_function("document.getElementById('toast').textContent.includes('유효한 설정 JSON')", timeout=3000)
                toast_cls = page.get_attribute("#toast", "class") or ""
                check(f"잘못된 JSON 거부({label}): 오류 토스트 + 설정 유지",
                      "유효한 설정 JSON 파일이 아닙니다." in page.inner_text("#toast") and "toast-error" in toast_cls
                      and page.input_value("#sellerFeeRate") == "7.5",
                      page.inner_text("#toast"))

            page.wait_for_timeout(5300)  # 오류 토스트(5초)까지 사라진 뒤 깔끔한 스크린샷
            page.click('.tab[data-tab="seller"]')
            page.evaluate("window.scrollTo(0, 0)")
            page.screenshot(path=str(BASE / "preview-v4-seller.png"), full_page=True)

            # =========================================================
            # 4) 다중 행 머리글 자동 감지 + parseIntLike 실전 (새 컨텍스트)
            # =========================================================
            ctx2 = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page2 = ctx2.new_page()
            page2.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
            page2.on("pageerror", lambda e: page_errors.append(str(e)))
            page2.goto(URL, wait_until="domcontentloaded")
            page2.wait_for_function("window.__docHelperReady !== undefined")
            page2.evaluate("() => window.__docHelperReady")

            # 학원 샘플 → 알리고 문자 xlsx 텍스트 서식 확인
            page2.click('.tab[data-tab="academy"]')
            page2.click("#acadSampleBtn")
            page2.wait_for_selector("#acadResult:not([hidden])")
            with page2.expect_download() as dl:
                page2.click("#acadDlSmsXlsx")
            aligo_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(aligo_path))
            _, aws = read_sheet(aligo_path)
            acell = aws.cell(row=2, column=1)
            check("알리고 xlsx: 수신번호 number_format '@'(텍스트)",
                  acell.data_type == "s" and str(acell.value).startswith("010") and acell.number_format == "@",
                  f"{acell.data_type}:{acell.value}:{acell.number_format}")

            # 상단 2줄 제목 + 빈 줄이 있는 은행 거래내역 xlsx
            page2.set_input_files("#acadBankInput", str(bank_titled))
            page2.wait_for_function("document.getElementById('acadBankNote').textContent.includes('입금 2건')", timeout=6000)
            bank_note = page2.inner_text("#acadBankNote")
            check("은행 xlsx: 상단 제목 2행 + 빈 줄 건너뛰고 머리글 자동 감지 → 입금 2건",
                  bank_note == "bank_titled.xlsx · 입금 2건", bank_note)
            check("은행 xlsx: '572,000원'·'300,000원' 파싱 + 머리글 감지 후 매칭 → 입금 872,000 · 미수금 1,880,000",
                  page2.inner_text("#acadStatPaid") == "872,000" and page2.inner_text("#acadStatUnpaid") == "1,880,000",
                  (page2.inner_text("#acadStatPaid"), page2.inner_text("#acadStatUnpaid")))
            check("은행 xlsx: 입금 2건(3명) 매칭 → 미납 6명 유지 (김서연·김서준 형제 합산 572,000 완납)",
                  page2.inner_text("#acadStatMiss") == "6", page2.inner_text("#acadStatMiss"))

            # 제목 행 없는 일반 xlsx (0행 머리글) 회귀
            page2.set_input_files("#acadBankInput", str(flat_bank))
            page2.wait_for_function("document.getElementById('acadBankNote').textContent.includes('flat_bank.xlsx')", timeout=6000)
            check("머리글 0행 xlsx: 정상 감지 → 입금 1건 · 입금 350,000",
                  page2.inner_text("#acadBankNote") == "flat_bank.xlsx · 입금 1건" and page2.inner_text("#acadStatPaid") == "350,000",
                  (page2.inner_text("#acadBankNote"), page2.inner_text("#acadStatPaid")))

            # 상단 2줄 제목이 있는 POS 판매 xlsx (매장 탭)
            page2.click('.tab[data-tab="store"]')
            page2.set_input_files("#storeSalesInput", str(pos_titled))
            page2.wait_for_function("document.getElementById('storeFileNote').textContent.includes('판매: pos_titled.xlsx')", timeout=6000)
            page2.wait_for_timeout(120)
            check("POS xlsx: 상단 제목 2행 건너뛰고 머리글 감지 → 판매 3건",
                  "판매: pos_titled.xlsx (3건)" in page2.inner_text("#storeFileNote"), page2.inner_text("#storeFileNote"))
            pos_rows = page2.evaluate("""() => Array.from(document.querySelectorAll('#storeInvTable tbody tr')).map((tr) => Array.from(tr.children).map((td) => td.textContent.trim()))""")
            sold = { (r[1] + '|' + r[2]): r[3] for r in pos_rows }
            check("POS xlsx: '2개'·'3개'·'1개' 수량 파싱 → SKU 2 (에어포스1 250 판매 5 · 볼캡 FREE 판매 1)",
                  page2.inner_text("#storeStatSku") == "2" and sold.get("에어포스 1|250") == "5" and sold.get("볼캡|FREE") == "1",
                  (page2.inner_text("#storeStatSku"), sold))

            # =========================================================
            # 5) 앞자리 0 보존 — downloadAoaXlsx openpyxl number_format '@'
            # =========================================================
            page2.click('.tab[data-tab="seller"]')
            page2.set_input_files("#sellerFileInput", str(zero_order_csv))
            page2.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page2.wait_for_timeout(150)
            check("셀러 csv: '38,000원'·'2개(수량)' 파싱 → 매출 38,000",
                  page2.inner_text("#sellerStatRevenue") == "38,000", page2.inner_text("#sellerStatRevenue"))
            with page2.expect_download() as dl:
                page2.click("#sellerDlShipXlsx")
            cj_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(cj_path))
            _, cws = read_sheet(cj_path)
            c_no = cws.cell(row=2, column=1)
            c_ph = cws.cell(row=2, column=3)
            c_qty = cws.cell(row=2, column=8)
            check("CJ xlsx: 주문번호 '00123' 앞자리 0 유지 + number_format '@'",
                  str(c_no.value) == "00123" and c_no.data_type == "s" and c_no.number_format == "@",
                  f"{c_no.data_type}:{c_no.value}:{c_no.number_format}")
            check("CJ xlsx: 전화번호 010… number_format '@'",
                  str(c_ph.value).startswith("010") and c_ph.data_type == "s" and c_ph.number_format == "@",
                  f"{c_ph.data_type}:{c_ph.value}:{c_ph.number_format}")
            check("CJ xlsx: 일반 숫자(수량 2)는 텍스트 서식 아님",
                  c_qty.value == 2 and c_qty.number_format != "@", f"{c_qty.value}:{c_qty.number_format}")

            # 엑셀 정리 탭 다운로드도 동일 적용
            page2.click('.tab[data-tab="general"]') if page2.query_selector('.tab[data-tab="general"]') else None
            page2.set_input_files("#xlFileInput", str(zero_order_csv))
            page2.wait_for_selector("#workView:not([hidden])", timeout=6000)
            page2.wait_for_timeout(200)
            with page2.expect_download() as dl:
                page2.click("#xlDlXlsxBtn")
            gen_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(gen_path))
            _, gws = read_sheet(gen_path)
            g_no = gws.cell(row=2, column=1)
            g_ph = gws.cell(row=2, column=3)
            check("엑셀 정리 xlsx: 주문번호 '00123'·전화번호 모두 number_format '@'",
                  str(g_no.value) == "00123" and g_no.number_format == "@" and str(g_ph.value).startswith("010") and g_ph.number_format == "@",
                  f"{g_no.value}:{g_no.number_format} / {g_ph.value}:{g_ph.number_format}")

            # ---------- 모바일 390px 가로 스크롤 없음 (4탭, v4 UI 포함) ----------
            mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR")
            mpage = mctx.new_page()
            merrs = []
            mpage.on("pageerror", lambda e: merrs.append(str(e)))
            mpage.goto(URL, wait_until="domcontentloaded")
            mpage.wait_for_function("window.__docHelperReady !== undefined")
            mpage.evaluate("() => window.__docHelperReady")
            overflow = {}
            mpage.click("#xlSampleBtn")
            mpage.wait_for_selector("#workView:not([hidden])")
            overflow["general"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="seller"]')
            mpage.click("#sellerSampleBtn")
            mpage.wait_for_selector("#sellerResult:not([hidden])")
            overflow["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]')
            mpage.click("#acadSampleBtn")
            mpage.wait_for_selector("#acadResult:not([hidden])")
            overflow["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]')
            mpage.click("#storeSampleBtn")
            mpage.wait_for_selector("#storePayResult:not([hidden])")
            overflow["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            check("모바일 390px: 가로 스크롤 없음(4탭 · 옵션 원가표 4열 · 백업/복원 버튼 포함)",
                  all(v <= 0 for v in overflow.values()), overflow)
            check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
            mctx.close()

            check("콘솔 오류 0건", len(console_errors) == 0, console_errors[:3])
            check("pageerror 0건", len(page_errors) == 0, page_errors[:3])
            ctx2.close()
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
