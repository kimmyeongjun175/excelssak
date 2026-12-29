#!/usr/bin/env python3
"""엑셀 정리 도우미 v3 검증 (Playwright + Chromium headless + openpyxl)

- 로컬 http.server로 index.html 서빙 → 테스트 종료 시 서버 종료(포트 닫힘 확인)
- 콘솔 오류 0 / pageerror 0
- 아코디언 접힘·펼침, 원가 배지, 3.3%↔4대보험 토글
- localStorage 저장·새로고침 복원·초기화
- CJ대한통운/로젠·한진/범용 택배 양식 + 알리고/뿌리오 문자 양식 다운로드 → openpyxl 검증
- CDN 차단 시 한글 안내 배너
- 새 스크린샷 preview-v3-*.png 저장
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
PORT = 8765
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v3test_"))

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + str(detail)) if detail else ""))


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


def read_xlsx(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    rows = [[c.value for c in row] for row in ws.iter_rows()]
    return wb, rows


def read_csv(path):
    text = Path(path).read_text(encoding="utf-8-sig")
    return list(csv.reader(text.splitlines()))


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
            lib_ok = page.evaluate("() => window.__docHelperReady")
            check("SheetJS CDN 로드 성공", lib_ok is True, lib_ok)

            # ---------- 공통 푸터 ----------
            footer = page.inner_text("footer.site-footer")
            check("푸터: 브라우저 내 처리 문구", "데이터는 브라우저 안에서만 처리되며 외부 서버로 전송되지 않습니다" in footer)
            check("푸터: 법적/세무 참고용 문구", "법적/세무 참고용(최종 신고·급여 지급 전 재확인 권장)" in footer)
            check("v8 푸터: GitHub Issues 링크 삭제 · '참고용 데모 · 개발자 연락처 추후 안내' 안내", "GitHub Issues" not in footer and "참고용 데모" in footer and "개발자 연락처 추후 안내" in footer and page.query_selector("footer.site-footer a") is None, footer[:120])
            check("푸터: 문의/오류 제보 문구", "문의/오류 제보" in footer)

            # =========================================================
            # 1) 엑셀 정리 탭 — 샘플 + 아코디언
            # =========================================================
            page.click("#xlSampleBtn")
            page.wait_for_selector("#workView:not([hidden])")
            check("엑셀 정리 샘플: 14행", page.inner_text("#xlStatRows") == "14", page.inner_text("#xlStatRows"))
            check("엑셀 정리 샘플: 10열", page.inner_text("#xlStatCols") == "10")
            check("단순 계산 합계 597,000", page.inner_text("#calcSum") == "597,000", page.inner_text("#calcSum"))

            pivot_open = page.eval_on_selector("#pivotFold", "e => e.open")
            cmp_open = page.eval_on_selector("#cmpFold", "e => e.open")
            check("아코디언: 그룹별 요약 기본 접힘", pivot_open is False)
            check("아코디언: 두 파일 비교 기본 접힘", cmp_open is False)
            pivot_visible = page.is_visible("#pivotResult")
            check("아코디언: 접힌 상태에서 요약 결과 숨김", pivot_visible is False)

            closed_h = page.evaluate("document.documentElement.scrollHeight")
            page.click("#pivotFold > summary")
            page.wait_for_timeout(150)
            check("아코디언: 그룹별 요약 펼침", page.eval_on_selector("#pivotFold", "e => e.open") is True)
            check("아코디언: 펼치면 요약표 보임", page.is_visible("#pivotResult") and "경기" in page.inner_text("#pivotResult"))
            page.click("#cmpFold > summary")
            page.wait_for_timeout(150)
            check("아코디언: 두 파일 비교 펼침", page.eval_on_selector("#cmpFold", "e => e.open") is True)
            # 피벗 내용 확인
            ptr = page.inner_text("#pivotResult")
            check("피벗: 경기 267,000 / 서울 194,000", "267,000" in ptr and "194,000" in ptr, ptr[:120].replace("\n", " "))
            # 두 파일 비교 샘플
            page.click("#cmpSampleBtn")
            page.click("#cmpRunBtn")
            page.wait_for_selector("#cmpStatCommon")
            check("두 파일 비교 샘플: 공통 10", page.inner_text("#cmpStatCommon") == "10", page.inner_text("#cmpStatCommon"))
            check("두 파일 비교 샘플: A만 2", page.inner_text("#cmpStatA") == "2")
            check("두 파일 비교 샘플: B만 2", page.inner_text("#cmpStatB") == "2")
            open_h = page.evaluate("document.documentElement.scrollHeight")
            check("아코디언: 펼치면 세로 길이 증가", open_h > closed_h, f"closed={closed_h} open={open_h}")
            # 다시 접기
            page.click("#pivotFold > summary")
            page.click("#cmpFold > summary")
            page.wait_for_timeout(150)
            check("아코디언: 다시 접힘", page.eval_on_selector("#pivotFold", "e => e.open") is False and page.eval_on_selector("#cmpFold", "e => e.open") is False)
            check("첫 작업 화면 세로 길이: 접힘 < 펼침*0.8", closed_h < open_h * 0.8, f"closed={closed_h} open={open_h} ratio={closed_h / open_h:.2f}")

            page.wait_for_timeout(3300)  # 토스트 사라진 뒤 깔끔한 스크린샷
            page.screenshot(path=str(BASE / "preview-v3-clean.png"), full_page=True)

            # =========================================================
            # 2) 셀러 탭
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            page.wait_for_timeout(150)

            check("셀러 샘플: 통합 주문 10", page.inner_text("#sellerStatOrders") == "10", page.inner_text("#sellerStatOrders"))
            check("셀러 샘플: 합배송 4", page.inner_text("#sellerStatDup") == "4")
            check("셀러 샘플: 매출 529,000", page.inner_text("#sellerStatRevenue") == "529,000", page.inner_text("#sellerStatRevenue"))
            check("셀러 샘플: 순수익 208,459 (정수)", page.inner_text("#sellerStatProfit") == "208,459", page.inner_text("#sellerStatProfit"))
            check("셀러 샘플: 마진율 39.4%", page.inner_text("#sellerStatMargin") == "39.4", page.inner_text("#sellerStatMargin"))
            check("셀러 계산: 부가세 48,091 (정수)", page.inner_text("#sellerCalcVat") == "48,091", page.inner_text("#sellerCalcVat"))
            check("셀러 계산: 수수료 26,450", page.inner_text("#sellerCalcFee") == "26,450")
            check("셀러 계산: 배송비 25,000", page.inner_text("#sellerCalcShip") == "25,000")
            check("셀러 계산: 원가 221,000", page.inner_text("#sellerCalcCost") == "221,000")
            check("셀러 계산: 순수익 208,459", page.inner_text("#sellerCalcProfit") == "208,459")

            seller_text = page.inner_text('[data-panel="seller"]')
            decimals = re.findall(r"\d+\.\d+%?", seller_text)
            bad_dec = [d for d in decimals if not d.endswith("%")]
            check("셀러 탭: 원화 금액 소수점 0건 (마진율 %만 소수 유지)", len(bad_dec) == 0, f"소수점={decimals[:8]} 비허용={bad_dec[:5]}")
            check("셀러 탭: '208,459.09' 문자열 없음", "208,459.09" not in seller_text and "48,090.91" not in seller_text and "16,181.82" not in seller_text)

            # 원가 열 매핑 상태 → 배지 숨김
            check("원가 배지: 원가 열 있을 때 숨김", page.is_hidden("#sellerCostBadge"))
            # 원가 열 매핑 해제
            cost_sels = page.query_selector_all('select[data-seller-field="cost"]')
            check("셀러: 원가 매핑 셀렉트 2개(파일 2개)", len(cost_sels) == 2, len(cost_sels))
            for s in cost_sels:
                s.select_option("-1")
            page.wait_for_timeout(120)
            check("원가 배지: 매핑 없으면 표시", page.is_visible("#sellerCostBadge"))
            badge_txt = page.inner_text("#sellerCostBadge")
            check("원가 배지: 안내 문구 (v8: 원가(1개당) × 수량)", "원가 열이 매핑되지 않았습니다" in badge_txt and "원가(1개당)" in badge_txt and "원가(건당)" not in badge_txt, badge_txt[:80])
            badge_bg = page.eval_on_selector("#sellerCostBadge", "e => getComputedStyle(e).backgroundColor")
            check("원가 배지: 주황색 배경", badge_bg not in ("rgba(0, 0, 0, 0)", "transparent"), badge_bg)
            fallback_profit = page.inner_text("#sellerCalcProfit")
            # B 파일 원가 열 복원 (매입단가)
            b_idx = page.evaluate("""() => {
                const s = document.querySelectorAll('select[data-seller-field="cost"]')[1];
                for (const o of s.options) if (o.textContent.includes('매입단가')) return o.value;
                return '-1';
            }""")
            page.query_selector_all('select[data-seller-field="cost"]')[1].select_option(b_idx)
            page.wait_for_timeout(120)
            check("원가 배지: 원가 열 복원 시 다시 숨김", page.is_hidden("#sellerCostBadge"))
            check("셀러: 원가 열 복원 후 순수익 208,459", page.inner_text("#sellerCalcProfit") == "208,459", page.inner_text("#sellerCalcProfit"))

            # 상품별 원가표 → localStorage 저장 + 계산 반영
            inp = page.query_selector('input[data-cost-product="무선마우스"]')
            check("상품별 원가표: 상품 입력칸 렌더", inp is not None)
            inp.fill("5000")
            page.wait_for_timeout(120)
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("상품별 원가표: localStorage costMap 저장", stored["seller"]["costMap"].get("무선마우스") == 5000, stored["seller"]["costMap"])
            check("상품별 원가표: 무선마우스 5000 적용 시 원가 186,000", page.inner_text("#sellerCalcCost") == "186,000", page.inner_text("#sellerCalcCost"))
            check("상품별 원가표: 순수익 243,459", page.inner_text("#sellerCalcProfit") == "243,459", page.inner_text("#sellerCalcProfit"))
            inp.fill("")
            page.wait_for_timeout(120)
            stored2 = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("상품별 원가표: 비우면 costMap에서 삭제", "무선마우스" not in stored2["seller"]["costMap"], stored2["seller"]["costMap"])
            check("상품별 원가표: 삭제 후 순수익 208,459 복귀", page.inner_text("#sellerCalcProfit") == "208,459", page.inner_text("#sellerCalcProfit"))

            # 다운로드 — CJ대한통운 CNPLUS
            check("셀러: 택배사 양식 옵션 3개", page.eval_on_selector("#sellerCarrierSel", "e => e.options.length") == 3)
            check("셀러: 기본 양식 cj", page.input_value("#sellerCarrierSel") == "cj")
            check("셀러: 예시 양식 배지 표시", page.inner_text("#sellerCarrierBadge") == "기본 예시 양식 — 업로드 전 택배사 최신 양식과 확인", page.inner_text("#sellerCarrierBadge"))
            with page.expect_download() as dl:
                page.click("#sellerDlShipXlsx")
            cj_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(cj_path))
            check("CJ xlsx 파일명", cj_path.name == "CJ대한통운_CNPLUS_대량발송.xlsx", cj_path.name)
            wb, rows = read_xlsx(cj_path)
            cj_headers = ["고객주문번호", "받는분성명", "받는분전화번호", "받는분기타연락처", "받는분우편번호", "받는분주소(전체, 분할)", "품목명", "내품수량", "배송메세지1"]
            check("CJ xlsx 헤더 9열 1:1 일치", rows[0] == cj_headers, rows[0])
            check("CJ xlsx 데이터 10행", len(rows) == 11, len(rows))
            check("CJ xlsx 1행 값", rows[1][0] == "A-2026-1214" and rows[1][1] == "김민수" and rows[1][2] == "010-1234-5678" and rows[1][6] == "무선마우스 블랙" and rows[1][7] == 2 and rows[1][8] == "문 앞에 놔주세요", rows[1])
            phone_cell = wb[wb.sheetnames[0]].cell(row=2, column=3)
            check("CJ xlsx 전화번호 텍스트 서식(앞자리 0 유지)", phone_cell.data_type == "s" and str(phone_cell.value).startswith("010"), f"{phone_cell.data_type}:{phone_cell.value}")
            blank_opt = all(r[3] in (None, "") and r[4] in (None, "") for r in rows[1:])
            check("CJ xlsx 기타연락처·우편번호 빈칸", blank_opt)

            with page.expect_download() as dl:
                page.click("#sellerDlShipCsv")
            cj_csv = TMP / dl.value.suggested_filename
            dl.value.save_as(str(cj_csv))
            crow = read_csv(cj_csv)
            check("CJ csv 헤더/10행", crow[0] == cj_headers and len(crow) == 11, f"{crow[0]} / {len(crow)}")

            # 로젠·한진 호환형
            page.select_option("#sellerCarrierSel", "logen")
            page.wait_for_timeout(100)
            check("셀러: 로젠·한진 예시 배지", "기본 예시 양식" in page.inner_text("#sellerCarrierBadge"))
            with page.expect_download() as dl:
                page.click("#sellerDlShipXlsx")
            logen_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(logen_path))
            check("로젠·한진 파일명", logen_path.name == "로젠한진_대량발송.xlsx", logen_path.name)
            _, lrows = read_xlsx(logen_path)
            logen_headers = ["주문번호", "수하인명", "수하인전화", "수하인핸드폰", "수하인주소", "품목명", "수량", "배송메세지"]
            check("로젠·한진 xlsx 헤더 8열", lrows[0] == logen_headers, lrows[0])
            check("로젠·한진 xlsx 1행: 핸드폰에 번호", lrows[1][0] == "A-2026-1214" and lrows[1][1] == "김민수" and lrows[1][2] in (None, "") and lrows[1][3] == "010-1234-5678", lrows[1])

            # 범용 통합형
            page.select_option("#sellerCarrierSel", "generic")
            page.wait_for_timeout(100)
            check("셀러: 범용 양식 배지 안내", "범용 양식" in page.inner_text("#sellerCarrierBadge"), page.inner_text("#sellerCarrierBadge"))
            with page.expect_download() as dl:
                page.click("#sellerDlShipXlsx")
            gen_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(gen_path))
            check("범용 파일명", gen_path.name == "통합발송_양식.xlsx", gen_path.name)
            _, grows = read_xlsx(gen_path)
            check("범용 xlsx 헤더 10열", grows[0] == ["받는사람", "전화번호", "주소", "상품명", "옵션", "수량", "주문번호", "배송메모", "출처", "합배송/중복"], grows[0])
            check("범용 xlsx 10행", len(grows) == 11)

            # 정산 요약 xlsx — 금액 정수 확인
            page.select_option("#sellerCarrierSel", "cj")
            with page.expect_download() as dl:
                page.click("#sellerDlSettleXlsx")
            settle_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(settle_path))
            swb, _ = read_xlsx(settle_path)
            check("정산요약 시트 3장", swb.sheetnames == ["정산요약", "상품별", "통합주문"], swb.sheetnames)
            srows = [[c.value for c in row] for row in swb["정산요약"].iter_rows()]
            smap = {r[0]: r[1] for r in srows if r and r[0]}
            check("정산요약: 매출 529000 · 수수료 26450 · 배송비 25000", smap.get("매출") == 529000 and smap.get("수수료 (5%)") == 26450 and smap.get("배송비") == 25000, smap)
            check("정산요약: 원가 221000 · 부가세 48091 · 예상 순이익(세무 정산 아님) 208459", smap.get("원가") == 221000 and smap.get("부가세 (10%)") == 48091 and smap.get("예상 순이익 (세무 정산 아님)") == 208459 and "진짜 순수익" not in smap, smap)
            check("정산요약: 마진율 39.4", smap.get("마진율(%)") == "39.4", smap.get("마진율(%)"))
            all_money_int = all(isinstance(smap.get(k), int) for k in ["매출", "수수료 (5%)", "배송비", "원가", "부가세 (10%)", "예상 순이익 (세무 정산 아님)"])
            check("정산요약: 금액이 모두 정수(int)", all_money_int)
            prod_sheet = [[c.value for c in row] for row in swb["상품별"].iter_rows()]
            numeric_cells = [v for r in prod_sheet[1:] for v in r[3:8]]
            check("상품별 시트 금액 정수", all(isinstance(v, int) for v in numeric_cells), numeric_cells[:6])
            ord_sheet = [[c.value for c in row] for row in swb["통합주문"].iter_rows()]
            amts = [r[8] for r in ord_sheet[1:]]
            check("통합주문 금액 정수", all(isinstance(v, int) for v in amts), amts[:5])

            page.evaluate("window.scrollTo(0, 0)")
            page.wait_for_timeout(3300)  # 토스트 사라진 뒤
            page.screenshot(path=str(BASE / "preview-v3-seller.png"), full_page=True)

            # =========================================================
            # 3) 학원 탭
            # =========================================================
            page.click('.tab[data-tab="academy"]')
            page.click("#acadSampleBtn")
            page.wait_for_selector("#acadResult:not([hidden])")
            check("학원 샘플: 수강생 9명", page.inner_text("#acadStatStudents") == "9", page.inner_text("#acadStatStudents"))
            check("학원 샘플: 청구 총액 2,752,000", page.inner_text("#acadStatBill") == "2,752,000", page.inner_text("#acadStatBill"))
            page.click("#acadBankSampleBtn")
            page.wait_for_timeout(150)
            check("학원 샘플+입금: 미수금 370,000", page.inner_text("#acadStatUnpaid") == "370,000", page.inner_text("#acadStatUnpaid"))
            check("학원 샘플+입금: 입금 확인 2,382,000", page.inner_text("#acadStatPaid") == "2,382,000", page.inner_text("#acadStatPaid"))
            check("학원 샘플+입금: 미납 2명", page.inner_text("#acadStatMiss") == "2", page.inner_text("#acadStatMiss"))
            check("학원: 문자 8통(형제 1통 합산)", page.eval_on_selector_all("#acadMsgList .msg", "els => els.length") == 8)
            check("학원: 문자 양식 기본 aligo", page.input_value("#acadSmsFormatSel") == "aligo")
            check("학원: 알리고 예시 양식 배지", "기본 예시 양식" in page.inner_text("#acadSmsBadge"))
            check("학원: 알리고 열 구성 안내", page.inner_text("#acadSmsNote").startswith("열 구성: 수신번호 · 이름 · 문자내용"), page.inner_text("#acadSmsNote"))

            with page.expect_download() as dl:
                page.click("#acadDlSmsXlsx")
            aligo_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(aligo_path))
            check("알리고 파일명", aligo_path.name == "대진PT_알리고_문자발송.xlsx", aligo_path.name)
            awb, arows = read_xlsx(aligo_path)
            check("알리고 xlsx 헤더 ['수신번호','이름','문자내용']", arows[0] == ["수신번호", "이름", "문자내용"], arows[0])
            check("알리고 xlsx 8행", len(arows) == 9, len(arows))
            check("알리고 1행: 수신번호 텍스트 · 이름 · 문자내용", arows[1][0] == "010-2222-1111" and arows[1][1] == "이정은" and "김서연·김서준" in (arows[1][2] or ""), arows[1])
            ph_cell = awb[awb.sheetnames[0]].cell(row=2, column=1)
            check("알리고: 수신번호 셀 텍스트 서식", ph_cell.data_type == "s" and str(ph_cell.value).startswith("010"), f"{ph_cell.data_type}:{ph_cell.value}")

            page.select_option("#acadSmsFormatSel", "ppurio")
            page.wait_for_timeout(100)
            check("학원: 뿌리오 열 구성 안내", page.inner_text("#acadSmsNote").startswith("열 구성: 이름 · 휴대폰번호 · 문자내용"), page.inner_text("#acadSmsNote"))
            with page.expect_download() as dl:
                page.click("#acadDlSmsXlsx")
            pp_path = TMP / dl.value.suggested_filename
            dl.value.save_as(str(pp_path))
            check("뿌리오 파일명", pp_path.name == "대진PT_뿌리오_문자발송.xlsx", pp_path.name)
            _, prows = read_xlsx(pp_path)
            check("뿌리오 xlsx 헤더 ['이름','휴대폰번호','문자내용']", prows[0] == ["이름", "휴대폰번호", "문자내용"], prows[0])
            check("뿌리오 xlsx 8행", len(prows) == 9)

            # =========================================================
            # 4) 매장 탭 — 3.3% ↔ 4대보험 토글
            # =========================================================
            page.click('.tab[data-tab="store"]')
            page.click("#storeSampleBtn")
            page.wait_for_selector("#storePayResult:not([hidden])")
            page.wait_for_timeout(150)
            check("매장 샘플: SKU 8", page.inner_text("#storeStatSku") == "8", page.inner_text("#storeStatSku"))
            check("매장 샘플: 품절임박 2", page.inner_text("#storeStatSoon") == "2")
            check("매장 샘플: 악성 재고 4", page.inner_text("#storeStatBad") == "4")
            check("매장 샘플: 추천 발주 8", page.inner_text("#storeStatOrder") == "8")
            # v5: 야간(22~06)에서도 휴게시간 비례 차감 — 샘플 야간 2회(18:00~23:00·휴게 30분)가 60분→54분으로 줄어 지급 총액 1,180,608→1,179,576
            check("매장 샘플(v8 2027 기준): 지급 총액 1,223,010 (시급 10,700 · 주휴·야간 포함)", page.inner_text("#storeStatGross") == "1,223,010", page.inner_text("#storeStatGross"))
            check("매장 샘플(v8 2027 기준): 실지급 1,100,833 (4대보험 9.99% 기본)", page.inner_text("#storeStatNet") == "1,100,833", page.inner_text("#storeStatNet"))
            check("매장(v8): 기본은 4대보험 → 요율 칸 표시·활성화 · 3.3% 경고 숨김", page.input_value("#storePayType") == "4ins" and page.is_visible("#storeInsField") and page.eval_on_selector("#storeInsRate", "e => e.disabled") is False and page.is_hidden("#storePay33Warn"))
            check("매장(v8): 기본 시급 10,700 · 요율 9.99 · 5인 이상/2027 기준 배지 표시", page.input_value("#storeWage") == "10700" and page.input_value("#storeInsRate") == "9.99" and page.input_value("#storeSizeSel") == "5plus" and "2027년 최저임금 기준" in page.inner_text("#storeWageYearBadge") and "2027년 4대보험 근로자 요율 기준" in page.inner_text("#storeInsYearBadge"))
            page.wait_for_timeout(3300)  # 토스트 사라진 뒤
            page.screenshot(path=str(BASE / "preview-v3-store.png"), full_page=True)

            page.select_option("#storePayType", "33")
            page.wait_for_timeout(150)
            check("매장: 3.3% 선택 → 4대보험 요율 칸 숨김·비활성 + 프리랜서 경고 표시", page.is_hidden("#storeInsField") and page.eval_on_selector("#storeInsRate", "e => e.disabled") is True and page.is_visible("#storePay33Warn") and "법적 분쟁 소지" in page.inner_text("#storePay33Warn"))
            net_33 = page.inner_text("#storeStatNet")
            check("매장: 3.3% 선택 시 실지급 1,182,652", net_33 == "1,182,652" and net_33 != "1,100,833", net_33)
            check("매장: 3.3% 표기", page.inner_text("#storePayNote").startswith("3.3% 원천징수"), page.inner_text("#storePayNote"))
            page.select_option("#storePayType", "4ins")
            page.wait_for_timeout(150)
            check("매장: 4대보험 선택 → 요율 칸 표시·활성화", page.is_visible("#storeInsField") and page.is_visible("#storeInsRate") and page.eval_on_selector("#storeInsRate", "e => e.disabled") is False)
            check("매장: 4대보험 표기 (2027 9.99%)", "4대보험 9.99%" in page.inner_text("#storePayNote"), page.inner_text("#storePayNote"))
            page.select_option("#storePayType", "none")
            page.wait_for_timeout(100)
            check("매장: 공제 없음 → 요율 칸 숨김", page.is_hidden("#storeInsField"))
            check("매장: 공제 없음 → 실지급=지급", page.inner_text("#storeStatNet") == page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet"))
            page.select_option("#storePayType", "4ins")
            page.wait_for_timeout(100)
            check("매장: 4대보험 복귀 → 실지급 1,100,833", page.inner_text("#storeStatNet") == "1,100,833", page.inner_text("#storeStatNet"))

            # =========================================================
            # 5) localStorage 저장 → 새로고침 복원 → 초기화
            # =========================================================
            def fill(sel, val):
                el = page.query_selector(sel)
                el.fill(val)
                el.dispatch_event("input")

            page.click('.tab[data-tab="seller"]')
            fill("#sellerFeeRate", "7.5")
            fill("#sellerVatRate", "12")
            fill("#sellerShipCost", "3000")
            fill("#sellerUnitCost", "13000")
            page.select_option("#sellerCarrierSel", "logen")
            inp = page.query_selector('input[data-cost-product="무선마우스"]')
            inp.fill("5000")
            page.wait_for_timeout(100)

            page.click('.tab[data-tab="academy"]')
            fill("#acadName", "테스트학원")
            fill("#acadSessions", "10")
            page.select_option("#acadAbsentMode", "deduct")
            fill("#acadDiscount", "15")
            fill("#acadTpl", "안녕하세요 {학생} 학부모님, {금액}원입니다.")
            fill("#acadKeywords", "님, 엄마")
            page.select_option("#acadSmsFormatSel", "ppurio")
            page.wait_for_timeout(100)

            page.click('.tab[data-tab="store"]')
            fill("#storeWage", "11000")
            fill("#storeLead", "12")
            fill("#storeSafety", "5")
            page.select_option("#storePayType", "4ins")
            fill("#storeInsRate", "8.8")
            page.wait_for_timeout(150)

            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("저장: 셀러 수수료율 7.5 · 배송비 3000 · 원가 13000 · 택배사 logen",
                  stored["seller"]["feeRate"] == "7.5" and stored["seller"]["shipCost"] == "3000" and stored["seller"]["unitCost"] == "13000" and stored["seller"]["carrier"] == "logen", stored["seller"])
            check("저장: 셀러 상품별 원가표 {무선마우스: 5000}", stored["seller"]["costMap"].get("무선마우스") == 5000)
            check("저장: 학원명·결석처리·형제할인·문자템플릿·키워드·문자양식",
                  stored["academy"]["name"] == "테스트학원" and stored["academy"]["absentMode"] == "deduct" and stored["academy"]["discount"] == "15"
                  and stored["academy"]["tpl"].startswith("안녕하세요") and stored["academy"]["keywords"] == "님, 엄마" and stored["academy"]["smsFormat"] == "ppurio", stored["academy"])
            check("저장: 매장 시급·리드타임·안전재고·공제방식·4대보험 요율",
                  stored["store"]["wage"] == "11000" and stored["store"]["lead"] == "12" and stored["store"]["safety"] == "5"
                  and stored["store"]["payType"] == "4ins" and stored["store"]["insRate"] == "8.8", stored["store"])
            check("저장: 방금 저장 표시", "방금 저장" in page.inner_text("#storeSaveNote"), page.inner_text("#storeSaveNote"))

            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.evaluate("() => window.__docHelperReady")

            check("복원: 셀러 입력값", page.input_value("#sellerFeeRate") == "7.5" and page.input_value("#sellerVatRate") == "12"
                  and page.input_value("#sellerShipCost") == "3000" and page.input_value("#sellerUnitCost") == "13000"
                  and page.input_value("#sellerCarrierSel") == "logen", page.input_value("#sellerFeeRate"))
            check("복원: 학원 입력값", page.input_value("#acadName") == "테스트학원" and page.input_value("#acadSessions") == "10"
                  and page.input_value("#acadAbsentMode") == "deduct" and page.input_value("#acadDiscount") == "15"
                  and page.input_value("#acadTpl").startswith("안녕하세요") and page.input_value("#acadKeywords") == "님, 엄마"
                  and page.input_value("#acadSmsFormatSel") == "ppurio")
            check("복원: 매장 입력값", page.input_value("#storeWage") == "11000" and page.input_value("#storeLead") == "12"
                  and page.input_value("#storeSafety") == "5" and page.input_value("#storePayType") == "4ins" and page.input_value("#storeInsRate") == "8.8")
            page.click('.tab[data-tab="store"]')
            page.click("#storeSampleBtn")
            page.wait_for_selector("#storePayResult:not([hidden])")
            page.wait_for_timeout(120)
            check("복원: 4대보험 선택 상태면 요율 칸 보임", page.is_visible("#storeInsField") and page.eval_on_selector("#storeInsRate", "e => e.disabled") is False)
            check("복원: 매장 시급 11,000 · 4대보험 8.8% 표기", page.inner_text("#storePayNote").startswith("4대보험 8.8%"), page.inner_text("#storePayNote"))
            check("복원: 저장 안내 '이전 설정 불러옴'", "이전 설정 불러옴" in page.inner_text("#sellerSaveNote") and "이전 설정 불러옴" in page.inner_text("#acadSaveNote") and "이전 설정 불러옴" in page.inner_text("#storeSaveNote"), page.inner_text("#sellerSaveNote"))
            restored_cm = page.evaluate("window.__docHelper.settings.seller.costMap")
            check("복원: 상품별 원가표 유지", restored_cm.get("무선마우스") == 5000, restored_cm)
            # 복원된 값으로 샘플 계산 시 원가표·수수료 반영 확인
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])")
            check("복원 후 샘플: 상품별 원가표 입력칸에 5000 표시",
                  page.input_value('input[data-cost-product="무선마우스"]') == "5000", page.input_value('input[data-cost-product="무선마우스"]'))
            check("셀러: 설정 초기화 버튼 문구", "설정 초기화" in page.inner_text("#sellerSettingsReset"))

            # 초기화 버튼 3탭 모두
            page.click("#sellerSettingsReset")
            page.wait_for_timeout(100)
            check("초기화(셀러): 기본값 복귀", page.input_value("#sellerFeeRate") == "5" and page.input_value("#sellerVatRate") == "10"
                  and page.input_value("#sellerShipCost") == "2500" and page.input_value("#sellerUnitCost") == "12000"
                  and page.input_value("#sellerCarrierSel") == "cj")
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("초기화(셀러): costMap 비움", stored["seller"]["costMap"] == {}, stored["seller"]["costMap"])
            check("초기화(셀러): 순수익 208,459 복귀", page.inner_text("#sellerStatProfit") == "208,459", page.inner_text("#sellerStatProfit"))

            page.click('.tab[data-tab="academy"]')
            page.click("#acadSettingsReset")
            page.wait_for_timeout(100)
            check("초기화(학원): 기본값 복귀", page.input_value("#acadName") == "대진PT" and page.input_value("#acadAbsentMode") == "carry"
                  and page.input_value("#acadDiscount") == "10" and page.input_value("#acadSmsFormatSel") == "aligo"
                  and page.input_value("#acadKeywords").startswith("어머님"))
            page.click('.tab[data-tab="store"]')
            page.click("#storeSettingsReset")
            page.wait_for_timeout(100)
            check("초기화(매장): 기본값 복귀 (v8: 10,700 · 4대보험 · 9.99 · 5인 이상)", page.input_value("#storeWage") == "10700" and page.input_value("#storeLead") == "10"
                  and page.input_value("#storeSafety") == "7" and page.input_value("#storePayType") == "4ins" and page.input_value("#storeInsRate") == "9.99" and page.input_value("#storeSizeSel") == "5plus")
            check("초기화(매장): 4대보험 기본 → 요율 칸 표시", page.is_visible("#storeInsField"))
            stored = page.evaluate("JSON.parse(localStorage.getItem('doc-helper-settings-v1'))")
            check("초기화: localStorage도 기본값 저장", stored["seller"]["feeRate"] == "5" and stored["academy"]["name"] == "대진PT" and stored["store"]["wage"] == "10700", stored)

            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            check("초기화 후 새로고침: 기본값 유지", page.input_value("#sellerFeeRate") == "5" and page.input_value("#acadName") == "대진PT" and page.input_value("#storeWage") == "10700")

            # ---------- 콘솔/페이지 오류 ----------
            check("콘솔 오류 0건", len(console_errors) == 0, console_errors[:3])
            check("pageerror 0건", len(page_errors) == 0, page_errors[:3])

            # =========================================================
            # 5-b) 모바일 390px — 가로 스크롤 없음 확인
            # =========================================================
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
            check("모바일 390px: 가로 스크롤 없음(4탭)", all(v <= 0 for v in overflow.values()), overflow)
            check("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
            mctx.close()

            # =========================================================
            # 6) CDN 차단 → 한글 안내 배너
            # =========================================================
            ctx2 = browser.new_context(viewport={"width": 1200, "height": 800}, locale="ko-KR")
            page2 = ctx2.new_page()
            errs2 = []
            page2.on("pageerror", lambda e: errs2.append(str(e)))
            page2.route(re.compile(r"^https?://(?!127\.0\.0\.1)"), lambda route: route.abort())
            page2.goto(URL, wait_until="domcontentloaded")
            page2.wait_for_function("window.__docHelperReady !== undefined")
            ready2 = page2.evaluate("() => window.__docHelperReady")
            check("CDN 차단: 라이브러리 로드 실패(false)", ready2 is False, ready2)
            check("CDN 차단: 한글 안내 배너 표시", page2.is_visible("#libWarn"))
            warn_txt = page2.inner_text("#libWarn")
            check("CDN 차단: 배너 문구", "SheetJS" in warn_txt and "불러오지 못했습니다" in warn_txt and "인터넷 연결" in warn_txt, warn_txt[:90])
            check("CDN 차단: pageerror 0건", len(errs2) == 0, errs2[:2])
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
