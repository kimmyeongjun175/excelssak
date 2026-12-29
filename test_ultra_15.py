#!/usr/bin/env python3
"""엑셀싹 v11 — 초고난도 극악 함정 15개 전수 검증 (test_ultra_15.py)

- review-gemini-v10-ultra.md 의 극악 함정 12개(표 #6은 파이프 분리로 유실 → 합리적 기대값 직접 정의)
  + v8 부록 극악 케이스 3개(① 프로토타입 오염 JSON 복원 ② 101동 201/202호 + 동일 전화 뒷4자리
    ③ 1일 2교대 / 899 vs 900분 주휴 경계) = 총 15개
- 실제 Playwright + Chromium headless + 실제 .xlsx/.csv 업로드·다운로드 + openpyxl 확인
- v11 패치(0.18.5 폴백 경고 · 음수 수량/판매량 방어 · 잘못된 날짜 가드 · escapeHtml 보강 ·
  --muted 대비 · 모바일 .tabbar 페이드 마스크 · 헤더 pill 44px · 스크롤 힌트 표 위 이동 ·
  파괴적 버튼 .btn-danger) 전부 검증
- 콘솔 오류 0 / pageerror 0 / 모바일 390px 가로 스크롤 0 / 서버 종료 확인
- 결과 리포트: work/doc-helper-web/qa-ultra-15-report.md
실행: python3 test_ultra_15.py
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
import traceback
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8773
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="ultra15_"))

BAD_TEXT_RE = re.compile(r"\bNaN\b|Infinity|undefined")

SCENARIOS = []
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
GLOBAL_CHECKS = []


def scenario(no, tab, title, expect):
    def deco(fn):
        SCENARIOS.append({"no": no, "tab": tab, "title": title, "expect": expect, "fn": fn})
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    CUR["c0"] = len(CONSOLE_ERRORS)
    CUR["p0"] = len(PAGE_ERRORS)
    sc = next(s for s in SCENARIOS if s["no"] == no)
    print(f"\n=== #{no:02d} [{sc['tab']}] {sc['title']} ===")


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 1200:
        d = d[:1200] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "detail": d})
    print(("  PASS " if ok else "  FAIL ") + name + ((" — " + d) if d else ""))


def gcheck(name, ok, detail=""):
    d = str(detail)
    GLOBAL_CHECKS.append({"name": name, "ok": bool(ok), "detail": d})
    print(("PASS " if ok else "FAIL ") + "[전체] " + name + ((" — " + d) if d else ""))


# ------------------------------------------------------------------
# 파일 · UI 헬퍼
# ------------------------------------------------------------------
def write_xlsx(name, rows, sheet="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for ri, row in enumerate(rows, 1):
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            c.value = v
            if isinstance(v, str):
                c.data_type = "s"
    p = TMP / name
    wb.save(p)
    return p


def write_csv(name, rows):
    p = TMP / name
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(r)
    return p


def xl_rows(path, sheet=None):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    return [[("" if v is None else v) for v in row] for row in ws.iter_rows(values_only=True)]


def wait_text_in(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def wait_note(page, note_id, substr, timeout=8000):
    wait_text_in(page, "#" + note_id, substr, timeout)


def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(str(val))
    el.dispatch_event("input")


def download(page, sel, tag=""):
    with page.expect_download() as dl:
        page.click(sel)
    d = dl.value
    name = d.suggested_filename
    path = TMP / ((tag + "_" + name) if tag else name)
    d.save_as(str(path))
    return name, path


def table_rows(page, sel):
    return page.evaluate(
        """(sel) => Array.from(document.querySelectorAll(sel + ' tbody tr')).map(tr =>
            Array.from(tr.children).map(td => td.textContent.trim().replace(/\\s+/g, ' ')))""",
        sel,
    )


def preview_cells(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#xlPreviewTable tbody tr')).map(tr =>
            Array.from(tr.children).slice(1).map(td => td.textContent))"""
    )


def accept_reset(page):
    # v17: 작업 내용이 있으면 ‘다른 파일’ 클릭 시 confirm이 뜬다 — 테스트에서는 확인을 자동 수락
    page.evaluate("() => { window.__origConfirm = window.confirm; window.confirm = () => true; }")
    page.click("#xlResetBtn")
    page.evaluate("() => { if (window.__origConfirm) window.confirm = window.__origConfirm; }")
    page.wait_for_timeout(80)


def reset_general(page):
    page.click('.tab[data-tab="general"]')
    if page.is_visible("#workView"):
        if page.is_checked("#xlExactChk"):
            page.uncheck("#xlExactChk")
        accept_reset(page)
    page.wait_for_timeout(40)


def reset_seller(page):
    page.click('.tab[data-tab="seller"]')
    if page.is_visible("#sellerResetBtn"):
        page.click("#sellerResetBtn")
    page.click("#sellerSettingsReset")
    page.wait_for_timeout(120)


def reset_academy(page):
    page.click('.tab[data-tab="academy"]')
    if page.is_visible("#acadResetBtn"):
        page.click("#acadResetBtn")
    page.click("#acadSettingsReset")
    page.wait_for_timeout(120)


def reset_store(page):
    page.click('.tab[data-tab="store"]')
    if page.is_visible("#storeResetBtn"):
        page.click("#storeResetBtn")
    page.click("#storeSettingsReset")
    page.wait_for_timeout(120)


def acad_rows(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#acadTable tbody tr')).map(tr => ({
            cells: Array.from(tr.children).map(td => td.textContent.trim().replace(/\\s+/g, ' ')),
            badges: Array.from(tr.querySelectorAll('.badge')).map(b => ({ text: b.textContent.trim(), cls: b.className })),
            rowCls: tr.className
        }))"""
    )


def acad_upload_students(page, path):
    page.set_input_files("#acadFileInput", str(path))
    page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
    page.wait_for_timeout(200)


def acad_upload_bank(page, path):
    page.set_input_files("#acadBankInput", str(path))
    wait_note(page, "acadBankNote", path.name)
    page.wait_for_timeout(200)


def store_upload(page, input_sel, path, note_substr):
    page.set_input_files(input_sel, str(path))
    wait_note(page, "storeFileNote", note_substr)
    page.wait_for_timeout(200)


# ------------------------------------------------------------------
# 15개 극악 시나리오
# ------------------------------------------------------------------
@scenario(1, "엑셀 정리", "과학적 표기법 주문번호/바코드(1.23E+12 · 00123 · 1e5) 원형 보존", "CSV의 문자열 번호 3종이 숫자·지수로 망가지지 않고 미리보기·XLSX에서 원형 유지, 계산 열(금액) 합계 60,000")
def sc01(page):
    reset_general(page)
    rows = [
        ["주문번호", "고객명", "금액"],
        ["1.23E+12", "김철수", "10000"],
        ["00123", "이영희", "20000"],
        ["1e5", "박민수", "30000"],
    ]
    f = write_csv("ultra_sci_orders.csv", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "ultra_sci_orders.csv")
    page.wait_for_timeout(150)

    cells = preview_cells(page)
    got_nos = [r[0] for r in cells]
    check("미리보기 주문번호 3종 원형 유지(1.23E+12 · 00123 · 1e5)", got_nos == ["1.23E+12", "00123", "1e5"], got_nos)
    check("계산 열 자동 선택 = 금액(3번째 열)", page.input_value("#numColSel") == "2", page.input_value("#numColSel"))
    check("금액 합계 60,000 (주문번호는 계산 열이 아니므로 영향 없음)", page.inner_text("#calcSum").strip() == "60,000", page.inner_text("#calcSum"))

    name, path = download(page, "#xlDlXlsxBtn", "u01")
    xr = xl_rows(path)
    got_x = [str(r[0]) for r in xr[1:4]]
    check("다운로드 .xlsx 주문번호도 원형 유지(문자열)", name == "ultra_sci_orders_정리.xlsx" and got_x == ["1.23E+12", "00123", "1e5"], {"name": name, "got": got_x})


@scenario(2, "엑셀 정리", "전각 쉼표·마이너스 + 통화 기호(－３５，０００원 · ＋１０，０００원)", "parseIntLike가 -35000 / 10000으로 파싱 → 합계 -25,000 · 숫자 2개")
def sc02(page):
    reset_general(page)
    rows = [
        ["항목", "금액"],
        ["a", "－３５，０００원"],
        ["b", "＋１０，０００원"],
    ]
    f = write_xlsx("ultra_fullwidth_money.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "ultra_fullwidth_money.xlsx")
    page.wait_for_timeout(150)

    got = {
        "sum": page.inner_text("#calcSum").strip(),
        "count": page.inner_text("#calcCount").strip(),
        "min": page.inner_text("#calcMin").strip(),
        "max": page.inner_text("#calcMax").strip(),
    }
    check("전각 －３５，０００원 → -35000 · ＋１０，０００원 → 10000 · 합계 -25,000", got["sum"] == "-25,000", got)
    check("숫자 2개 · 최솟값 -35,000 · 최댓값 10,000", got["count"] == "2개" and got["min"] == "-35,000" and got["max"] == "10,000", got)
    check("계산 결과에 NaN/Infinity 없음", not BAD_TEXT_RE.search(page.inner_text("#calcNote") or ""), page.inner_text("#calcNote"))


@scenario(3, "엑셀 정리", "두 파일 비교: B 파일에 동일 키 A-1 중복 3행(1000·2000·3000)", "공통 3건(1:3 매칭) · A만 0 · B만 0")
def sc03(page):
    reset_general(page)
    fa = write_xlsx("ultra_cmp_A.xlsx", [
        ["주문번호", "고객명"],
        ["A-1", "김철수"],
    ])
    fb = write_xlsx("ultra_cmp_B.xlsx", [
        ["주문번호", "메모"],
        ["A-1", "1000"],
        ["A-1", "2000"],
        ["A-1", "3000"],
    ])
    page.set_input_files("#xlFileInput", str(fa))
    wait_text_in(page, "#xlFileName", "ultra_cmp_A.xlsx")
    page.wait_for_timeout(150)
    page.evaluate("document.getElementById('cmpFold').open = true")
    page.set_input_files("#cmpFileInput", str(fb))
    wait_note(page, "cmpFileNote", "ultra_cmp_B.xlsx")
    page.wait_for_timeout(120)
    page.select_option("#cmpASel", "0")
    page.select_option("#cmpBColSel", "0")
    page.click("#cmpRunBtn")
    page.wait_for_timeout(150)

    stats = (page.inner_text("#cmpStatCommon").strip(), page.inner_text("#cmpStatA").strip(), page.inner_text("#cmpStatB").strip())
    rows = table_rows(page, "#cmpResult table")
    b_vals = sorted(r[3] for r in rows if len(r) > 3)
    check("통계: 공통 3건 · A만 0 · B만 0 (1:3 매칭)", stats == ("3", "0", "0"), stats)
    check("비교 표 3행 모두 '공통' · B 내용(A-1 · 1000/2000/3000) 전부 표시",
          len(rows) == 3 and all(r[0] == "공통" for r in rows) and b_vals == ["A-1 · 1000", "A-1 · 2000", "A-1 · 3000"],
          [r[0] for r in rows] + [b_vals])


@scenario(4, "엑셀 정리", "피벗 요약 전체 합계가 정확히 0 (A:100 · B:-100)", "비중이 NaN%·Infinity%가 아니라 0%로 표시")
def sc04(page):
    reset_general(page)
    f = write_xlsx("ultra_pivot_zero.xlsx", [
        ["구분", "금액"],
        ["A", 100],
        ["B", -100],
    ])
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "ultra_pivot_zero.xlsx")
    page.wait_for_timeout(150)
    page.evaluate("document.getElementById('pivotFold').open = true")
    page.select_option("#pivotKeySel", "0")
    page.select_option("#pivotKey2Sel", "-1")
    page.select_option("#pivotValSel", "1")
    page.wait_for_timeout(150)
    pr = table_rows(page, "#pivotResult table")
    shares = [r[4] for r in pr if len(r) > 4]
    txt = page.inner_text("#pivotResult")
    check("피벗 2묶음(A 합계 100 · B 합계 -100) · 비중 모두 0%", len(pr) == 2 and shares == ["0%", "0%"], pr)
    check("NaN% / Infinity% / NaN / Infinity 텍스트 없음", not re.search(r"NaN|Infinity", txt), txt.replace("\n", " ")[:200])


@scenario(5, "셀러", "반품 주문 음수 수량(수량 -1 · 금액 -19000 · 원가 5000)", "v11 방어: 원가 0(음수 원가 상쇄 금지) · 반품 1건 별도 경고 · 매출 -19,000 · 순이익 -18,823")
def sc05(page):
    reset_seller(page)
    f = write_xlsx("ultra_seller_neg_qty.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션", "수량", "결제금액", "원가"],
        ["R-1", "김철수", "010-1111-0001", "서울시 중구 세종대로 1", "마우스", "", -1, -19000, 5000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "1건")
    page.wait_for_timeout(200)

    rows = table_rows(page, "#sellerOrderTable")
    check("주문 1건 · 수량 -1 · 금액 -19,000 그대로 표시", len(rows) == 1 and rows[0][7] == "-1" and rows[0][8] == "-19,000", rows)
    calc = {
        "rev": page.inner_text("#sellerCalcRevenue").strip(),
        "cost": page.inner_text("#sellerCalcCost").strip(),
        "fee": page.inner_text("#sellerCalcFee").strip(),
        "ship": page.inner_text("#sellerCalcShip").strip(),
        "vat": page.inner_text("#sellerCalcVat").strip(),
        "profit": page.inner_text("#sellerCalcProfit").strip(),
    }
    # revenue -19000 / fee -950 / ship 2500 / cost 0 (qty<0 → 원가 수량 0) / vat -1727.27 → profit -18822.73 → -18,823
    check("원가 0 (음수 수량에 원가 5000×-1 = -5,000 상쇄 안 함)", calc["cost"] == "0", calc)
    check("매출 -19,000 · 수수료 -950 · 배송비 2,500 · 부가세 -1,727 · 순이익 -18,823", calc["rev"] == "-19,000" and calc["fee"] == "-950" and calc["ship"] == "2,500" and calc["vat"] == "-1,727" and calc["profit"] == "-18,823", calc)
    pt = table_rows(page, "#sellerProductTable")
    check("상품별 표: 마우스 1건 · 수량 -1 · 매출 -19,000 · 원가 0", len(pt) == 1 and pt[0][1:5] == ["1", "-1", "-19,000", "0"], pt)
    warn = page.inner_text("#sellerReturnWarn")
    check("반품 경고 배너 표시 · '반품·취소(음수 수량) 1건' · 원가 상쇄 방지 문구", page.is_visible("#sellerReturnWarn") and "반품·취소(음수 수량) 1건" in warn and "원가 계산에서 0" in warn, warn[:160])
    check("주문 목록 헤더 노트에 '반품(음수 수량) 1건' 표기", "반품(음수 수량) 1건" in page.inner_text("#sellerOrderNote"), page.inner_text("#sellerOrderNote"))
    check("셀러 화면에 NaN/Infinity/undefined 없음", not BAD_TEXT_RE.search(page.inner_text('[data-panel="seller"]')), BAD_TEXT_RE.findall(page.inner_text('[data-panel="seller"]'))[:3])


@scenario(6, "셀러", "상품명·옵션에 파이프(|) 포함 시 원가표 키 충돌(표 #6 유실 → 기대값 직접 정의)", "상품명 'A | B'+옵션 'C' vs 상품명 'A'+옵션 'B | C'가 서로 다른 원가 키 → 가격 적용이 섞이지 않음")
def sc06(page):
    reset_seller(page)
    f = write_xlsx("ultra_seller_pipe.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션", "수량", "결제금액"],
        ["P-1", "김철수", "010-1111-0001", "서울시 중구 세종대로 1", "A | B", "C", 1, 10000],
        ["P-2", "이영희", "010-1111-0002", "서울시 중구 세종대로 2", "A", "B | C", 1, 10000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "2건")
    page.wait_for_timeout(200)
    fill(page, "#sellerUnitCost", "0")  # 기본 폴백 원가 0으로 두어 원가표 키 충돌만 분리 관찰
    page.wait_for_timeout(300)

    keys = page.evaluate("""() => Array.from(document.querySelectorAll('#sellerCostTable input[data-cost-product]')).map(i => ({
        key: i.getAttribute('data-cost-product'), name: i.getAttribute('data-cost-name'), opt: i.getAttribute('data-cost-option')
    }))""")
    check("원가표 2행 · data-cost-product 키 2개가 서로 다름(충돌 0)", len(keys) == 2 and len(set(k["key"] for k in keys)) == 2, keys)

    # 첫 상품(A | B / C)에만 원가 1000 입력
    page.evaluate("""() => {
        const inp = Array.from(document.querySelectorAll('#sellerCostTable input[data-cost-product]'))
            .find(i => i.getAttribute('data-cost-name') === 'A | B' && i.getAttribute('data-cost-option') === 'C');
        inp.value = '1000';
        inp.dispatchEvent(new Event('input', { bubbles: true }));
    }""")
    page.wait_for_timeout(200)

    states = page.evaluate("""() => Array.from(document.querySelectorAll('#sellerCostTable tbody tr')).map(tr => ({
        name: tr.children[0] ? tr.children[0].textContent.trim() : '', opt: tr.children[1] ? tr.children[1].textContent.trim() : '',
        badge: tr.querySelector('.js-cost-state') ? tr.querySelector('.js-cost-state').textContent.trim() : '',
        val: tr.querySelector('input[data-cost-product]') ? tr.querySelector('input[data-cost-product]').value : ''
    }))""")
    a_state = next((s for s in states if s["name"] == "A | B"), None)
    b_state = next((s for s in states if s["name"] == "A"), None)
    check("첫 상품만 '원가표 적용'(입력 1000) · 둘째 상품은 '1개당 원가' 유지(키 섞임 0)", a_state is not None and b_state is not None and a_state["badge"] == "원가표 적용" and b_state["badge"] == "1개당 원가" and b_state["val"] == "", states)
    check("원가 합계 1,000 (충돌 시 2,000으로 번졌을 것)", page.inner_text("#sellerCalcCost").strip() == "1,000", page.inner_text("#sellerCalcCost"))


@scenario(7, "셀러", "costMap에 문자열 'NaN' · 음수 -5000 주입 JSON 복원", "두 항목 모두 거부 · 기존 기본값 유지 · 원가는 '원가(1개당)' 폴백")
def sc07(page):
    reset_seller(page)
    bad = TMP / "ultra_costmap_bad.json"
    bad.write_text(json.dumps({"seller": {"costMap": {"무선마우스": "NaN", "키보드": -5000}}}, ensure_ascii=False), encoding="utf-8")
    page.set_input_files("#settingsImportInput", str(bad))
    page.wait_for_timeout(300)

    cm = page.evaluate("""() => {
        const cm = window.__docHelper.settings.seller.costMap;
        return { keys: Object.keys(cm), hasMouse: Object.prototype.hasOwnProperty.call(cm, '무선마우스'),
                 hasKey: Object.prototype.hasOwnProperty.call(cm, '키보드'), unit: document.getElementById('sellerUnitCost').value };
    }""")
    check("costMap에 '무선마우스'(NaN)·'키보드'(-5000) 모두 거부됨", cm["keys"] == [] and cm["hasMouse"] is False and cm["hasKey"] is False, cm)

    f = write_xlsx("ultra_costmap_orders.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["C-1", "김철수", "010-1111-0001", "서울시 중구 세종대로 1", "무선마우스", 1, 30000],
        ["C-2", "이영희", "010-1111-0002", "서울시 중구 세종대로 2", "키보드", 1, 40000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "2건")
    page.wait_for_timeout(200)
    check("주입 원가 무시 → 기본 '원가(1개당)' 12,000 × 2건 = 원가 24,000", page.inner_text("#sellerCalcCost").strip() == "24,000", page.inner_text("#sellerCalcCost"))


@scenario(8, "학원", "보호자 연락처 없는 동명 보호자 2명(김민수/김영희/빈칸 × 2)", "'g:김영희' 키로 형제 묶임 → 둘째 10% 할인(30,000) · 청구 270,000")
def sc08(page):
    reset_academy(page)
    f = write_xlsx("ultra_acad_nophone.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김민수", "김영희", "", 300000, 0],
        ["김민수", "김영희", "", 300000, 0],
    ])
    acad_upload_students(page, f)
    rows = acad_rows(page)
    keys = page.evaluate("() => window.__docHelper.academy.students.map(s => s.payerKey)")
    check("2명 모두 보호자명 기반 키 'g:김영희'로 묶임", keys == ["g:김영희", "g:김영희"], keys)
    check("두 행 모두 '형제' 배지 표시", len(rows) == 2 and all(any(b["text"] == "형제" for b in r["badges"]) for r in rows), [r["badges"] for r in rows])
    # cells: [#, 수강생, 보호자, 연락처, 수강료, 결석, 이월, 형제할인, 청구액, 입금, 상태]
    check("첫째 할인 0 · 청구 300,000 / 둘째 할인 30,000(10%) · 청구 270,000",
          rows[0]["cells"][7:9] == ["0", "300,000"] and rows[1]["cells"][7:9] == ["30,000", "270,000"],
          [r["cells"][7:9] for r in rows])


@scenario(9, "학원", "은행 입금자명에 정규식 메타문자(김(민수)[12월]어머님 · 키워드 '어머님, [12월]')", "nameSimplify의 esc()가 정규식 오류 없이 '김민수' 추출 → 정확 일치 완납")
def sc09(page):
    reset_academy(page)
    fill(page, "#acadKeywords", "어머님, [12월]")
    page.wait_for_timeout(100)
    fs = write_xlsx("ultra_acad_regex_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김민수", "정영희", "010-2222-3333", 300000, 0],
    ])
    fb = write_xlsx("ultra_acad_regex_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2027-01-03 09:00", "김(민수)[12월]어머님", 300000, "수강료"],
    ])
    acad_upload_students(page, fs)
    acad_upload_bank(page, fb)
    rows = acad_rows(page)
    check("정규식 메타문자 입금자명이 오류 없이 '김민수'로 정리되어 정확 일치 완납", len(rows) == 1 and rows[0]["cells"][-1].startswith("완납") and rows[0]["cells"][9] == "300,000", rows)
    check("확인 대기(pending) 0건 · 미납 0명", page.evaluate("() => window.__docHelper.academy.pending.length") == 0 and page.inner_text("#acadStatUnpaid").strip() == "0", (page.evaluate("() => window.__docHelper.academy.pending.length"), page.inner_text("#acadStatUnpaid")))


@scenario(10, "매장", "판매 내역에 음수 반품만 존재(에어포스 1 / 250 / -5개 · 재고 10)", "상태 '반품 초과'(warn) · 품절임박/악성 재고 오분류 0 · 추천 발주 0 · 소진일 —")
def sc10(page):
    reset_store(page)
    fs = write_csv("ultra_store_neg_sales.csv", [
        ["상품명", "옵션", "판매수량"],
        ["에어포스 1", "250", -5],
    ])
    fk = write_csv("ultra_store_neg_stock.csv", [
        ["상품명", "옵션", "재고"],
        ["에어포스 1", "250", 10],
    ])
    store_upload(page, "#storeSalesInput", fs, "1건")
    store_upload(page, "#storeStockInput", fk, "1개")
    page.wait_for_timeout(150)

    rows = table_rows(page, "#storeInvTable")
    exp = ["1", "에어포스 1", "250", "-5", "-0.17", "10", "—", "—", "0", "반품 초과"]
    check("행 값: 판매량 -5 · 일평균 -0.17 · 재고 10 · 소진일 — · 품절예상 — · 추천 0 · 상태 '반품 초과'", len(rows) == 1 and rows[0] == exp, rows)
    badge_cls = page.evaluate("() => { const b = document.querySelector('#storeInvTable .badge'); return b ? b.className : ''; }")
    check("상태 배지 warn 스타일 · 품절임박/악성 재고 아님", "warn" in badge_cls and page.inner_text("#storeStatSoon").strip() == "0" and page.inner_text("#storeStatBad").strip() == "0", (badge_cls, page.inner_text("#storeStatSoon"), page.inner_text("#storeStatBad")))
    check("추천 발주 0 · 통계 추천 발주 0", rows[0][8] == "0" and page.inner_text("#storeStatOrder").strip() == "0", page.inner_text("#storeStatOrder"))
    note = page.inner_text("#storeInvNote")
    check("안내 문구에 '반품 초과 1개 상품 — 판매량이 음수입니다' 경고 표시", "반품 초과 1개 상품" in note and "판매량이 음수" in note, note)
    check("표에 NaN/Infinity/undefined 없음", not BAD_TEXT_RE.search(page.inner_text("#storeInvResult")), BAD_TEXT_RE.findall(page.inner_text("#storeInvResult"))[:3])


@scenario(11, "매장", "출퇴근 기록에 store.att의 date가 'bad-date' 등으로 우회 유입", "weekKey 'NaN-NaN-NaN' 병합 0 → '미분류 날짜' 격리 · 주휴수당 계산 제외 · 경고 표시 · d.date escapeHtml")
def sc11(page):
    reset_store(page)
    page.evaluate("""() => {
        const store = window.__docHelper.store;
        store.att = [
            { name: 'A', date: 'bad-date', start: '09:00', end: '18:00', brk: 60 },
            { name: 'A', date: 'bad-date', start: '09:00', end: '18:00', brk: 60 },
            { name: 'B', date: '2026-12-28', start: '09:00', end: '18:00', brk: 60 },
            { name: 'B', date: '<img src=x onerror="window.__xss=1">', start: '09:00', end: '18:00', brk: 60 }
        ];
        // 결과 영역이 숨겨져 있으므로(att를 직접 주입) 설정 컨트롤에 이벤트를 보내 storeBuildPay()를 깨운다
        const st = document.getElementById('storePayType');
        st.value = 'none';
        st.dispatchEvent(new Event('change', { bubbles: true }));
        const wg = document.getElementById('storeWage');
        wg.value = '10000';
        wg.dispatchEvent(new Event('input', { bubbles: true }));
    }""")
    page.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
    page.wait_for_timeout(200)

    warns = page.inner_text("#storePayNote")
    bad_cnt = page.evaluate("() => window.__docHelper.store.payBadDates")
    body_txt = page.evaluate("() => document.body.innerText")
    pay_rows = table_rows(page, "#storePayTable")
    row_a = next((r for r in pay_rows if r and r[0] == "A"), None)
    row_b = next((r for r in pay_rows if r and r[0] == "B"), None)
    check("잘못된 날짜 3건('bad-date'×2 + HTML 문자열×1) → payBadDates=3", bad_cnt == 3, bad_cnt)
    check("'NaN-NaN-NaN' 키 병합 없음 — 화면 어디에도 NaN-NaN-NaN 없음", "NaN-NaN-NaN" not in body_txt, "NaN-NaN-NaN" in body_txt)
    check("A: 잘못된 날짜 2건 × 8h = 16.0h · 기본급 160,000 · 주휴수당 0(과다 계산 차단) · 지급 160,000",
          row_a is not None and row_a[1:] == ["2", "16.0", "160,000", "0", "0", "160,000", "0", "160,000"], row_a)
    check("B: 유효 1일 8h + 불명 1일 8h = 16.0h · 주휴 0", row_b is not None and row_b[1:] == ["2", "16.0", "160,000", "0", "0", "160,000", "0", "160,000"], row_b)
    check("급여 안내 문구에 '날짜를 해석할 수 없는 기록 3건 … 주휴수당 계산에서 제외' 경고", "날짜를 해석할 수 없는 기록 3건" in warns and "주휴수당 계산에서 제외" in warns, warns)
    img_count = page.evaluate("() => document.querySelectorAll('#storeDayTable img').length")
    xss = page.evaluate("() => window.__xss")
    # 일별 상세 표는 접힌 details 안에 있어 innerText는 비어 있으므로 textContent로 확인
    day_txt = page.evaluate("() => document.getElementById('storeDayTable').textContent")
    check("일별 상세 d.date escapeHtml: <img> 태그 실행 0(img 0개 · __xss undefined) · 원문은 텍스트로 표시",
          img_count == 0 and xss is None and "<img src=x" in day_txt, (img_count, xss, "<img src=x" in day_txt, day_txt[:120]))


@scenario(12, "보안/CDN", "공식 CDN(cdn.sheetjs.com 0.20.3) 차단 → 백업 0.18.5 폴백", "백업 0.18.5 로드 성공 시에만 #libWarn 보안 경고 배너 노출 · 정상 0.20.3 로드 시 숨김")
def sc12(page, browser):
    # 정상 로드(0.20.3)에서는 배너 숨김
    ver = page.evaluate("() => (typeof XLSX !== 'undefined' ? XLSX.version : null)")
    check("정상 로드: XLSX 0.20.3 · #libWarn 숨김", ver == "0.20.3" and page.is_hidden("#libWarn"), (ver, page.is_visible("#libWarn")))

    cctx = browser.new_context(viewport={"width": 1280, "height": 900}, locale="ko-KR")
    p12 = cctx.new_page()
    errs, cons = [], []
    p12.on("pageerror", lambda e: errs.append(str(e)))
    p12.on("console", lambda m: cons.append(m.text) if m.type == "error" else None)
    p12.route(re.compile(r"cdn\.sheetjs\.com"), lambda route: route.abort())
    p12.goto(URL, wait_until="domcontentloaded")
    p12.wait_for_function("window.__docHelperReady !== undefined", timeout=10000)
    ready = p12.evaluate("() => window.__docHelperReady")
    p12.wait_for_timeout(300)
    ver2 = p12.evaluate("() => (typeof XLSX !== 'undefined' ? XLSX.version : null)")
    warn_visible = p12.is_visible("#libWarn")
    warn_txt = p12.inner_text("#libWarn") if warn_visible else ""
    check("공식 CDN 차단 → 백업 CDN으로 로드 성공(ready True · XLSX 0.18.5)", ready is True and ver2 == "0.18.5", (ready, ver2))
    check("#libWarn 경고 배너 노출 · '백업 라이브러리(SheetJS 0.18.5)로 실행 중입니다' + CVE 안내",
          warn_visible and "백업 라이브러리(SheetJS 0.18.5)로 실행 중입니다" in warn_txt and "CVE-2023-30533" in warn_txt and "출처가 불분명한 엑셀 파일은 열지 마세요" in warn_txt,
          warn_txt[:180])
    check("폴백 컨텍스트 pageerror 0건", len(errs) == 0, errs[:2])
    cctx.close()


@scenario(13, "보안/설정", "(v8 부록 ①) 프로토타입 오염 JSON 복원 — __proto__·constructor·prototype", "Object.prototype 오염 0 · 위험 키 costMap 거부 · 정상 원가만 반영")
def sc13(page):
    payload = {
        "__proto__": {"polluted": "yes"},
        "constructor": {"prototype": {"polluted2": "yes"}},
        "seller": {"feeRate": "5", "costMap": {"__proto__": 999, "constructor": 888, "prototype": 777, "무선마우스": 5000}},
        "academy": {"__proto__": {"hacked": True}},
        "store": {"__proto__": {"x": 1}},
    }
    p = TMP / "ultra_proto.json"
    p.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    page.set_input_files("#settingsImportInput", str(p))
    page.wait_for_timeout(400)
    res = page.evaluate("""() => {
        const cm = window.__docHelper.settings.seller.costMap;
        return {
            polluted: ({}).polluted === undefined ? 'none' : String(({}).polluted),
            polluted2: ({}).polluted2 === undefined ? 'none' : String(({}).polluted2),
            hacked: ({}).hacked === undefined ? 'none' : String(({}).hacked),
            protoHacked: Object.prototype.hacked === undefined ? 'none' : String(Object.prototype.hacked),
            keys: Object.keys(cm),
            mouse: cm['무선마우스'],
            hasOwnProto: Object.prototype.hasOwnProperty.call(cm, '__proto__'),
            stored: localStorage.getItem('doc-helper-settings-v1') || ''
        };
    }""")
    check("Object.prototype 오염 0 · ({}).polluted/polluted2/hacked 모두 undefined",
          res["polluted"] == "none" and res["polluted2"] == "none" and res["hacked"] == "none" and res["protoHacked"] == "none", res)
    check("costMap: __proto__·constructor·prototype 키 거부 · '무선마우스' 5000만 반영",
          res["keys"] == ["무선마우스"] and res["mouse"] == 5000 and res["hasOwnProto"] is False, (res["keys"], res["mouse"], res["hasOwnProto"]))
    check("localStorage 저장값에 __proto__·polluted 문자열 없음", "__proto__" not in res["stored"] and "polluted" not in res["stored"], res["stored"][:160])


@scenario(14, "셀러", "(v8 부록 ②) 101동 201호 vs 101동 202호 + 동일 전화 뒷4자리(5678)", "동·호수 충돌 차단 → 추가 합배송 후보(similarGroups) 0건 · 오탐 0")
def sc14(page):
    reset_seller(page)
    f = write_xlsx("ultra_seller_units.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["S-1", "김민수", "010-1111-5678", "경기도 시흥시 배곧동 123-4 101동 201호", "무선마우스", 1, 30000],
        ["S-2", "이서연", "010-2222-5678", "경기도 시흥시 배곧동 123-4 101동 202호", "USB허브", 1, 20000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "2건")
    page.wait_for_timeout(200)
    sim_n = page.evaluate("() => window.__docHelper.seller.similarGroups.length")
    sim_note = page.inner_text("#sellerSimilarSaveNote")
    alert_badges = page.evaluate("""() => Array.from(document.querySelectorAll('#sellerOrderTable .badge.alert')).length""")
    check("동일 전화 뒷4자리(5678)라도 201호/202호는 추가 합배송 후보 0건", sim_n == 0 and alert_badges == 0 and "추가 합배송 후보" not in sim_note, (sim_n, alert_badges, sim_note))
    check("확정 합배송(중복)도 0건 · 합배송 통계 0", page.evaluate("() => window.__docHelper.seller.groups.length") == 0 and page.inner_text("#sellerStatDup").strip() == "0", page.inner_text("#sellerStatDup"))


@scenario(15, "매장", "(v8 부록 ③) 1일 2교대 + 899 vs 900분 주휴 경계", "같은 날 2교대 10h 합산(2행 모두 반영) · 899분 주휴 0원 · 900분 주휴 30,000원(15h 기준)")
def sc15(page):
    reset_store(page)
    f = write_xlsx("ultra_store_boundary.xlsx", [
        ["이름", "날짜", "출근", "퇴근", "휴게(분)"],
        # 두교대: 같은 날 2교대(5h + 5h = 10h) + 다음날 5h = 15h = 900분 → 주휴 3h(30,000)
        ["두교대", "2026-12-28", "09:00", "14:00", 0],
        ["두교대", "2026-12-28", "18:00", "23:00", 0],
        ["두교대", "2026-12-29", "09:00", "14:00", 0],
        # 경계899: 540 + 359 = 899분 → 주휴 0
        ["경계899", "2026-12-28", "09:00", "18:00", 0],
        ["경계899", "2026-12-29", "09:00", "14:59", 0],
        # 정확900: 540 + 360 = 900분 → 주휴 3h(30,000)
        ["정확900", "2026-12-28", "09:00", "18:00", 0],
        ["정확900", "2026-12-29", "09:00", "15:00", 0],
    ])
    store_upload(page, "#storeAttInput", f, "7건")
    page.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
    page.wait_for_timeout(200)
    # 결과가 보인 뒤 설정 조정: 시급 10,000 · 공제 없음 · 야간가산 끔(주휴 경계만 관찰)
    fill(page, "#storeWage", "10000")
    page.select_option("#storePayType", "none")
    if page.is_checked("#storeNightChk"):
        page.uncheck("#storeNightChk")
    page.wait_for_timeout(250)

    rows = {r[0]: r for r in table_rows(page, "#storePayTable") if r}
    r_two = rows.get("두교대")
    r_899 = rows.get("경계899")
    r_900 = rows.get("정확900")
    # [이름, 근무일, 근무시간, 기본급, 주휴수당, 야간가산, 지급합계, 공제, 실지급]
    check("두교대: 같은 날 2교대 2행 모두 합산 → 근무일 3 · 15.0h · 기본급 150,000 · 주휴 30,000 · 지급 180,000 (연장가산 미계산 한계 유지)",
          r_two is not None and r_two[1:] == ["3", "15.0", "150,000", "30,000", "0", "180,000", "0", "180,000"], r_two)
    check("경계899: 899분(14h 59m) → 주휴수당 0 · 기본급 149,833 · 지급 149,833",
          r_899 is not None and r_899[1:] == ["2", "15.0", "149,833", "0", "0", "149,833", "0", "149,833"], r_899)
    check("정확900: 900분(15h) → 주휴수당 30,000 · 기본급 150,000 · 지급 180,000",
          r_900 is not None and r_900[1:] == ["2", "15.0", "150,000", "30,000", "0", "180,000", "0", "180,000"], r_900)
    check("일별 상세에 같은 날 2교대 행 2개가 각각 5.0h로 표시(09:00~14:00 · 18:00~23:00)",
          sum(1 for r in table_rows(page, "#storeDayTable") if r and r[0] == "두교대") == 3
          and len([r for r in table_rows(page, "#storeDayTable") if r and r[0] == "두교대" and r[1] == "2026-12-28"]) == 2,
          [r for r in table_rows(page, "#storeDayTable") if r and r[0] == "두교대"])
    check("매장 급여 표에 NaN/Infinity/undefined 없음", not BAD_TEXT_RE.search(page.inner_text("#storePayResult")), BAD_TEXT_RE.findall(page.inner_text("#storePayResult"))[:3])


# ------------------------------------------------------------------
# 리포트
# ------------------------------------------------------------------
def write_report(path, outcomes, global_checks, meta):
    total_sc = len(outcomes)
    pass_sc = sum(1 for o in outcomes if o["ok"])
    total_sub = sum(len(o["checks"]) for o in outcomes)
    pass_sub = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    total_c = sum(len(o["checks"]) for o in outcomes)
    lines = []
    lines.append("# 🧊 엑셀싹 v11 — 초고난도 극악 함정 15개 전수 검증 결과 (`qa-ultra-15-report.md`)")
    lines.append("")
    lines.append(f"- 실행 스크립트: `work/doc-helper-web/test_ultra_15.py` (Playwright + Chromium headless + 실제 `.xlsx`/`.csv` 업로드·다운로드 + openpyxl)")
    lines.append(f"- 실행 시각: {meta['time']} · 대상 파일: `work/doc-helper-web/index.html` (엑셀싹 v11 — 제미나이 v10 리뷰 최종 패치 5개 + 음수 수량 원가 왜곡 방어)")
    lines.append(f"- **시나리오 결과: {total_sc}개 중 {pass_sc} PASS / {total_sc - pass_sc} FAIL** · 세부 체크 {total_sub}개 중 {pass_sub} 통과")
    lines.append(f"- 전체 점검: {sum(1 for g in global_checks if g['ok'])}/{len(global_checks)} 통과 (v11 디자인 패치 · escapeHtml 정적 확인 · 모바일 390px 가로 스크롤 0 · 콘솔 오류 0 · pageerror 0 · 서버 종료)")
    lines.append("")
    lines.append("## 📋 15개 극악 시나리오 결과표")
    lines.append("")
    lines.append("| # | 탭 | 시나리오 | 기대 결과 | 결과 | 세부 | 콘솔/pageerror |")
    lines.append("|---|---|---|---|---|---|---|")
    for o in outcomes:
        cnt_ok = sum(1 for c in o["checks"] if c["ok"])
        err_txt = f"{o['console_delta']} / {o['pageerror_delta']}"
        esc = lambda t: str(t).replace('|', '\\|')
        lines.append(f"| #{o['no']:02d} | {esc(o['tab'])} | {esc(o['title'])} | {esc(o['expect'])} | {'✅ PASS' if o['ok'] else '❌ FAIL'} | {cnt_ok}/{len(o['checks'])} | {err_txt} |")
    lines.append("")
    fails = [o for o in outcomes if not o["ok"]]
    lines.append("## ❌ 실패 시나리오 상세 (기대값 vs 실제값)")
    lines.append("")
    if not fails:
        lines.append("- 없음 (15개 전부 통과)")
    for o in fails:
        lines.append(f"### #{o['no']:02d} {o['title']}")
        for c in o["checks"]:
            if not c["ok"]:
                lines.append(f"- ❌ **{c['name']}** — 실제: `{c['detail']}`")
        lines.append("")
    lines.append("## 🔎 전체 세부 체크 내역")
    for o in outcomes:
        lines.append("")
        lines.append(f"### #{o['no']:02d} [{o['tab']}] {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        lines.append(f"- 기대 결과: {o['expect']}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            lines.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    lines.append("")
    lines.append("## 🌐 v11 패치 · 전체 점검")
    for g in global_checks:
        lines.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — `{g['detail']}`" if g["detail"] else ""))
    lines.append("")
    lines.append("## 📝 메모")
    lines.append("")
    lines.append("- 제미나이 v10 리뷰 표 #6은 인라인 코드 안의 `|` 이스케이프 누락으로 기대 결과·위험도·예측 칸이 유실됐다. 그래서 #6의 기대값을 **‘상품명·옵션에 파이프가 들어가도 원가표 키가 충돌하지 않는다’**로 직접 정의하고 v11에서 `sellerCostKeyOf()` 이스케이프를 추가해 통과시켰다.")
    lines.append("- #5(반품 음수 수량)의 v10 리뷰 예측은 ‘통과’였으나 실제로는 원가가 음수로 상쇄되어 순이익이 부풀려지는 상태였다(리뷰 부록 메모). v11에서는 음수 수량의 원가 수량을 0으로 처리하고 별도 ‘반품(음수 수량)’ 경고·건수를 표시한다.")
    lines.append("- #8은 리뷰가 ‘형제 묶여 할인 적용(동명이인 보호자 주의)’을 기대 결과로 제시한 그대로 동작한다 — 연락처가 비어 있고 보호자 이름이 같으면 `g:보호자명` 키로 형제 묶음이 된다(동명이인 보호자는 같은 키로 묶이는 기존 한계).")
    lines.append("- #11은 업로드 경로(`normalizeDateValue`)가 잘못된 날짜를 이미 걸러내므로 `store.att` 직접 주입으로 우회 경로를 검증했다. ‘미분류 날짜’ 키는 주휴수당 합산에서 제외되고 화면에 경고가 표시된다.")
    lines.append("- #12는 정상 로드(0.20.3)에서 `#libWarn`이 숨겨지고, `cdn.sheetjs.com` 차단 시에만 0.18.5 폴백 경고 배너가 뜨는 것을 확인했다.")
    lines.append("")
    Path(path).write_text("\n".join(lines), encoding="utf-8")


def main():
    index_html = (BASE / "index.html").read_text(encoding="utf-8")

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
    mobile_overflow = {}
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page = ctx.new_page()
            page.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            ready = page.evaluate("() => window.__docHelperReady")
            gcheck("SheetJS 공식 CDN(0.20.3) 로드 성공 · 앱 초기화 완료", ready is True and page.evaluate("() => XLSX.version") == "0.20.3", (ready, page.evaluate("() => (typeof XLSX !== 'undefined' ? XLSX.version : null)")))

            for sc in SCENARIOS:
                begin(sc["no"])
                c0, p0 = len(CONSOLE_ERRORS), len(PAGE_ERRORS)
                try:
                    if sc["no"] == 12:
                        sc["fn"](page, browser)
                    else:
                        sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                checks = CUR["checks"]
                ok = len(checks) > 0 and all(c["ok"] for c in checks)
                outcomes.append({
                    "no": sc["no"], "tab": sc["tab"], "title": sc["title"], "expect": sc["expect"], "ok": ok,
                    "checks": [dict(c) for c in checks],
                    "console_delta": len(CONSOLE_ERRORS) - c0,
                    "pageerror_delta": len(PAGE_ERRORS) - p0,
                })
                print(f"--- #{sc['no']:02d}: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")

            # ==========================================================
            # v11 패치 정적 확인 (escapeHtml · 소스 계약)
            # ==========================================================
            gcheck("정적: storeBuildInv의 r.soldout·r.status·r.cls 모두 escapeHtml()",
                  "escapeHtml(r.soldout)" in index_html and "escapeHtml(r.status)" in index_html and "escapeHtml(r.cls)" in index_html)
            gcheck("정적: storeBuildPay d.date escapeHtml() · renderCmpResult row.kind/it[1] escapeHtml()",
                  "escapeHtml(d.date)" in index_html and "escapeHtml(row.kind)" in index_html and "escapeHtml(it[1])" in index_html)
            gcheck("정적: acadRenderTable s.absent/s.carry escapeHtml()", "escapeHtml(s.absent)" in index_html and "escapeHtml(s.carry)" in index_html)
            gcheck("정적: storeBuildInv g.sold < 0 → '반품 초과' 분기 · recommend avg > 0 가드",
                  "if (g.sold < 0) { status = '반품 초과'; cls = 'warn'; }" in index_html and "(g.hasStock && avg > 0)" in index_html)
            gcheck("정적: storeBuildPay 잘못된 날짜 isNaN(d.getTime()) → INVALID_WEEK_KEY('미분류 날짜') 격리 · 주휴 제외",
                  "if (isNaN(d.getTime())) {" in index_html and "const INVALID_WEEK_KEY = '미분류 날짜';" in index_html and "if (wk === INVALID_WEEK_KEY) return;" in index_html)
            gcheck("정적: loadXlsxLib 인덱스 루프 + i > 0 폴백 시에만 #libWarn 경고",
                  "for (let i = 0; i < SHEETJS_URLS.length; i++)" in index_html and "if (i > 0) {" in index_html and "백업 라이브러리(SheetJS 0.18.5)로 실행 중입니다." in index_html)
            gcheck("정적: sellerCostQty() 음수 수량 원가 0 처리 · sellerCostKeyOf() 파이프 이스케이프",
                  "function sellerCostQty(o)" in index_html and "o.qty > 0 ? o.qty : 0" in index_html and "function sellerCostKeyOf(product, option)" in index_html)

            # ==========================================================
            # v11 디자인 패치 — 데스크톱(1440) + 좁은 화면(900) + 모바일(390)
            # ==========================================================
            page.click('.tab[data-tab="general"]')
            if page.is_visible("#workView"):
                accept_reset(page)
                page.wait_for_timeout(20)
            light_muted = page.evaluate("getComputedStyle(document.documentElement).getPropertyValue('--muted').trim()")
            gcheck("라이트 모드 --muted #4B5A5F 강화", light_muted.lower() == "#4b5a5f", light_muted)
            btn_danger = page.evaluate("""() => {
                const b = document.getElementById('xlResetBtn');
                const cs = getComputedStyle(b);
                const s = document.getElementById('sellerSettingsReset');
                return { cls: b.className, color: cs.color, border: cs.borderColor,
                         sellerCls: s.className, sellerColor: getComputedStyle(s).color };
            }""")
            gcheck("파괴적/초기화 버튼 .btn-danger 스타일 적용(#xlResetBtn·설정 초기화 버튼, 색은 --danger 계열)",
                  "btn-danger" in btn_danger["cls"] and "btn-danger" in btn_danger["sellerCls"]
                  and btn_danger["color"] == "rgb(200, 30, 30)" and btn_danger["sellerColor"] == "rgb(200, 30, 30)", btn_danger)
            page.click("#themeToggle")
            page.wait_for_timeout(200)
            dark_muted = page.evaluate("getComputedStyle(document.documentElement).getPropertyValue('--muted').trim()")
            gcheck("다크 모드 --muted #8FA5A1 그대로 보존", dark_muted.lower() == "#8fa5a1", dark_muted)
            page.click("#themeToggle")
            page.wait_for_timeout(200)

            # 표 스크롤 힌트: 표 위(beforebegin)
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(300)
            page.set_viewport_size({"width": 900, "height": 900})
            page.wait_for_timeout(450)
            hint_pos = page.evaluate("""() => {
                const w = document.getElementById('sellerOrderTable').closest('.table-wrap');
                const prev = w.previousElementSibling;
                const next = w.nextElementSibling;
                const h = (prev && prev.classList && prev.classList.contains('table-scroll-hint')) ? prev
                        : ((next && next.classList && next.classList.contains('table-scroll-hint')) ? next : null);
                if (!h) return { found: false };
                const hr = h.getBoundingClientRect(), wr = w.getBoundingClientRect();
                return { found: true, isPrev: h === prev, isNext: h === next, hidden: h.hidden, overflow: w.scrollWidth - w.clientWidth,
                         aboveTable: hr.bottom <= wr.top + 1, text: h.textContent };
            }""")
            gcheck("좁은 화면(900px): 스크롤 힌트가 표 앞(.table-wrap의 previousElementSibling)에 표시 · 표 위에 위치",
                  hint_pos.get("found") is True and hint_pos.get("isPrev") is True and hint_pos.get("isNext") is False
                  and hint_pos.get("hidden") is False and hint_pos.get("overflow", 0) > 0 and hint_pos.get("aboveTable") is True
                  and "좌우로 밀어" in hint_pos.get("text", ""), hint_pos)
            page.set_viewport_size({"width": 1440, "height": 900})
            page.wait_for_timeout(450)
            hint_hidden = page.evaluate("""() => {
                const w = document.getElementById('sellerOrderTable').closest('.table-wrap');
                const h = w.previousElementSibling;
                return h && h.classList.contains('table-scroll-hint') ? h.hidden : null;
            }""")
            gcheck("1440px에서 표가 다 들어가면 스크롤 힌트 숨김", hint_hidden in (True, None), hint_hidden)

            # 모바일 390px
            mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR")
            mpage = mctx.new_page()
            merrs = []
            mpage.on("pageerror", lambda e: merrs.append(str(e)))
            mpage.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
            mpage.goto(URL, wait_until="domcontentloaded")
            mpage.evaluate("localStorage.clear()")
            mpage.reload(wait_until="domcontentloaded")
            mpage.wait_for_function("window.__docHelperReady !== undefined")
            mpage.wait_for_timeout(400)

            mob = mpage.evaluate("""() => {
                const tb = document.querySelector('.tabbar');
                const cs = getComputedStyle(tb);
                const btns = Array.from(document.querySelectorAll('.header-actions .btn, .header-actions .theme-toggle'));
                return {
                    mask: cs.maskImage || cs.webkitMaskImage || '',
                    btnHeights: btns.map(b => Math.round(b.getBoundingClientRect().height)),
                    btnCount: btns.length
                };
            }""")
            gcheck("모바일 390px: .tabbar 우측 페이드 마스크(linear-gradient) 적용", "linear-gradient" in mob["mask"], mob["mask"])
            gcheck("모바일 390px: 헤더 pill 버튼 터치 높이 ≥ 44px",
                  mob["btnCount"] >= 2 and all(h >= 44 for h in mob["btnHeights"]), mob["btnHeights"])

            # 4탭 가로 스크롤 0 (샘플 데이터로 각 탭 렌더)
            mpage.click("#xlSampleBtn")
            mpage.wait_for_selector("#workView:not([hidden])", timeout=6000)
            mobile_overflow["general"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="seller"]')
            mpage.click("#sellerSampleBtn")
            mpage.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            mpage.wait_for_timeout(200)
            mobile_overflow["seller"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="academy"]')
            mpage.click("#acadSampleBtn")
            mpage.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            mpage.wait_for_timeout(200)
            mobile_overflow["academy"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            mpage.click('.tab[data-tab="store"]')
            mpage.click("#storeSampleBtn")
            mpage.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
            mpage.wait_for_timeout(200)
            mobile_overflow["store"] = mpage.evaluate("document.documentElement.scrollWidth - window.innerWidth")
            gcheck("모바일 390px: 가로 스크롤 없음(4탭)", all(v <= 0 for v in mobile_overflow.values()), mobile_overflow)
            gcheck("모바일 390px: pageerror 0건", len(merrs) == 0, merrs[:2])
            mctx.close()

            gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
            gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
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
    print(f"\n===== 극악 시나리오 {len(outcomes)}개: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['title']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    print(f"전체 점검: {sum(1 for g in GLOBAL_CHECKS if g['ok'])}/{len(GLOBAL_CHECKS)} 통과")

    meta = {"time": time.strftime("%Y-%m-%d %H:%M:%S")}
    if len(outcomes) == 15:
        write_report(BASE / "qa-ultra-15-report.md", outcomes, GLOBAL_CHECKS, meta)
        print("리포트 작성: work/doc-helper-web/qa-ultra-15-report.md")
    (TMP / "ultra15_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
