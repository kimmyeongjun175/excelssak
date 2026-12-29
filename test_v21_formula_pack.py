#!/usr/bin/env python3
"""엑셀싹 v21 — 수식 보존 · 요약 행 차단 · 함정 #21~#30 (test_v21_formula_pack)

Playwright + Chromium으로 실제 화면을 조작하고 openpyxl로 .xlsx를 재검증한다.
  1) TOP 1 — isSummaryRow로 📊 합계·📊 평균 요약 행 이중 계산 차단
     (비중(%) 합 100% · 단순 계산 합계 2배 방지 · 가로/열 계산·할인율·정렬·중복 삭제에서 요약 행 보호 · 재삽입 차단)
  2) TOP 2 — .xlsx 내 진짜 엑셀 수식 =SUM / =AVERAGE + 캐시 값(v)
     (openpyxl data_only=False/True 양쪽 · sheet XML <f>/<v> · 체크박스 OFF 시 숫자만 · CSV/TSV는 평문)
  3) TOP 3 — parseIntLike 부호·통화·한글 단위 혼종('₩ -12,500' · '△₩15,000' · '(₩10,000)' · '3만5천원')
  4) TOP 3 (#25) — HEADER_SYNONYMS 복합어 보호('주문자 전화번호' ≠ '수취인 전화번호' ≠ '전화번호')
  5) TOP 3 (#29) — 인라인 편집 중 정렬·삭제·탭 이동·다운로드 가드
  6) TOP 4 (#28) — patchLongDigitsFromXlsx 시트 XML 15MB 상한 가드 (경계값 단위 검증 + 코드 경로)
  7) TOP 5 (#24) — CSV 앞자리 0 유지 옵션(="00123") OFF/ON · 수식 인젝션 방어 유지
  8) 보너스 — 정리_리포트 공유 문구 1줄 · 1904 날짜 시스템 안내 배너(#26)

결과: work/doc-helper-web/qa-v21-formula-pack-report.md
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
import zipfile
from datetime import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8841
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v21_formula_"))

SCENARIOS = {}
CUR = {"no": None, "checks": []}
CONSOLE_ERRORS, PAGE_ERRORS, DIALOGS = [], [], []


def scenario(no, title):
    def deco(fn):
        SCENARIOS[no] = {"no": no, "title": title, "fn": fn}
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    print(f"\n=== #{no:02d} {SCENARIOS[no]['title']} ===")


def check(name, ok, detail="", sev="hard"):
    d = "" if detail is None else str(detail)
    if len(d) > 1500:
        d = d[:1500] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "sev": sev, "detail": d})
    print(("  PASS " if ok else "  FAIL ") + f"[{sev}] " + name + ((" — " + d[:220]) if d else ""))


def write_xlsx(name, rows, sheet="Sheet1", as_text_cols=None, date1904=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    if date1904:
        wb.epoch = CALENDAR_MAC_1904
    for r in rows:
        ws.append(r)
    if as_text_cols:
        for row in ws.iter_rows():
            for c in row:
                if c.column in as_text_cols and c.value is not None:
                    c.number_format = "@"
                    c.data_type = "s"
    p = TMP / name
    wb.save(p)
    return p


def wait_text_in(page, sel, substr, timeout=10000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def state_xl(page):
    return page.evaluate("""() => {
      const x = window.__docHelper.xl;
      return { rows: x.data.length, headers: x.headers.slice(), data: JSON.parse(JSON.stringify(x.data)),
        steps: x.steps.map(s => s.label + (s.detail ? ' — ' + s.detail : '')), ec: Object.assign({}, x.editCount),
        dupRemoved: x.dupRemoved, blankRemoved: x.blankRemoved, origRows: x.origRows, origCols: x.origCols,
        hist: x.history.length, notices: (x.notices || []).slice(), textCols: x.textCols.slice() };
    }""")


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def reset_general(page):
    page.click('.tab[data-tab="general"]')
    page.wait_for_timeout(40)
    if page.is_visible("#workView"):
        page.evaluate("() => { window.__origConfirm = window.confirm; window.confirm = () => true; }")
        page.click("#xlResetBtn")
        page.evaluate("() => { if (window.__origConfirm) window.confirm = window.__origConfirm; }")
        page.wait_for_timeout(80)


def upload_single(page, path):
    reset_general(page)
    page.set_input_files("#xlFileInput", str(path))
    wait_text_in(page, "#xlFileName", Path(path).name)
    page.wait_for_timeout(260)


def download(page, sel, tag, timeout=30000):
    with page.expect_download(timeout=timeout) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


def sheet_xml(path, idx=1):
    with zipfile.ZipFile(path) as zin:
        return zin.read(f"xl/worksheets/sheet{idx}.xml").decode("utf-8")


def report_rows(path):
    wb = openpyxl.load_workbook(path)
    if "정리_리포트" not in wb.sheetnames:
        return wb, []
    ws = wb["정리_리포트"]
    return wb, [[("" if c.value is None else c.value) for c in r] for r in ws.iter_rows()]


# ================================================================
# #1 TOP 1 — 요약 행 이중 계산 차단 (isSummaryRow)
# ================================================================
@scenario(1, "TOP 1 — isSummaryRow 요약 행 차단: 비중 합 100% · 합계 2배 방지 · 정렬·중복·계산 보호")
def sc01(page):
    f = write_xlsx("v21_summary.xlsx", [
        ["품목", "수량", "단가", "금액"],
        ["사과", 2, 1000, 2000],
        ["배", 3, 2000, 6000],
        ["포도", 1, 3000, 3000],
    ], sheet="요약")
    upload_single(page, f)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    st = state_xl(page)
    d = st["data"]
    check("세로 합계·평균 행 — 3행→5행 · 📊 합계 [6, 6000, 11000] · 📊 평균 [2, 2000, 3666.67]",
          st["rows"] == 5 and d[3][0] == "📊 합계" and d[3][1] == 6 and d[3][2] == 6000 and d[3][3] == 11000
          and d[4][0] == "📊 평균" and d[4][1] == 2 and d[4][2] == 2000 and abs(float(d[4][3]) - 3666.67) < 0.01,
          {"sum": d[3], "avg": d[4]})
    # isSummaryRow 직접 검증
    sm = page.evaluate("""() => { const s = window.__docHelper.isSummaryRow;
      return [['📊 합계', 1, 2], ['x', '📊 평균'], ['📊  합계', ''], ['', '📊합계'], ['보통', 1], [null, null], []].map(s); }""")
    check("isSummaryRow 판별 — ['📊 합계',…]·['x','📊 평균']·['📊  합계']·['','📊합계'] → true · 일반 행 → false",
          sm == [True, True, True, True, False, False, False], sm)
    # 재삽입 차단
    page.click("#colTotalsBtn"); page.wait_for_timeout(180)
    st2 = state_xl(page)
    check("이미 요약 행이 있으면 다시 넣지 않음 — ‘이미 표에 합계·평균 요약 행이 있습니다’ · 5행 유지",
          "이미" in toast_text(page) and st2["rows"] == 5 and sum(1 for r in st2["data"] if str(r[0]).startswith("📊")) == 2,
          {"toast": toast_text(page), "rows": st2["rows"]})
    # 단순 계산 합계 — 요약 행이 빠져 11,000(3개)이어야 함 (2배 22,000이면 실패)
    page.select_option("#numColSel", "3"); page.wait_for_timeout(150)
    calc = page.evaluate("() => ({sum: calcSum.textContent, count: calcCount.textContent, note: calcNote.textContent})")
    check("단순 계산(금액) — 요약 행 제외 · 합계 11,000 · 개수 3개 (요약 행 포함 시 22,000/5개가 되는 버그 차단)",
          calc["sum"] == "11,000" and calc["count"] == "3개", calc)
    # 비중(%) — 분모에 📊 합계(11000)가 섞이면 9.09/27.27/13.64(합 50%)로 반토막 → 18.18/54.55/27.27(합 100%)
    page.select_option("#colCalcModeSel", "share"); page.wait_for_timeout(80)
    page.select_option("#pctShareSel", "3"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(260)
    st3 = state_xl(page)
    d3 = st3["data"]
    shares = [d3[0][4], d3[1][4], d3[2][4]]
    check("비중(%) — 18.18 · 54.55 · 27.27 (합 100.00%) · 요약 행 비중칸은 덮어쓰지 않고 빈칸",
          shares == [18.18, 54.55, 27.27] and abs(sum(shares) - 100) < 0.01 and d3[3][4] == "" and d3[4][4] == "",
          {"shares": shares, "sum": sum(shares), "summary_share": [d3[3][4], d3[4][4]]})
    check("비중 계산 뒤에도 요약 행 값 그대로 — 📊 합계 금액 11000 · 📊 평균 금액 3666.67",
          d3[3][0] == "📊 합계" and d3[3][3] == 11000 and abs(float(d3[4][3]) - 3666.67) < 0.01,
          {"sum_row": d3[3], "avg_row": d3[4]})
    # 할인율 적용 — 요약 행은 건드리지 않음
    page.select_option("#colCalcModeSel", "discount"); page.wait_for_timeout(80)
    page.select_option("#pctAmtSel", "3"); page.wait_for_timeout(60)
    page.select_option("#pctRateSel", "4"); page.wait_for_timeout(60)  # 비중(%) = 18.18 등 → 할인율로 쓰면 0~100 사이
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(260)
    st4 = state_xl(page)
    d4 = st4["data"]
    check("할인율 적용 — 데이터 3행만 계산(요약 행 2행은 빈칸 그대로, 합계 행 금액 11000 보존)",
          d4[3][0] == "📊 합계" and d4[3][3] == 11000 and d4[3][5] == "" and d4[4][5] == ""
          and d4[0][5] != "" and d4[1][5] != "" and d4[2][5] != "",
          {"h": st4["headers"], "summary": d4[3], "row0": d4[0]})
    # 정렬 — 요약 행은 항상 맨 아래에 남음
    page.select_option("#sortColSel", "3"); page.wait_for_timeout(80)
    page.click("#sortDescBtn"); page.wait_for_timeout(220)
    st5 = state_xl(page)
    d5 = st5["data"]
    check("내림차순 정렬(금액) — 데이터 [배, 포도, 사과] · 📊 합계·📊 평균 행은 정렬에서 빠져 맨 아래 유지",
          [d5[0][0], d5[1][0], d5[2][0]] == ["배", "포도", "사과"]
          and d5[3][0] == "📊 합계" and d5[4][0] == "📊 평균" and d5[3][3] == 11000,
          {"order": [r[0] for r in d5], "sum_row": d5[3]})
    page.click("#sortAscBtn"); page.wait_for_timeout(220)
    st6 = state_xl(page)
    d6 = st6["data"]
    check("오름차순 정렬(금액) — 데이터 [사과, 포도, 배] · 요약 행 맨 아래 유지",
          [d6[0][0], d6[1][0], d6[2][0]] == ["사과", "포도", "배"]
          and d6[3][0] == "📊 합계" and d6[4][0] == "📊 평균",
          [r[0] for r in d6])
    # 중복 삭제 — 요약 행 보호
    f2 = write_xlsx("v21_summary_dup.xlsx", [["이름", "금액"], ["A", 100], ["A", 100], ["B", 200]], sheet="중복")
    upload_single(page, f2)
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    page.click("#dupFindBtn"); page.wait_for_timeout(220)
    dup_text = page.inner_text("#dupResult")
    check("요약 행이 있어도 중복 찾기 — 데이터 중복 1건만 잡음 (요약 행은 중복 판정 제외)",
          "중복 1건" in dup_text, dup_text[:120])
    page.click("#dupDelBtn"); page.wait_for_timeout(240)
    st7 = state_xl(page)
    d7 = st7["data"]
    check("중복 행 삭제 — 데이터 3→2행 + 요약 2행 = 4행 · 📊 합계·📊 평균 행 그대로 보존",
          st7["rows"] == 4 and d7[2][0] == "📊 합계" and d7[3][0] == "📊 평균" and d7[2][1] == 300,
          {"rows": st7["rows"], "data": d7})
    # 가로(행별) 합계·평균 — 요약 행 건드리지 않음
    f3 = write_xlsx("v21_summary_rowcalc.xlsx", [
        ["품목", "수량", "단가", "금액"], ["사과", 2, 1000, 2000], ["배", 3, 2000, 6000], ["포도", 1, 3000, 3000],
    ], sheet="가로")
    upload_single(page, f3)
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    if not page.is_checked("#rowCalcAvgChk"):
        page.check("#rowCalcAvgChk")
    if not page.is_checked("#rowCalcSumChk"):
        page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st8 = state_xl(page)
    d8 = st8["data"]
    check("가로 합계·평균 계산(요약 행 있는 상태) — 📊 합계 행 [6, 6000, 11000] 유지 · 새 결과 열은 데이터 3행만 채움",
          len(st8["headers"]) == 6 and d8[3][0] == "📊 합계" and d8[3][1] == 6 and d8[3][2] == 6000 and d8[3][3] == 11000
          and d8[3][4] == "" and d8[3][5] == "" and d8[0][4] != "" and d8[0][5] != "",
          {"h": st8["headers"], "sum_row": d8[3], "row0": d8[0]})
    # 열 계산기(단가×수량) — 요약 행을 덮어쓰지 않음
    f4 = write_xlsx("v21_summary_colcalc.xlsx", [
        ["품목", "단가", "수량"], ["사과", 1000, 2], ["배", 2000, 3],
    ], sheet="열계산")
    upload_single(page, f4)
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    page.select_option("#colCalcModeSel", "formula"); page.wait_for_timeout(60)
    page.select_option("#colCalcASel", "1")
    page.select_option("#colCalcOpSel", "*")
    page.select_option("#colCalcBSel", "2"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(260)
    st9 = state_xl(page)
    d9 = st9["data"]
    check("열 계산(단가×수량) — 새 열 데이터 2행 [2000, 6000] · 📊 합계 행 단가 3000·수량 5 그대로, 새 열은 빈칸",
          st9["headers"] == ["품목", "단가", "수량", "단가×수량"]
          and d9[0][3] == 2000 and d9[1][3] == 6000
          and d9[2][0] == "📊 합계" and d9[2][1] == 3000 and d9[2][2] == 5 and d9[2][3] == "",
          {"h": st9["headers"], "data": d9})


# ================================================================
# #2 TOP 2 — 진짜 엑셀 수식 =SUM / =AVERAGE + 캐시 값(v)
# ================================================================
@scenario(2, "TOP 2 — .xlsx 진짜 수식 =SUM/AVERAGE + 캐시 값(v) · 체크박스 ON/OFF · CSV/TSV 평문")
def sc02(page):
    f = write_xlsx("v21_formula.xlsx", [
        ["품목", "수량", "단가", "금액"],
        ["사과", 2, 1000, 2000],
        ["배", 3, 2000, 6000],
        ["포도", 1, 3000, 3000],
    ], sheet="수식")
    upload_single(page, f)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    chk = page.evaluate("() => ({ exists: !!document.getElementById('xlKeepFormulaChk'), checked: document.getElementById('xlKeepFormulaChk') && document.getElementById('xlKeepFormulaChk').checked, label: document.getElementById('xlKeepFormulaWrap') ? document.getElementById('xlKeepFormulaWrap').textContent : '' })")
    check("#xlKeepFormulaChk 체크박스 — 존재 · 기본 ON · 안내 ‘합계·평균을 엑셀 수식(=SUM·=AVERAGE)으로 저장’",
          chk["exists"] and chk["checked"] and "수식" in chk["label"], chk)
    name, out = download(page, "#xlDlXlsxBtn", "formula_on")
    wb_f = openpyxl.load_workbook(out)                 # 수식 문자열
    ws_f = wb_f.worksheets[0]
    wb_v = openpyxl.load_workbook(out, data_only=True)  # 캐시 값
    ws_v = wb_v.worksheets[0]
    f_vals = [[c.value for c in r] for r in ws_f.iter_rows()]
    v_vals = [[c.value for c in r] for r in ws_v.iter_rows()]
    check("data_only=False — 📊 합계 행 '=SUM(B2:B4)'·'=SUM(C2:C4)'·'=SUM(D2:D4)' · 📊 평균 행 '=AVERAGE(B2:B4)'·'=AVERAGE(C2:C4)'·'=AVERAGE(D2:D4)'",
          f_vals[4][1] == "=SUM(B2:B4)" and f_vals[4][2] == "=SUM(C2:C4)" and f_vals[4][3] == "=SUM(D2:D4)"
          and f_vals[5][1] == "=AVERAGE(B2:B4)" and f_vals[5][2] == "=AVERAGE(C2:C4)" and f_vals[5][3] == "=AVERAGE(D2:D4)",
          {"sum": f_vals[4], "avg": f_vals[5]})
    check("data_only=True(캐시 값) — 합계 [6, 6000, 11000] · 평균 [2, 2000, 3666.67] · 라벨 '📊 합계'·'📊 평균'",
          v_vals[4][0] == "📊 합계" and v_vals[4][1:4] == [6, 6000, 11000]
          and v_vals[5][0] == "📊 평균" and v_vals[5][1] == 2 and v_vals[5][2] == 2000 and abs(float(v_vals[5][3]) - 3666.67) < 0.01,
          {"sum": v_vals[4], "avg": v_vals[5]})
    xml_on = sheet_xml(out, 1)
    check("sheet XML — <c r=\"B5\"><f>SUM(B2:B4)</f><v>6</v></c> · <c r=\"B6\"><f>AVERAGE(B2:B4)</f><v>2</v></c> (수식+캐시 동시 기록)",
          bool(re.search(r'<c r="B5"[^>]*><f>SUM\(B2:B4\)</f><v>6</v></c>', xml_on))
          and bool(re.search(r'<c r="B6"[^>]*><f>AVERAGE\(B2:B4\)</f><v>2</v></c>', xml_on)),
          xml_on[xml_on.find('r="B5"') - 20: xml_on.find('r="B5"') + 160])
    # CSV·TSV는 평문 숫자만 (수식 인젝션 방어와 충돌 없음)
    _, csv_on = download(page, "#xlDlCsvBtn", "formula_csv")
    csv_text = csv_on.read_bytes().decode("utf-8-sig")
    check("CSV — 합계·평균은 평문 숫자(6 · 6000 · 11000) · '=SUM'·'=AVERAGE' 문자열 없음",
          "📊 합계,6,6000,11000" in csv_text and "📊 평균,2,2000,3666.67" in csv_text
          and "=SUM" not in csv_text and "=AVERAGE" not in csv_text,
          csv_text[:200])
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(200)
    tsv = page.evaluate("async () => await navigator.clipboard.readText()")
    check("TSV 복사 — 합계·평균 평문 숫자 그대로 · 수식 문자열 없음",
          "📊 합계\t6\t6000\t11000" in tsv and "📊 평균\t2\t2000\t3666.67" in tsv and "=SUM" not in tsv,
          tsv[-120:])
    # 체크박스 OFF → 숫자만 (수식 없음)
    page.uncheck("#xlKeepFormulaChk"); page.wait_for_timeout(60)
    _, out_off = download(page, "#xlDlXlsxBtn", "formula_off")
    wb_off = openpyxl.load_workbook(out_off)
    ws_off = wb_off.worksheets[0]
    off_vals = [[c.value for c in r] for r in ws_off.iter_rows()]
    xml_off = sheet_xml(out_off, 1)
    check("체크박스 OFF — 수식 없이 숫자만 [6, 6000, 11000]·[2, 2000, 3666.67] · XML에 <f> 없음",
          off_vals[4][1:4] == [6, 6000, 11000] and off_vals[5][1] == 2 and abs(float(off_vals[5][3]) - 3666.67) < 0.01
          and "<f>" not in xml_off,
          {"sum": off_vals[4], "has_f": "<f>" in xml_off})
    page.check("#xlKeepFormulaChk"); page.wait_for_timeout(60)


# ================================================================
# #3 TOP 3 — parseIntLike 부호·통화·한글 단위 혼종
# ================================================================
@scenario(3, "TOP 3 — parseIntLike 부호·통화·괄호·한글 단위 혼종(₩ -12,500 · △₩15,000 · (₩10,000) · 3만5천원)")
def sc03(page):
    parsed = page.evaluate("""() => { const p = window.__docHelper.parseIntLike;
      return ['₩ -12,500','- ₩12,500','△₩15,000','(₩10,000)','￦-3,000','3만5천원','5천원','2억3,000만원',
              '₩12,500','(15,000)','△15,000','10,000원','-3,000','＋１０，０００원','－３５，０００원',
              '10%','3일전','3원 4개','무료',''].map(p); }""")
    exp = [-12500, -12500, -15000, -10000, -3000, 35000, 5000, 230000000,
           12500, -15000, -15000, 10000, -3000, 10000, -35000,
           None, None, None, None, None]
    check("parseIntLike 혼종 15종 — '₩ -12,500'→-12500 · '△₩15,000'→-15000 · '(₩10,000)'→-10000 · '￦-3,000'→-3000 · '3만5천원'→35000",
          parsed[:15] == exp[:15], list(zip(['₩ -12,500', '- ₩12,500', '△₩15,000', '(₩10,000)', '￦-3,000', '3만5천원', '5천원', '2억3,000만원'], parsed[:8])))
    check("한글 단위 정확값 — '5천원'=5000 · '2억3,000만원'=230,000,000",
          parsed[6] == 5000 and parsed[7] == 230000000, parsed[6:8])
    check("기존 규칙 유지 — '10%'·'3일전'·'3원 4개'·'무료'·빈칸 → null",
          parsed[15:] == [None, None, None, None, None], parsed[15:])
    # 실제 셀 합산 — 혼종 6개 합 -18,000 · 개수 6개
    f = write_xlsx("v21_mixed.xlsx", [
        ["항목", "금액"],
        ["a", "₩ -12,500"], ["b", "- ₩12,500"], ["c", "△₩15,000"],
        ["d", "(₩10,000)"], ["e", "￦-3,000"], ["f", "3만5천원"],
    ], sheet="혼종", as_text_cols=[2])
    upload_single(page, f)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(150)
    calc = page.evaluate("() => ({sum: calcSum.textContent, count: calcCount.textContent, note: calcNote.textContent})")
    check("업로드 후 단순 계산 — 혼종 6칸 합계 -18,000 · 숫자 6개(누락 0)",
          calc["sum"] == "-18,000" and calc["count"] == "6개", calc)


# ================================================================
# #4 #25 — HEADER_SYNONYMS 복합어 보호
# ================================================================
@scenario(4, "#25 HEADER_SYNONYMS 복합어 보호 — 주문자 전화번호 ≠ 수취인 전화번호 ≠ 전화번호")
def sc04(page):
    keys = page.evaluate("""() => { const m = window.__docHelper.mergeHeaderKey;
      return { order: m('주문자 전화번호'), recv: m('수취인 전화번호'), recv2: m('수취인 연락처'), phone: m('전화번호'), contact: m('연락처'),
               addr: m('배송지'), addr2: m('배송지 주소'), name: m('성함'), orderName: m('주문자'), company: m('회사 전화번호') }; }""")
    check("mergeHeaderKey — '주문자 전화번호'→'주문자전화번호' · '수취인 전화번호'→'수취인전화번호' · '수취인 연락처'→'수취인연락처' (동의어 병합 안 함)",
          keys["order"] == "주문자전화번호" and keys["recv"] == "수취인전화번호" and keys["recv2"] == "수취인연락처",
          keys)
    check("정확 일치 동의어는 그대로 병합 — '전화번호'·'연락처'→'__syn:전화번호' · '배송지'→'__syn:주소' · '성함'·'주문자'→'__syn:고객명'",
          keys["phone"] == "__syn:전화번호" and keys["contact"] == "__syn:전화번호" and keys["addr"] == "__syn:주소"
          and keys["name"] == "__syn:고객명" and keys["orderName"] == "__syn:고객명",
          keys)
    check("복합어 보호 — '배송지 주소'→'배송지주소' · '회사 전화번호'→'회사전화번호' (뜻 다른 열 오병합 금지)",
          keys["addr2"] == "배송지주소" and keys["company"] == "회사전화번호", keys)
    f1 = write_xlsx("v21_syn1.xlsx", [["주문자 전화번호", "수취인 전화번호", "전화번호", "고객명"], ["010-1111-1111", "010-2222-2222", "010-3333-3333", "김민수"]], sheet="1월")
    f2 = write_xlsx("v21_syn2.xlsx", [["주문자 전화번호", "수취인 연락처", "연락처", "성함"], ["010-4444-4444", "010-5555-5555", "010-6666-6666", "박지훈"]], sheet="2월")
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(f1), str(f2)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=20000)
    page.wait_for_timeout(250)
    st = state_xl(page)
    check("2개 파일 병합 — 머리글 [원본 파일, 주문자 전화번호, 수취인 전화번호, 전화번호, 고객명, 수취인 연락처] (6열 · 오병합 0)",
          st["headers"] == ["원본 파일", "주문자 전화번호", "수취인 전화번호", "전화번호", "고객명", "수취인 연락처"],
          st["headers"])
    check("값 정렬 — 2월 행: 주문자 전화번호 010-4444-4444 · 수취인 연락처(6열) 010-5555-5555 · 연락처는 전화번호 열로 010-6666-6666 · 성함은 고객명 열로 박지훈",
          st["data"][1][1] == "010-4444-4444" and st["data"][1][5] == "010-5555-5555"
          and st["data"][1][3] == "010-6666-6666" and st["data"][1][4] == "박지훈",
          st["data"][1])
    syn = [s for s in st["steps"] if "동의어 열 통합" in s]
    check("단계 로그 ‘동의어 열 통합’ — 연락처 → 전화번호 · 성함 → 고객명 (주문자/수취인 복합어는 로그에 없음)",
          bool(syn) and "연락처 → 전화번호" in syn[0] and "성함 → 고객명" in syn[0]
          and "주문자" not in syn[0] and "수취인" not in syn[0],
          syn)


# ================================================================
# #5 #29 — 인라인 편집 중 정렬·삭제·탭 이동·다운로드 가드
# ================================================================
@scenario(5, "#29 인라인 편집 가드 — 편집 중 정렬·중복 삭제·탭 이동·다운로드 시 자동 종료(cellEdit)")
def sc05(page):
    f = write_xlsx("v21_editguard.xlsx", [["이름", "금액"], ["가", 100], ["나", 200], ["다", 300]], sheet="편집")
    upload_single(page, f)
    pe0 = len(PAGE_ERRORS)
    # 정렬 가드
    page.locator('#xlPreviewTable td[data-r="0"][data-c="0"]').dblclick(); page.wait_for_timeout(120)
    act0 = page.evaluate("() => window.__docHelper.cellEditActive()")
    page.evaluate("() => window.__docHelper.xlSort(-1)"); page.wait_for_timeout(200)
    st = state_xl(page)
    act1 = page.evaluate("() => window.__docHelper.cellEditActive()")
    first = page.evaluate("() => { const td = document.querySelector('#xlPreviewTable td[data-r=\"0\"][data-c=\"0\"]'); return { editable: td.getAttribute('contenteditable'), text: td.textContent }; }")
    check("편집 중 정렬(xlSort) — 편집 상태 해제 · 첫 행 ‘다’로 내림차순 정렬 · contenteditable 제거 · pageerror 0",
          act0 is True and act1 is False and st["data"][0][0] == "다" and first["editable"] is None and len(PAGE_ERRORS) == pe0,
          {"act0": act0, "act1": act1, "rows": [r[0] for r in st["data"]], "td": first})
    # xlChanged 가드
    page.locator('#xlPreviewTable td[data-r="0"][data-c="1"]').dblclick(); page.wait_for_timeout(100)
    page.evaluate("() => window.__docHelper.xlChanged()"); page.wait_for_timeout(160)
    act2 = page.evaluate("() => window.__docHelper.cellEditActive()")
    check("편집 중 xlChanged — 편집 취소 후 다시 그려도 예외 없음 · cellEdit 해제",
          act2 is False and len(PAGE_ERRORS) == pe0, {"act2": act2, "pageerrors": PAGE_ERRORS[pe0:]})
    # 탭 이동 가드
    page.locator('#xlPreviewTable td[data-r="0"][data-c="0"]').dblclick(); page.wait_for_timeout(100)
    page.evaluate("() => window.__docHelper.switchTab('seller')"); page.wait_for_timeout(120)
    act3 = page.evaluate("() => window.__docHelper.cellEditActive()")
    page.evaluate("() => window.__docHelper.switchTab('general')"); page.wait_for_timeout(100)
    check("편집 중 탭 이동(switchTab) — 편집 자동 취소 · 셀러 탭 이동 성공 · cellEdit 해제",
          act3 is False and len(PAGE_ERRORS) == pe0, {"act3": act3})
    # 다운로드 가드
    page.locator('#xlPreviewTable td[data-r="0"][data-c="0"]').dblclick(); page.wait_for_timeout(100)
    act4a = page.evaluate("() => window.__docHelper.cellEditActive()")
    _, out = download(page, "#xlDlXlsxBtn", "editguard")
    act4 = page.evaluate("() => window.__docHelper.cellEditActive()")
    check("편집 중 .xlsx 다운로드 — 편집 자동 종료 후 정상 저장 · 다운로드 성공 · cellEdit 해제",
          act4a is True and act4 is False and out.exists() and out.stat().st_size > 1000, {"act4a": act4a, "act4": act4})
    # 중복 삭제 가드
    f2 = write_xlsx("v21_editguard_dup.xlsx", [["이름", "금액"], ["A", 100], ["A", 100], ["B", 200]], sheet="중복2")
    upload_single(page, f2)
    page.click("#dupFindBtn"); page.wait_for_timeout(220)
    page.locator('#xlPreviewTable td[data-r="0"][data-c="0"]').dblclick(); page.wait_for_timeout(100)
    act5a = page.evaluate("() => window.__docHelper.cellEditActive()")
    page.evaluate("() => window.__docHelper.xlDeleteDups()"); page.wait_for_timeout(220)
    act5 = page.evaluate("() => window.__docHelper.cellEditActive()")
    st2 = state_xl(page)
    check("편집 중 중복 행 삭제(xlDeleteDups) — 편집 자동 취소 · 중복 1행 삭제(3→2행) · 예외 없음",
          act5a is True and act5 is False and st2["rows"] == 2 and len(PAGE_ERRORS) == pe0,
          {"act5a": act5a, "act5": act5, "rows": st2["rows"], "pageerrors": PAGE_ERRORS[pe0:]})


# ================================================================
# #6 #28 — patchLongDigitsFromXlsx XML 15MB 상한 가드
# ================================================================
@scenario(6, "#28 XML 15MB 상한 가드 — 15MB 경계 단위 검증 + 코드 경로(건너뛰기·안내) 확인")
def sc06(page):
    units = page.evaluate("""() => { const H = window.__docHelper; const f = H.isXmlTooLargeForPatch;
      return { max: H.XML_PATCH_MAX_BYTES, at15: f(15 * 1024 * 1024), over15: f(15 * 1024 * 1024 + 1), small: f(2 * 1024 * 1024), huge: f(30 * 1024 * 1024) }; }""")
    check("XML_PATCH_MAX_BYTES = 15 × 1024 × 1024 (15,728,640) · isXmlTooLargeForPatch 경계: 15MB 정확히 false · +1byte true · 2MB false · 30MB true",
          units["max"] == 15 * 1024 * 1024 and units["at15"] is False and units["over15"] is True
          and units["small"] is False and units["huge"] is True, units)
    src = (BASE / "index.html").read_text(encoding="utf-8")
    i_guard = src.find("if (isXmlTooLargeForPatch(entries[f] && entries[f].byteLength))")
    i_dec = src.find("const xml = dec(entries[f]);", i_guard if i_guard >= 0 else 0)
    i_skip = src.find("skippedLarge.push({ sheet:", i_guard if i_guard >= 0 else 0)
    check("코드 경로 — 시트 XML 크기 검증(isXmlTooLargeForPatch) → skippedLarge 기록 → 해제(dec(entries[f])) 전에 continue",
          i_guard > 0 and i_dec > i_guard and i_skip > i_guard and i_skip < i_dec,
          {"guard": i_guard, "skip": i_skip, "dec": i_dec})
    notice_txt = "대용량 파일이라 17자리 숫자 원문 복원은 생략했습니다."
    check("안내 문구 — ‘대용량 파일이라 17자리 숫자 원문 복원은 생략했습니다. (시트 XML NMB > 15MB)’가 xl.notices에 추가되는 경로 존재",
          notice_txt in src and "skipped[0].mb + 'MB > 15MB)'" in src and "xl.notices.push('" + notice_txt in src, "")


# ================================================================
# #7 TOP 5 #24 — CSV 앞자리 0 유지 옵션
# ================================================================
@scenario(7, "TOP 5 #24 — CSV 앞자리 0 유지 옵션(=\"00123\") 기본 OFF · ON 시 0 보존 · 수식 인젝션 방어 유지")
def sc07(page):
    f = write_xlsx("v21_leadingzero.xlsx", [
        ["코드", "전화", "수량"],
        ["00123", "010-1234-5678", 10],
        ["00456", "010-9999-8888", 20],
    ], sheet="앞자리0", as_text_cols=[1, 2])
    upload_single(page, f)
    st = state_xl(page)
    check("업로드 — '00123'·'010-1234-5678' 문자열 그대로",
          st["data"][0][0] == "00123" and st["data"][0][1] == "010-1234-5678", st["data"][0])
    ui = page.evaluate("() => { const c = document.getElementById('xlKeepZeroChk'); const w = document.getElementById('xlKeepZeroWrap'); return { exists: !!c, checked: c && c.checked, label: w ? w.textContent : '' }; }")
    check("#xlKeepZeroChk 체크박스 — 존재 · 기본 OFF · 안내 ‘앞자리 0 유지 (엑셀용: =\"00123\")’",
          ui["exists"] and ui["checked"] is False and "앞자리 0 유지" in ui["label"] and '="00123"' in ui["label"], ui)
    # OFF 다운로드 — 기존과 동일한 평문
    _, out_off = download(page, "#xlDlCsvBtn", "zero_off")
    rows_off = list(csv.reader(io.StringIO(out_off.read_bytes().decode("utf-8-sig"))))
    check("OFF 다운로드 — '00123' 평문 그대로 · '=\"00123\"' 래핑 없음",
          rows_off[1][0] == "00123" and rows_off[1][1] == "010-1234-5678" and '="00123"' not in out_off.read_text(encoding="utf-8-sig"),
          rows_off)
    # ON 다운로드
    page.check("#xlKeepZeroChk"); page.wait_for_timeout(60)
    _, out_on = download(page, "#xlDlCsvBtn", "zero_on")
    raw_on = out_on.read_bytes().decode("utf-8-sig")
    rows_on = list(csv.reader(io.StringIO(raw_on)))
    check("ON 다운로드 — csv 셀 값 '=\"00123\"' · '=\"010-1234-5678\"' (엑셀에서 앞자리 0 보존) · 숫자 10은 평문 유지",
          rows_on[1][0] == '="00123"' and rows_on[1][1] == '="010-1234-5678"' and rows_on[1][2] == "10"
          and rows_on[2][0] == '="00456"' and rows_on[0][0] == "코드" and rows_on[0][2] == "수량",
          {"raw": raw_on.splitlines()[1], "parsed": rows_on[1]})
    # toCsvText 단위 — ON/OFF + 수식 인젝션 방어 유지
    cv = page.evaluate("""() => { const c = window.__docHelper.toCsvText;
      return { off: c([['00123'], ['10'], ['=EVIL()']]),
               on: c([['00123'], ['10'], ['=EVIL()']], { keepLeadingZero: true }),
               onCol: c([['ABC-1'], ['123']], { keepLeadingZero: true, textCols: [0] }) }; }""")
    check("toCsvText 단위 — OFF: '00123'·'10' 평문 · ON: CSV 이스케이프 \"=\"\"00123\"\"\" · '=EVIL()'은 여전히 작은따옴표로 무력화",
          cv["off"].splitlines()[0] == "00123" and cv["off"].splitlines()[2] == "'=EVIL()"
          and list(csv.reader(io.StringIO(cv["on"])))[0][0] == '="00123"' and list(csv.reader(io.StringIO(cv["on"])))[2][0] == "'=EVIL()",
          cv)
    check("toCsvText ON + 텍스트 보호 열 — 'ABC-1'(텍스트 열)은 =\"ABC-1\"로, 숫자 '123'은 평문",
          list(csv.reader(io.StringIO(cv["onCol"])))[0][0] == '="ABC-1"' and cv["onCol"].splitlines()[1] == "123", cv["onCol"])
    page.uncheck("#xlKeepZeroChk"); page.wait_for_timeout(40)


# ================================================================
# #8 보너스 — 정리_리포트 공유 문구 · 1904 날짜 시스템 안내
# ================================================================
@scenario(8, "보너스 — 정리_리포트 공유 문구 1줄 · Mac 1904 날짜 시스템 안내 배너(#26)")
def sc08(page):
    f = write_xlsx("v21_report.xlsx", [["항목", "금액"], ["사과", 2000], ["배", 6000]], sheet="리포트")
    upload_single(page, f)
    _, out = download(page, "#xlDlXlsxBtn", "report")
    wb, rep = report_rows(out)
    share_txt = "엑셀싹(excelssak)으로 정리됨 — 무료·무가입·서버 전송 0 · https://kimmyeongjun175.github.io/excelssak/"
    cells = [str(c) for r in rep for c in r if c not in (None, "")]
    hits = [c for c in cells if c == share_txt]
    check("정리_리포트 맨 아래 공유 문구 1줄 — 정확히 1회 · 시트 [리포트, 정리_리포트] 유지",
          len(hits) == 1 and "정리_리포트" in wb.sheetnames and str(rep[-1][1]) == share_txt,
          {"last": rep[-1], "hits": len(hits), "sheets": wb.sheetnames})
    # 1904
    from datetime import date
    f1904 = write_xlsx("v21_1904.xlsx", [["날짜", "금액"], [date(2026, 1, 18), 1000], [date(2026, 1, 19), 2000]], sheet="맥날짜", date1904=True)
    with zipfile.ZipFile(f1904) as zin:
        wbxml = zin.read("xl/workbook.xml").decode("utf-8")
    upload_single(page, f1904)
    notice = page.inner_text("#xlDataNotice")
    vis = page.evaluate("() => !document.getElementById('xlDataNotice').hidden")
    st = state_xl(page)
    check("Mac(1904) 날짜 시스템 파일 — workbook.xml에 date1904 기록 확인 + 안내 배너 ‘Mac(1904) 날짜 형식 파일입니다. 날짜 열을 확인해 주세요.’ 노출",
          ("date1904" in wbxml) and vis and "Mac(1904) 날짜 형식 파일입니다. 날짜 열을 확인해 주세요." in notice and st["rows"] == 2,
          {"wbxml": wbxml[:200], "notice": notice, "rows": st["rows"]})
    # 일반 파일은 1904 안내 없음
    upload_single(page, f)
    notice2 = page.inner_text("#xlDataNotice")
    check("일반 파일 — 1904 안내 문구 없음", "1904" not in notice2, notice2)


def main():
    wanted = [int(a) for a in sys.argv[1:] if a.isdigit()]
    nos = sorted(SCENARIOS.keys()) if not wanted else sorted(set(wanted))
    server = subprocess.Popen([sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
                              cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    t0 = time.time()
    while time.time() - t0 < 10:
        s = socket.socket(); s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", PORT)); s.close(); break
        except OSError:
            s.close(); time.sleep(0.15)
    outcomes = []
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            ctx.grant_permissions(["clipboard-read", "clipboard-write"], origin=f"http://127.0.0.1:{PORT}")
            page = ctx.new_page()
            page.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
            page.on("dialog", lambda d: (DIALOGS.append(d.message), d.dismiss()))
            page.goto(URL, wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.evaluate("() => localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            for no in nos:
                sc = SCENARIOS[no]
                begin(no)
                ce0, pe0, dg0 = len(CONSOLE_ERRORS), len(PAGE_ERRORS), len(DIALOGS)
                try:
                    sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                    traceback.print_exc()
                checks = [dict(c) for c in CUR["checks"]]
                out = {"no": no, "title": sc["title"], "checks": checks,
                       "console": len(CONSOLE_ERRORS) - ce0, "pageerror": len(PAGE_ERRORS) - pe0}
                outcomes.append(out)
                print(f"--- #{no:02d}: {sum(1 for c in checks if c['ok'])}/{len(checks)} console {out['console']} pageerror {out['pageerror']} ---")
            ctx.close(); browser.close()
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()

    if not wanted:
        L = []
        L.append("# 🧾 엑셀싹 v21 — 수식 보존 · 요약 행 차단 · 함정 #21~#30 실측 리포트 (qa-v21-formula-pack)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({ (BASE / 'index.html').stat().st_size:,} bytes, v21)")
        L.append("- 실행 방법: `python3 test_v21_formula_pack.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl(data_only=False/True)로 .xlsx 재검증.")
        tot = sum(len(o["checks"]) for o in outcomes)
        ok = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
        L.append(f"- **결과: 시나리오 {sum(1 for o in outcomes if all(c['ok'] for c in o['checks']))}/{len(outcomes)} PASS · 세부 체크 {ok}/{tot}**")
        L.append("")
        L.append("| # | 시나리오 | 결과 | 체크 |")
        L.append("|---|---|:---:|---|")
        for o in outcomes:
            okc = sum(1 for c in o["checks"] if c["ok"])
            L.append(f"| #{o['no']:02d} | {o['title']} | {'✅ PASS' if okc == len(o['checks']) else '❌ FAIL'} | {okc}/{len(o['checks'])} |")
        L.append("")
        L.append("## 세부 체크")
        L.append("")
        for o in outcomes:
            L.append(f"### #{o['no']:02d} {o['title']}")
            for c in o["checks"]:
                L.append(f"- {'✅' if c['ok'] else '❌'} [{c['sev']}] {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
            L.append("")
        L.append("## 알려진 한계 (정직 기록)")
        L.append("- 진짜 엑셀 수식은 **세로 합계·평균 행(📊 합계·📊 평균)**에만 넣습니다. 가로 계산(단가×수량 등)의 결과 칸은 숫자 값으로 저장됩니다(수식 보존은 세로 합계·평균 1순위만 적용).")
        L.append("- 합계·평균 수식의 범위는 머리글 다음 행(2행)부터 첫 요약 행 바로 위까지입니다. 요약 행이 중간에 끼어 있으면 그 위까지의 연속 범위만 계산합니다(정렬·재삽입으로 요약 행은 항상 맨 아래에 유지).")
        L.append("- 15MB XML 상한은 **17자리 숫자 원문 복원(patchLongDigitsFromXlsx) 단계만** 건너뜁니다. 시트 읽기 자체는 SheetJS가 처리합니다.")
        L.append("- CSV 앞자리 0 유지(=\"00123\")는 엑셀에서 열 때만 유용한 형식입니다. 구글 시트·다른 도구에서는 수식 문자열로 보일 수 있어 기본 OFF로 두었습니다.")
        L.append("- Mac(1904) 날짜 시스템은 **안내 배너만** 띄우고, 날짜 변환은 SheetJS(cellDates:true)의 기본 처리를 따릅니다.")
        L.append("")
        (BASE / "qa-v21-formula-pack-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v21-formula-pack-report.md")

    print("\n===== v21 formula pack 결과 =====")
    allok = True
    for o in outcomes:
        okc = sum(1 for c in o["checks"] if c["ok"])
        bad = [c["name"] for c in o["checks"] if not c["ok"]]
        print(f"  #{o['no']:02d} {okc}/{len(o['checks'])}" + ((" FAIL: " + "; ".join(bad)) if bad else ""))
        allok = allok and not bad
    for o in outcomes:
        if o["console"] or o["pageerror"]:
            print(f"  !! #{o['no']:02d} console {o['console']} pageerror {o['pageerror']}")
            allok = False
    return 0 if allok else 1


if __name__ == "__main__":
    sys.exit(main())
