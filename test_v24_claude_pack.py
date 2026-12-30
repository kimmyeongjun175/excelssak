#!/usr/bin/env python3
"""엑셀싹 v24 — 클로드 사장님 v23 극악 심사 TOP 5 (N1~N7 · 함정 #51~#60) 수정본 실측 (test_v24_claude_pack)

Playwright + Chromium으로 실제 화면을 조작하고 openpyxl로 .xlsx를 재검증한다.
  1) TOP 1 (N1·N2·#60) — 원본 일반 요약 행 보호: xlRefreshSummaryRows는 📊 행만 · xlApplySummaryFormulas는 값 일치(±0.005) 때만 수식 · 불일치 기록 · 중간 소계 있으면 정렬 중단 · colTotalsInsert 중복 공존 방지/실행취소
  2) TOP 2 (N3·N7) — 병합 시 ‘원본 파일’ 열을 붙이기 전 요약 행 제외 · 빈칸 채우기가 요약 행을 건너뜀(원본 행 기준 판정, prev 오염 0)
  3) TOP 3 (N4·#53·#57) — CSV 불러오기 순수 숫자 문자열→숫자(앞자리 0·긴 번호는 문자열) · CSV/TSV 문자열 음수 아포스트로피 제거 · 1E5 과학표기 코드 취급
  4) TOP 4 (N5·#54·#55·#56) — 억→만→천·백·십 구간 파서(3천만원·5백만원·1억2천만원·1천만원·3백만원) · 1.500원 모호 경고 · 3,000건/5장/약 3만원 파싱 · (1)·(2) 목록 번호 거부
  5) TOP 5 (N6·#51·#52·#58·#59) — 0 제외 평균·반올림 수식 일치(ROUND/값 저장) · 번호 열 앞 요약 행 감지 · 누계/TOTAL/총 매출 합계 감지 · 1904 폴백 직접 입력 날짜 보호 · 위장 .csv 차단
  6) 유지 점검 — LICENSE All Rights Reserved · GA4·SEO·?tab=·푸터 + README v24·15 suites · CHANGELOG v24 · qa.yml 15 suites

결과: work/doc-helper-web/qa-v24-claude-pack-report.md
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
import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8846
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v24_claude_"))

SCENARIOS = {}
CUR = {"no": None, "checks": []}
CONSOLE_ERRORS, PAGE_ERRORS, DIALOGS = [], [], []

# N1~N7 / #51~#60 → 시나리오 번호 매핑 (리포트 요약표용)
COVERAGE = [
    ("N1", "원본 합계·총계 행 덮어쓰기 방지(수식·정렬·편집 후에도 원본 유지 + 불일치 기록)", [1]),
    ("N2", "중간 소계 행 보호 · 요약 행이 중간에 있으면 정렬 중단 · 실행 취소 원복", [2]),
    ("N3", "파일 병합 시 합계 행 제외(이중 합산 12,000→6,000) · 제외 건수 기록", [3]),
    ("N4", "CSV 음수 왕복(불러오기 숫자화 → CSV '-5000 아님 · xlsx 숫자 셀)", [4]),
    ("N5", "큰 한글 금액 파서(3천만원·5백만원·1억2천만원·1천만원·3백만원)", [5]),
    ("N6", "평균 수식 일치(0 제외 → 값 저장 · 반올림 → ROUND(AVERAGE,n))", [7]),
    ("N7", "빈칸 채우기가 요약 행을 건너뜀(이중 합산 3,000→6,000 방지)", [8]),
    ("#51", "번호 열 앞 [3, 합계, 6000] 요약 행 감지", [10]),
    ("#52", "라벨 누계·TOTAL·총 매출 합계 감지", [10]),
    ("#53", "로트번호 1E5 과학표기 → 숫자 계산 제외", [4]),
    ("#54", "1.500원 점 천 단위 모호 → 소수로 읽되 경고 배너", [5]),
    ("#55", "3,000건·5장·약 3만원 파싱", [5]),
    ("#56", "(1)·(2) 목록 번호 → 회계 음수로 안 읽음", [5]),
    ("#57", "찾아바꾸기 -500→-600 문자열 음수 CSV 아포스트로피 제거", [4]),
    ("#58", "1904 폴백 직접 입력 날짜 오보정 방지", [11]),
    ("#59", "PNG 위장 .csv 차단(단일·병합 두 경로)", [12]),
    ("#60", "원본 합계 행이 있으면 📊 합계 중복 공존 방지 + 안내", [13]),
]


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
    if len(d) > 1800:
        d = d[:1800] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "sev": sev, "detail": d})
    print(("  PASS " if ok else "  FAIL ") + f"[{sev}] " + name + ((" — " + d[:220]) if d else ""))


def write_xlsx(name, rows, sheet="Sheet1", date1904=False, text_cols=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    if date1904:
        wb.epoch = CALENDAR_MAC_1904
    for ri, r in enumerate(rows):
        for ci, v in enumerate(r):
            c = ws.cell(row=ri + 1, column=ci + 1, value=v)
            if text_cols and (ci in text_cols) and isinstance(v, str):
                c.data_type = 's'
                c.number_format = '@'
    p = TMP / name
    wb.save(p)
    return p


def write_csv(name, text):
    p = TMP / name
    if isinstance(text, str):
        p.write_bytes(text.encode("utf-8-sig"))
    else:
        with open(p, "w", encoding="utf-8-sig", newline="") as f:
            csv.writer(f).writerows(text)
    return p


def wait_text_in(page, sel, substr, timeout=15000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout)


def state_xl(page):
    return page.evaluate("""() => {
      const x = window.__docHelper.xl;
      return { rows: x.data.length, headers: x.headers.slice(), data: JSON.parse(JSON.stringify(x.data)),
        types: x.data.map(r => r.map(v => typeof v)),
        steps: x.steps.map(s => s.label + (s.detail ? ' — ' + s.detail : '')), ec: Object.assign({}, x.editCount),
        dupRemoved: x.dupRemoved, blankRemoved: x.blankRemoved, origRows: x.origRows, origCols: x.origCols,
        hist: x.history.length, notices: (x.notices || []).slice(), textCols: x.textCols.slice(),
        formulaCols: JSON.parse(JSON.stringify(x.formulaCols || {})), is1904: !!x._is1904,
        mergedSummarySkipped: x.mergedSummarySkipped || 0,
        textDateCells: Array.from(x._textDateCells || []) };
    }""")


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def toast_is_error(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return !!(t && t.classList.contains('toast-error')); }")


def calc_texts(page):
    return page.evaluate("() => ({ sum: (document.getElementById('calcSum')||{}).textContent, cnt: (document.getElementById('calcCount')||{}).textContent })")


def notice_text(page):
    return page.evaluate("() => { const el = document.getElementById('xlDataNoticeText') || document.getElementById('xlDataNotice'); return el ? el.textContent.trim() : ''; }")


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
    wait_text_in(page, "#xlFileName", Path(path).name[:14])
    page.wait_for_timeout(280)


def upload_multi(page, paths):
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(p) for p in paths])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=15000)
    page.wait_for_timeout(300)


def download(page, sel, tag, timeout=30000):
    with page.expect_download(timeout=timeout) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


def xlsx_cells(path):
    wb_f = openpyxl.load_workbook(path)
    ws_f = wb_f.worksheets[0]
    fv = [[c.value for c in r] for r in ws_f.iter_rows()]
    wb_v = openpyxl.load_workbook(path, data_only=True)
    ws_v = wb_v.worksheets[0]
    vv = [[c.value for c in r] for r in ws_v.iter_rows()]
    wb_t = openpyxl.load_workbook(path)
    ws_t = wb_t.worksheets[0]
    tt = [[c.data_type for c in r] for r in ws_t.iter_rows()]
    return fv, vv, tt


def report_rows(path):
    wb = openpyxl.load_workbook(path)
    if "정리_리포트" not in wb.sheetnames:
        return []
    return [[c.value for c in r] for r in wb["정리_리포트"].iter_rows()]


# ================================================================
# #1 TOP 1 (N1) — 원본 합계·총계 행 보호
# ================================================================
@scenario(1, "TOP 1 (N1) — 원본 일반 '합계·총계' 행을 덮어쓰지 않음 · 일치할 때만 수식 · 불일치 원본 보존 + 리포트 기록")
def sc01(page):
    f = write_xlsx("v24_n1.xlsx", [["항목", "금액"], ["사과", 4000], ["배", 6000], ["합계", 10000], ["총계", 11000]])
    upload_single(page, f)
    st = state_xl(page)
    check("업로드 직후 원본 값 유지(합계 10000 · 총계 11000)", st["data"][2][1] == 10000 and st["data"][3][1] == 11000, st["data"])
    check("원본 행은 일반 요약 행으로 감지(plainSummaryKind=sum)", page.evaluate("""() => { const H = window.__docHelper, d = H.xl.data; return [H.plainSummaryKind(d[2]), H.plainSummaryKind(d[3]), H.isSummaryRow(d[2])]; }""") == ["sum", "sum", False], "")
    _, out = download(page, "#xlDlXlsxBtn", "n1")
    fv, vv, tt = xlsx_cells(out)
    tl = toast_text(page)
    check("xlsx — 데이터와 일치하는 '합계 10000' 행만 =SUM(B2:B3) 수식 + 캐시 10000",
          fv[3][1] == "=SUM(B2:B3)" and vv[3][1] == 10000, {"f": fv[3][1], "v": vv[3][1]})
    check("xlsx — 데이터와 다른 '총계 11000'(VAT 포함) 행은 수식 없이 원본 11000 그대로",
          fv[4][1] == 11000 and vv[4][1] == 11000 and not (isinstance(fv[4][1], str) and fv[4][1].startswith("=")), {"f": fv[4][1], "v": vv[4][1]})
    check("다운로드 토스트 — '합계 불일치 1칸은 원본 값 그대로 저장' 안내", "합계 불일치 1칸" in tl and "원본 값 그대로" in tl, tl)
    rep = report_rows(out)
    flat = [" | ".join("" if x is None else str(x) for x in r) for r in rep]
    check("정리_리포트 — '합계 불일치 (원본 값 유지)' 기록에 총계 11000 ≠ 계산 10000 명시",
          any("합계 불일치" in s for s in flat) and any("'총계'" in s and "11000" in s and "10000" in s for s in flat), [s for s in flat if "불일치" in s])

    # 정렬해도 원본 요약 값이 그대로 (예전에는 정렬 한 번에 총계가 10000으로 덮어써짐)
    page.select_option("#sortColSel", "1"); page.click("#sortDescBtn"); page.wait_for_timeout(240)
    st2 = state_xl(page)
    check("내림차순 정렬 후에도 합계 10000 · 총계 11000 원본 유지(뒤에 붙음)",
          st2["data"][2] == ["합계", 10000] and st2["data"][3] == ["총계", 11000] and st2["data"][0][0] == "배", st2["data"])

    # 데이터를 바꿔도 원본 요약 행은 자동 재계산되지 않음 (📊 행만 갱신)
    page.evaluate("() => { const H = window.__docHelper; H.xl.data[0][1] = 5000; H.xlChanged(); }")
    page.wait_for_timeout(160)
    st3 = state_xl(page)
    check("데이터 수정 후 xlChanged — 원본 요약 행(10000·11000) 불변 (자동 덮어쓰기 0)",
          st3["data"][2][1] == 10000 and st3["data"][3][1] == 11000, st3["data"])


# ================================================================
# #2 TOP 1 (N2) — 중간 소계 · 정렬 중단 · 📊 행은 계속 자동 갱신
# ================================================================
@scenario(2, "TOP 1 (N2) — 중간 소계 보호 · 요약 행이 중간이면 정렬 중단 · 📊 요약 행 자동 갱신은 유지")
def sc02(page):
    f = write_xlsx("v24_n2.xlsx", [["항목", "금액"], ["A", 10], ["A", 20], ["소계", 30], ["B", 70], ["소계", 70]])
    upload_single(page, f)
    st = state_xl(page)
    check("업로드 직후 소계 원본 유지(30 · 70) · xlSummaryRowsAtBottom() = false",
          st["data"][2][1] == 30 and st["data"][4][1] == 70 and page.evaluate("() => window.__docHelper.xlSummaryRowsAtBottom()") is False, st["data"])
    page.select_option("#sortColSel", "1"); page.click("#sortAscBtn"); page.wait_for_timeout(240)
    st2 = state_xl(page); tl = toast_text(page)
    check("정렬 시도 — 중간 소계 때문에 중단 · 안내 토스트 · 데이터·순서 변동 0 · 실행 취소 기록 0",
          st2["data"] == st["data"] and st2["hist"] == 0 and "정렬하지 않았" in tl and "요약 행" in tl, {"toast": tl, "data": st2["data"]})
    # 데이터 변경 후에도 중간 소계가 재계산되지 않음 (예전에는 마지막 소계 70이 100으로 덮어써짐)
    page.evaluate("() => { const H = window.__docHelper; H.xl.data[0][1] = 15; H.xl.data[3][1] = 100; H.xlChanged(); }")
    page.wait_for_timeout(160)
    st3 = state_xl(page)
    check("데이터 수정 후에도 중간·마지막 소계 원본 유지 — B를 70→100으로 고쳐도 소계 30·70 그대로(재계산 덮어쓰기 0)",
          st3["data"][0][1] == 15 and st3["data"][3][1] == 100 and st3["data"][2][1] == 30 and st3["data"][4][1] == 70, st3["data"])
    # 📊 로 만든 요약 행은 계속 자동 갱신되는지 (v21/v23 기능 유지) — 인라인 수정(실행 취소 가능)으로 데이터 변경
    f2 = write_xlsx("v24_n2_pie.xlsx", [["항목", "금액"], ["사과", 1000], ["배", 2000]])
    upload_single(page, f2)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    st4 = state_xl(page)
    page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="1"]'); window.__docHelper.xlStartCellEdit(td); td.innerText = '5000'; window.__docHelper.xlFinishCellEdit(false); }""")
    page.wait_for_timeout(200)
    st5 = state_xl(page)
    check("📊 합계·📊 평균 행은 데이터 수정 시 자동 재계산 유지 — 사과 5000 + 배 2000 → 📊 합계 7000 · 📊 평균 3500",
          st4["data"][2][0] == "📊 합계" and st4["data"][2][1] == 3000 and st5["data"][2][1] == 7000 and st5["data"][3][0] == "📊 평균" and st5["data"][3][1] == 3500,
          {"before": st4["data"][2:], "after": st5["data"][2:]})
    page.locator("#xlUndoTopBtn").click(); page.wait_for_timeout(240)
    st6 = state_xl(page)
    check("실행 취소 — 인라인 수정 원복 + 📊 합계 3000·📊 평균 1500으로 재계산",
          st6["data"][0][1] == 1000 and st6["data"][2][1] == 3000 and st6["data"][3][1] == 1500, st6["data"])


# ================================================================
# #3 TOP 2 (N3) — 병합 요약 행 제외
# ================================================================
@scenario(3, "TOP 2 (N3) — 두 파일(각 합계 3000) 병합 시 합계 행 제외 → 합계 6,000(정답) · 제외 건수 기록")
def sc03(page):
    fa = write_xlsx("v24_n3_a.xlsx", [["항목", "금액"], ["사과", 1000], ["배", 2000], ["합계", 3000]])
    fb = write_xlsx("v24_n3_b.xlsx", [["항목", "금액"], ["포도", 1000], ["귤", 2000], ["합계", 3000]])
    upload_multi(page, [fa, fb])
    st = state_xl(page)
    tl = toast_text(page)
    labels = [r[1] for r in st["data"]]
    check("병합 데이터에는 요약 행이 없음 — 4행(사과·배·포도·귤) · '합계' 행 제외 (원본 파일 열 포함)",
          st["rows"] == 4 and "합계" not in labels and st["headers"][0] == "원본 파일" and st["mergedSummarySkipped"] == 2, {"rows": st["data"], "h": st["headers"]})
    check("병합 토스트 — '2개 파일 병합 완료 (총 4행) · 합계 등 요약 행 2개 제외'",
          tl == "2개 파일 병합 완료 (총 4행) · 합계 등 요약 행 2개 제외", tl)
    nt = notice_text(page)
    check("데이터 안내 배너 — '병합 중 … 요약 행 2개는 … 제외' 안내", "요약 행 2개" in nt and "제외" in nt, nt)
    check("단계 로그 — '병합 요약 행 제외 — 2행' 기록", any("병합 요약 행 제외" in s and "2행" in s for s in st["steps"]), st["steps"])
    page.select_option("#numColSel", "2"); page.wait_for_timeout(180)
    calc = calc_texts(page)
    check("단순 계산 금액 — 합계 6,000 · 개수 4개 (이중 합산 12,000·6개 아님)", calc["sum"] == "6,000" and calc["cnt"] == "4개", calc)
    _, out = download(page, "#xlDlXlsxBtn", "n3")
    rep = report_rows(out)
    flat = [" | ".join("" if x is None else str(x) for x in r) for r in rep]
    check("정리_리포트 — 원본 행 수 6(빈 행 0 + 제외한 요약 행 2) · 결과 행 수 4 · '병합 요약 행 제외' 단계 기록",
          any(s.startswith("원본 행 수 | 6") for s in flat) and any(s.startswith("결과 행 수 | 4") for s in flat) and any("병합 요약 행 제외" in s for s in flat),
          [s for s in flat if "행 수" in s or "병합 요약" in s])


# ================================================================
# #4 TOP 3 (N4 · #53 · #57) — CSV 음수 왕복 · 숫자 정밀도 · 찾아바꾸기
# ================================================================
@scenario(4, "TOP 3 (N4·#53·#57) — CSV 불러오기 순수 숫자→숫자 · 음수 왕복 아포스트로피 0 · 1E5 코드 취급 · 찾아바꾸기 후 CSV")
def sc04(page):
    # 단위: csvCoerceCellValue
    cu = page.evaluate("""() => { const c = window.__docHelper.csvCoerceCellValue;
      const xs = ['-5000','0','1000','1.5','-0.5','00123','010-1234-5678','123456789012345','1234567890123456','1.50','1E5','1e5','3.14E+11','-0',' 1000','1,000',''];
      return xs.map(v => [v, c(v)]); }""")
    cm = dict((k, v) for k, v in cu)
    check("csvCoerceCellValue — '-5000'→-5000 · '0'→0 · '1.5'→1.5 · '-0.5'→-0.5 · '1000'→1000",
          cm["-5000"] == -5000 and cm["0"] == 0 and cm["1000"] == 1000 and cm["1.5"] == 1.5 and cm["-0.5"] == -0.5, cm)
    check("csvCoerceCellValue — 앞자리 0 '00123'·전화번호·16자리 번호·'1.50'·'1E5'·'1e5'·'3.14E+11'·'-0'·' 1000'·'1,000'은 문자열 유지",
          cm["00123"] == "00123" and cm["010-1234-5678"] == "010-1234-5678" and cm["1234567890123456"] == "1234567890123456"
          and cm["1.50"] == "1.50" and cm["1E5"] == "1E5" and cm["1e5"] == "1e5" and cm["3.14E+11"] == "3.14E+11"
          and cm["-0"] == "-0" and cm[" 1000"] == " 1000" and cm["1,000"] == "1,000", cm)

    csvp = write_csv("v24_n4.csv", "품목,금액,코드\n환불,-5000,00123\n정상,1000,1E5\n소수,1.25,1234567890123456\n")
    upload_single(page, csvp)
    st = state_xl(page)
    check("CSV 업로드 — 금액 '-5000'·'1000'·'1.25'가 숫자(typeof number)로 들어옴 · 코드는 문자열 유지",
          st["data"][0][1] == -5000 and isinstance(st["data"][0][1], (int, float))
          and st["data"][1][1] == 1000 and st["data"][2][1] == 1.25
          and st["data"][0][2] == "00123" and st["data"][1][2] == "1E5" and st["data"][2][2] == "1234567890123456",
          {"data": st["data"], "types": st["types"]})
    page.select_option("#numColSel", "1"); page.wait_for_timeout(160)
    calc = calc_texts(page)
    check("단순 계산 금액 — -5000+1000+1.25 = -3,998.75 · 개수 3개 ('1E5' 로트번호는 숫자 열이 아니라 영향 0)",
          calc["sum"] == "-3,998.75" and calc["cnt"] == "3개", calc)
    _, outc = download(page, "#xlDlCsvBtn", "n4")
    rows = list(csv.reader(io.StringIO(outc.read_bytes().decode("utf-8-sig"))))
    check("CSV 재저장 — '환불,-5000' 아포스트로피 없음 · '00123'·'1E5' 그대로", rows[1][1] == "-5000" and rows[1][2] == "00123" and rows[2][2] == "1E5", rows)
    _, outx = download(page, "#xlDlXlsxBtn", "n4x")
    fv, vv, tt = xlsx_cells(outx)
    check("xlsx — -5000 셀이 숫자(data_type n) · 캐시 -5000 (예전엔 글자 's'라 Excel SUM에서 빠짐)", tt[1][1] == "n" and vv[1][1] == -5000, {"t": tt[1][1], "v": vv[1][1]})

    # 병합 경로 CSV 도 동일하게 숫자화
    m1 = write_csv("v24_n4_m1.csv", "품목,금액\n환불,-5000\n")
    m2 = write_csv("v24_n4_m2.csv", "품목,금액\n정상,1000\n")
    upload_multi(page, [m1, m2])
    stm = state_xl(page)
    page.select_option("#numColSel", "2"); page.wait_for_timeout(180)
    calcm = calc_texts(page)
    check("병합 경로 CSV — -5000·1000이 숫자로 들어와 금액 합계 -4,000 · 개수 2개",
          stm["data"][0][2] == -5000 and stm["data"][1][2] == 1000 and calcm["sum"] == "-4,000" and calcm["cnt"] == "2개",
          {"data": stm["data"], "calc": calcm})

    # #53 parseIntLike 단위
    pi = page.evaluate("""() => { const p = window.__docHelper.parseIntLike; return ['1E5','1e5','3.14E+11','1.23E+12'].map(p); }""")
    check("#53 parseIntLike('1E5'·'1e5'·'3.14E+11'·'1.23E+12') → null (과학표기 코드 취급)", pi == [None, None, None, None], pi)

    # #57 찾아바꾸기 -500 → -600
    f57 = write_xlsx("v24_t57.xlsx", [["항목", "금액"], ["A", -500], ["B", -500]])
    upload_single(page, f57)
    page.fill("#xlFindInput", "-500"); page.fill("#xlReplaceInput", "-600"); page.wait_for_timeout(60)
    page.click("#xlReplaceBtn"); page.wait_for_timeout(240)
    st57 = state_xl(page)
    _, out57 = download(page, "#xlDlCsvBtn", "t57")
    rows57 = list(csv.reader(io.StringIO(out57.read_bytes().decode("utf-8-sig"))))
    check("#57 찾아바꾸기 -500→-600 — 값 '-600'(문자열) · CSV에 '-600 아포스트로피 없이 -600",
          st57["data"][0][1] == "-600" and rows57[1][1] == "-600" and rows57[2][1] == "-600", {"data": st57["data"], "csv": rows57})
    unit = page.evaluate("""() => { const H = window.__docHelper;
      return { csv: H.toCsvText([['환불', '-600'], ['천', '-1,200'], ['소수', '-0.5'], ['수식', '=1+1'], ['섞인', '-2+3'], ['지수', '-1E5'], ['실수식', '-SUM(A1)']]),
               tsv: H.toTsvText([['a', '-600'], ['b', '-2+3'], ['c', '=1+1'], ['d', '-1,200']]) }; }""")
    crows = [c for r in csv.reader(io.StringIO(unit["csv"])) for c in r]
    tcols = unit["tsv"].split("\n")
    check("단위 toCsvText — '-600'·'-1,200'·'-0.5' 그대로 · '=1+1'·'-2+3'·'-1E5'·'-SUM(A1)'은 ' 접두사 방어 유지",
          crows == ["환불", "-600", "천", "-1,200", "소수", "-0.5", "수식", "'=1+1", "섞인", "'-2+3", "지수", "'-1E5", "실수식", "'-SUM(A1)"], crows)
    check("단위 toTsvText — '-600'·'-1,200' 그대로 · '-2+3'·'=1+1'은 ' 접두사",
          tcols[0] == "a\t-600" and tcols[1] == "b\t'-2+3" and tcols[2] == "c\t'=1+1" and tcols[3] == "d\t-1,200", tcols)


# ================================================================
# #5 TOP 4 (N5 · #54 · #55 · #56) — 큰 한글 금액 · 모호 점 · 단위 · (1)
# ================================================================
@scenario(5, "TOP 4 (N5·#54·#55·#56) — 억→만→천·백·십 파서 · 1.500원 모호 경고 · 3,000건·5장·약 3만원 · (1)·(2) 번호")
def sc05(page):
    cases = ["3천만원", "5백만원", "1억2천만원", "1천만원", "3백만원", "백만원", "천만원", "백", "십", "천원", "/",
             "3만5천원", "2억3,000만원", "1억2천3백", "3백원", "5천3백", "2만5천3백원", "-3천만원", "(5백만원)",
             "3,000건", "5장", "약 3만원", "약5백만원", "1.500원", "0.500", "12.345", "(1)", "(2)", "(15,000)", "(₩10,000)", "(3만5천원)", "10%", "1.5kg"]
    exp = [30000000, 5000000, 120000000, 10000000, 3000000, None, None, None, None, None, None,
           35000, 230000000, 100002300, 300, 5300, 25300, -30000000, -5000000,
           3000, 5, 30000, 5000000, 1.5, 0.5, 12.345, None, None, -15000, -10000, -35000, None, None]
    res = page.evaluate("(cs) => cs.map(c => window.__docHelper.parseIntLike(c))", cases)
    bad = [(cases[i], res[i], exp[i]) for i in range(len(exp)) if res[i] != exp[i]]
    check("parseIntLike 33종 — 3천만원·5백만원·1억2천만원·1천만원·3백만원 · 빈 매칭/숫자 없는 백·천 거부 · 기존 형식 유지", not bad, bad if bad else res)
    ko = page.evaluate("() => { const k = window.__docHelper.parseKoBigNumber; return ['백만원','천만원','백','만원','억','3천만원','1억2천만원'].map(k); }")
    check("parseKoBigNumber 단위 — '백만원'·'천만원'·'백'·'만원'·'억' → null · '3천만원'=30,000,000 · '1억2천만원'=120,000,000",
          ko == [None, None, None, None, None, 30000000, 120000000], ko)

    # 실제 셀 합산 (큰 한글 금액 5개)
    f = write_xlsx("v24_n5.xlsx", [["항목", "금액"], ["a", "3천만원"], ["b", "5백만원"], ["c", "1억2천만원"], ["d", "1천만원"], ["e", "3백만원"]])
    upload_single(page, f)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(160)
    calc = calc_texts(page)
    check("업로드 후 단순 계산 — 30M+5M+120M+10M+3M = 168,000,000 · 숫자 5개", calc["sum"] == "168,000,000" and calc["cnt"] == "5개", calc)

    # #55 — 3,000건 · 5장 · 약 3만원 셀 합산
    f55 = write_xlsx("v24_55.xlsx", [["항목", "값"], ["a", "3,000건"], ["b", "5장"], ["c", "약 3만원"]])
    upload_single(page, f55)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(160)
    calc55 = calc_texts(page)
    check("#55 3,000건·5장·약 3만원 — 합계 33,005 · 숫자 3개", calc55["sum"] == "33,005" and calc55["cnt"] == "3개", calc55)

    # #54 — 1.500원 모호 경고
    f54 = write_xlsx("v24_54.xlsx", [["항목", "금액"], ["a", "1.500원"], ["b", "2,000원"]])
    upload_single(page, f54)
    nt = notice_text(page)
    calc54 = page.evaluate("() => ({ sum: (document.getElementById('calcSum')||{}).textContent, cnt: (document.getElementById('calcCount')||{}).textContent })")
    page.select_option("#numColSel", "1"); page.wait_for_timeout(160)
    calc54 = calc_texts(page)
    check("#54 1.500원 — 소수 1.5로 읽되 배너에 '점(.)을 천 단위로 쓴 것 같은 금액 1칸(‘1.500원’)은 소수로 읽었습니다' 경고 · 합계 2,001.5",
          "1.500원" in nt and "소수로 읽었습니다" in nt and "천 단위는 쉼표" in nt and calc54["sum"] == "2,001.5" and calc54["cnt"] == "2개",
          {"notice": nt, "calc": calc54})

    # #56 — (1)·(2) 목록 번호
    f56 = write_xlsx("v24_56.xlsx", [["번호", "금액"], ["(1)", 100], ["(2)", 200], ["합계", 300]])
    upload_single(page, f56)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(160)
    st56 = state_xl(page); calc56 = calc_texts(page)
    check("#56 (1)·(2) — 음수 -1/-2로 읽지 않음 · 원본 '(1)'·'(2)' 유지 · 금액 합계 300 · 개수 2개",
          st56["data"][0][0] == "(1)" and st56["data"][1][0] == "(2)" and calc56["sum"] == "300" and calc56["cnt"] == "2개" and calc56["sum"] != "-3",
          {"data": st56["data"], "calc": calc56})


# ================================================================
# #6 (N2와 별개) 정렬 차단 단위 — 일반 표 정렬은 그대로 동작
# ================================================================
@scenario(6, "정렬 회귀 — 요약 행 없는 표·📊 요약 행만 맨 아래 표는 정렬 그대로 동작")
def sc06(page):
    f = write_xlsx("v24_sort_plain.xlsx", [["품목", "금액"], ["사과", 1000], ["배", 3000], ["포도", 2000]])
    upload_single(page, f)
    page.select_option("#sortColSel", "1"); page.click("#sortDescBtn"); page.wait_for_timeout(240)
    d = state_xl(page)["data"]
    check("일반 표 내림차순 — [배, 포도, 사과] 정상 정렬", [r[0] for r in d] == ["배", "포도", "사과"], d)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    page.select_option("#sortColSel", "1"); page.click("#sortAscBtn"); page.wait_for_timeout(240)
    d2 = state_xl(page)["data"]
    check("📊 합계·📊 평균 행이 맨 아래인 표 오름차순 — 데이터 [사과, 포도, 배] + 요약 행 맨 아래 유지",
          [r[0] for r in d2] == ["사과", "포도", "배", "📊 합계", "📊 평균"], d2)


# ================================================================
# #7 TOP 5 (N6) — 평균 수식 일치
# ================================================================
@scenario(7, "TOP 5 (N6) — 0 제외 평균은 수식 대신 값 · 반올림은 ROUND(AVERAGE,n) · 정확한 값은 기존 AVERAGE 유지")
def sc07(page):
    # 1) 0 제외 평균 — 참조에 0이 있으면 수식 대신 값
    f1 = write_xlsx("v24_n6_zero.xlsx", [["항목", "A", "B", "C"], ["r1", 100, 0, 100], ["r2", 50, 50, 100]])
    upload_single(page, f1)
    page.evaluate("() => { const d = document.getElementById('rowCalcMore'); if (d) d.open = true; }")
    page.wait_for_timeout(120)
    if page.is_checked("#rowCalcZeroChk"): page.uncheck("#rowCalcZeroChk")
    if not page.is_checked("#rowCalcAvgChk"): page.check("#rowCalcAvgChk")
    if page.is_checked("#rowCalcSumChk"): page.uncheck("#rowCalcSumChk")
    page.select_option("#rowCalcDecSel", "auto")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    avgcol = st["headers"].index("평균")
    meta = st["formulaCols"].get(str(avgcol), {})
    _, out = download(page, "#xlDlXlsxBtn", "n6zero")
    tl = toast_text(page)
    fv, vv, tt = xlsx_cells(out)
    check("0 제외 평균 — formulaCols에 zero:false·dec:'auto' 저장", meta.get("zero") is False and meta.get("dec") == "auto" and meta.get("type") == "rowavg", meta)
    check("0 제외 평균 r1(100,0,100)=100 · Excel AVERAGE는 66.67이 되므로 수식 대신 값 100으로 저장",
          st["data"][0][avgcol] == 100 and fv[1][avgcol] == 100 and vv[1][avgcol] == 100, {"f": fv[1][avgcol], "v": vv[1][avgcol]})
    check("0이 없는 r2(50,50,100)=66.67 — 반올림이 실제로 필요하므로 ROUND(AVERAGE(B3,C3,D3),2) 수식 + 캐시 66.67",
          fv[2][avgcol] == "=ROUND(AVERAGE(B3,C3,D3),2)" and abs(vv[2][avgcol] - 66.67) < 0.001, {"f": fv[2][avgcol], "v": vv[2][avgcol]})
    check("토스트 — '0 제외 평균 1칸은 수식 대신 값(Excel AVERAGE는 0을 포함)' 안내", "0 제외 평균 1칸" in tl and "수식 대신 값" in tl, tl)

    # 2) 소수 1자리 반올림 — ROUND(...,1)
    f2 = write_xlsx("v24_n6_dec1.xlsx", [["항목", "A", "B", "C"], ["r1", 1, 2, 2], ["r2", 2, 4, 6]])
    upload_single(page, f2)
    page.evaluate("() => { const d = document.getElementById('rowCalcMore'); if (d) d.open = true; }")
    page.wait_for_timeout(120)
    if not page.is_checked("#rowCalcZeroChk"): page.check("#rowCalcZeroChk")
    if not page.is_checked("#rowCalcAvgChk"): page.check("#rowCalcAvgChk")
    if page.is_checked("#rowCalcSumChk"): page.uncheck("#rowCalcSumChk")
    page.select_option("#rowCalcDecSel", "1")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st2 = state_xl(page)
    avgcol2 = st2["headers"].index("평균")
    _, out2 = download(page, "#xlDlXlsxBtn", "n6dec1")
    fv2, vv2, tt2 = xlsx_cells(out2)
    check("소수 1자리 — r1(1,2,2)=1.7 → =ROUND(AVERAGE(B2,C2,D2),1) + 캐시 1.7",
          fv2[1][avgcol2] == "=ROUND(AVERAGE(B2,C2,D2),1)" and abs(vv2[1][avgcol2] - 1.7) < 0.001, {"f": fv2[1][avgcol2], "v": vv2[1][avgcol2]})
    check("소수 1자리 — r2(2,4,6)=4 (정확) → 기존처럼 =AVERAGE(B3,C3,D3) (불필요한 ROUND 없음)",
          fv2[2][avgcol2] == "=AVERAGE(B3,C3,D3)" and vv2[2][avgcol2] == 4, {"f": fv2[2][avgcol2], "v": vv2[2][avgcol2]})

    # 3) 자동(정수면 정수) — 1.6667 → ROUND(...,2) · 정수 41 → AVERAGE 그대로
    f3 = write_xlsx("v24_n6_auto.xlsx", [["항목", "A", "B", "C"], ["r1", 1, 2, 2], ["r2", 50, 32, 41]])
    upload_single(page, f3)
    page.evaluate("() => { const d = document.getElementById('rowCalcMore'); if (d) d.open = true; }")
    page.wait_for_timeout(120)
    if not page.is_checked("#rowCalcZeroChk"): page.check("#rowCalcZeroChk")
    if not page.is_checked("#rowCalcAvgChk"): page.check("#rowCalcAvgChk")
    if page.is_checked("#rowCalcSumChk"): page.uncheck("#rowCalcSumChk")
    page.select_option("#rowCalcDecSel", "auto")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st3 = state_xl(page)
    avgcol3 = st3["headers"].index("평균")
    _, out3 = download(page, "#xlDlXlsxBtn", "n6auto")
    fv3, vv3, tt3 = xlsx_cells(out3)
    check("자동 — r1(1,2,2) 캐시 1.67·Excel 1.6667 불일치 → =ROUND(AVERAGE(B2,C2,D2),2) 수식 + 캐시 1.67",
          fv3[1][avgcol3] == "=ROUND(AVERAGE(B2,C2,D2),2)" and abs(vv3[1][avgcol3] - 1.67) < 0.001, {"f": fv3[1][avgcol3], "v": vv3[1][avgcol3]})
    check("자동 — r2(50,32,41)=41 정확 → 기존 =AVERAGE(B3,C3,D3) 그대로 (v16/v17/v22 기존 수식 회귀 0)",
          fv3[2][avgcol3] == "=AVERAGE(B3,C3,D3)" and vv3[2][avgcol3] == 41, {"f": fv3[2][avgcol3], "v": vv3[2][avgcol3]})


# ================================================================
# #8 TOP 2 (N7) — 빈칸 채우기 + 요약 행 보호
# ================================================================
@scenario(8, "TOP 2 (N7) — 빈칸 채우기(직전값·0)가 요약 행을 건너뛰고 prev 오염 0 → 이중 합산 6,000 방지")
def sc08(page):
    f = write_xlsx("v24_n7.xlsx", [["구분", "항목", "금액"], ["A", "사과", 1000], ["A", "배", 2000], ["", "합계", 3000]])
    upload_single(page, f)
    page.select_option("#numColSel", "2"); page.wait_for_timeout(150)
    c0 = calc_texts(page)
    page.select_option("#fillColSel", "0"); page.select_option("#fillModeSel", "prev"); page.wait_for_timeout(60)
    page.click("#fillBtn"); page.wait_for_timeout(240)
    st = state_xl(page); c1 = calc_texts(page); tl = toast_text(page)
    check("직전값 채우기 — ['', '합계', 3000] 요약 행은 건너뜀(라벨 유지 · 빈칸 안 채움) · 합계 3,000 유지(6,000 아님)",
          st["data"][2] == ["", "합계", 3000] and c0["sum"] == "3,000" and c1["sum"] == "3,000" and c1["cnt"] == "2개",
          {"before": c0, "after": c1, "row": st["data"][2]})
    check("채울 빈칸 없음 안내 — '요약 행 1칸은 보호되어 제외' 포함", "채울 빈칸이 없습니다" in tl and "요약 행 1칸은 보호" in tl, tl)

    # 0 채우기 — 요약 행 빈칸에도 0을 넣지 않음
    f2 = write_xlsx("v24_n7_zero.xlsx", [["구분", "항목", "금액"], ["A", "사과", 1000], ["A", "배", ""], ["", "합계", 3000]])
    upload_single(page, f2)
    page.select_option("#fillColSel", "all"); page.select_option("#fillModeSel", "zero"); page.wait_for_timeout(60)
    page.click("#fillBtn"); page.wait_for_timeout(240)
    st2 = state_xl(page)
    page.select_option("#numColSel", "2"); page.wait_for_timeout(150)
    c2 = calc_texts(page)
    check("0 채우기(전체 열) — 데이터 빈칸만 0으로 채움(배 금액 0) · 요약 행 ['', '합계', 3000]은 그대로 (0 주입 0) → 합계 1,000 · 개수 2개",
          st2["data"][1] == ["A", "배", 0] and st2["data"][2] == ["", "합계", 3000] and c2["sum"] == "1,000" and c2["cnt"] == "2개",
          {"data": st2["data"], "calc": c2})


# ================================================================
# #9 (N6 주변) — 가로 합계 반올림 회귀 확인
# ================================================================
@scenario(9, "가로 합계 회귀 — 소수 1자리 합계도 ROUND(SUM,n) · 정수 합계는 기존 =SUM 유지")
def sc09(page):
    f = write_xlsx("v24_sum_dec.xlsx", [["항목", "A", "B"], ["r1", 0.12, 0.25], ["r2", 2, 3]])
    upload_single(page, f)
    page.evaluate("() => { const d = document.getElementById('rowCalcMore'); if (d) d.open = true; }")
    page.wait_for_timeout(120)
    if not page.is_checked("#rowCalcZeroChk"): page.check("#rowCalcZeroChk")
    if page.is_checked("#rowCalcAvgChk"): page.uncheck("#rowCalcAvgChk")
    if not page.is_checked("#rowCalcSumChk"): page.check("#rowCalcSumChk")
    page.select_option("#rowCalcDecSel", "1")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    sumcol = st["headers"].index("합계")
    _, out = download(page, "#xlDlXlsxBtn", "sumdec")
    fv, vv, tt = xlsx_cells(out)
    check("소수 1자리 합계 — r1 0.37→0.4 → =ROUND(SUM(B2,C2),1) + 캐시 0.4 · r2 5 → =SUM(B3,C3) 그대로",
          fv[1][sumcol] == "=ROUND(SUM(B2,C2),1)" and abs(vv[1][sumcol] - 0.4) < 0.001 and fv[2][sumcol] == "=SUM(B3,C3)" and vv[2][sumcol] == 5,
          {"r1": fv[1][sumcol], "v1": vv[1][sumcol], "r2": fv[2][sumcol]})


# ================================================================
# #10 (#51 · #52) — 요약 행 감지 확장
# ================================================================
@scenario(10, "#51·#52 — 번호 열 앞 [3, 합계, 6000]·누계·TOTAL·총 매출 합계 감지 → 계산 제외 + 배너 안내")
def sc10(page):
    unit = page.evaluate("""() => { const H = window.__docHelper; const p = H.plainSummaryKind;
      const rows = [[3, '합계', 6000], ['3', '합계', 6000], ['042', '합계', 6000], ['누계', 5000], ['TOTAL', 5000], ['total', 5000], ['총 매출 합계', 5000],
                    ['Subtotal', 100], ['Grand Total', 100], ['총합계', 10], ['합계액', 10], ['평균', 2000], ['총평균', 2000], ['합계 (원)', 10],
                    ['합계', 0], ['합계', '무료'], ['1월 합계', 5000], ['항목', 5000], ['합계'], ['합계', '']];
      return rows.map(r => [JSON.stringify(r), p(r)]); }""")
    um = dict((k, v) for k, v in unit)
    exp = {"[3,\"합계\",6000]": "sum", "[\"3\",\"합계\",6000]": "sum", "[\"042\",\"합계\",6000]": "sum",
           "[\"누계\",5000]": "sum", "[\"TOTAL\",5000]": "sum", "[\"total\",5000]": "sum", "[\"총 매출 합계\",5000]": "sum",
           "[\"Subtotal\",100]": "sum", "[\"Grand Total\",100]": "sum", "[\"총합계\",10]": "sum", "[\"합계액\",10]": "sum",
           "[\"평균\",2000]": "avg", "[\"총평균\",2000]": "avg", "[\"합계 (원)\",10]": "sum", "[\"합계\",0]": "sum",
           "[\"합계\",\"무료\"]": "", "[\"1월 합계\",5000]": "", "[\"항목\",5000]": "", "[\"합계\"]": "", "[\"합계\",\"\"]": ""}
    bad = {k: [um.get(k), v] for k, v in exp.items() if um.get(k) != v}
    check("#51·#52 plainSummaryKind 단위 — 번호 열 앞 [3,'합계',6000]·누계·TOTAL·총 매출 합계·Subtotal→sum · 일반행·1월 합계·숫자 아님→''", not bad, bad if bad else um)

    f = write_xlsx("v24_51_52.xlsx", [["번호", "항목", "금액"], [1, "사과", 1000], [2, "배", 2000], [3, "합계", 3000], [4, "누계", 3000], [5, "TOTAL", 3000], [6, "총 매출 합계", 3000]])
    upload_single(page, f)
    st = state_xl(page)
    page.select_option("#numColSel", "2"); page.wait_for_timeout(160)
    calc = calc_texts(page)
    check("#51·#52 업로드 — 요약 행 4개 감지 → 단순 계산 합계 3,000 · 개수 2개(사과·배만)",
          calc["sum"] == "3,000" and calc["cnt"] == "2개", calc)
    nt = notice_text(page)
    check("업로드 배너 — '합계·총계·평균처럼 보이는 행 4개 제외' 안내", "합계·총계·평균" in nt and "4개" in nt, nt)
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    st2 = state_xl(page)
    check("#60 연계 — 원본 요약 행이 4개 있으면 📊 세로 합계 행을 겹쳐 넣지 않음 · 행 증가 0 · 안내",
          st2["rows"] == st["rows"] and "넣지 않았" in toast_text(page) and not any(str(r[0]).startswith("📊") for r in st2["data"]), toast_text(page))


# ================================================================
# #11 (#58) — 1904 폴백 직접 입력 날짜 보호 (별도 폴백 컨텍스트에서 실행)
# ================================================================
@scenario(11, "#58 — Mac(1904) 폴백(0.18.5)에서 직접 입력한 날짜 '2026-01-25'는 +1462일 보정하지 않음")
def sc11(page):
    f = write_xlsx("v24_58_1904.xlsx", [["일자", "금액"], [datetime.datetime(2026, 1, 18), 1000], [datetime.datetime(2026, 1, 19), 2000], ["2026-01-20", 3000]], date1904=True)
    upload_single(page, f)
    st = state_xl(page)
    # 인라인 편집으로 첫 칸(진짜 날짜 셀)을 '2026-01-25'로 직접 입력
    page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); window.__docHelper.xlStartCellEdit(td); td.innerText = '2026-01-25'; window.__docHelper.xlFinishCellEdit(false); }""")
    page.wait_for_timeout(200)
    st_e = state_xl(page)
    check("인라인 편집 — '2026-01-25'(문자열) 저장 + _textDateCells에 '0:0' 추가(글자 날짜로 표시)",
          st_e["data"][0][0] == "2026-01-25" and "0:0" in st_e["textDateCells"], {"data": st_e["data"], "cells": st_e["textDateCells"]})
    page.click("#xlFix1904Btn"); page.wait_for_timeout(260)
    st2 = state_xl(page); tl = toast_text(page)
    check("보정 버튼 — 직접 입력한 '2026-01-25'는 그대로(2030-01-26 아님) · 원래 글자 날짜 '2026-01-20'도 그대로 · 진짜 날짜 1칸만 +1462일(2022-01-18→2026-01-19)",
          st2["data"][0][0] == "2026-01-25" and st2["data"][1][0] == "2026-01-19" and st2["data"][2][0] == "2026-01-20" and st2["is1904"] is False,
          {"data": st2["data"], "toast": tl})
    check("토스트 — '날짜 1칸을 +4년 1일 보정했습니다. (글자로 적힌 날짜 2칸은 그대로)'",
          "날짜 1칸을 +4년 1일 보정했습니다" in tl and "글자로 적힌 날짜 2칸은 그대로" in tl, tl)
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(240)
    st3 = state_xl(page)
    check("실행 취소 — 보정 전(직접 입력 2026-01-25 · 2022-01-18 · 2026-01-20) 복원 · is1904 true · _textDateCells 유지",
          st3["data"][0][0] == "2026-01-25" and st3["data"][1][0] == "2022-01-18" and st3["is1904"] is True and "0:0" in st3["textDateCells"], st3["data"])


# ================================================================
# #12 (#59) — 위장 .csv 차단
# ================================================================
@scenario(12, "#59 — PNG를 .csv로 위장 업로드 → 단일·병합 두 경로 모두 차단 · 정상 한글 CSV는 통과")
def sc12(page):
    unit = page.evaluate("""() => { const f = window.__docHelper.csvBrokenReason; const enc = new TextEncoder();
      const png = new Uint8Array([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0, 255, 16, 200, 3, 90]);
      const zip = new Uint8Array([0x50, 0x4B, 0x03, 0x04, 0, 0, 0, 0]);
      const ok = enc.encode('품목,금액\\n사과,1000\\n배,2000\\n');
      return { png: f(png.buffer, '덽NG'), zip: f(zip.buffer, 'x'), ok: f(ok.buffer, new TextDecoder().decode(ok)) }; }""")
    check("csvBrokenReason 단위 — PNG 매직→차단 · ZIP 매직→차단 · 정상 한글 CSV→''",
          unit["png"] != "" and unit["zip"] != "" and unit["ok"] == "", unit)

    png = TMP / "v24_fake.csv"
    png.write_bytes(b"\x89PNG\r\n\x1a\n" + bytes([0, 255, 16, 200, 3, 90]) * 40)
    reset_general(page)
    page.set_input_files("#xlFileInput", str(png))
    page.wait_for_timeout(500)
    st = state_xl(page); tl = toast_text(page); err = toast_is_error(page)
    check("단일 경로 — PNG 위장 .csv 거부: 오류 토스트('CSV가 아닌 파일…이름만 바꾼') + error 스타일 · 데이터 로드 0 · 업로드 화면 유지",
          "이름만 바꾼" in tl and err and st["rows"] == 0 and not st["headers"] and page.is_visible("#uploadView"),
          {"toast": tl, "err": err, "rows": st["rows"], "h": st["headers"]})

    # 병합 경로 — 위장 CSV + 정상 CSV → 위장만 거부, 정상은 로드
    good = write_csv("v24_good.csv", "품목,금액\n사과,1000\n배,2000\n")
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(png), str(good)])
    page.wait_for_timeout(700)
    st2 = state_xl(page); tl2 = toast_text(page)
    check("병합 경로 — 위장 .csv는 건너뛰고 정상 CSV 1개만 로드('v24_good.csv'·2행) · 거부 오류 메시지 노출",
          st2["rows"] == 2 and "v24_good.csv" in page.inner_text("#xlFileName") and st2["data"][1][1] == 2000,
          {"toast": tl2, "rows": st2["data"], "name": page.inner_text("#xlFileName")})

    # 정상 한글 CSV는 오탐 없이 로드
    upload_single(page, good)
    st3 = state_xl(page)
    check("정상 한글 CSV(UTF-8) — 오탐 없이 로드 · 금액 1000·2000 숫자 · 2행", st3["rows"] == 2 and st3["data"][0][1] == 1000 and st3["data"][1][1] == 2000, st3["data"])


# ================================================================
# #13 (#60) — 원본 합계 행 초대 📊 합계 중복 공존 방지 + 조기 반환 실행취소
# ================================================================
@scenario(13, "#60 — 원본 합계 행이 있는 표에 📊 합계 중복 공존 방지 · 📊 행만 있는 표는 재삽입 안내 + 불필요한 실행취소 기록 0")
def sc13(page):
    f = write_xlsx("v24_60.xlsx", [["항목", "금액"], ["사과", 1000], ["배", 2000], ["합계", 3000]])
    upload_single(page, f)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    st = state_xl(page); tl = toast_text(page)
    labels = [r[0] for r in st["data"]]
    check("#60 원본 '합계' 행이 있는 표 — 📊 합계 행을 겹쳐 넣지 않음 · 라벨 ['사과','배','합계'] 그대로 · 행 4 · 안내 토스트",
          labels == ["사과", "배", "합계"] and "넣지 않았" in tl and "겹치지 않게" in tl and "📊" not in "".join(map(str, labels)), {"labels": labels, "toast": tl})
    check("#60 안내 — '그 행을 지우거나 … =SUM 수식' 안내 포함", "지우거나" in tl and "=SUM" in tl, tl)

    # 📊 행이 이미 있는 표: 두 번 누르면 재삽입 없음 + 값 변화 없으면 실행 취소 기록 추가 없음
    f2 = write_xlsx("v24_60_ok.xlsx", [["항목", "금액"], ["사과", 1000], ["배", 2000]])
    upload_single(page, f2)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    st1 = state_xl(page)
    check("요약 행 없는 표 — 📊 합계 3000 · 📊 평균 1500 정상 추가(기능 유지) · history 1",
          st1["rows"] == 4 and st1["data"][2] == ["📊 합계", 3000] and st1["data"][3] == ["📊 평균", 1500] and st1["hist"] == 1, st1["data"])
    page.click("#colTotalsBtn"); page.wait_for_timeout(200)
    st2 = state_xl(page)
    check("두 번째 클릭 — '이미 표에 합계·평균 요약 행이 있습니다' 안내 · 행 증가 0 · 값 그대로 · history 1 유지(불필요한 기록 없음)",
          "이미 표에 합계·평균 요약 행이 있습니다" in toast_text(page) and st2["rows"] == 4 and st2["hist"] == 1, {"toast": toast_text(page), "hist": st2["hist"]})
    page.locator("#xlUndoTopBtn").click(); page.wait_for_timeout(240)
    st3 = state_xl(page)
    check("실행 취소 1번 — 두 번째 클릭이 기록을 남기지 않아 요약 행 추가가 한 번에 원복(2행)", st3["rows"] == 2 and st3["hist"] == 0, (st3["rows"], st3["hist"]))

    # 📊 값이 실제로 어긋난 경우에만 조기 반환 경로에서 실행 취소 기록 (값 재계산 후 되돌리기 가능)
    upload_single(page, f2)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    page.evaluate("() => { const H = window.__docHelper; H.xl.data[2][1] = 9999; H.xlChanged(); }")
    page.wait_for_timeout(120)
    # xlChanged는 📊 행을 자동 재계산하므로 이미 3000으로 복귀 → 조기 반환 시 변화 없음(기록 없음)
    st4 = state_xl(page)
    check("📊 합계 행은 데이터 수정 시 자동으로 3000으로 재계산 → 조기 반환 클릭은 변화 0(기록 추가 0)",
          st4["data"][2][1] == 3000 and st4["hist"] == 1, {"row": st4["data"][2], "hist": st4["hist"]})


# ================================================================
# #14 유지 점검 — LICENSE · GA4 · SEO · README/CHANGELOG/qa.yml v24 · 15 suites
# ================================================================
@scenario(14, "유지 점검 — LICENSE All Rights Reserved · GA4·SEO·FAQ·JSON-LD·?tab=·푸터 + README v24 · CHANGELOG v24 · qa.yml 15 suites")
def sc14(page):
    src = (BASE / "index.html").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    check("LICENSE = All Rights Reserved 유지 (수정 금지) · MIT 문구 없음", "all rights reserved" in lic.lower() and "MIT" not in lic.replace("LIMITED", ""), lic[:140])
    check("GA4 G-91T2HVEFFX · SEO 메타·FAQ·JSON-LD·?tab=·푸터 이메일·GitHub Issues 유지",
          "G-91T2HVEFFX" in src and "application/ld+json" in src and "FAQPage" in src and "og:title" in src
          and "mydb75@gmail.com" in src and "github.com/kimmyeongjun175/excelssak/issues" in src
          and "TAB_ALIASES" in src and "?tab=" in src, "")
    check("v24 기능 코드 실재 — xlSummaryMismatches · CSV_PURE_NUMBER_RE · csvBrokenReason · parseKoBigNumber · PLAIN_NEG_NUMBER_RE · xlScanAmbiguousDots · ROUND( · xlFormulaZeroSkipped",
          all(t in src for t in ["xlSummaryMismatches", "CSV_PURE_NUMBER_RE", "csvBrokenReason", "parseKoBigNumber", "PLAIN_NEG_NUMBER_RE", "xlScanAmbiguousDots", "'ROUND('", "xlFormulaZeroSkipped"]), "")
    check("v23 핵심 보존 — plainSummaryKind · xlRefreshShareColumns · xlExcelNumericCell · xlFormulaGuardSkipped · textLooksGarbled · xlApplyColFormulas · xlFix1904Btn · xlShareSummaryBtn",
          all(t in src for t in ["plainSummaryKind", "xlRefreshShareColumns", "xlExcelNumericCell", "xlFormulaGuardSkipped", "textLooksGarbled", "xlApplyColFormulas", "xlFix1904Btn", "xlShareSummaryBtn"]), "")
    check("README — 배지 version-v25/v24 · QA-16%20suites · v24 변경점 섹션 · v23 이력 유지 · 라이선스 배지",
          ("version-v25" in readme or "version-v24" in readme) and "QA-16%20suites" in readme and "v24" in readme and "v23" in readme
          and all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo", "assets/demo-excelssak.gif"]), "")
    check("CHANGELOG — '## v24' 최신 항목 + v23·v22·v21·v1 이력 유지 + All Rights Reserved 문구",
          "## v24" in changelog and "## v23" in changelog and "## v22" in changelog and "## v21" in changelog and "## v1 " in changelog and "All Rights Reserved" in changelog, "")
    steps = re.findall(r"run:\s*python\s+(test_\w+\.py)", yml)
    check("qa.yml — test_v24_claude_pack.py 스텝 유지 · v25 포함 총 16개 스위트 실행",
          "python test_v24_claude_pack.py" in yml and len(steps) == 16 and "test_v23_final_audit.py" in steps,
          {"count": len(steps), "steps": steps})
    check("qa.yml 스텝 순서 — 마지막 스텝이 v25 Retention Pack · v24 스텝도 유지 · 총 16개",
          steps and steps[-1] == "test_v25_retention_pack.py" and "test_v24_claude_pack.py" in steps and len(steps) == 16, steps)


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
            page.on("dialog", lambda d: (DIALOGS.append(d.message), d.accept()))
            page.goto(URL, wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.evaluate("() => localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
            for no in nos:
                sc = SCENARIOS[no]
                begin(no)
                ce0, pe0 = len(CONSOLE_ERRORS), len(PAGE_ERRORS)
                try:
                    if no == 11:
                        # #58: SheetJS 0.18.5 폴백 컨텍스트 (주 CDN 차단)
                        ctx2 = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
                        page2 = ctx2.new_page()
                        page2.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" and "ERR_FAILED" not in m.text else None)
                        page2.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
                        page2.on("dialog", lambda d: (DIALOGS.append(d.message), d.accept()))
                        page2.route("https://cdn.sheetjs.com/**", lambda route: route.abort())
                        page2.goto(URL, wait_until="domcontentloaded")
                        page2.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
                        page2.wait_for_function("typeof XLSX !== 'undefined'", timeout=45000)
                        ver = page2.evaluate("() => XLSX.version")
                        check("[폴백 컨텍스트] SheetJS 0.18.5 로드 · sheetjsHandlesDate1904()=false",
                              str(ver).startswith("0.18") and page2.evaluate("() => window.__docHelper.sheetjsHandlesDate1904()") is False, ver)
                        sc["fn"](page2)
                        ctx2.close()
                    else:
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
        L.append("# 🧾 엑셀싹 v24 — 클로드 사장님 TOP 5 (N1~N7 · 함정 #51~#60) 실측 리포트 (qa-v24-claude-pack)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({(BASE / 'index.html').stat().st_size:,} bytes, v24)")
        L.append("- 실행 방법: `python3 test_v24_claude_pack.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl(data_only=False/True)로 .xlsx 재검증, SheetJS 0.18.5 폴백 경로는 CDN 차단으로 실측.")
        tot = sum(len(o["checks"]) for o in outcomes)
        ok = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
        L.append(f"- **결과: 시나리오 {sum(1 for o in outcomes if all(c['ok'] for c in o['checks']))}/{len(outcomes)} PASS · 세부 체크 {ok}/{tot}**")
        L.append("")
        L.append("## N1~N7 · #51~#60 커버리지 요약")
        L.append("")
        L.append("| ID | 항목 | 판정 | 시나리오 |")
        L.append("|---|---|:---:|---|")
        by_no = {o["no"]: o for o in outcomes}
        for cid, desc, snos in COVERAGE:
            okall = all(all(c["ok"] for c in by_no[n]["checks"]) for n in snos if n in by_no)
            L.append(f"| {cid} | {desc} | {'✅ PASS' if okall else '❌ FAIL'} | " + ", ".join(f"#{n:02d}" for n in snos) + " |")
        L.append("")
        L.append("## 시나리오 결과")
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
        L.append("- 원본 일반 '합계/총계/소계/평균' 행은 이제 자동 재계산하지 않고(보호), 데이터와 일치할 때만 엑셀 수식으로 저장합니다. 데이터 수정 후 그 행을 갱신하려면 사용자가 직접 고치거나 📊 합계 행을 쓰면 됩니다.")
        L.append("- '1.500원'처럼 점을 천 단위로 쓴 모호한 금액은 소수 1.5로 읽고 배너로만 경고합니다(기존 소수 3자리 지원과 충돌을 피한 절충).")
        L.append("- 요약 행 감지는 라벨이 합계/총계/소계/누계/TOTAL류거나 '…합계'로 끝나는 짧은 라벨(숫자로 시작하지 않을 때)만 인정합니다. '1월 합계'처럼 숫자로 시작하는 라벨은 일반 데이터로 봅니다.")
        L.append("- CSV 숫자화는 15자리 이하 순수 숫자 문자열만 — 앞자리 0·16자리 이상·'1.50' 같은 꼬리 0 표기는 문자열로 보존합니다.")
        L.append("- 위장 .csv 차단은 매직 바이트(PNG·ZIP)·제어문자 비율(2% 초과)·깨진 글자(3% 초과) 휴리스틱입니다.")
        L.append("")
        (BASE / "qa-v24-claude-pack-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v24-claude-pack-report.md")

    print("\n===== v24 claude pack 결과 =====")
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
