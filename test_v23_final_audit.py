#!/usr/bin/env python3
"""엑셀싹 v23 — v22 합동 극악 감사(B1~B9) 수정 최종본 실측 (test_v23_final_audit)

Playwright + Chromium으로 실제 화면을 조작하고 openpyxl로 .xlsx를 재검증한다.
  1) B1+B9 — 수식 정확도 가드(텍스트 숫자·텍스트 %·중간 요약 행 → 평문 값, 토스트 안내) + 비중 수식 분모 SUM($열$2:$열$N) 교정
  2) B2 — CSV/TSV 음수 숫자는 아포스트로피 없이 그대로 · 문자열 수식성 값은 기존 방어 유지
  3) B3+B8 — parseIntLike 소수 3자리(0.500→0.5) · -0 정규화 · U+2212 마이너스 · 백 단위 · 기존 형식 유지
  4) B4 — 📊 없는 일반 합계/총계/평균 행 감지(plainSummaryKind) → 단순계산·피벗·가로/열 계산·정렬·세로 합계·수식에서 제외 · 안내
  5) B5 — 중복 행 삭제 후 비중(%) 캐시 자동 갱신(20/20/40 → 25/25/50) + 실행 취소
  6) B6 — Mac(1904) 혼종: 구버전 폴백(0.18.5) 보정 버튼이 글자로 적힌 날짜는 건드리지 않음(정렬 후에도) · 주 엔진(0.20.3)은 그대로 정확
  7) B7 — 깨진 인코딩 .txt는 조용히 모지바케 1건으로 올리지 않고 오류 안내 · EUC-KR/UTF-16 정상 파일은 통과
  8) 유지 점검 — LICENSE All Rights Reserved · GA4·SEO·?tab=·푸터 + README v23·14 suites · CHANGELOG · qa.yml 14 suites

결과: work/doc-helper-web/qa-v23-final-audit-report.md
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
import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8845
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v23_audit_"))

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


def wait_text_in(page, sel, substr, timeout=15000):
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
        hist: x.history.length, notices: (x.notices || []).slice(), textCols: x.textCols.slice(),
        formulaCols: JSON.parse(JSON.stringify(x.formulaCols || {})), is1904: !!x._is1904,
        textDateCells: Array.from(x._textDateCells || []) };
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
    wait_text_in(page, "#xlFileName", Path(path).name[:14])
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


def xlsx_cells(path):
    wb_f = openpyxl.load_workbook(path)
    ws_f = wb_f.worksheets[0]
    fv = [[c.value for c in r] for r in ws_f.iter_rows()]
    wb_v = openpyxl.load_workbook(path, data_only=True)
    ws_v = wb_v.worksheets[0]
    vv = [[c.value for c in r] for r in ws_v.iter_rows()]
    return fv, vv


def apply_rowcalc(page):
    if not page.is_checked("#rowCalcAvgChk"): page.check("#rowCalcAvgChk")
    if not page.is_checked("#rowCalcSumChk"): page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(240)


def apply_colcalc(page, mode, a=None, b=None, op="*", share=None, amt=None, rate=None):
    page.select_option("#colCalcModeSel", mode); page.wait_for_timeout(50)
    if mode == "formula":
        page.select_option("#colCalcASel", str(a))
        page.select_option("#colCalcOpSel", op)
        page.select_option("#colCalcBSel", str(b))
    elif mode == "share":
        page.select_option("#pctShareSel", str(share))
    else:
        page.select_option("#pctAmtSel", str(amt))
        page.select_option("#pctRateSel", str(rate))
    page.wait_for_timeout(70)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(260)


# ================================================================
# #1 B1 + B9 — 수식 정확도 가드 · 비중 분모 SUM
# ================================================================
@scenario(1, "B1+B9 — 수식 정확도 가드(텍스트 숫자·텍스트 %·중간 요약 행 → 평문 값 + 안내) · 비중 분모 SUM($열$2:$열$N) 교정")
def sc01(page):
    # A) 토종 숫자 데이터 — 수식 전부 기록 + 비중 분모 SUM
    f = write_xlsx("v23_numeric_formula.xlsx", [
        ["품목", "1월", "2월", "3월", "단가", "수량", "할인율"],
        ["사과", 100, 200, 300, 1000, 2, 10],
        ["배", 400, 500, 600, 2000, 3, 0],
        ["포도", 700, 800, 900, 3000, 1, 15],
    ], sheet="수식정확")
    upload_single(page, f)
    apply_rowcalc(page)                             # 평균(H) 합계(I)
    apply_colcalc(page, "formula", 4, 5, "*")       # 단가×수량(J)
    apply_colcalc(page, "share", share=8)           # 합계 비중(K)
    apply_colcalc(page, "discount", amt=9, rate=6)  # 할인적용금액(L)
    page.select_option("#sortColSel", "8"); page.click("#sortDescBtn"); page.wait_for_timeout(240)
    _, out = download(page, "#xlDlXlsxBtn", "numeric")
    fv, vv = xlsx_cells(out)
    xml = sheet_xml(out)
    r2 = fv[1]
    check("토종 숫자 데이터 — 가로평균 H2=AVERAGE(B2,C2,D2) · 가로합계 I2=SUM(B2,C2,D2) · J2=E2*F2 · L2=할인 수식 (가드 미작동)",
          r2[7] == "=AVERAGE(B2,C2,D2)" and r2[8] == "=SUM(B2,C2,D2)" and r2[9] == "=E2*F2"
          and r2[11] == "=IFERROR(J2*(1-IF(G2<1,G2*100,G2)/100),J2)", r2)
    check("B9 교정 — 비중 수식이 마지막 행 값($I$4)이 아니라 SUM($I$2:$I$4) 분모: K2=IFERROR(I2/SUM($I$2:$I$4)*100,0)",
          r2[10] == "=IFERROR(I2/SUM($I$2:$I$4)*100,0)", r2[10])
    # Excel 재계산 값과 캐시 일치: I열 캐시 2400,1500,600 합 4500 → 53.33/33.33/13.33
    isum = sum(vv[r][8] for r in (1, 2, 3))
    exp_share = [round(vv[r][8] / isum * 100, 2) for r in (1, 2, 3)]
    check("B9 교정 검증 — Excel SUM 재계산 환산값 = 캐시값 (2400/1500/600, 합 4500 → 53.33·33.33·13.33)",
          isum == 4500 and exp_share == [53.33, 33.33, 13.33] and [vv[r][10] for r in (1, 2, 3)] == exp_share,
          {"isum": isum, "exp": exp_share, "cached": [vv[r][10] for r in (1, 2, 3)]})
    check("data_only=True 캐시 — H/I/J/K/L 2행 = 800·2400·3000·53.33·2550 (기존 v22 유지)",
          vv[1][7:12] == [800, 2400, 3000, 53.33, 2550], vv[1][7:12])
    check("sheet XML — <f>IFERROR(I2/SUM($I$2:$I$4)*100,0)</f><v>53.33</v> 동시 기록",
          bool(re.search(r'<c r="K2"[^>]*><f>IFERROR\(I2/SUM\(\$I\$2:\$I\$4\)\*100,0\)</f><v>53\.33</v></c>', xml)),
          xml[xml.find('r="K2"') - 10: xml.find('r="K2"') + 130])

    # B) 텍스트 숫자 혼합 — 수식 대신 평문 값(캐시 보존) + 안내
    f = write_xlsx("v23_textnum_guard.xlsx", [
        ["품목", "1월", "2월", "단가", "수량", "할인율"],
        ["사과", "3만5천원", 200, "1만원", 2, "10%"],
        ["배", 400, "5,000", 2000, 3, "0%"],
        ["포도", 700, 800, 3000, 1, "15%"],
    ], sheet="텍스트숫자")
    upload_single(page, f)
    apply_rowcalc(page)                             # 평균(G) 합계(H)
    apply_colcalc(page, "formula", 3, 4, "*")       # 단가×수량(I)
    apply_colcalc(page, "share", share=7)           # 합계 비중(J)
    apply_colcalc(page, "discount", amt=8, rate=5)  # 할인적용금액(K)
    st = state_xl(page)
    _, out = download(page, "#xlDlXlsxBtn", "textnum")
    tl = toast_text(page)
    fv2, vv2 = xlsx_cells(out)
    check("텍스트 숫자 행(사과: '3만5천원'·'1만원'·'10%') — 가로평균/합계(G2·H2)는 수식이 아니라 평문 숫자 17600·35200",
          fv2[1][6] == 17600 and fv2[1][7] == 35200 and vv2[1][6] == 17600 and vv2[1][7] == 35200, fv2[1])
    check("텍스트 숫자 행(사과) — 단가×수량(I2=20000)·할인(K2=18000) 모두 수식이 아니라 평문 숫자 (['1만원']×2, '10%' → 18000)",
          fv2[1][8] == 20000 and fv2[1][10] == 18000 and vv2[1][10] == 18000, {"I2": fv2[1][8], "K2": fv2[1][10]})
    check("부분 텍스트 행(배: '5,000'·'0%') — 가로평균/합계(G3·H3)·할인(K3) 평문 값, 단가×수량(I3)은 숫자만이라 수식 =D3*E3",
          fv2[2][6] == 2700 and fv2[2][7] == 5400 and fv2[2][8] == "=D3*E3" and fv2[2][10] == 6000, fv2[2])
    check("안전 행(포도) — 가로평균/합계 수식은=numeric? 사과·배는 평문, 포도 G4=AVERAGE(B4,C4)·H4=SUM(B4,C4) · 할인 K4는 텍스트 '15%'라 평문 2550",
          fv2[3][6] == "=AVERAGE(B4,C4)" and fv2[3][7] == "=SUM(B4,C4)" and fv2[3][8] == "=D4*E4" and fv2[3][10] == 2550, fv2[3])
    # 비중(J) — src=합계(H) 열은 캐시 값이 전부 숫자(35200/5400/1500)라 삼항 안전 → 수식 + 합 SUM
    check("비중(J) — src 합계(H) 열이 전부 숫자(캐시)라 수식 유지, 분모는 SUM($H$2:$H$4) · 캐시 83.61 = 35200/42100",
          fv2[1][9] == "=IFERROR(H2/SUM($H$2:$H$4)*100,0)" and vv2[1][9] == 83.61
          and abs(vv2[1][9] - round(vv2[1][7] / (vv2[1][7] + vv2[2][7] + vv2[3][7]) * 100, 2)) < 0.011,
          {"J2": fv2[1][9], "cache": vv2[1][9]})
    check("다운로드 토스트 — '텍스트 숫자 N칸은 수식 대신 값으로 저장(Excel 재계산 오류 방지)' 안내", "텍스트 숫자" in tl and "수식 대신 값" in tl, tl)

    # C) 비중 원본 열 자체가 텍스트 숫자 열 — 비중 수식 없이 평문 값
    f = write_xlsx("v23_share_textsrc.xlsx", [["품목", "금액"], ["사과", "3만5천원"], ["배", 2000], ["포도", 3000]])
    upload_single(page, f)
    apply_colcalc(page, "share", share=1)
    _, out = download(page, "#xlDlXlsxBtn", "share_textsrc")
    fv3, vv3 = xlsx_cells(out)
    check("비중 원본(set = 금액)에 텍스트 숫자('3만5천원') → 비중 열 전체 수식 생략(평문 87.5·5·7.5)",
          all(isinstance(fv3[r][2], (int, float)) for r in (1, 2, 3)) and [vv3[r][2] for r in (1, 2, 3)] == [87.5, 5, 7.5],
          [fv3[r][2] for r in (1, 2, 3)])

    # D) 중간 '소계' 행 — 비중·세로 수식 생략, 소계 값은 원본 유지(덮어쓰지 않음)
    f = write_xlsx("v23_mid_subtotal.xlsx", [["품목", "금액"], ["사과", 1000], ["소계", 1000], ["배", 2000], ["포도", 3000]])
    upload_single(page, f)
    calc = page.evaluate("() => ({sum: calcSum.textContent, cnt: calcCount.textContent})")
    apply_colcalc(page, "share", share=1)
    _, out = download(page, "#xlDlXlsxBtn", "mid_subtotal")
    fv4, vv4 = xlsx_cells(out)
    check("중간 '소계' 행 — 단순계산 합계 6,000·개수 3개(소계 행 제외), 소계 원본 값 1000 유지",
          calc["sum"] == "6,000" and calc["cnt"] == "3개" and vv4[2][1] == 1000 and vv4[2][0] == "소계", {"calc": calc, "row3": vv4[2]})
    check("중간 '소계' 행이 있는 표 — 비중 수식 생략(분모 SUM 범위가 잘리므로 평문 값)", all(not (isinstance(fv4[r][2], str) and fv4[r][2].startswith("=")) for r in (1, 3, 4)), [fv4[r][2] for r in (1, 3, 4)])

    # E) 일반 합계 행이 맨 아래 — 수식 기록(SUM/AVERAGE) + 텍스트 숫자 열은 평문
    f = write_xlsx("v23_plain_bottom.xlsx", [["품목", "금액"], ["사과", 1000], ["배", 2000], ["포도", 3000], ["합계", 6000], ["평균", 2000]])
    upload_single(page, f)
    _, out = download(page, "#xlDlXlsxBtn", "plain_bottom")
    fv5, vv5 = xlsx_cells(out)
    check("맨 아래 일반 '합계'·'평균' 행 — 토종 숫자 열이므로 =SUM(B2:B4)·=AVERAGE(B2:B4) 수식 + 캐시 6000·2000",
          fv5[4][1] == "=SUM(B2:B4)" and fv5[5][1] == "=AVERAGE(B2:B4)" and vv5[4][1] == 6000 and vv5[5][1] == 2000,
          {"sum": fv5[4], "avg": fv5[5]})
    f = write_xlsx("v23_plain_textcol.xlsx", [["품목", "금액"], ["사과", "3만5천원"], ["배", 2000], ["합계", 37000]])
    upload_single(page, f)
    _, out = download(page, "#xlDlXlsxBtn", "plain_textcol")
    fv6, vv6 = xlsx_cells(out)
    check("텍스트 숫자가 있는 열의 일반 '합계' 행 — 수식 대신 평문 37000 (Excel SUM이 글자를 무시해 0이 되는 것 방지)",
          fv6[3][1] == 37000 and vv6[3][1] == 37000, fv6[3])


# ================================================================
# #2 B2 — CSV/TSV 음수 숫자
# ================================================================
@scenario(2, "B2 — CSV/TSV 음수 숫자는 아포스트로피 없이 그대로 · 문자열 수식성 값('-3'·'-2+3'·=1+1 등)은 기존 방어 유지")
def sc02(page):
    f = write_xlsx("v23_csv_negative.xlsx", [
        ["품목", "금액", "메모"],
        ["환불", -5000, "=1+1"],
        ["할인", -12000, "+1+1"],
        ["x", -0.5, "@SUM(A1)"],
        ["y", "-12000", "-2+3"],
        ["z", 3000, "00123"],
    ], text_cols=[2])
    upload_single(page, f)
    _, out = download(page, "#xlDlCsvBtn", "neg")
    txt = out.read_bytes().decode("utf-8-sig")
    rows = list(csv.reader(io.StringIO(txt)))
    check("CSV — 숫자 음수(-5000, -12000, -0.5)가 아포스트로피 없이 그대로", rows[1][1] == "-5000" and rows[2][1] == "-12000" and rows[3][1] == "-0.5", [r[1] for r in rows[1:4]])
    # v24 #57: 문자열이 된 순수 음수('-12000'·'-3')는 아포스트로피 없이 그대로 — '-2+3'·=1+1·+1+1·@SUM 같은 수식성 값만 ' 접두사
    check("CSV — 수식성 문자열 =1+1·+1+1·@SUM·'-2+3'은 ' 접두사 유지 · 문자열 '-12000'은 v24부터 그대로",
          rows[4][1] == "-12000" and rows[1][2] == "'=1+1" and rows[2][2] == "'+1+1" and rows[3][2] == "'@SUM(A1)" and rows[4][2] == "'-2+3",
          {"row2": rows[2], "row5": rows[5]})
    check("CSV — 숫자 3000·'00123' 같은 일반 값은 그대로(keepZero OFF)", rows[5][1] == "3000" and rows[5][2] == "00123", rows[5])
    page.check("#xlKeepZeroChk"); page.wait_for_timeout(60)
    _, out2 = download(page, "#xlDlCsvBtn", "neg_kz")
    rows2 = list(csv.reader(io.StringIO(out2.read_bytes().decode("utf-8-sig"))))
    check("keepZero ON — 숫자 음수는 여전히 -5000 그대로(이중 래핑·아포스트로피 0), '00123'은 =\"00123\" 유지",
          rows2[1][1] == "-5000" and rows2[5][2] == '="00123"', [rows2[1][1], rows2[5][2]])
    page.uncheck("#xlKeepZeroChk"); page.wait_for_timeout(50)
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(200)
    tsv = page.evaluate("async () => await navigator.clipboard.readText()")
    lines = tsv.splitlines()
    check("TSV — 숫자 음수 -5000·-12000·-0.5 그대로, 문자열 '-2+3'은 ' 접두사 유지",
          lines[1].split("\t")[1] == "-5000" and lines[2].split("\t")[1] == "-12000" and lines[3].split("\t")[1] == "-0.5"
          and lines[4].split("\t")[2] == "'-2+3", lines[1:5])
    unit = page.evaluate("""() => ({ a: window.__docHelper.toCsvText([[-5000, '=1+1', '+1+1', '@x', '-3', '-2+3', '00123', '-12000']], { keepLeadingZero: true }),
                                        b: window.__docHelper.toTsvText([[-5000, '=1+1', '-3']]) })""")
    ua = list(csv.reader(io.StringIO(unit["a"])))[0]
    check("단위 검증 — toCsvText 숫자 -5000 그대로 · 문자열 '-3'·'-12000'도 v24부터 그대로 · +1+1·@x·=1+1·'-2+3' 방어 · 00123 래핑",
          ua[0] == "-5000" and ua[1] == "'=1+1" and ua[2] == "'+1+1" and ua[3] == "'@x" and ua[4] == "-3" and ua[5] == "'-2+3" and ua[6] == '="00123"' and ua[7] == "-12000", ua)
    check("단위 검증 — toTsvText 숫자 -5000 그대로 · '=1+1' 문자열은 ' 접두사 · '-3'은 v24부터 그대로", unit["b"] == "-5000\t'=1+1\t-3", repr(unit["b"]))


# ================================================================
# #3 B3 + B8 — parseIntLike
# ================================================================
@scenario(3, "B3+B8 — parseIntLike 소수 3자리 정상(0.500→0.5) · -0 정규화 · U+2212 마이너스 · 백 단위 · 기존 형식 유지")
def sc03(page):
    cases = ["0.500", "1.500", "12.345", "0.001", "0.123", "100.500", "1.234", "0.1234",
             "1.234.567", "1.234,56", "-1.234,56", "1 234,56", "1.234.567,89",
             "-0", "-0원", "+0", "0", "−5,000", "−1.234,56", "3백원", "1억2천3백", "2만5천3백원", "5천3백",
             "3만5천원", "1,234.56", "2026.12.30", "1.5kg", "1,234", "2026-12-30", "010-1234-5678", "10%", "무료", ""]
    exp = [0.5, 1.5, 12.345, 0.001, 0.123, 100.5, 1.234, 0.1234,
           1234567, 1234.56, -1234.56, 1234.56, 1234567.89,
           0, 0, 0, 0, -5000, -1234.56, 300, 100002300, 25300, 5300,
           35000, 1234.56, None, None, 1234, None, None, None, None, None]
    res = page.evaluate("(cs) => cs.map(c => window.__docHelper.parseIntLike(c))", cases)
    bad = [(cases[i], res[i], exp[i]) for i in range(len(exp)) if res[i] != exp[i]]
    check("parseIntLike 33종 — 소수 3자리·유럽식 2점 이상·U+2212·백 단위·-0 정규화·기존 형식 모두 일치", not bad, bad if bad else res)
    neg0 = page.evaluate("() => ({ a: Object.is(window.__docHelper.parseIntLike('-0'), -0), b: window.__docHelper.parseIntLike('-0') })")
    check("-0 정규화 — Object.is(parseIntLike('-0'), -0) === false, 값 0", neg0["a"] is False and neg0["b"] == 0, neg0)
    # 실제 셀 합산 — 0.5+1.5+12.345+0.123+1234567 = 1234581.468 → 1,234,581.47
    f = write_xlsx("v23_decimals.xlsx", [["품목", "금액"], ["a", "0.500"], ["b", "1.500"], ["c", "12.345"], ["d", "0.123"], ["e", "1.234.567"]])
    upload_single(page, f)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(150)
    calc = page.evaluate("() => ({ sum: calcSum.textContent, cnt: calcCount.textContent })")
    check("업로드 후 단순 계산 — 0.500·1.500·12.345·0.123·1.234.567 합계 1,234,581.47 · 숫자 5개 (1000배 뻥튀기 0)",
          calc["sum"] == "1,234,581.47" and calc["cnt"] == "5개", calc)


# ================================================================
# #4 B4 — 📊 없는 일반 합계/평균 행
# ================================================================
@scenario(4, "B4 — 일반 합계·총계·평균 행 감지(plainSummaryKind): 단순계산·피벗·가로/열 계산·정렬·세로 합계·수식에서 제외 + 업로드 안내")
def sc04(page):
    f = write_xlsx("v23_plain_summary.xlsx", [["품목", "금액"], ["사과", 1000], ["배", 2000], ["포도", 3000], ["합계", 6000], ["평균", 2000]])
    upload_single(page, f)
    st = state_xl(page)
    notice = page.evaluate("() => document.getElementById('xlDataNoticeText').textContent")
    check("업로드 안내 배너 — '합계·총계·평균'처럼 보이는 행 2개 제외 문구", "합계·총계·평균" in notice and "2개" in notice, notice)
    calc = page.evaluate("() => ({ sum: calcSum.textContent, cnt: calcCount.textContent, avg: calcAvg.textContent })")
    check("단순 계산 — 합계 6,000 · 개수 3개 · 평균 2,000 (이중 합산 14,000 아님)", calc == {"sum": "6,000", "cnt": "3개", "avg": "2,000"}, calc)
    page.evaluate("() => { document.getElementById('pivotFold').open = true; }")
    page.select_option("#pivotKeySel", "0"); page.select_option("#pivotKey2Sel", "-1"); page.select_option("#pivotValSel", "1"); page.wait_for_timeout(200)
    prow = page.evaluate("() => Array.from(document.querySelectorAll('#pivotResult table tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))")
    labels = [r[0] for r in prow]
    check("피벗 — 합계·평균 그룹이 섞이지 않고 3그룹(포도·배·사과)만, 합 6000", len(prow) == 3 and "합계" not in labels and "평균" not in labels
          and sorted(labels) == sorted(["사과", "배", "포도"]), prow)
    unit = page.evaluate("""() => { const p = window.__docHelper.plainSummaryKind, s = window.__docHelper.isSummaryRow;
      return { p: [['합계', 6000], ['총계', 100], ['소계', 50], ['총합계', 10], ['합계금액', 5], ['평균', 2000], ['평균값', 3], ['총평균', 2],
                    [' 평균 (원) ', 10], ['합계', ''], ['합계'], [1000, '합계'], ['상품', 1000], ['총합계', 6], ['합계', '무료']].map(p),
               sOld: s(['총합계', 6]) }; }""")
    exp_p = ["sum", "sum", "sum", "sum", "sum", "avg", "avg", "avg", "avg", "", "", "sum", "", "sum", ""]
    check("plainSummaryKind 단위 — 합계/총계/소계/총합계/합계금액→sum · 평균/평균값/총평균→avg · ' 평균 (원) '→avg · [1000,'합계']는 v24 #51부터 sum · 숫자 없음/일반행/숫자 아닌 값→'' · isSummaryRow(📊)는 기존대로 false",
          unit["p"] == exp_p and unit["sOld"] is False, unit)
    # v24 #60: 원본 일반 '합계·평균' 행이 이미 있는 표 — 📊 합계 행을 겹쳐 넣지 않고 안내만 (중복 공존 방지)
    page.click("#colTotalsBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    tl = toast_text(page)
    check("원본 합계·평균 행이 있는 표에 세로 합계 추가 — 겹쳐 넣지 않고 안내(행 증가 0 · 📊 행 0)",
          st["rows"] == 5 and not any(str(r[0]).startswith("📊") for r in st["data"]) and "넣지 않았" in tl and "겹치지 않게" in tl,
          {"rows": st["data"][3:], "toast": tl})
    # 정렬 — 데이터 3행 뒤에 원본 요약 행(합계·평균) 유지
    page.select_option("#sortColSel", "1"); page.click("#sortDescBtn"); page.wait_for_timeout(220)
    order = [r[0] for r in state_xl(page)["data"]]
    check("정렬 — 데이터 [포도, 배, 사과] 뒤에 요약 행 [합계, 평균] 유지",
          order[:3] == ["포도", "배", "사과"] and order[3:] == ["합계", "평균"], order)

    # 가로 계산 — 일반 요약 행 결과 칸 비움
    f = write_xlsx("v23_plain_rowcalc.xlsx", [["품목", "1월", "2월"], ["사과", 100, 200], ["배", 300, 400], ["합계", 400, 600]])
    upload_single(page, f)
    page.evaluate("() => { window.__docHelper.xl.formulaCols = {}; }")
    if page.is_checked("#rowCalcAvgChk"): page.uncheck("#rowCalcAvgChk")
    if not page.is_checked("#rowCalcSumChk"): page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(240)
    d = state_xl(page)["data"]
    check("가로 합계 — 데이터 2행만 [300, 700], '합계' 행 결과 칸은 빈칸(요약 행 제외)",
          d[0][3] == 300 and d[1][3] == 700 and d[2][3] == "", d)

    # 공유 요약 dataRows — 3행(일반 요약 행 제외)
    upload_single(page, f)
    share_txt = page.evaluate("() => window.__docHelper.xlShareSummaryText()")
    check("결과 요약 문구 — '엑셀싹으로 2행'… 실제 데이터 행(2행)만 집계하고 '합계' 행은 제외", share_txt.startswith("엑셀싹으로 2행"), share_txt)

    # 라벨을 직접 바꾸면 데이터로 복귀(동적 감지)
    upload_single(page, f)
    page.evaluate("() => { const H = window.__docHelper; H.xl.data[2][0] = '사과(추가)'; H.xlChanged(); }")
    page.wait_for_timeout(150)
    calc2 = page.evaluate("() => ({ sum: calcSum.textContent, cnt: calcCount.textContent })")
    check("'합계' 라벨을 '사과(추가)'로 바꾸면 일반 데이터로 복귀 — 1월 합계 800·개수 3개", calc2["sum"] == "800" and calc2["cnt"] == "3개", calc2)


# ================================================================
# #5 B5 — 비중 캐시 자동 갱신(중복 삭제)
# ================================================================
@scenario(5, "B5 — 중복 행 삭제 후 비중(%) 캐시 자동 갱신(20/20/20/40 → 25/25/50) + 수식 분모 SUM + 실행 취소 복원")
def sc05(page):
    f = write_xlsx("v23_share_refresh.xlsx", [["이름", "금액"], ["A", 1000], ["B", 1000], ["B", 1000], ["C", 2000]])
    upload_single(page, f)
    apply_colcalc(page, "share", share=1)
    before = [r[2] for r in state_xl(page)["data"]]
    check("비중 계산 직후 — 20·20·20·40 (합 100)", before == [20, 20, 20, 40], before)
    page.select_option("#dupModeSel", "row"); page.wait_for_timeout(50)
    page.click("#dupFindBtn"); page.wait_for_timeout(180)
    page.click("#dupDelBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    after = [r[2] for r in st["data"]]
    check("중복 1행 삭제 후 — 비중 캐시가 새 합계(4000)로 자동 갱신 25·25·50 (합 100, 옛 값 20/20/40 아님)",
          [r[0] for r in st["data"]] == ["A", "B", "C"] and after == [25, 25, 50], st["data"])
    _, out = download(page, "#xlDlXlsxBtn", "share_refresh")
    fv, vv = xlsx_cells(out)
    check("수식도 새 행 번호·분모 SUM($B$2:$B$4) — K? C2=IFERROR(B2/SUM($B$2:$B$4)*100,0) 캐시 25 = Excel 재계산값",
          fv[1][2] == "=IFERROR(B2/SUM($B$2:$B$4)*100,0)" and vv[1][2] == 25 and vv[3][2] == 50, {"C2": fv[1][2], "cache": [vv[r][2] for r in (1, 2, 3)]})
    page.locator(".js-undo").first.click(); page.wait_for_timeout(250)
    st2 = state_xl(page)
    check("실행 취소 — 4행·비중 20/20/20/40 복원", [r[2] for r in st2["data"]] == [20, 20, 20, 40] and len(st2["data"]) == 4, st2["data"])


# ================================================================
# #6 B6 — 1904 혼종(구버전 폴백 + 주 엔진)
# ================================================================
def make_1904_mixed():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "날짜혼종"
    wb.epoch = CALENDAR_MAC_1904
    ws.append(["일자", "금액"])
    ws.append([datetime.datetime(2026, 1, 18), 1000])
    ws.append([datetime.datetime(2026, 1, 19), 2000])
    ws.append(["2026-01-20", 3000])
    p = TMP / "v23_1904_mixed.xlsx"; wb.save(p); return p


@scenario(6, "B6 — Mac(1904) 혼종: 폴백 0.18.5 보정 버튼이 글자 날짜는 유지(정렬 후에도) · 주 엔진 0.20.3은 그대로 정확 · 토스트·실행 취소")
def sc06(page):
    f = make_1904_mixed()
    upload_single(page, f)
    st = state_xl(page)
    check("주 엔진(0.20.3) — 혼종 파일 날짜 3칸 모두 정확(2026-01-18·19·20) · 보정 버튼은 안내만",
          st["data"] == [["2026-01-18", 1000], ["2026-01-19", 2000], ["2026-01-20", 3000]] and st["is1904"] is True, st["data"])
    page.click("#xlFix1904Btn"); page.wait_for_timeout(200)
    check("주 엔진 보정 클릭 — 날짜 무변경 · '이미 올바르게 변환' 안내", "이미 올바르게 변환" in toast_text(page) and state_xl(page)["data"] == st["data"], toast_text(page))


def sc06_fallback(page2):
    f = make_1904_mixed()
    upload_single(page2, f)
    st = state_xl(page2)
    check("[폴백 0.18.5] 업로드 — 진짜 날짜 2칸은 4년 밀림(2022-01-17·18), 글자 날짜 '2026-01-20'은 그대로 · _textDateCells 1칸",
          st["data"] == [["2022-01-17", 1000], ["2022-01-18", 2000], ["2026-01-20", 3000]] and st["textDateCells"] == ["2:0"], st)
    # 정렬 먼저(금액 내림차순) → _textDateCells도 함께 이동해야 글자 날짜 보호 유지
    page2.select_option("#sortColSel", "1"); page2.click("#sortDescBtn"); page2.wait_for_timeout(240)
    st_sorted = state_xl(page2)
    check("[폴백 0.18.5] 정렬 후 — 글자 날짜 행이 맨 위로, _textDateCells가 '0:0'으로 리맵",
          st_sorted["data"][0] == ["2026-01-20", 3000] and st_sorted["textDateCells"] == ["0:0"], {"data": st_sorted["data"], "td": st_sorted["textDateCells"]})
    page2.click("#xlFix1904Btn"); page2.wait_for_timeout(260)
    st2 = state_xl(page2)
    check("[폴백 0.18.5] 보정 버튼 — 진짜 날짜 2칸만 +1462일(2026-01-19·18), 글자 날짜는 '2026-01-20' 유지(2030-01-21 아님)",
          st2["data"] == [["2026-01-20", 3000], ["2026-01-19", 2000], ["2026-01-18", 1000]], st2["data"])
    tl = toast_text(page2)
    check("[폴백 0.18.5] 토스트 — '날짜 2칸을 +4년 1일 보정했습니다' + '(글자로 적힌 날짜 1칸은 그대로)' · 단계 로그에 '글자 날짜 1칸 제외'",
          "Mac(1904) 날짜 2칸을 +4년 1일 보정했습니다." in tl and "글자로 적힌 날짜 1칸은 그대로" in tl
          and any("글자 날짜 1칸 제외" in s for s in st2["steps"]), {"toast": tl, "steps": st2["steps"]})
    # 실행 취소 → 2022 날짜 + 2026 글자 날짜 원복, _textDateCells 복원
    page2.locator(".js-undo").first.click(); page2.wait_for_timeout(260)
    st3 = state_xl(page2)
    check("[폴백 0.18.5] 실행 취소 — 보정 전(2026-01-20 글자 · 2022-01-18/17 날짜) 복원 · is1904=true · _textDateCells 복원",
          st3["data"] == [["2026-01-20", 3000], ["2022-01-18", 2000], ["2022-01-17", 1000]] and st3["is1904"] is True and st3["textDateCells"] == ["0:0"], st3)


# ================================================================
# #7 B7 — 깨진 인코딩 .txt
# ================================================================
@scenario(7, "B7 — 깨진 인코딩 .txt(UTF-16 BOM + 쓰레기 바이트)를 조용히 1건으로 올리지 않고 오류 안내 · EUC-KR/UTF-16 정상 파일 통과")
def sc07(page):
    page.click('.tab[data-tab="text"]'); page.wait_for_timeout(200)
    page.fill("#textInput", "김철수 010-1111-2222 서울시 강남구 역삼동 10000원"); page.wait_for_timeout(400)
    before_rows = page.evaluate("() => window.__docHelper.textState.rows.length")
    before_val = page.input_value("#textInput")
    # 깨진 파일
    bad = TMP / "v23_broken.txt"
    bad.write_bytes(b"\xff\xfe\x00\xd8" + "김철수 010-1111-2222 10000원".encode("utf-8") + b"\x80\x81")
    page.evaluate("() => { window.confirm = () => true; }")
    page.set_input_files("#textFileInput", str(bad)); page.wait_for_timeout(600)
    tl = toast_text(page)
    note = page.evaluate("() => document.getElementById('textFileNote').textContent")
    err_cls = page.evaluate("() => document.getElementById('toast').classList.contains('toast-error')")
    check("깨진 .txt — 오류 토스트 '글자가 깨진 것 같아요…' + error 스타일", "글자가 깨진 것 같아요" in tl and err_cls is True, {"toast": tl, "err": err_cls})
    check("깨진 .txt — 안내 배너 '⚠️ … 글자가 깨져 보여 불러오지 않았어요…' · 기존 입력·건수 유지(모지바케 1건 추가 0)",
          note.startswith("⚠️") and "불러오지 않았어요" in note
          and page.evaluate("() => window.__docHelper.textState.rows.length") == before_rows
          and page.input_value("#textInput") == before_val, {"note": note, "rows": before_rows})
    # 단위: textLooksGarbled
    g = page.evaluate("""() => { const f = window.__docHelper.textLooksGarbled;
      return { ok: f('정상적인 한글 문장입니다. 010-1234-5678 10000원'), bad: f('맪\\uec80ꂲ裬ₘⴰㄱㄱ㈭㈲′〱〰\\uec30邛\\ueb0a閰飬\\ued81겝'), empty: f('') }; }""")
    check("textLooksGarbled 단위 — 정상 한글 false · 깨진(사용자정의영역·제어문자) 문자열 true · 빈 문자열 false",
          g["ok"] is False and g["bad"] is True and g["empty"] is False, g)
    # EUC-KR 정상 파일
    page.fill("#textInput", ""); page.wait_for_timeout(300)
    p_euckr = TMP / "v23_euckr.txt"; p_euckr.write_bytes("김철수 010-1111-2222 서울시 강남구 역삼동 123-45 10,000원\n이영희 010-3333-4444 부산시 해운대구 우동 10000원".encode("euc-kr"))
    page.set_input_files("#textFileInput", str(p_euckr)); page.wait_for_timeout(600)
    note2 = page.evaluate("() => document.getElementById('textFileNote').textContent")
    rows2 = page.evaluate("() => JSON.parse(JSON.stringify(window.__docHelper.textState.rows))")
    check("EUC-KR 정상 .txt — 'EUC-KR(한글) · 2줄 → 2건' · 2행 정상 파싱(오탐 차단 0)",
          "EUC-KR(한글)" in note2 and len(rows2) == 2 and rows2[0][0] == "김철수" and rows2[1][0] == "이영희", {"note": note2, "rows": rows2})
    # UTF-16 BOM 정상 파일
    page.fill("#textInput", ""); page.wait_for_timeout(300)
    p_u16 = TMP / "v23_u16.txt"; p_u16.write_bytes(b"\xff\xfe" + "김철수 010-1111-2222 10000원\n이영희 010-3333-4444 20000원".encode("utf-16le"))
    page.set_input_files("#textFileInput", str(p_u16)); page.wait_for_timeout(600)
    note3 = page.evaluate("() => document.getElementById('textFileNote').textContent")
    rows3 = page.evaluate("() => JSON.parse(JSON.stringify(window.__docHelper.textState.rows))")
    check("UTF-16LE BOM 정상 .txt — 'UTF-16 · 2줄 → 2건' · 2행 정상 파싱", "UTF-16" in note3 and len(rows3) == 2, {"note": note3, "rows": rows3})


# ================================================================
# #8 유지 점검 (정적)
# ================================================================
@scenario(8, "유지 점검 — LICENSE All Rights Reserved · GA4·SEO·FAQ·JSON-LD·?tab=·푸터 + README v23·14 suites · CHANGELOG v23 · qa.yml 14 suites")
def sc08(page):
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
    check("v23 기능 코드 실재 — plainSummaryKind · isSummaryLikeRow · xlRefreshShareColumns · xlExcelNumericCell · xlFormulaGuardSkipped · textLooksGarbled · SUM($ 분모",
          all(t in src for t in ["plainSummaryKind", "isSummaryLikeRow", "xlRefreshShareColumns", "xlExcelNumericCell", "xlFormulaGuardSkipped", "textLooksGarbled", "'/SUM($'"]), "")
    check("v23 핵심 보존 — xlApplyColFormulas · formulaCols · xlFix1904Btn · xlShareSummaryBtn · xlLargeSkipWarning · looksLikeHtmlTable · result_share_copy",
          all(t in src for t in ["xlApplyColFormulas", "formulaCols", "xlFix1904Btn", "xlShareSummaryBtn", "xlLargeSkipWarning", "looksLikeHtmlTable", "result_share_copy"]), "")
    check("README — 배지 version-v25 · QA-16%20suites · v23 변경점 이력 유지 · 기존 핵심 문구 유지 (v24·v25 문서 갱신 반영)",
          ("version-v25" in readme or "version-v24" in readme or "version-v23" in readme) and ("QA-16%20suites" in readme or "QA-15%20suites" in readme or "QA-14%20suites" in readme) and "v23" in readme
          and all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo", "assets/demo-excelssak.gif"]), "")
    check("CHANGELOG — '## v23' 이력 항목 + v22·v21·v1 이력 유지 + All Rights Reserved 문구",
          "## v23" in changelog and "## v22" in changelog and "## v21" in changelog and "## v1 " in changelog and "All Rights Reserved" in changelog, "")
    steps = re.findall(r"run:\s*python\s+(test_\w+\.py)", yml)
    check("qa.yml — test_v23_final_audit.py 스텝 유지 · v24·v25 포함 총 14~16개 스위트 실행",
          "python test_v23_final_audit.py" in yml and len(steps) in (14, 15, 16) and "test_v22_boss_pack.py" in steps,
          {"count": len(steps), "steps": steps})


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
                    sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                    traceback.print_exc()
                if no == 6:
                    # B6 폴백 엔진(SheetJS 0.18.5) 별도 컨텍스트 — 주 CDN 차단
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
                    check("[폴백 컨텍스트] SheetJS 0.18.5 로드 · sheetjsHandlesDate1904()=false", str(ver).startswith("0.18") and page2.evaluate("() => window.__docHelper.sheetjsHandlesDate1904()") is False, ver)
                    try:
                        sc06_fallback(page2)
                    except Exception as e:
                        tb = traceback.format_exc().strip().splitlines()[-1]
                        check("[폴백] 시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                        traceback.print_exc()
                    ctx2.close()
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
        L.append("# 🧾 엑셀싹 v23 최종본 — 합동 극악 감사(B1~B9) 수정 실측 리포트 (qa-v23-final-audit)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({(BASE / 'index.html').stat().st_size:,} bytes, v23)")
        L.append("- 실행 방법: `python3 test_v23_final_audit.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl(data_only=False/True)로 .xlsx 재검증, SheetJS 0.18.5 폴백 경로는 CDN 차단으로 실측.")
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
        L.append("- 진짜 수식은 `#xlKeepFormulaChk` ON일 때만(기본 ON). CSV·TSV는 평문 숫자만.")
        L.append("- 수식 정확도 가드: 원본에 텍스트 숫자('3만5천원')·텍스트 퍼센트('10%')·중간 요약 행이 섞인 참조는 Excel 재계산 불일치를 막기 위해 **수식 대신 평문 값**으로 저장합니다(토스트·리포트에 '텍스트 숫자 N칸' 안내).")
        L.append("- 일반 '합계/총계/소계/평균' 행 감지는 첫 번째 비어 있지 않은 칸 라벨이 정확히 그 단어이고 같은 행에 숫자가 있을 때만 동작합니다. 중간 '소계' 행은 계산에서는 제외하되 값은 원본 그대로 두며 새로 계산하지 않습니다.")
        L.append("- CSV/TSV 음수 보호는 **진짜 숫자 셀**(xlsx 숫자)에만 적용 — 문자열 `'-12000'`·`'-3'`은 기존 CSV 수식 인젝션 방어(아포스트로피)를 유지합니다.")
        L.append("- Mac(1904) 글자 날짜 보호는 원본 셀이 문자열이었던 칸만 대상 — 주 엔진(SheetJS 0.20.3)은 자동 변환하므로 보정 버튼은 안내만 합니다.")
        L.append("- 깨진 인코딩 .txt 차단은 U+FFFD·제어문자·사용자정의영역 비율 3% 초과 기준입니다.")
        L.append("- 15MB 초과 XML 스킵 파일의 17자리 송장번호 원문 복원 생략은 그대로입니다(재경고·안내).")
        L.append("")
        (BASE / "qa-v23-final-audit-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v23-final-audit-report.md")

    print("\n===== v23 final audit 결과 =====")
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
