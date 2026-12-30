#!/usr/bin/env python3
"""엑셀싹 v22 — 음수 한글 단위 · 피벗 차단 · 가로 계산 진짜 수식 · XML 재경고+1904 보정 · 공유 카드 (test_v22_boss_pack)

Playwright + Chromium으로 실제 화면을 조작하고 openpyxl로 .xlsx를 재검증한다.
  1) TOP 1 — parseIntLike 음수 한글 단위('-3만5천원' → -35000) + 유럽식 숫자('1.234,56' → 1234.56) (#32·#33)
  2) TOP 2 — renderPivot() + xlReplace()까지 isSummaryRow 방어선 통일 · isSummaryRow 라벨 변형(📊 총합계·📊 소계) (#31·#39·#40)
  3) TOP 3 — 가로 계산(단가×수량·가로 합계·가로 평균·비중%·할인율) 진짜 엑셀 수식(<f>) + 캐시 값(<v>) · 정렬 후 행 인덱스 정합성 (#34)
  4) TOP 4 — keepZero `="=SUM..."` 이중 충돌 차단(#36) · _xmlSkippedLarge 다운로드 재경고(#37) · Mac(1904) 원클릭 보정 버튼(#38) · 가짜 .xls HTML 표 안내(#38)
  5) TOP 5 — ‘정리 결과 → 바로 공유’ 결과 요약 복사 버튼(개인정보·셀 값 0 · GA4 result_share_copy)
  6) 유지 점검 — LICENSE All Rights Reserved · GA4·SEO·?tab=·데모 GIF·푸터 + README v22 배지·CHANGELOG·qa.yml 13 suites

결과: work/doc-helper-web/qa-v22-boss-pack-report.md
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
from datetime import date, datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8843
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v22_boss_"))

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
        hist: x.history.length, notices: (x.notices || []).slice(), textCols: x.textCols.slice(),
        formulaCols: JSON.parse(JSON.stringify(x.formulaCols || {})), is1904: !!x._is1904 };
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


# ================================================================
# #1 TOP 1 — parseIntLike 음수 한글 단위 + 유럽식 숫자
# ================================================================
@scenario(1, "TOP 1 — parseIntLike 음수 한글 단위('-3만5천원'→-35000) + 유럽식 숫자('1.234,56'→1234.56) · 기존 형식 깨짐 0")
def sc01(page):
    parsed = page.evaluate("""() => { const p = window.__docHelper.parseIntLike;
      return ['-3만5천원','△3만5천원','(3만5천원)','-₩3만5천원','△1억2천','(2만5,000원)','-3만','+3만5천','3만5천원','5천원','2억3,000만원',
              '-2만5,000원','2만5000원','1만','-1천원',
              '1.234,56','1.234.567','1 234,56','₩1.234,56','-1.234,56','(1.234,56)원','1.234,56원',
              '1,234.56','2026.12.30','1.5kg','1,234','2026-12-30','010-1234-5678','10%','3일전','3원 4개','무료',''].map(p); }""")
    exp = [-35000, -35000, -35000, -35000, -100002000, -25000, -30000, 35000, 35000, 5000, 230000000,
           -25000, 25000, 10000, -1000,
           1234.56, 1234567, 1234.56, 1234.56, -1234.56, -1234.56, 1234.56,
           1234.56, None, None, 1234, None, None, None, None, None, None, None]
    labels = ['-3만5천원', '△3만5천원', '(3만5천원)', '-₩3만5천원', '△1억2천', '(2만5,000원)', '-3만', '+3만5천', '3만5천원', '5천원', '2억3,000만원',
              '-2만5,000원', '2만5000원', '1만', '-1천원',
              '1.234,56', '1.234.567', '1 234,56', '₩1.234,56', '-1.234,56', '(1.234,56)원', '1.234,56원',
              '1,234.56', '2026.12.30', '1.5kg', '1,234', '2026-12-30', '010-1234-5678', '10%', '3일전', '3원 4개', '무료', '']
    bad = [(labels[i], parsed[i], exp[i]) for i in range(len(exp)) if parsed[i] != exp[i]]
    check("음수 한글 단위 — '-3만5천원'→-35000(기존 -25000 버그) · '△3만5천원'·'(3만5천원)'·'-₩3만5천원'→-35000 · '△1억2천'→-100002000 · '(2만5,000원)'→-25000 · '-2만5,000원'→-25000",
          not bad, bad if bad else parsed[:15])
    check("양수 한글 단위 기존 유지 — '3만5천원'=35000 · '5천원'=5000 · '2억3,000만원'=230000000 · '2만5000원'=25000 · '1만'=10000 · '-1천원'=-1000",
          parsed[8:15] == exp[8:15], parsed[8:15])
    check("유럽식 숫자 — '1.234,56'→1234.56 · '1.234.567'→1234567 · '1 234,56'→1234.56 · '₩1.234,56'·'1.234,56원'→1234.56 · '-1.234,56'·'(1.234,56)원'→-1234.56",
          parsed[15:22] == exp[15:22], list(zip(labels[15:22], parsed[15:22])))
    check("기존 형식 깨짐 0 — '1,234.56'=1234.56 · 날짜 '2026.12.30'=null · '1.5kg'=null · '1,234'=1234 · '2026-12-30'=null · '010-1234-5678'=null · '10%'=null",
          parsed[22:] == exp[22:], list(zip(labels[22:], parsed[22:])))
    # 실제 셀 합산 — 음수 한글 단위 4개(-140,000) + 유럽식 1,234.56 = -138,765.44
    f = write_xlsx("v22_negative_korean.xlsx", [
        ["항목", "금액"],
        ["a", "-3만5천원"], ["b", "△3만5천원"], ["c", "(3만5천원)"], ["d", "-₩3만5천원"], ["e", "1.234,56"],
    ], sheet="음수한글", as_text_cols=[2])
    upload_single(page, f)
    page.select_option("#numColSel", "1"); page.wait_for_timeout(150)
    calc = page.evaluate("() => ({sum: calcSum.textContent, count: calcCount.textContent, avg: calcAvg.textContent})")
    check("업로드 후 단순 계산 — 합계 -138,765.44 · 숫자 5개(누락 0)", calc["sum"] == "-138,765.44" and calc["count"] == "5개", calc)


# ================================================================
# #2 TOP 2 — renderPivot() + xlReplace() isSummaryRow 방어선 통일
# ================================================================
@scenario(2, "TOP 2 — renderPivot 요약 행 제외(총합 1배) · xlReplace 요약 행 보호 · isSummaryRow 라벨 변형(📊 총합계·📊 소계) 차단")
def sc02(page):
    f = write_xlsx("v22_pivot_summary.xlsx", [
        ["지역", "상품", "금액"],
        ["서울", "사과", 1000], ["서울", "배", 2000], ["부산", "사과", 3000],
    ], sheet="피벗")
    upload_single(page, f)
    page.click("#colTotalsBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    check("세로 합계·평균 행 추가 — 3행→5행 · 📊 합계 금액 6000 · 📊 평균 금액 2000",
          st["rows"] == 5 and st["data"][3][0] == "📊 합계" and st["data"][3][2] == 6000
          and st["data"][4][0] == "📊 평균" and st["data"][4][2] == 2000, st["data"][3:])
    page.evaluate("() => { document.getElementById('pivotFold').open = true; }")
    page.select_option("#pivotKeySel", "0"); page.wait_for_timeout(100)
    page.select_option("#pivotKey2Sel", "-1"); page.wait_for_timeout(100)
    page.select_option("#pivotValSel", "2"); page.wait_for_timeout(200)
    prow = page.evaluate("""() => Array.from(document.querySelectorAll('#pivotResult table tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))""")
    ptxt = page.inner_text("#pivotResult")
    labels = [r[0] for r in prow]
    check("renderPivot — 📊 합계·📊 평균 행이 그룹으로 섞이지 않음 (그룹 2개: 서울·부산 · 3묶음이면 버그)",
          len(prow) == 2 and "📊" not in ptxt and sorted(labels) == ["부산", "서울"], {"rows": prow, "labels": labels})
    check("피벗 합계 1배 — 서울 3000(2건) · 부산 3000(1건) · 전체 합 6000 (요약 행 포함 시 12000)",
          sum(float(r[1]) for r in prow) == 3 and abs(sum(float(r[2].replace(',', '')) for r in prow) - 6000) < 0.01,
          prow)
    # xlReplace — 요약 행 라벨 보호
    page.fill("#xlFindInput", "📊 평균"); page.fill("#xlReplaceInput", "평균값"); page.wait_for_timeout(60)
    page.click("#xlReplaceBtn"); page.wait_for_timeout(220)
    st2 = state_xl(page)
    check("xlReplace — 요약 행 라벨 '📊 평균'은 보호되어 바뀌지 않음 · 찾지 못했다는 안내 + 보호 문구 · 요약 행 그대로",
          st2["data"][4][0] == "📊 평균" and "찾지 못했습니다" in toast_text(page) and "요약 행은 보호" in toast_text(page)
          and st2["data"][3][0] == "📊 합계", {"toast": toast_text(page), "avg_row": st2["data"][4]})
    # xlReplace — 데이터는 정상 치환, 요약 행은 그대로
    page.fill("#xlFindInput", "사과"); page.fill("#xlReplaceInput", "딸기"); page.wait_for_timeout(60)
    page.click("#xlReplaceBtn"); page.wait_for_timeout(240)
    st3 = state_xl(page)
    check("xlReplace — 데이터 '사과' 2곳만 '딸기'로 치환 · 📊 합계·📊 평균 행은 그대로(요약 값 6000/2000 유지)",
          st3["data"][0][1] == "딸기" and st3["data"][2][1] == "딸기"
          and st3["data"][3][0] == "📊 합계" and st3["data"][3][2] == 6000
          and st3["data"][4][0] == "📊 평균" and st3["data"][4][2] == 2000,
          {"toast": toast_text(page), "data": st3["data"]})
    # isSummaryRow 라벨 변형 (#40)
    variant = page.evaluate("""() => { const s = window.__docHelper.isSummaryRow; const k = window.__docHelper.summaryRowKind;
      const rows = [['📊 총합계', 1], ['📊 소계', 2], ['📊합계', 3], ['📊 평균', 4], ['📊 총평균', 5], ['총합계', 6], ['📊 합계 아님?', 7]];
      return rows.map(r => [s(r), k(r)]); }""")
    check("isSummaryRow 라벨 변형 차단 — '📊 총합계'·'📊 소계'·'📊합계'·'📊 평균' → true · '총합계'(이모지 없음) → false · '📊 총평균' → true(평균)",
          variant[0][0] is True and variant[1][0] is True and variant[2][0] is True and variant[3][0] is True
          and variant[4][0] is True and variant[5][0] is False
          and variant[0][1] == "sum" and variant[1][1] == "sum" and variant[3][1] == "avg" and variant[4][1] == "avg",
          variant)
    # 총합계로 라벨을 직접 바꿔도 이중 계산·피벗 중복이 없어야 함
    page.evaluate("""() => { const H = window.__docHelper; H.xl.data[3][0] = '📊 총합계'; H.xl.data[4][0] = '📊 소계'; H.xlChanged(); }""")
    page.wait_for_timeout(200)
    page.select_option("#pivotKeySel", "0"); page.wait_for_timeout(200)
    prow2 = page.evaluate("""() => Array.from(document.querySelectorAll('#pivotResult table tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))""")
    calc = page.evaluate("() => ({sum: calcSum.textContent, count: calcCount.textContent})")
    check("라벨을 '📊 총합계'·'📊 소계'로 바꿔도 — 피벗 그룹 2개 유지 · 단순 계산 합계 6000/개수 3개 (이중 계산 0)",
          len(prow2) == 2 and calc["sum"] == "6,000" and calc["count"] == "3개", {"pivot": prow2, "calc": calc})
    _, out = download(page, "#xlDlXlsxBtn", "pivot_variant")
    wb_f = openpyxl.load_workbook(out)
    ws_f = wb_f.worksheets[0]
    fv = [[c.value for c in r] for r in ws_f.iter_rows()]
    check("'📊 총합계'·'📊 소계' 라벨 요약 행도 엑셀 수식으로 — 둘 다 합계(=SUM(C2:C4)) · '📊 소계'는 소계(SUM) 수식",
          fv[4][0] == "📊 총합계" and fv[4][2] == "=SUM(C2:C4)" and fv[5][0] == "📊 소계" and fv[5][2] == "=SUM(C2:C4)",
          {"sum": fv[4], "sub": fv[5]})


# ================================================================
# #3 TOP 3 — 가로 계산 진짜 엑셀 수식 + 캐시 + 정렬 정합성
# ================================================================
@scenario(3, "TOP 3 — 가로 계산(단가×수량·가로 합계·가로 평균·비중%·할인율) 진짜 수식(<f>)+캐시(<v>) · 정렬 후 행 인덱스 정합성")
def sc03(page):
    f = write_xlsx("v22_colformula.xlsx", [
        ["품목", "1월", "2월", "3월", "단가", "수량", "할인율"],
        ["사과", 100, 200, 300, 1000, 2, 10],
        ["배", 400, 500, 600, 2000, 3, 0],
        ["포도", 700, 800, 900, 3000, 1, 15],
    ], sheet="가로수식")  # v23: 텍스트 '10%' 할인율은 수식 정확도 가드로 평문 값만 저장 → 수식 검증은 토종 숫자 할인율로
    upload_single(page, f)
    # 1) 세로 합계·평균 행 먼저 추가 (요약 행이 있어도 가로 수식이 안 섞이는지)
    page.click("#colTotalsBtn"); page.wait_for_timeout(240)
    # 2) 가로 합계·평균 (자동 체크 = 숫자 열 1월·2월·3월 → B,C,D)
    if not page.is_checked("#rowCalcAvgChk"):
        page.check("#rowCalcAvgChk")
    if not page.is_checked("#rowCalcSumChk"):
        page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    check("가로 합계·평균 열 추가 — 머리글 [평균(H)·합계(I)] · 사과 평균 200/합계 600 · 요약 행은 빈칸",
          st["headers"][7:] == ["평균", "합계"] and st["data"][0][7] == 200 and st["data"][0][8] == 600
          and st["data"][0][7] != "" and st["data"][3][0] == "📊 합계" and st["data"][3][7] == "" and st["data"][3][8] == "",
          {"headers": st["headers"], "row0": st["data"][0], "row3": st["data"][3]})
    check("formulaCols 메타 — 평균(H)=rowavg cols [1,2,3] · 합계(I)=rowsum cols [1,2,3]",
          st["formulaCols"].get("7", {}).get("type") == "rowavg" and st["formulaCols"].get("7", {}).get("cols") == [1, 2, 3]
          and st["formulaCols"].get("8", {}).get("type") == "rowsum" and st["formulaCols"].get("8", {}).get("cols") == [1, 2, 3],
          st["formulaCols"])
    # 3) 단가×수량
    page.select_option("#colCalcModeSel", "formula"); page.wait_for_timeout(60)
    page.select_option("#colCalcASel", "4")
    page.select_option("#colCalcOpSel", "*")
    page.select_option("#colCalcBSel", "5"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(280)
    st = state_xl(page)
    check("단가×수량 — 새 열 J '단가×수량' [2000, 6000, 3000] · 요약 행 빈칸 · formulaCols[9]=binary a4 * b5",
          st["headers"][9] == "단가×수량" and [st["data"][i][9] for i in range(3)] == [2000, 6000, 3000]
          and st["data"][3][9] == "" and st["formulaCols"].get("9") == {"type": "binary", "a": 4, "op": "*", "b": 5},
          {"headers": st["headers"], "fc": st["formulaCols"]})
    # 4) 비중% — 합계(I) 기준
    page.select_option("#colCalcModeSel", "share"); page.wait_for_timeout(60)
    page.select_option("#pctShareSel", "8"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(280)
    st = state_xl(page)
    check("비중% — 새 열 K '합계 비중(%)' [13.33, 33.33, 53.33] (합 100) · formulaCols[10]=share src8",
          st["headers"][10] == "합계 비중(%)" and [st["data"][i][10] for i in range(3)] == [13.33, 33.33, 53.33]
          and st["formulaCols"].get("10") == {"type": "share", "src": 8}, {"h": st["headers"][10], "vals": [st["data"][i][10] for i in range(3)]})
    # 5) 할인율 적용 — 단가×수량(J) 열 × 할인율(G)
    page.select_option("#colCalcModeSel", "discount"); page.wait_for_timeout(60)
    page.select_option("#pctAmtSel", "9")
    page.select_option("#pctRateSel", "6"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(280)
    st = state_xl(page)
    check("할인율 적용 — 새 열 L '할인적용금액' [1800, 6000, 2550] · formulaCols[11]=discount amount9 rate6",
          st["headers"][11] == "할인적용금액" and [st["data"][i][11] for i in range(3)] == [1800, 6000, 2550]
          and st["formulaCols"].get("11") == {"type": "discount", "amount": 9, "rate": 6},
          {"h": st["headers"][11], "vals": [st["data"][i][11] for i in range(3)], "fc": st["formulaCols"].get("11")})
    # 6) 정렬 — 합계(I) 내림차순 → 포도, 배, 사과 (수식은 열 기준 메타라 정렬 뒤에도 행 번호 재생성)
    page.select_option("#sortColSel", "8"); page.wait_for_timeout(80)
    page.click("#sortDescBtn"); page.wait_for_timeout(240)
    st = state_xl(page)
    order = [r[0] for r in st["data"]]
    check("정렬(합계 내림차순) — 데이터 [포도, 배, 사과] · 요약 행 맨 아래 유지 · formulaCols 메타 그대로",
          order == ["포도", "배", "사과", "📊 합계", "📊 평균"] and st["formulaCols"].get("9", {}).get("type") == "binary",
          {"order": order, "fc": st["formulaCols"]})
    # 7) 다운로드 → openpyxl data_only=False (수식) + data_only=True (캐시)
    _, out = download(page, "#xlDlXlsxBtn", "colformula")
    wb_f = openpyxl.load_workbook(out)
    ws_f = wb_f.worksheets[0]
    fv = [[c.value for c in r] for r in ws_f.iter_rows()]
    wb_v = openpyxl.load_workbook(out, data_only=True)
    ws_v = wb_v.worksheets[0]
    vv = [[c.value for c in r] for r in ws_v.iter_rows()]
    # 데이터 0행(포도, 엑셀 2행)
    r2 = fv[1]
    check("data_only=False — 2행(포도, 정렬 후) 진짜 수식: H2=AVERAGE(B2,C2,D2) · I2=SUM(B2,C2,D2) · J2=E2*F2 · K2=IFERROR(I2/SUM($I$2:$I$4)*100,0) · L2=할인 수식",
          r2[0] == "포도" and r2[7] == "=AVERAGE(B2,C2,D2)" and r2[8] == "=SUM(B2,C2,D2)"
          and r2[9] == "=E2*F2" and r2[10] == "=IFERROR(I2/SUM($I$2:$I$4)*100,0)"
          and r2[11] == "=IFERROR(J2*(1-IF(G2<1,G2*100,G2)/100),J2)",
          {"row2": r2})
    check("정렬 후 행 인덱스 정합성 — 사과는 엑셀 4행: H4=AVERAGE(B4,C4,D4) · I4=SUM(B4,C4,D4) · J4=E4*F4 · K4=IFERROR(I4/SUM($I$2:$I$4)*100,0)",
          fv[3][0] == "사과" and fv[3][7] == "=AVERAGE(B4,C4,D4)" and fv[3][8] == "=SUM(B4,C4,D4)"
          and fv[3][9] == "=E4*F4" and fv[3][10] == "=IFERROR(I4/SUM($I$2:$I$4)*100,0)", {"row4": fv[3]})
    check("data_only=True(캐시 값) — 2행(포도) 800 · 2400 · 3000 · 53.33 · 2550 · 3행(배) 500 · 1500 · 6000 · 33.33 · 6000 · 4행(사과) 200 · 600 · 2000 · 13.33 · 1800",
          vv[1][7:12] == [800, 2400, 3000, 53.33, 2550] and vv[2][7:12] == [500, 1500, 6000, 33.33, 6000]
          and vv[3][7:12] == [200, 600, 2000, 13.33, 1800],
          {"r2": vv[1][7:12], "r3": vv[2][7:12], "r4": vv[3][7:12]})
    xml = sheet_xml(out, 1)
    check("sheet XML — <f>AVERAGE(B2,C2,D2)</f><v>800</v> · <f>E2*F2</f><v>3000</v> · <f>IFERROR(I2/$I$4*100,0)</f><v>53.33</v> 동시 기록",
          bool(re.search(r'<c r="H2"[^>]*><f>AVERAGE\(B2,C2,D2\)</f><v>800</v></c>', xml))
          and bool(re.search(r'<c r="J2"[^>]*><f>E2\*F2</f><v>3000</v></c>', xml))
          and bool(re.search(r'<c r="K2"[^>]*><f>IFERROR\(I2/SUM\(\$I\$2:\$I\$4\)\*100,0\)</f><v>53\.33</v></c>', xml)),
          xml[xml.find('r="J2"') - 20: xml.find('r="J2"') + 120])
    check("세로 요약 수식도 유지 — 📊 합계 행(5행) B5=SUM(B2:B4)·F5=SUM(F2:F4) · 📊 평균 행(6행) B6=AVERAGE(B2:B4) (데이터 범위는 요약 행 위까지 · 나중에 추가된 빈 열 H~L은 수식 없음)",
          fv[4][0] == "📊 합계" and fv[4][1] == "=SUM(B2:B4)" and fv[4][5] == "=SUM(F2:F4)"
          and fv[5][0] == "📊 평균" and fv[5][1] == "=AVERAGE(B2:B4)" and fv[4][8] is None and fv[5][8] is None,
          {"sum": fv[4], "avg": fv[5]})
    # 8) CSV / TSV는 평문 숫자만 (CSV 수식 인젝션 방어 유지)
    _, csv_out = download(page, "#xlDlCsvBtn", "colformula_csv")
    csv_text = csv_out.read_bytes().decode("utf-8-sig")
    check("CSV — 가로 계산은 평문 숫자만(800·2400·3000·53.33·2550) · '='·'IFERROR'·'AVERAGE' 없음",
          "800,2400,3000,53.33,2550" in csv_text and "IFERROR" not in csv_text and "=SUM" not in csv_text and "AVERAGE" not in csv_text,
          csv_text.splitlines()[1] if len(csv_text.splitlines()) > 1 else csv_text[:200])
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(200)
    tsv = page.evaluate("async () => await navigator.clipboard.readText()")
    check("TSV 복사 — 평문 숫자 그대로(800\\t2400\\t3000\\t53.33\\t2550) · 수식 문자열 없음",
          "800\t2400\t3000\t53.33\t2550" in tsv and "IFERROR" not in tsv and "AVERAGE" not in tsv, tsv.splitlines()[1] if len(tsv.splitlines()) > 1 else tsv[:200])
    # 9) 체크박스 OFF → 가로 수식도 숫자만
    page.uncheck("#xlKeepFormulaChk"); page.wait_for_timeout(60)
    _, out_off = download(page, "#xlDlXlsxBtn", "colformula_off")
    xml_off = sheet_xml(out_off, 1)
    wb_off = openpyxl.load_workbook(out_off)
    off_row = [c.value for c in wb_off.worksheets[0][2]]
    check("체크박스 OFF — <f> 없음 · 2행 가로 계산은 숫자만 [800, 2400, 3000, 53.33, 2550]",
          "<f>" not in xml_off and off_row[7:12] == [800, 2400, 3000, 53.33, 2550], off_row)
    page.check("#xlKeepFormulaChk"); page.wait_for_timeout(60)
    # 10) 편집으로 원본 열을 바꾸면 캐시 불일치 방지용 메타 해제
    page.evaluate("() => window.__docHelper.xlInvalidateFormulasForColumns([4])")
    st_after = state_xl(page)
    check("원본 열(단가 E=4) 수정 시 그 열을 참조하는 J(단가×수량)와 J를 참조하는 L(할인)까지 연쇄 해제 · 무관한 H(평균)·I(합계)·K(비중)는 유지",
          "9" not in st_after["formulaCols"] and "11" not in st_after["formulaCols"] and "7" in st_after["formulaCols"]
          and "8" in st_after["formulaCols"] and "10" in st_after["formulaCols"],
          st_after["formulaCols"])


# ================================================================
# #4 TOP 4 — keepZero 충돌 차단 · XML 재경고 · 1904 보정 · 가짜 .xls
# ================================================================
@scenario(4, "TOP 4 — keepZero =\"=SUM...\" 차단(#36) · 대용량 XML 스킵 다운로드 재경고(#37) · Mac 1904 원클릭 보정(#38) · 가짜 .xls HTML 표 안내")
def sc04(page):
    # --- #36 keepZero 이중 래핑 차단 ---
    cv = page.evaluate("""() => { const c = window.__docHelper.toCsvText;
      return { off: c([['=SUM(A1:A5)'], ['00123'], ['010-1234-5678']]),
               on: c([['=SUM(A1:A5)'], ['00123'], ['010-1234-5678'], ['+1+1'], ['@cmd']], { keepLeadingZero: true }),
               onText: c([['=SUM(A1:A5)'], ['+82-10'], ['00123'], ['ABC-1'], ['-00123']], { keepLeadingZero: true, textCols: [0] }) }; }""")
    rows_on = list(csv.reader(io.StringIO(cv["on"])))
    rows_ontext = list(csv.reader(io.StringIO(cv["onText"])))
    check("keepZero ON — '=SUM(A1:A5)'·'+1+1'·'@cmd'는 =\"…\"로 감싸지 않고 ' 작은따옴표로 무력화 ('=SUM → \"'=SUM(A1:A5)\")",
          rows_on[0][0] == "'=SUM(A1:A5)" and rows_on[3][0] == "'+1+1" and rows_on[4][0] == "'@cmd"
          and '="=SUM' not in cv["on"], rows_on)
    check("keepZero ON — '00123'·'010-1234-5678'은 기존대로 =\"00123\"·=\"010-1234-5678\" 래핑 유지",
          rows_on[1][0] == '="00123"' and rows_on[2][0] == '="010-1234-5678"', rows_on[1:3])
    check("keepZero ON + 텍스트 보호 열 — '=SUM(A1:A5)'·'+82-10'은 '작은따옴표'(이중 래핑 0) · 'ABC-1'은 =\"ABC-1\" 유지",
          rows_ontext[0][0] == "'=SUM(A1:A5)" and rows_ontext[1][0] == "'+82-10"
          and rows_ontext[3][0] == '="ABC-1"' and rows_ontext[2][0] == '="00123"', rows_ontext)
    # --- #37 _xmlSkippedLarge 다운로드 재경고 ---
    f = write_xlsx("v22_largewarn.xlsx", [["송장번호", "금액"], ["12345678901234567", 1000], ["22222222222222222", 2000]], sheet="대용량")
    upload_single(page, f)
    t_clean = toast_text(page)
    _, out_clean = download(page, "#xlDlXlsxBtn", "clean")
    t_clean_dl = toast_text(page)
    check("일반 파일 다운로드 — 대용량 재경고 없음 · 정상 파일 생성",
          "대용량" not in t_clean_dl and "생략" not in t_clean_dl and out_clean.exists() and out_clean.stat().st_size > 1000, t_clean_dl)
    page.evaluate("() => { window.__docHelper.xl._xmlSkippedLarge = [{ sheet: window.__docHelper.xl.sheetName, mb: 16.3 }]; }")
    _, out_big = download(page, "#xlDlXlsxBtn", "bigwarn")
    t_big = toast_text(page)
    check("_xmlSkippedLarge 상태에서 .xlsx 다운로드 — 토스트에 '⚠️ 대용량(16.3MB)' · '17자리 송장번호 원문 복원이 생략' 재경고",
          "⚠️ 대용량(16.3MB)" in t_big and "17자리 송장번호 원문 복원이 생략" in t_big and "원본과 꼭 대조" in t_big, t_big)
    _, out_big_csv = download(page, "#xlDlCsvBtn", "bigwarn_csv")
    t_big_csv = toast_text(page)
    check("_xmlSkippedLarge 상태에서 .csv 다운로드 — 토스트에도 같은 재경고",
          "17자리 송장번호 원문 복원이 생략" in t_big_csv and "⚠️ 대용량" in t_big_csv, t_big_csv)
    src = (BASE / "index.html").read_text(encoding="utf-8")
    i_warn_def = src.find("function xlLargeSkipWarning()")
    i_warn_xlsx = src.find("xlLargeSkipWarning()", src.find("function xlDownloadXlsx()"))
    i_warn_csv = src.find("xlLargeSkipWarning()", src.find("function xlDownloadCsv()"))
    check("코드 경로 — xlLargeSkipWarning()이 xlDownloadXlsx·xlDownloadCsv 토스트에 모두 연결 · _xmlSkippedLarge가 skippedLarge에서 채워짐",
          i_warn_def > 0 and i_warn_xlsx > i_warn_def and i_warn_csv > i_warn_def
          and "xl._xmlSkippedLarge = (extra && extra.skippedLarge) || [];" in src, {"def": i_warn_def, "xlsx": i_warn_xlsx, "csv": i_warn_csv})
    # --- #38 Mac(1904) 원클릭 보정 ---
    f1904 = write_xlsx("v22_1904.xlsx", [["날짜", "금액"], [date(2026, 1, 18), 1000], [date(2026, 1, 19), 2000]], sheet="맥날짜", date1904=True)
    with zipfile.ZipFile(f1904) as zin:
        wbxml = zin.read("xl/workbook.xml").decode("utf-8")
    upload_single(page, f1904)
    notice = page.inner_text("#xlDataNotice")
    btn = page.evaluate("""() => { const b = document.getElementById('xlFix1904Btn'); if (!b) return null; const r = b.getBoundingClientRect();
      return { hidden: b.hidden, text: b.textContent.trim(), w: r.width, h: r.height, noticeVis: !document.getElementById('xlDataNotice').hidden }; }""")
    st = state_xl(page)
    handled = page.evaluate("() => window.__docHelper.sheetjsHandlesDate1904()")
    check("Mac(1904) 파일 — 배너 노출 + 안에 '📅 +4년 1일 보정하기' 버튼 표시 · xl._is1904 = true",
          "date1904" in wbxml and btn and btn["noticeVis"] and not btn["hidden"] and "4년 1일 보정하기" in btn["text"] and btn["w"] > 0
          and st["is1904"] is True, {"btn": btn, "is1904": st["is1904"]})
    check("SheetJS 0.20.3은 date1904를 자동 변환 — 날짜가 이미 올바름(2026-01-18·2026-01-19) · sheetjsHandlesDate1904() = true",
          handled is True and st["data"][0][0] == "2026-01-18" and st["data"][1][0] == "2026-01-19",
          {"handled": handled, "dates": [st["data"][0][0], st["data"][1][0]]})
    # 이미 올바른 날짜에 보정 버튼을 눌러도 날짜를 망가뜨리지 않음 (안전)
    page.click("#xlFix1904Btn"); page.wait_for_timeout(200)
    st_safe = state_xl(page)
    check("보정 버튼 클릭(이미 자동 변환된 브라우저) — 날짜 그대로 2026-01-18/19 · '이미 올바르게 변환' 안내 · 데이터 변경 0",
          st_safe["data"][0][0] == "2026-01-18" and st_safe["data"][1][0] == "2026-01-19"
          and "이미 올바르게 변환" in toast_text(page) and st_safe["hist"] == 0,
          {"toast": toast_text(page), "data": st_safe["data"], "hist": st_safe["hist"]})
    # 구버전 대체 엔진(0.18.5) 상황 재현: 4년 1일 밀린 날짜 → 버튼으로 +1462일 보정 → Undo로 원복
    unit = page.evaluate("""() => { const H = window.__docHelper; const f = H.shiftIsoDateByDays;
      return { a: f('2022-01-17', 1462), b: f('2022-01-18 09:30', 1462), bad: f('2026-02-31', 1462), slash: f('2022/1/17', 1462), plain: f('2022-01-17', -1462) }; }""")
    check("shiftIsoDateByDays 단위 — '2022-01-17'+1462='2026-01-18' · 시간 유지 '2026-01-19 09:30' · '2022/1/17'→'2026/01/18' · 가짜 날짜 '2026-02-31'→null · -1462='2018-01-16'",
          unit["a"] == "2026-01-18" and unit["b"] == "2026-01-19 09:30" and unit["bad"] is None
          and unit["slash"] == "2026/01/18" and unit["plain"] == "2018-01-16", unit)
    page.evaluate("""() => { const H = window.__docHelper;
      H.xl.data[0][0] = '2022-01-17'; H.xl.data[1][0] = '2022-01-18'; H.xlChanged(); }""")
    page.evaluate("() => { window.__origXlsxVer = XLSX.version; XLSX.version = '0.18.5'; }")
    legacy = page.evaluate("() => window.__docHelper.sheetjsHandlesDate1904()")
    page.click("#xlFix1904Btn"); page.wait_for_timeout(260)
    st_fix = state_xl(page)
    notice_fix = page.evaluate("() => ({ vis: !document.getElementById('xlDataNotice').hidden, btnHidden: document.getElementById('xlFix1904Btn').hidden, text: document.getElementById('xlDataNotice').innerText })")
    check("구버전 엔진(0.18.5) 상황 — sheetjsHandlesDate1904=false · 보정 버튼 → 2022-01-17→2026-01-18 · 2022-01-18→2026-01-19 (+1462일)",
          legacy is False and st_fix["data"][0][0] == "2026-01-18" and st_fix["data"][1][0] == "2026-01-19",
          {"legacy": legacy, "dates": [st_fix["data"][0][0], st_fix["data"][1][0]], "toast": toast_text(page)})
    check("보정 후 — 노란 표시(edited) · 단계 로그 'Mac(1904) 날짜 보정' · 배너의 1904 안내·버튼 사라짐 · 히스토리 1개",
          len(st_fix["steps"]) >= 1 and "Mac(1904) 날짜 보정" in st_fix["steps"][-1] and "1462일" in st_fix["steps"][-1]
          and notice_fix["btnHidden"] is True and "1904" not in notice_fix["text"] and st_fix["hist"] == 1,
          {"steps": st_fix["steps"], "notice": notice_fix, "hist": st_fix["hist"]})
    edited = page.evaluate("() => Array.from(window.__docHelper.xl.edited)")
    check("보정한 날짜 칸이 노란색(edited '0:0'·'1:0')으로 표시", "0:0" in edited and "1:0" in edited, edited)
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(240)
    st_undo = state_xl(page)
    notice_undo = page.evaluate("() => ({ vis: !document.getElementById('xlDataNotice').hidden, btnHidden: document.getElementById('xlFix1904Btn').hidden, text: document.getElementById('xlDataNotice').innerText })")
    check("Ctrl+Z·실행 취소 버튼 연동 — 날짜가 보정 전(2022-01-17/18)으로 원복 · xl._is1904=true · 1904 배너·버튼 다시 보임",
          st_undo["data"][0][0] == "2022-01-17" and st_undo["data"][1][0] == "2022-01-18" and st_undo["is1904"] is True
          and notice_undo["vis"] and not notice_undo["btnHidden"] and "1904" in notice_undo["text"],
          {"data": [st_undo["data"][0][0], st_undo["data"][1][0]], "is1904": st_undo["is1904"], "notice": notice_undo})
    # 키보드 Ctrl+Z 경로도 확인
    page.evaluate("() => { const H = window.__docHelper; H.xl.data[0][0] = '2022-01-17'; H.xl.data[1][0] = '2022-01-18'; H.xlChanged(); }")
    page.click("#xlFix1904Btn"); page.wait_for_timeout(240)
    st_fix2 = state_xl(page)
    page.keyboard.press("Control+z"); page.wait_for_timeout(240)
    st_kundo = state_xl(page)
    check("키보드 Ctrl+Z 실행 취소 — 보정(2026-01-18) 후 Ctrl+Z → 2022-01-17 원복",
          st_fix2["data"][0][0] == "2026-01-18" and st_kundo["data"][0][0] == "2022-01-17",
          {"fixed": st_fix2["data"][0][0], "undo": st_kundo["data"][0][0]})
    page.evaluate("() => { XLSX.version = window.__origXlsxVer; }")
    # --- #38 가짜 .xls (HTML 표) 안내 ---
    fake = TMP / "v22_fake_web.xls"
    fake.write_text("<html><head><meta charset='utf-8'></head><body><table><tr><th>이름</th><th>금액</th></tr><tr><td>가</td><td>1000</td></tr></table></body></html>", encoding="utf-8")
    lb = page.evaluate("""async () => { const H = window.__docHelper; const enc = new TextEncoder();
      const html = enc.encode('<html><body><table></table></body></html>');
      const pk = new Uint8Array([0x50, 0x4B, 0x03, 0x04, 0, 0, 0, 0]);
      return { html: H.looksLikeHtmlTable(html.buffer), zip: H.looksLikeHtmlTable(pk.buffer), notice: H.HTML_XLS_NOTICE }; }""")
    check("looksLikeHtmlTable — '<html><table>' → true · ZIP(PK) → false · 안내 문구에 '.xls인 HTML 표'·'.xlsx로 다시 저장' 포함",
          lb["html"] is True and lb["zip"] is False and "HTML 표" in lb["notice"] and ".xlsx로 다시 저장" in lb["notice"], lb)
    reset_general(page)
    page.set_input_files("#xlFileInput", str(fake))
    page.wait_for_timeout(700)
    after_fake = page.evaluate("""() => ({ toast: document.getElementById('toast').textContent.trim(),
      notice: document.getElementById('xlDataNotice').hidden ? '' : document.getElementById('xlDataNotice').innerText,
      rows: window.__docHelper.xl.data.length })""")
    combo = after_fake["toast"] + " " + after_fake["notice"]
    check("가짜 .xls(HTML 표) 업로드 — 'HTML 표' 친절 안내(토스트 또는 배너) · 앱 오류 없음",
          "HTML 표" in combo and ("확장자만 .xls" in combo), after_fake)


# ================================================================
# #5 TOP 5 — 정리 결과 → 바로 공유 (요약 복사·개인정보 0·GA4)
# ================================================================
@scenario(5, "TOP 5 — ‘정리 결과 바로 공유’ 📋 결과 요약 복사 버튼 · 파일 내용·개인정보 0 · GA4 result_share_copy")
def sc05(page):
    f = write_xlsx("v22_share_김철수_비밀.xlsx", [
        ["품명", "단가", "수량", "금액"],
        ["사과", 1000, 2, 2000],
        ["사과", 1000, 2, 2000],
        ["배", 2000, 3, 6000],
    ], sheet="공유")
    upload_single(page, f)
    ui = page.evaluate("""() => { const box = document.getElementById('xlResultShareBox'); const b = document.getElementById('xlShareSummaryBtn');
      return { box: !!box, btn: !!b, text: b ? b.textContent.trim() : '', inSaveCard: !!(b && b.closest('.card') && b.closest('.card').textContent.includes('저장하기')) }; }""")
    check("저장하기 카드 안에 버튼 존재 — '📋 결과 요약 복사 (공유용)'",
          ui["box"] and ui["btn"] and ui["text"] == "📋 결과 요약 복사 (공유용)" and ui["inSaveCard"], ui)
    # 정리: 중복 삭제 + 단가×수량(수식 메타)
    page.click("#dupFindBtn"); page.wait_for_timeout(220)
    page.click("#dupDelBtn"); page.wait_for_timeout(240)
    page.select_option("#colCalcModeSel", "formula"); page.wait_for_timeout(60)
    page.select_option("#colCalcASel", "1"); page.select_option("#colCalcOpSel", "*"); page.select_option("#colCalcBSel", "2"); page.wait_for_timeout(80)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(260)
    st = state_xl(page)
    check("정리 상태 — 중복 1건 삭제(3→2행) · '단가×수량' 2칸 계산 · formulaCols 1개",
          st["rows"] == 2 and st["dupRemoved"] == 1 and st["data"][0][4] == 2000 and st["data"][1][4] == 6000
          and len(st["formulaCols"]) == 1, {"rows": st["rows"], "dup": st["dupRemoved"], "fc": st["formulaCols"]})
    txt = page.evaluate("() => window.__docHelper.xlShareSummaryText()")
    check("요약 문구 형식 — '엑셀싹으로 2행 → 중복 1건 정리 · 칸 2개 정리 · 수식 보존 완료 (무료·서버 전송 0) · https://kimmyeongjun175.github.io/excelssak/'",
          txt == "엑셀싹으로 2행 → 중복 1건 정리 · 칸 2개 정리 · 수식 보존 완료 (무료·서버 전송 0) · https://kimmyeongjun175.github.io/excelssak/",
          txt)
    leaks = ["품명", "단가", "수량", "금액", "사과", "배", "1000", "2000", "6000", "김철수", "비밀", "v22_share", "공유"]
    hit = [w for w in leaks if w in txt]
    check("개인정보·셀 값 0 — 파일명(김철수·비밀)·머리글(품명·단가·수량·금액)·셀 값(사과·배·숫자) 모두 문구에 없음",
          not hit, hit)
    # GA4 mock
    page.evaluate("() => { window.__ga = []; window.gtag = function(){ window.__ga.push(Array.prototype.slice.call(arguments)); }; }")
    page.click("#xlShareSummaryBtn"); page.wait_for_timeout(240)
    copied = page.evaluate("async () => await navigator.clipboard.readText()")
    note = page.evaluate("() => document.getElementById('xlShareSummaryNote').textContent.trim()")
    ga = page.evaluate("() => window.__ga")
    ev = [e for e in ga if len(e) > 1 and e[0] == "event" and e[1] == "result_share_copy"]
    check("버튼 클릭 — 클립보드에 요약 문구 복사 · 아래 안내에 문구 표시 · '결과 요약을 복사했어요' 토스트",
          copied == txt and note == txt and "결과 요약을 복사했어요" in toast_text(page) and "개인정보 없음" in toast_text(page),
          {"copied": copied, "toast": toast_text(page)})
    check("GA4 이벤트 result_share_copy — 정확히 1회 · {tab:'general'} · 파일명·셀 값 없음",
          len(ev) == 1 and ev[0][2] == {"tab": "general"} and not any(w in json.dumps(ev, ensure_ascii=False) for w in leaks), ev)
    page.evaluate("() => { window.gtag = undefined; }")
    page.click("#xlShareSummaryBtn"); page.wait_for_timeout(180)
    check("gtag 없어도 복사 정상 · 콘솔 오류 0", "결과 요약을 복사했어요" in toast_text(page), toast_text(page))
    # 파일 없을 때
    reset_general(page)
    empty = page.evaluate("async () => { const ok = await window.__docHelper.xlCopyShareSummary(); return { ok, toast: document.getElementById('toast').textContent.trim() }; }")
    check("파일 없이 복사 시도 — 실패 안내 '먼저 파일을 불러와 주세요.' · false 반환",
          empty["ok"] is False and "먼저 파일을 불러와 주세요" in empty["toast"], empty)


# ================================================================
# #6 유지 점검 — LICENSE·GA4·SEO·?tab=·푸터 + README/CHANGELOG/qa.yml
# ================================================================
@scenario(6, "유지 점검 — LICENSE All Rights Reserved · GA4 G-91T2HVEFFX · SEO/FAQ/JSON-LD · ?tab= · 데모 GIF · 푸터 + README v22·13 suites · CHANGELOG v22 · qa.yml 13 suites")
def sc06(page):
    src = (BASE / "index.html").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    check("LICENSE = All Rights Reserved 유지 (LICENSE 파일 · 소문자 표기 포함) · MIT 문구 없음", "all rights reserved" in lic.lower() and "MIT" not in lic.replace("LIMITED", ""), lic[:160])
    check("GA4 G-91T2HVEFFX · SEO 메타·FAQ·JSON-LD·?tab=·푸터 이메일·GitHub Issues 유지",
          "G-91T2HVEFFX" in src and "application/ld+json" in src and "FAQPage" in src and "og:title" in src
          and "mydb75@gmail.com" in src and "github.com/kimmyeongjun175/excelssak/issues" in src
          and "TAB_ALIASES" in src and "?tab=" in src, "")
    check("v22 기능 코드 실재 — xlApplyColFormulas · formulaCols · xlFix1904Btn · xlShareSummaryBtn · xlLargeSkipWarning · looksLikeHtmlTable · result_share_copy",
          all(t in src for t in ["xlApplyColFormulas", "formulaCols", "xlFix1904Btn", "xlShareSummaryBtn", "xlLargeSkipWarning", "looksLikeHtmlTable", "result_share_copy"]), "")
    check("README — 배지 version-v22/v23/v24/v25 · QA-13/14/15/16%20suites · v22 변경점·검증 섹션 · 기존 핵심 문구 유지",
          ("version-v22" in readme or "version-v23" in readme or "version-v24" in readme or "version-v25" in readme) and ("QA-13%20suites" in readme or "QA-14%20suites" in readme or "QA-15%20suites" in readme or "QA-16%20suites" in readme) and "v22" in readme
          and all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo", "assets/demo-excelssak.gif"]), "")
    check("CHANGELOG — '## v22' 최신 항목 + v21·v1 이력 유지 + All Rights Reserved 문구",
          "## v22" in changelog and "## v21" in changelog and "## v1 " in changelog and "All Rights Reserved" in changelog, "")
    steps = re.findall(r"run:\s*python\s+(test_\w+\.py)", yml)
    check("qa.yml — test_v22_boss_pack.py 스텝 추가 · 총 13개 이상 스위트 실행(v23 14 · v24 15 · v25 16)",
          "python test_v22_boss_pack.py" in yml and len(steps) in (13, 14, 15, 16) and "test_v21_formula_pack.py" in steps,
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
            page.on("dialog", lambda d: (DIALOGS.append(d.message), d.dismiss()))
            page.goto(URL, wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.evaluate("() => localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            # CI에서는 CDN(SheetJS) 로딩이 느릴 수 있어, 첫 업로드 전에 라이브러리가 준비될 때까지 기다립니다
            page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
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
        L.append("# 🧾 엑셀싹 v22 — 음수 한글·피벗 차단·가로 수식·1904 보정·공유 카드 실측 리포트 (qa-v22-boss-pack)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({ (BASE / 'index.html').stat().st_size:,} bytes, v22)")
        L.append("- 실행 방법: `python3 test_v22_boss_pack.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl(data_only=False/True)로 .xlsx 재검증.")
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
        L.append("- 진짜 수식은 `#xlKeepFormulaChk`가 ON일 때만 기록됩니다(기본 ON). CSV·TSV는 기존대로 평문 숫자만 출력합니다(CSV 수식 인젝션 방어 유지).")
        L.append("- 비중(%) 수식의 분모는 `SUM(원본열 2행:마지막 데이터 행)`입니다. 원본 열에 `3만5천원` 같은 한글 단위 문자열이 있으면 Excel SUM은 글자를 무시하지만 엑셀싹은 숫자로 읽으므로, 그런 파일은 값이 다를 수 있습니다.")
        L.append("- `IFERROR(…,\"\")` 나눗셈 수식은 0으로 나누면 빈칸이 되고, 캐시 값은 기존 계산 결과를 그대로 기록했습니다. Excel에서 열면 `fullCalcOnLoad`로 전체 재계산됩니다.")
        L.append("- Mac(1904) 날짜: SheetJS 0.20.3은 date1904를 자동 변환하므로 보정 버튼은 날짜를 건드리지 않고 안내만 합니다. 구버전 대체 CDN(0.18.5)에서 4년 1일 밀린 경우에만 +1462일 보정이 실제 적용됩니다(실행 취소 연동).")
        L.append("- 15MB 초과 XML 스킵 재경고는 `_xmlSkippedLarge` 상태를 실제 파일 대신 주입해 검증했습니다(15MB 실제 파일 생성은 테스트 시간 절약을 위해 생략).")
        L.append("")
        (BASE / "qa-v22-boss-pack-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v22-boss-pack-report.md")

    print("\n===== v22 boss pack 결과 =====")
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
