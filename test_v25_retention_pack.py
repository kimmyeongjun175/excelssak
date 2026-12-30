#!/usr/bin/env python3
"""엑셀싹 v25 — 리텐션 TOP 3 + 실전 지저분한 파일 5종 원본 합계 1원 대조 (test_v25_retention_pack)

Playwright + Chromium으로 실제 화면을 조작·업로드·다운로드하고 openpyxl/csv로 재검증한다.
  1) TOP 1 — 지난달 작업 그대로 하기: 저장 레시피에 ‘📚 파일 합치기 포함(merge)’ 확장 · 여러 파일 올리면 병합+중복제거+형식통일+세로 합계까지 ▶ 버튼 한 번 · 처리 요약 토스트 · 실행 취소 1번 · 레시피 JSON 백업/불러오기
  2) TOP 2 — 저장 전 바뀐 내용 전후 확인(diff 영수증): ‘행 N건 삭제 · 합계 1,200,000원 → 1,150,000원 · 수정 셀 N칸’ 카드 + 확인창 모달 · ‘다음부턴 바로 저장’ 체크 · 기본은 바로 저장(기존 다운로드 QA 회귀 0)
  3) TOP 3 — 40~60대 사장님 첫 화면 큰 버튼 3개(📁 파일 합치기 · 🧹 중복 지우기 · 📊 합계·평균 내기) · 해당 칸 이동/안내 · 모바일 390px overflow 0
  4) 실전 지저분한 파일 5종 원본 합계 1원 대조 — 스마트스토어 정산표 · 쿠팡 CSV(UTF-8/EUC-KR) · 매장 월별 매출표 2개 병합 · 학원 수강생 명단 · 법인 카드 내역서
  5) 유지 점검 — LICENSE All Rights Reserved · GA4·SEO·?tab=·푸터 + README v25·16 suites · CHANGELOG v25 · qa.yml 16 suites

결과: work/doc-helper-web/qa-v25-retention-pack-report.md
"""
import csv
import datetime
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
PORT = 8848
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v25_retention_"))

SCENARIOS = {}
CUR = {"no": None, "checks": []}
CONSOLE_ERRORS, PAGE_ERRORS, DIALOGS = [], [], []
DL_EVENTS = []
FIXTURE_RESULTS = []  # 5종 원본 합계 1원 대조 결과표

COVERAGE = [
    ("F1", "스마트스토어 주문 정산표 — 앞자리 0 송장 · 취소/반품 음수 · 빈 행 · 병합/요약 행 → 원본 합계 88,000원 1원 일치", [1]),
    ("F2", "쿠팡 판매/정산 내역 — UTF-8·EUC-KR CSV 혼재 · ₩/￦ · 회계 음수 · 수수료 차감 → 정산금액 119,700원 1원 일치", [2]),
    ("F3", "동네 매장 월별 매출표 2개 병합 — 각 파일 합계 행 포함 → 이중 합산 0건 · 2,170,000원 1원 일치", [3]),
    ("F4", "학원 수강생·수강료 명단 — 전화번호 하이픈 혼재 · 3천만원/5백만원·15만원 · 중복 학생 → 원본 35,600,000원 1원 일치", [4]),
    ("F5", "법인/사업자 카드 내역서 — 승인취소 (5,800) 음수 · 3,000건/5장 · (1) 목록 번호 · 깨진 공백 → 159,500원 1원 일치", [5]),
    ("V25-1", "병합 포함 원클릭 레시피 — 여러 파일 병합 + 중복제거 + 형식통일 + 세로 합계를 ▶ 한 번 · 요약 토스트 · 실행 취소 1번", [6]),
    ("V25-1b", "레시피 JSON 백업/불러오기 — 내보내기 → 저장소 비운 뒤 불러오기 복원 · 깨진/가짜 JSON 차단 · 옛 배열 형식 호환", [7]),
    ("V25-2", "저장 전 바뀐 내용 전후 확인 — diff 영수증 카드 · 확인창 모달 · ‘바로 저장’ · ‘다음부턴 바로 저장’ 체크 · 기본 바로 저장 유지", [8]),
    ("V25-3", "첫 화면 큰 버튼 3개 — 파일 합치기(다중 선택창) · 중복 지우기/합계 내기(해당 칸 이동) · 모바일 390px overflow 0", [9]),
    ("유지", "LICENSE All Rights Reserved · GA4·SEO·?tab=·푸터 + README v25·16 suites · CHANGELOG v25 · qa.yml 16 suites", [10]),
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


def write_xlsx(name, rows, sheet="Sheet1", text_cols=None, merges=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for ri, r in enumerate(rows):
        for ci, v in enumerate(r):
            c = ws.cell(row=ri + 1, column=ci + 1, value=v)
            if text_cols and (ci in text_cols) and isinstance(v, str):
                c.data_type = 's'
                c.number_format = '@'
    for rng in (merges or []):
        ws.merge_cells(rng)
    p = TMP / name
    wb.save(p)
    return p


def write_csv_utf8(name, rows):
    p = TMP / name
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f, quoting=csv.QUOTE_ALL).writerows(rows)
    return p


def write_csv_euckr(name, rows):
    p = TMP / name
    with open(p, "w", encoding="euc-kr", newline="") as f:
        csv.writer(f, quoting=csv.QUOTE_ALL).writerows(rows)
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
        merged: !!x.merged, srcFiles: JSON.parse(JSON.stringify(x.srcFiles || [])),
        mergedSummarySkipped: x.mergedSummarySkipped || 0,
        edited: x.edited ? x.edited.size : 0,
        textDateCells: Array.from(x._textDateCells || []) };
    }""")


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def toast_is_error(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return !!(t && t.classList.contains('toast-error')); }")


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
    page.wait_for_timeout(320)


def upload_multi(page, paths):
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(p) for p in paths])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=15000)
    page.wait_for_timeout(320)


def download(page, sel, tag, timeout=30000):
    with page.expect_download(timeout=timeout) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


def col_index(page, header):
    return page.evaluate("(h) => window.__docHelper.xl.headers.findIndex(x => String(x == null ? '' : x).trim() === h)", header)


def app_sum(page, col):
    return page.evaluate("""(c) => {
      const H = window.__docHelper; let sum = 0, n = 0, filled = 0;
      for (const row of H.xl.data) {
        if (H.isSummaryLikeRow(row)) continue;
        const v = row[c];
        if (v == null || String(v).trim() === '') continue;
        filled++;
        const num = H.parseIntLike(v);
        if (num !== null) { sum += num; n++; }
      }
      return { sum: Math.round(sum * 1e6) / 1e6, n: n, filled: filled };
    }""", col)


def diff_headline(page):
    return page.inner_text("#xlDiffHeadline")


def diff_list(page):
    return page.inner_text("#xlDiffList")


def openpyxl_rows(path, data_only=True):
    wb = openpyxl.load_workbook(path, data_only=data_only)
    ws = wb.worksheets[0]
    return [[c.value for c in r] for r in ws.iter_rows()]


SUMMARY_LABEL_PY = {"합계", "총계", "소계", "누계", "평균", "total", "subtotal", "grandtotal", "sum"}
UNIT_PY = {"억": 10 ** 8, "천만": 10 ** 7, "백만": 10 ** 6, "만": 10 ** 4}


def py_is_summary_row(row):
    for v in row:
        if isinstance(v, str):
            t = v.replace(" ", "").strip().lower()
            if not t:
                continue
            if t.startswith("📊"):
                return True
            if t in SUMMARY_LABEL_PY:
                return True
            if t.endswith("합계") and len(t) <= 12 and not t[0].isdigit():
                return True
    return False


def py_parse_money(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip()
    if not s:
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        inner = s[1:-1].strip()
        if re.fullmatch(r"\d", inner):
            return None  # (1) 목록 번호
        neg = True
        s = inner
    if s[:1] in "△▲":
        neg = True
        s = s[1:]
    s = s.replace("₩", "").replace("￦", "").replace("$", "").replace(",", "").replace(" ", "")
    if s.endswith("원"):
        s = s[:-1]
    if s.startswith("-"):
        neg = True
        s = s[1:]
    n = None
    if re.fullmatch(r"\d+(?:\.\d+)?", s):
        n = float(s)
    else:
        for unit in ("천만", "백만", "만", "억"):
            if s.endswith(unit):
                left = s[: -len(unit)]
                if re.fullmatch(r"\d+(?:\.\d+)?", left):
                    n = float(left) * UNIT_PY[unit]
                break
    if n is None:
        return None
    return -n if neg else n


def py_col_sum_from_rows(rows):
    """헤더 1행 + 데이터 행들(요약 행 제외)에서 열별 합계·개수를 계산 (row[0] 헤더)"""
    if not rows:
        return {}
    headers = rows[0]
    out = {}
    for ci, h in enumerate(headers):
        total = 0.0
        cnt = 0
        for r in rows[1:]:
            if py_is_summary_row(r):
                continue
            if ci < len(r):
                n = py_parse_money(r[ci])
                if n is not None:
                    total += n
                    cnt += 1
        out[str(h).strip() if h is not None else f"열{ci + 1}"] = {"sum": round(total, 6), "n": cnt}
    return out


# ================================================================
# #01 F1 — 스마트스토어 주문 정산표
# ================================================================
@scenario(1, "F1 스마트스토어 주문 정산표 — 앞자리 0 송장 · 취소/반품 음수 · 빈 행 · 병합/요약 행 → 원본 합계 88,000원 1원 일치")
def sc01(page):
    f = write_xlsx(
        "v25_f1_스마트스토어_주문정산_11월.xlsx",
        [
            ["스마트스토어 주문 정산표 (2026년 11월)", None, None, None, None, None, None],
            [None, None, None, None, None, None, None],
            ["주문번호", "주문일", "상품명", "수량", "정산금액", "상태", "송장번호"],
            ["20261101-001", "2026-11-01", "무선마우스", 2, 38000, "배송완료", "0012345678"],
            ["20261101-002", "2026-11-01", "기계식키보드", 1, 89000, "배송완료", "0012345679"],
            [None, None, None, None, None, None, None],
            ["20261102-003", "2026-11-02", "모니터받침대", 1, -24000, "취소", "0012345680"],
            ["20261102-004", "2026-11-02", "USB허브", 3, -15000, "반품", "0012345681"],
            [None, None, None, None, None, None, None],
            ["합계", None, None, 7, 88000, None, None],
        ],
        sheet="정산",
        text_cols=[0, 6],
        merges=["A1:C1", "A10:B10"],
    )
    upload_single(page, f)
    st = state_xl(page)
    ci = col_index(page, "정산금액")
    inv = col_index(page, "송장번호")
    s = app_sum(page, ci)
    FIXTURE_RESULTS.append({"id": "F1", "name": "스마트스토어 주문 정산표", "file": f.name, "col": "정산금액", "expected": 88000, "measured": s["sum"], "n": s["n"], "ok": s["sum"] == 88000})
    check("F1 원본 합계 1원 대조 — 정산금액 합계 = 88,000원 (1원 오차 0) · 숫자 4개", s["sum"] == 88000 and s["n"] == 4, s)
    check("헤더 행 자동 인식 — 3행의 주문번호·주문일… (제목·빈 행 건너뜀) · 행 수 4 + 합계 1",
          st["headers"][:5] == ["주문번호", "주문일", "상품명", "수량", "정산금액"], st["headers"])
    check("취소/반품 음수(-24000 · -15000)가 합계에 반영 (86,000 아님)",
          "-24000" not in str(s["sum"]) and s["n"] == 4 and s["sum"] == 38000 + 89000 - 24000 - 15000, s)
    texts = [str(r[inv]) for r in st["data"] if len(r) > inv and r[inv] not in (None, "")]
    check("앞자리 0 송장번호 보존 — '0012345678' 문자열 그대로 (숫자 12345678 아님)",
          "0012345678" in texts and st["types"][st["data"].index(next(r for r in st["data"] if len(r) > inv and r[inv] == "0012345678"))][inv] == "string", texts)
    sum_rows = [r for r in st["data"] if page.evaluate("(r) => !!window.__docHelper.plainSummaryKind(r)", r)]
    check("병합된 '합계' 행은 요약 행으로 감지되어 계산에서 제외 (이중 합산 0)",
          len(sum_rows) == 1 and "합계" in str(sum_rows[0][0]) and not [r for r in st["data"] if r is not sum_rows[0] and any(str(x).strip() == "합계" for x in r)], sum_rows)
    # 내보낸 엑셀도 1원 대조
    _, out = download(page, "#xlDlXlsxBtn", "f1")
    rows = openpyxl_rows(out)
    pi = [str(h).strip() if h is not None else "" for h in rows[0]].index("정산금액")
    totals = py_col_sum_from_rows(rows)
    exp = 88000
    check("내보낸 .xlsx 재계산 — 정산금액 열 합계 88,000원 (1원 일치) · 합계 행 값 유지",
          abs(totals.get("정산금액", {}).get("sum", -1) - exp) < 0.001 and any(py_is_summary_row(r) and r[pi] == 88000 for r in rows[1:]),
          {"export": totals.get("정산금액"), "sum_row": [r for r in rows if py_is_summary_row(r)]})


# ================================================================
# #02 F2 — 쿠팡 판매/정산 내역 (CSV UTF-8 + EUC-KR 혼재)
# ================================================================
@scenario(2, "F2 쿠팡 판매/정산 내역 — UTF-8·EUC-KR CSV 혼재 · ₩/￦ · 회계 음수 · 수수료 차감 → 정산금액 119,700원 1원 일치")
def sc02(page):
    hdr = ["주문번호", "상품명", "판매금액", "수수료", "정산금액"]
    f1 = write_csv_utf8("v25_f2_쿠팡_정산_utf8.csv", [
        hdr,
        ["C-1001", "무선마우스", "₩38,000", "-₩3,800", "₩34,200"],
        ["C-1002", "기계식키보드", "₩89,000", "-₩8,900", "₩80,100"],
        ["C-1003", "모니터받침대", "(₩24,000)", "₩2,400", "(₩21,600)"],
    ])
    # EUC-KR은 ₩(U+20A9)를 못 담아 전각 ￦(U+FFE6)를 씀 → 앱이 반각 ₩로 바꿔 읽음
    f2 = write_csv_euckr("v25_f2_쿠팡_정산_euckr.csv", [
        hdr,
        ["C-1004", "USB허브", "￦45,000", "-￦4,500", "￦40,500"],
        ["C-1005", "노트북거치대", "￦44,000", "-￦4,400", "￦39,600"],
        ["C-1006", "웹캠", "(￦59,000)", "￦5,900", "(￦53,100)"],
    ])
    upload_multi(page, [f1, f2])
    st = state_xl(page)
    iSale = col_index(page, "판매금액")
    iFee = col_index(page, "수수료")
    iNet = col_index(page, "정산금액")
    ss, sf, sn = app_sum(page, iSale), app_sum(page, iFee), app_sum(page, iNet)
    FIXTURE_RESULTS.append({"id": "F2", "name": "쿠팡 판매/정산 내역 (CSV 2개 병합)", "file": f1.name + " + " + f2.name, "col": "정산금액", "expected": 119700, "measured": sn["sum"], "n": sn["n"], "ok": sn["sum"] == 119700})
    check("F2 원본 합계 1원 대조 — 정산금액 합계 = 119,700원 (1원 오차 0) · 숫자 6개", sn["sum"] == 119700 and sn["n"] == 6, sn)
    check("판매금액 133,000원 · 수수료 -13,300원 → 판매 + 수수료 = 정산 119,700원 (수수료 차감 일치)",
          ss["sum"] == 133000 and sf["sum"] == -13300 and round(ss["sum"] + sf["sum"], 2) == sn["sum"], {"sale": ss, "fee": sf, "net": sn})
    check("UTF-8·EUC-KR 두 CSV 모두 읽혀 6행 병합 (한글 상품명 깨짐 0 · '원본 파일' 열)",
          st["merged"] and len(st["data"]) == 6 and st["headers"][0] == "원본 파일"
          and sorted(r[2] for r in st["data"]) == sorted(["무선마우스", "기계식키보드", "모니터받침대", "USB허브", "노트북거치대", "웹캠"]), st["data"])
    check("₩ · ￦(전각) · 회계 음수 (₩21,600) → -21600 · -₩3,800 → -3800 파싱",
          page.evaluate("""() => { const H = window.__docHelper; return [H.parseIntLike('₩38,000'), H.parseIntLike('￦45,000'), H.parseIntLike('(₩21,600)'), H.parseIntLike('-₩3,800'), H.parseIntLike('(￦53,100)')]; }""")
          == [38000, 45000, -21600, -3800, -53100], "")
    # CSV로 내보내기 왕복 — 음수 아포스트로피 0 · 다시 읽어도 합계 119,700원
    fname, out_csv = download(page, "#xlDlCsvBtn", "f2")
    txt = out_csv.read_text(encoding="utf-8-sig")
    check("CSV 내보내기 — 통화 음수 '-₩3,800' 아포스트로피 없이 그대로 · 헤더+6행 유지",
          "'-₩" not in txt and "-₩3,800" in txt and len([l for l in txt.splitlines() if l.strip()]) == 7, txt[:260])
    # xlsx 내보내기 재계산
    _, out = download(page, "#xlDlXlsxBtn", "f2")
    rows = openpyxl_rows(out)
    totals = py_col_sum_from_rows(rows)
    check("내보낸 .xlsx 재계산 — 정산금액 119,700원 · 판매금액 133,000원 · 수수료 -13,300원 (1원 일치)",
          abs(totals.get("정산금액", {}).get("sum", -1) - 119700) < 0.001
          and abs(totals.get("판매금액", {}).get("sum", -1) - 133000) < 0.001
          and abs(totals.get("수수료", {}).get("sum", -1) + 13300) < 0.001, totals)


# ================================================================
# #03 F3 — 동네 매장 월별 매출표 2개 병합 (합계 행 이중 합산 0)
# ================================================================
@scenario(3, "F3 매장 월별 매출표 2개 병합 — 각 파일 합계 행 포함 → 이중 합산 0건 · 2,170,000원 1원 일치")
def sc03(page):
    hdr = ["일자", "품목", "수량", "매출"]
    f1 = write_xlsx("v25_f3_매장매출_10월.xlsx", [
        hdr,
        ["2026-10-01", "커피", 12, 320000],
        ["2026-10-02", "커피", 15, 410000],
        ["2026-10-03", "베이커리", 9, 280000],
        ["합계", None, 36, 1010000],
    ], sheet="10월")
    f2 = write_xlsx("v25_f3_매장매출_11월.xlsx", [
        hdr,
        ["2026-11-01", "커피", 13, 350000],
        ["2026-11-02", "커피", 14, 390000],
        ["2026-11-03", "베이커리", 11, 420000],
        ["합계", None, 38, 1160000],
    ], sheet="11월")
    upload_multi(page, [f1, f2])
    st = state_xl(page)
    iAmt = col_index(page, "매출")
    iQty = col_index(page, "수량")
    sa, sq = app_sum(page, iAmt), app_sum(page, iQty)
    FIXTURE_RESULTS.append({"id": "F3", "name": "매장 월별 매출표 2개 병합", "file": f1.name + " + " + f2.name, "col": "매출", "expected": 2170000, "measured": sa["sum"], "n": sa["n"], "ok": sa["sum"] == 2170000})
    check("F3 원본 합계 1원 대조 — 매출 합계 = 2,170,000원 (1원 오차 0) · 숫자 6개", sa["sum"] == 2170000 and sa["n"] == 6, sa)
    check("각 파일 '합계' 행 2개 제외 (mergedSummarySkipped=2) · 총 6행 · 데이터에 '합계' 라벨 없음",
          st["mergedSummarySkipped"] == 2 and len(st["data"]) == 6 and not any("합계" in str(x) for r in st["data"] for x in r), {"skip": st["mergedSummarySkipped"], "rows": st["data"]})
    check("이중 합산 0건 — 4,340,000원(요약 행까지 더한 오답) 아님 · 수량 합계 74개",
          sa["sum"] != 4340000 and sq["sum"] == 74 and sq["n"] == 6, {"qty": sq})
    check("병합 안내 배너 — '요약 행 2개는 … 제외' 표시", "요약 행 2개" in notice_text(page) and "제외" in notice_text(page), notice_text(page))
    check("병합 토스트 — '2개 파일 병합 완료 (총 6행) · 합계 등 요약 행 2개 제외'", toast_text(page) == "2개 파일 병합 완료 (총 6행) · 합계 등 요약 행 2개 제외", toast_text(page))
    # 📊 모든 숫자 열 합계·평균 행 추가 → 매출 합계 2,170,000원 (요약 행 제외)
    page.click("#colTotalsBtn"); page.wait_for_timeout(300)
    st2 = state_xl(page)
    last_sum = st2["data"][-2]
    check("세로 합계 행 추가 — 📊 합계 매출 2,170,000원 · 수량 74 (이중 합산 0) · 📊 평균 매출 361,666.67",
          str(last_sum[0]).startswith("📊 합계") and last_sum[iAmt] == 2170000 and last_sum[iQty] == 74
          and st2["data"][-1][iAmt] == 361666.67, st2["data"][-2:])


# ================================================================
# #04 F4 — 학원 수강생·수강료 명단
# ================================================================
@scenario(4, "F4 학원 수강생·수강료 명단 — 전화번호 하이픈 혼재 · 3천만원/5백만원·15만원 · 중복 학생 → 원본 35,600,000원 1원 일치")
def sc04(page):
    f = write_xlsx("v25_f4_학원_수강생_수강료.xlsx", [
        ["이름", "연락처", "강좌", "수강료", "등록일"],
        ["김지훈", "010-1234-5678", "수학", "15만원", "2026-11-01"],
        ["이서연", "01012345678", "영어", "15만원", "2026-11-02"],
        ["박민수", "010 2345 6789", "수학", "3천만원", "2026-11-03"],
        ["최유진", "+82 10-3456-7890", "과학", "5백만원", "2026-11-04"],
        ["김지훈", "010-1234-5678", "수학", "15만원", "2026-11-01"],
        ["정하윤", "010.5678.1234", "영어", "15만원", "2026-11-05"],
    ], sheet="수강생")
    upload_single(page, f)
    st = state_xl(page)
    iFee = col_index(page, "수강료")
    iTel = col_index(page, "연락처")
    s0 = app_sum(page, iFee)
    FIXTURE_RESULTS.append({"id": "F4", "name": "학원 수강생·수강료 명단", "file": f.name, "col": "수강료", "expected": 35600000, "measured": s0["sum"], "n": s0["n"], "ok": s0["sum"] == 35600000})
    check("F4 원본 합계 1원 대조 — 수강료 원본 합계 = 35,600,000원 (1원 오차 0) · 숫자 6개", s0["sum"] == 35600000 and s0["n"] == 6, s0)
    check("한글 큰 금액 파싱 — 3천만원=30,000,000 · 5백만원=5,000,000 · 15만원=150,000",
          page.evaluate("""() => window.__docHelper.xl.data.map(r => window.__docHelper.parseIntLike(r[3]))""") == [150000, 150000, 30000000, 5000000, 150000, 150000], "")
    check("원본 연락처 형식 혼재 확인 — '01012345678'·'010 2345 6789'·'+82 10-3456-7890'·'010.5678.1234'",
          sorted(str(r[iTel]) for r in st["data"] if r[0] == "이서연" or r[0] == "박민수" or r[0] == "최유진" or r[0] == "정하윤")
          == sorted(["01012345678", "010 2345 6789", "+82 10-3456-7890", "010.5678.1234"]), [r[iTel] for r in st["data"]])
    # 전화번호 통일 → 중복 학생 제거
    page.select_option("#formatColSel", str(iTel)); page.wait_for_timeout(80)
    page.click("#fmtPhoneBtn"); page.wait_for_timeout(320)
    st1 = state_xl(page)
    s1 = app_sum(page, iFee)
    check("전화번호 통일 후 수강료 합계 그대로 35,600,000원 (값 변형 0) · 전화번호 모두 010-XXXX-XXXX",
          s1["sum"] == 35600000 and all(re.match(r"^010-\d{4}-\d{4}$", str(r[iTel])) for r in st1["data"]), [r[iTel] for r in st1["data"]])
    page.click("#dupFindBtn"); page.wait_for_timeout(200)
    page.click("#dupDelBtn"); page.wait_for_timeout(320)
    st2 = state_xl(page)
    s2 = app_sum(page, iFee)
    check("중복 학생 김지훈 1건 삭제 → 5행 · 수강료 합계 35,450,000원 (원본 35,600,000 − 150,000)",
          st2["dupRemoved"] == 1 and len(st2["data"]) == 5 and s2["sum"] == 35450000, {"dup": st2["dupRemoved"], "rows": len(st2["data"]), "sum": s2})
    check("남은 학생 순서 유지 — 김지훈·이서연·박민수·최유진·정하윤", [r[0] for r in st2["data"]] == ["김지훈", "이서연", "박민수", "최유진", "정하윤"], [r[0] for r in st2["data"]])


# ================================================================
# #05 F5 — 법인/사업자 카드 내역서
# ================================================================
@scenario(5, "F5 법인/사업자 카드 내역서 — 승인취소 (5,800) 음수 · 3,000건/5장 · (1) 목록 번호 · 깨진 공백 → 159,500원 1원 일치")
def sc05(page):
    f = write_xlsx("v25_f5_법인카드_내역서_11월.xlsx", [
        ["번호", "사용일", "가맹점", "사용금액", "비고"],
        ["(1)", "2026-11-01", " \u00A0스타벅스 시흥점 ", "5,800", "3,000건"],
        ["(2)", "2026-11-01", "쿠팡\u3000\u3000(본사)", "32,000", "5장"],
        ["(3)", "2026-11-02", " 주유소\u00A0GS ", "60,000", ""],
        ["(4)", "2026-11-03", "스타벅스 시흥점", "(5,800)", "승인취소"],
        ["(5)", "2026-11-04", "문구점 ", "12,500", "3,000건"],
        ["(6)", "2026-11-05", "  통신요금  ", "55,000", "5장"],
        [None, None, None, None, None],
        ["합계", None, None, "159,500", None],
    ], sheet="카드내역")
    upload_single(page, f)
    st = state_xl(page)
    iAmt = col_index(page, "사용금액")
    s = app_sum(page, iAmt)
    FIXTURE_RESULTS.append({"id": "F5", "name": "법인/사업자 카드 내역서", "file": f.name, "col": "사용금액", "expected": 159500, "measured": s["sum"], "n": s["n"], "ok": s["sum"] == 159500})
    check("F5 원본 합계 1원 대조 — 사용금액 합계 = 159,500원 (1원 오차 0) · 숫자 6개", s["sum"] == 159500 and s["n"] == 6, s)
    check("승인취소 (5,800) → -5,800 회계 음수로 합계 반영 (다른 금액 5,800 양수 아님)",
          5800 + 32000 + 60000 - 5800 + 12500 + 55000 == s["sum"] and page.evaluate("() => window.__docHelper.parseIntLike('(5,800)')") == -5800, s)
    nums = page.evaluate("() => window.__docHelper.xl.data.filter(r => /^\\(\\d\\)$/.test(String(r[0] || '').trim())).map(r => window.__docHelper.parseIntLike(r[0]))")
    check("(1)~(6) 목록 번호는 회계 음수로 읽지 않음 — 전부 null (사용금액 합계 오염 0)",
          len(nums) == 6 and all(v is None for v in nums), nums)
    check("'3,000건' → 3000 · '5장' → 5 파싱", page.evaluate("() => [window.__docHelper.parseIntLike('3,000건'), window.__docHelper.parseIntLike('5장')]") == [3000, 5], "")
    check("깨진 공백(NBSP·전각 공백) 포함 가맹점명 로드 — 읽을 때 NBSP·전각 공백 정리 · 앞뒤 공백은 남아 있음",
          any(str(r[2]).startswith(" ") or str(r[2]).endswith(" ") for r in st["data"]) and all("\u00A0" not in str(r[2]) and "\u3000" not in str(r[2]) for r in st["data"]), [r[2] for r in st["data"]])
    # 앞뒤 공백 제거 후에도 합계 그대로 + 앞뒤 공백 정리
    page.click("#xlTrimBtn"); page.wait_for_timeout(320)
    st2 = state_xl(page)
    s2 = app_sum(page, iAmt)
    merchants = [str(r[2]) for r in st2["data"] if r[0] != "합계"]
    check("앞뒤 공백 제거 후 합계 그대로 159,500원 · NBSP/전각 공백 0 · '스타벅스 시흥점' 정리",
          s2["sum"] == 159500 and s2["n"] == 6 and all("\u00A0" not in m and "\u3000" not in m for m in merchants)
          and merchants[0] == "스타벅스 시흥점", merchants)
    # 내보낸 xlsx 재계산 (사용금액은 숫자로 저장됨)
    _, out = download(page, "#xlDlXlsxBtn", "f5")
    rows = openpyxl_rows(out)
    totals = py_col_sum_from_rows(rows)
    check("내보낸 .xlsx 재계산 — 사용금액 159,500원 (1원 일치) · 합계 행 유지",
          abs(totals.get("사용금액", {}).get("sum", -1) - 159500) < 0.001 and any(py_is_summary_row(r) for r in rows[1:]), totals.get("사용금액"))


# ================================================================
# #06 V25 TOP 1 — 병합 포함 원클릭 레시피
# ================================================================
@scenario(6, "V25-1 병합 포함 원클릭 레시피 — 여러 파일 병합 + 중복제거 + 형식통일 + 세로 합계를 ▶ 한 번 · 요약 토스트 · 실행 취소 1번")
def sc06(page):
    page.evaluate("() => localStorage.removeItem('doc-helper-recipes-v1')")
    hdr = ["주문번호", "고객명", "연락처", "금액"]
    w1 = write_xlsx("v25_r_주문_11월1주.xlsx", [
        hdr,
        ["A-01", " 김민수 ", "01012345678", 120000],
        ["A-02", "이서연", "010-2222-3333", 80000],
        ["A-01", " 김민수 ", "01012345678", 120000],
        [None, None, None, None],
    ], sheet="1주")
    w2 = write_xlsx("v25_r_주문_11월2주.xlsx", [
        hdr,
        ["A-03", "박지훈", "010 4444 5555", 60000],
        ["A-04", "최유진", "010.6666.7777", 40000],
    ], sheet="2주")
    upload_multi(page, [w1, w2])
    st0 = state_xl(page)
    check("여러 파일 올리면 불러올 때 자동 병합 — 2개 파일 · 5행 · '원본 파일' 열 · merge 체크박스 존재",
          st0["merged"] and len(st0["srcFiles"]) == 2 and st0["headers"][0] == "원본 파일" and len(st0["data"]) == 5 and page.locator("#recipeMergeChk").count() == 1, st0["headers"])
    # 레시피 단계 기록: trim → 중복 → 전화번호 통일 → 세로 합계
    page.click("#xlTrimBtn"); page.wait_for_timeout(200)
    page.click("#dupFindBtn"); page.wait_for_timeout(200)
    page.click("#dupDelBtn"); page.wait_for_timeout(260)
    page.select_option("#formatColSel", "3"); page.wait_for_timeout(80)
    page.click("#fmtPhoneBtn"); page.wait_for_timeout(260)
    page.click("#colTotalsBtn"); page.wait_for_timeout(320)
    cur = page.evaluate("() => window.__docHelper.recipeState.current")
    check("레시피 단계 4개 기록 — trim → dup → phone → colTotals(세로 합계)",
          [s["type"] for s in cur] == ["trim", "dup", "phone", "colTotals"], cur)
    page.fill("#recipeNameInput", "월 주문 정리")
    page.click("#recipeSaveBtn"); page.wait_for_timeout(280)
    store = json.loads(page.evaluate("() => localStorage.getItem('doc-helper-recipes-v1')") or "[]")
    check("저장 — localStorage에 merge:true · steps 4개 · 이름 '월 주문 정리'",
          len(store) == 1 and store[0]["name"] == "월 주문 정리" and store[0]["merge"] is True and [s["type"] for s in store[0]["steps"]] == ["trim", "dup", "phone", "colTotals"], store)
    check("저장 후 — '📚 파일 합치기 포함' 체크 · 안내줄에 병합 포함 표시",
          page.is_checked("#recipeMergeChk") and "📚 파일 합치기 포함" in page.inner_text("#recipeStepsNote") and "저장된 ‘월 주문 정리’ (4단계)" in page.inner_text("#recipeStepsNote"), page.inner_text("#recipeStepsNote"))
    # 지난달 결과 확인 (이번 달 파일에 그대로)
    st1 = state_xl(page)
    iAmt = col_index(page, "금액")
    s1 = app_sum(page, iAmt)
    check("레시피 4단계 실행 결과 — 중복 1건 삭제(4명) · 전화번호 통일 · 📊 합계 300,000원 · 📊 평균 75,000원",
          st1["dupRemoved"] == 1 and len([r for r in st1["data"] if not str(r[0]).startswith("📊")]) == 4 and s1["sum"] == 300000
          and str(st1["data"][-2][0]).startswith("📊 합계") and st1["data"][-2][iAmt] == 300000 and st1["data"][-1][iAmt] == 75000, {"data": st1["data"], "sum": s1})

    # ---- 다음 달: 파일만 다시 올리고 ▶ 한 번 ----
    m1 = write_xlsx("v25_r_주문_12월1주.xlsx", [
        hdr,
        ["A-11", " 김민수 ", "01012345678", 200000],
        ["A-12", "이서연", "010-2222-3333", 100000],
        ["A-11", " 김민수 ", "01012345678", 200000],
        ["A-13", "박지훈", "010 4444 5555", 50000],
    ], sheet="1주")
    m2 = write_xlsx("v25_r_주문_12월2주.xlsx", [
        hdr,
        ["A-14", "최유진", "010.6666.7777", 70000],
    ], sheet="2주")
    upload_multi(page, [m1, m2])
    stb = state_xl(page)
    check("다음 달 파일 2개 다시 올리면 자동 병합 — 5행(정리 전) · 저장 레시피 선택 상태 유지",
          stb["merged"] and len(stb["data"]) == 5 and page.input_value("#recipeSelect") == "월 주문 정리", {"rows": stb["data"], "sel": page.input_value("#recipeSelect")})
    note_new = page.inner_text("#recipeStepsNote")
    check("안내줄 — '📚 파일 합치기 포함' + '지금 2개 파일이 합쳐져 있어요' 안내", "📚 파일 합치기 포함" in note_new and "지금 2개 파일이 합쳐져 있어요" in note_new, note_new)
    page.click("#recipeRunBtn"); page.wait_for_timeout(900)
    t = toast_text(page)
    check("▶ 한 번 실행 토스트 — 병합 포함·2개 파일 병합됨·4단계·'행 1건 삭제'·'합계 620,000원 → 420,000원'·실행 취소 안내",
          "월 주문 정리" in t and "파일 합치기 포함" in t and "2개 파일 병합됨" in t and "4단계를 실행했습니다" in t
          and "행 1건 삭제" in t and "합계 620,000원 → 420,000원" in t and "실행 취소" in t, t)
    st2 = state_xl(page)
    s2 = app_sum(page, iAmt)
    data_rows = [r for r in st2["data"] if not str(r[0]).startswith("📊")]
    check("결과 — 4행(중복 1건 삭제) · 전화번호 전부 통일 · 합계 420,000원 · 📊 합계 420,000 · 📊 평균 105,000",
          len(data_rows) == 4 and s2["sum"] == 420000 and all(re.match(r"^010-\d{4}-\d{4}$", str(r[3])) for r in data_rows)
          and st2["data"][-2][iAmt] == 420000 and st2["data"][-1][iAmt] == 105000, {"data": st2["data"], "sum": s2})
    check("실행 취소 1번으로 전체 되돌리기 가능 (기록 1단계 · 단계 로그에 '파일 병합(레시피)')",
          st2["hist"] == 1 and any("파일 병합(레시피)" in x for x in st2["steps"]), {"hist": st2["hist"], "steps": st2["steps"]})
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(320)
    st3 = state_xl(page)
    check("실행 취소 1번 → 병합 직후 5행으로 원복 (기록 0)",
          len(st3["data"]) == 5 and st3["hist"] == 0 and str(st3["data"][0][2]).strip() == "김민수" and "01012345678" in [str(r[3]) for r in st3["data"]], st3["data"])

    # ---- 단일 파일일 때도 레시피 동작 (병합할 다른 파일 없음) ----
    single = write_xlsx("v25_r_주문_12월_단일.xlsx", [
        hdr,
        ["A-21", " 김민수 ", "01012345678", 100000],
        ["A-22", "이서연", "010-2222-3333", 60000],
        ["A-21", " 김민수 ", "01012345678", 100000],
    ], sheet="단일")
    upload_single(page, single)
    page.select_option("#recipeSelect", "월 주문 정리"); page.wait_for_timeout(100)
    page.click("#recipeRunBtn"); page.wait_for_timeout(800)
    t2 = toast_text(page)
    st4 = state_xl(page)
    iAmtSingle = col_index(page, "금액")
    check("단일 파일 — 레시피 (파일 합치기 포함) 4단계 실행 · '병합됨' 없음 · 중복 1건 삭제 · 합계 160,000원",
          "파일 합치기 포함" in t2 and "병합됨" not in t2 and "4단계를 실행했습니다" in t2
          and st4["dupRemoved"] == 1 and app_sum(page, iAmtSingle)["sum"] == 160000 and st4["data"][-2][iAmtSingle] == 160000, {"toast": t2, "rows": st4["data"]})


# ================================================================
# #07 V25 TOP 1b — 레시피 JSON 백업/불러오기
# ================================================================
@scenario(7, "V25-1b 레시피 JSON 백업/불러오기 — 내보내기 → 저장소 비운 뒤 불러오기 복원 · 깨진/가짜 JSON 차단 · 옛 배열 형식 호환")
def sc07(page):
    check("백업 버튼 존재 — ⬇ 레시피 백업 · ⬆ 불러오기", page.locator("#recipeExportBtn").count() == 1 and page.locator("#recipeImportBtn").count() == 1, "")
    dl_before = len(DL_EVENTS)
    with page.expect_download(timeout=20000) as dl:
        page.click("#recipeExportBtn")
    d = dl.value
    backup = TMP / "v25_recipes_backup.json"
    d.save_as(str(backup))
    payload = json.loads(backup.read_text(encoding="utf-8"))
    check("레시피 백업 JSON — 파일명 '엑셀싹_레시피_백업.json' · kind/recipes · '월 주문 정리' merge:true · steps 4개",
          d.suggested_filename == "엑셀싹_레시피_백업.json" and payload.get("kind") == "excelssak-recipes"
          and len(payload.get("recipes", [])) == 1 and payload["recipes"][0]["name"] == "월 주문 정리"
          and payload["recipes"][0]["merge"] is True and [s["type"] for s in payload["recipes"][0]["steps"]] == ["trim", "dup", "phone", "colTotals"], payload)
    check("백업 토스트 — 개수·JSON 안내", "1개를 JSON 파일로 백업" in toast_text(page), toast_text(page))
    # 저장소 비우고 새로고침 → 불러오기
    page.evaluate("() => localStorage.removeItem('doc-helper-recipes-v1')")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.click("#xlSampleBtn"); page.wait_for_timeout(420)
    check("저장소 비운 뒤 — 저장된 레시피 0 · 안내줄 '아직 저장한 레시피가 없습니다'", page.evaluate("() => window.__docHelper.recipeState.list.length") == 0 and "아직 저장한 레시피가 없습니다" in page.inner_text("#recipeStepsNote"), page.inner_text("#recipeStepsNote"))
    page.set_input_files("#recipeImportInput", str(backup))
    page.wait_for_timeout(400)
    imported = page.evaluate("() => window.__docHelper.recipeState.list")
    check("불러오기 — '월 주문 정리' 복원(merge:true · 4단계) · localStorage 저장 · 드롭다운 선택 · 병합 체크 표시",
          len(imported) == 1 and imported[0]["name"] == "월 주문 정리" and imported[0]["merge"] is True and len(imported[0]["steps"]) == 4
          and page.input_value("#recipeSelect") == "월 주문 정리" and page.is_checked("#recipeMergeChk")
          and "📚 파일 합치기 포함" in page.inner_text("#recipeStepsNote"), imported)
    check("불러오기 토스트 — '레시피 1개를 불러왔습니다'", "레시피 1개를 불러왔습니다" in toast_text(page), toast_text(page))
    # 깨진 JSON → 오류 · 목록 그대로
    bad = TMP / "v25_bad.json"
    bad.write_text("{ this is not json", encoding="utf-8")
    page.set_input_files("#recipeImportInput", str(bad))
    page.wait_for_timeout(320)
    check("깨진 JSON 불러오기 → 오류 토스트 · 목록 그대로 1개",
          toast_is_error(page) and "읽지 못했습니다" in toast_text(page) and page.evaluate("() => window.__docHelper.recipeState.list.length") == 1, toast_text(page))
    # 가짜 단계(모르는 type)만 있는 JSON → 차단
    bad2 = TMP / "v25_bad2.json"
    bad2.write_text(json.dumps({"recipes": [{"name": "해킹", "steps": [{"type": "eval"}, {"type": "constructor"}]}]}), encoding="utf-8")
    page.set_input_files("#recipeImportInput", str(bad2))
    page.wait_for_timeout(320)
    check("모르는 단계(eval 등)만 있는 JSON → '불러올 수 있는 레시피가 없습니다' 오류 · 목록 변동 0",
          toast_is_error(page) and "불러올 수 있는 레시피가 없습니다" in toast_text(page) and page.evaluate("() => window.__docHelper.recipeState.list.length") == 1, toast_text(page))
    # 옛 배열 형식 호환 + 위험 단계 섞임 → 안전한 단계만 남김
    legacy = TMP / "v25_legacy.json"
    legacy.write_text(json.dumps([{"name": "옛 레시피", "steps": [{"type": "trim"}, {"type": "eval"}]}], ensure_ascii=False), encoding="utf-8")
    page.set_input_files("#recipeImportInput", str(legacy))
    page.wait_for_timeout(360)
    lst = page.evaluate("() => window.__docHelper.recipeState.list")
    check("옛 배열 형식 불러오기 — 새 레시피 1개 추가 · 모르는 단계는 버리고 trim만 보존 · 총 2개",
          len(lst) == 2 and lst[0]["name"] == "옛 레시피" and [s["type"] for s in lst[0]["steps"]] == ["trim"]
          and "레시피 1개를 불러왔습니다" in toast_text(page), lst)
    check("불러오기는 데이터로만 처리 — __proto__ 오염 없음", page.evaluate("() => ({}).polluted === undefined && Object.prototype.hasOwnProperty('recipes') === false"), "")


# ================================================================
# #08 V25 TOP 2 — 저장 전 바뀐 내용 전후 확인 (diff)
# ================================================================
@scenario(8, "V25-2 저장 전 바뀐 내용 전후 확인 — diff 영수증 카드 · 확인창 모달 · ‘바로 저장’ · ‘다음부턴 바로 저장’ 체크 · 기본 바로 저장 유지")
def sc08(page):
    f = write_xlsx("v25_diff_preview.xlsx", [
        ["품목", "금액"],
        ["사과", 500000],
        ["배", 500000],
        ["포도", 200000],
        ["사과", 500000],
    ], sheet="매출")
    upload_single(page, f)
    check("영수증 카드 존재 — 업로드 직후 '아직 바뀐 내용이 없습니다' · 금액 열 자동 감지(변동 없음)",
          "아직 바뀐 내용이 없습니다" in diff_headline(page) and "금액 열 ‘금액’: 1,700,000원 → 1,700,000원 (변동 없음)" in diff_list(page), (diff_headline(page), diff_list(page)))
    check("확인창 옵션 기본 OFF — 다운로드 버튼 한 번이면 바로 저장(기존 QA 흐름 유지)", not page.is_checked("#xlDiffConfirmChk"), "")
    # 중복 1건 삭제 → 1,700,000 → 1,200,000
    page.click("#dupFindBtn"); page.wait_for_timeout(220)
    page.click("#dupDelBtn"); page.wait_for_timeout(320)
    hl1 = diff_headline(page)
    check("중복 삭제 후 영수증 — '행 1건 삭제 · 합계 1,700,000원 → 1,200,000원' · 상세 '4행 → 3행'",
          hl1 == "행 1건 삭제 · 합계 1,700,000원 → 1,200,000원" and "데이터 행: 4행 → 3행 (1행 삭제)" in diff_list(page) and "중복 행 삭제: 1건" in diff_list(page), (hl1, diff_list(page)))
    # 표에서 바로 고치기: 포도 200000 → 150000
    page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="2"][data-c="1"]'); window.__docHelper.xlStartCellEdit(td); td.innerText = '150000'; window.__docHelper.xlFinishCellEdit(false); }""")
    page.wait_for_timeout(320)
    hl2 = diff_headline(page)
    dl_txt = diff_list(page)
    check("인라인 수정 후 영수증 — '행 1건 삭제 · 합계 1,700,000원 → 1,150,000원 · 수정 셀 1칸'",
          hl2 == "행 1건 삭제 · 합계 1,700,000원 → 1,150,000원 · 수정 셀 1칸", hl2)
    check("상세 — '금액 열 ‘금액’: 1,700,000원 → 1,150,000원 (▼550,000원)' · '수정한 칸: 1칸' · 적용한 정리 순서",
          "금액 열 ‘금액’: 1,700,000원 → 1,150,000원 (▼550,000원)" in dl_txt and "수정한 칸: 1칸" in dl_txt and "적용한 정리:" in dl_txt, dl_txt)
    # 기본 바로 저장: 확인창 OFF → 클릭 즉시 다운로드
    page.click("#xlDlXlsxBtn") if False else None
    _, out = download(page, "#xlDlXlsxBtn", "diff_direct")
    rows = openpyxl_rows(out)
    vals = [r[1] for r in rows[1:]]
    check("기본(확인창 OFF) — 다운로드 버튼 1번으로 바로 저장 · .xlsx 값 [500000, 500000, 150000] 합계 1,150,000원",
          not page.is_visible("#xlDiffModal") and vals == [500000, 500000, 150000] and sum(vals) == 1150000, vals)
    # 확인창 옵션 ON
    page.check("#xlDiffConfirmChk"); page.wait_for_timeout(120)
    check("확인창 옵션 체크 → localStorage에 '1' 저장", page.evaluate("() => localStorage.getItem('doc-helper-diff-confirm-v1')") == "1", "")
    dl_before = len(DL_EVENTS)
    page.click("#xlDlXlsxBtn"); page.wait_for_timeout(350)
    modal_vis = page.is_visible("#xlDiffModal")
    body = page.inner_text("#xlDiffModalBody")
    check("확인창 ON — 다운로드 클릭 시 모달 먼저 열림 · 다운로드 0건 · 모달에 영수증 문구",
          modal_vis and len(DL_EVENTS) == dl_before and "행 1건 삭제 · 합계 1,700,000원 → 1,150,000원 · 수정 셀 1칸" in body
          and "금액 열 ‘금액’: 1,700,000원 → 1,150,000원 (▼550,000원)" in body, {"modal": modal_vis, "dl": len(DL_EVENTS) - dl_before, "body": body[:300]})
    check("모달 — 다음부턴 바로 저장 체크박스 · 바로 저장(.xlsx/.csv) 버튼 존재",
          page.locator("#xlDiffSkipChk").count() == 1 and page.locator("#xlDiffSaveXlsx").count() == 1 and page.locator("#xlDiffSaveCsv").count() == 1, "")
    page.click("#xlDiffCancel"); page.wait_for_timeout(200)
    check("취소하고 더 고치기 → 모달 닫힘 · 다운로드 여전히 0건", (not page.is_visible("#xlDiffModal")) and len(DL_EVENTS) == dl_before, "")
    # CSV 확인창 → '다음부턴 바로 저장' 체크 후 바로 저장
    page.click("#xlDlCsvBtn"); page.wait_for_timeout(300)
    csv_modal = page.is_visible("#xlDiffModal")
    page.check("#xlDiffSkipChk"); page.wait_for_timeout(60)
    with page.expect_download(timeout=20000) as dl:
        page.click("#xlDiffSaveCsv")
    d = dl.value
    out_csv = TMP / ("dl_" + d.suggested_filename)
    d.save_as(str(out_csv))
    csv_lines = [l for l in out_csv.read_text(encoding="utf-8-sig").splitlines() if l.strip()]
    check("CSV 확인창 — '바로 저장 (.csv)' 클릭 → .csv 다운로드 · 4행(헤더+3) · 합계 1,150,000원",
          csv_modal and d.suggested_filename.endswith(".csv") and len(csv_lines) == 4
          and sum(int(l.split(",")[1]) for l in csv_lines[1:]) == 1150000, csv_lines)
    check("'다음부턴 바로 저장' 체크 → 확인창 옵션 해제 · localStorage '0' · 모달 닫힘",
          (not page.is_checked("#xlDiffConfirmChk")) and page.evaluate("() => localStorage.getItem('doc-helper-diff-confirm-v1')") == "0" and not page.is_visible("#xlDiffModal"), "")
    # 다시 옵션 켜고 xlsx '바로 저장' 버튼
    page.check("#xlDiffConfirmChk"); page.wait_for_timeout(100)
    page.click("#xlDlXlsxBtn"); page.wait_for_timeout(300)
    check("xlsx 확인창 열림", page.is_visible("#xlDiffModal"), "")
    with page.expect_download(timeout=20000) as dl2:
        page.click("#xlDiffSaveXlsx")
    d2 = dl2.value
    out2 = TMP / ("dl2_" + d2.suggested_filename)
    d2.save_as(str(out2))
    rows2 = openpyxl_rows(out2)
    check("'바로 저장 (.xlsx)' 버튼 → xlsx 다운로드 · 값 [500000, 500000, 150000] · 모달 닫힘",
          not page.is_visible("#xlDiffModal") and [r[1] for r in rows2[1:]] == [500000, 500000, 150000], [r[1] for r in rows2[1:]])
    # 확인창 버튼(영수증 카드의 '확인창 열기')도 동작
    page.uncheck("#xlDiffConfirmChk"); page.wait_for_timeout(100)
    page.click("#xlDiffPreviewBtn"); page.wait_for_timeout(250)
    check("영수증 카드 '확인창 열기' 버튼 → 모달 열림 · 닫기 버튼", page.is_visible("#xlDiffModal"), "")
    page.click("#xlDiffClose"); page.wait_for_timeout(150)
    check("닫기 ✕ → 모달 닫힘", not page.is_visible("#xlDiffModal"), "")
    # 실행 취소 → 영수증도 원래 전후로 되돌아감
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(320)
    check("실행 취소 → 영수증 다시 '행 1건 삭제 · 합계 1,700,000원 → 1,200,000원' (수정 셀 0칸)",
          diff_headline(page) == "행 1건 삭제 · 합계 1,700,000원 → 1,200,000원", diff_headline(page))


# ================================================================
# #09 V25 TOP 3 — 첫 화면 큰 버튼 3개 + 모바일 390px
# ================================================================
@scenario(9, "V25-3 첫 화면 큰 버튼 3개 — 파일 합치기(다중 선택창) · 중복 지우기/합계 내기(해당 칸 이동) · 모바일 390px overflow 0")
def sc09(page):
    reset_general(page)
    page.wait_for_timeout(150)
    ui = page.evaluate("""() => {
      const box = document.getElementById('xlQuickActions');
      const ids = ['xlQuickMergeBtn', 'xlQuickDupBtn', 'xlQuickSumBtn'];
      return { box: !!box, visible: box && box.getClientRects().length > 0,
        btns: ids.map(id => { const b = document.getElementById(id); if (!b) return { id: id, ok: false };
          const r = b.getBoundingClientRect(); const st = b.querySelector('strong'); const sub = b.querySelector('.quick-text span');
          return { id: id, text: b.textContent.replace(/\\s+/g, ' ').trim(), h: Math.round(r.height), w: Math.round(r.width),
                   top: Math.round(r.top), left: Math.round(r.left), right: Math.round(r.right),
                   strongPx: parseFloat(getComputedStyle(st).fontSize), subPx: parseFloat(getComputedStyle(sub).fontSize),
                   visible: r.width > 0 && r.height > 0 }; }) };
    }""")
    texts = [b["text"] for b in ui["btns"]]
    check("첫 화면 최상단 큰 버튼 3개 표시 — 📁 파일 합치기 · 🧹 중복 지우기 · 📊 합계·평균 내기",
          ui["box"] and ui["visible"] and all(b["visible"] for b in ui["btns"])
          and "📁" in texts[0] and "파일 합치기" in texts[0] and "🧹" in texts[1] and "중복 지우기" in texts[1]
          and "📊" in texts[2] and "합계·평균 내기" in texts[2], texts)
    check("큰 버튼 크기·글씨 — 높이 ≥ 60px · 제목 17px 이상 · 보조 13px 이상",
          all(b["h"] >= 60 for b in ui["btns"]) and all(b["strongPx"] >= 17 for b in ui["btns"]) and all(b["subPx"] >= 13 for b in ui["btns"]),
          [(b["h"], b["strongPx"], b["subPx"]) for b in ui["btns"]])
    # 1) 파일 합치기 → 다중 파일 선택창
    fa = write_xlsx("v25_q_합치기_a.xlsx", [["품목", "금액"], ["사과", 1000], ["배", 2000]], sheet="a")
    fb = write_xlsx("v25_q_합치기_b.xlsx", [["품목", "금액"], ["포도", 3000]], sheet="b")
    with page.expect_file_chooser() as fc_info:
        page.click("#xlQuickMergeBtn")
    fc = fc_info.value
    note_merge = page.inner_text("#xlQuickNote")
    check("📁 파일 합치기 클릭 — 다중 파일 선택창(multiple) 열림 · 병합 안내 문구 표시",
          fc.is_multiple() and "여러 파일" in note_merge and "자동으로 합쳐" in note_merge, note_merge)
    fc.set_files([str(fa), str(fb)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=15000)
    page.wait_for_timeout(320)
    st = state_xl(page)
    check("다중 선택창에서 두 파일 고르면 자동 병합 — 배지 표시 · 3행 · '원본 파일' 열",
          len(st["srcFiles"]) == 2 and len(st["data"]) == 3 and st["headers"][0] == "원본 파일", st["data"])
    # 2) 중복 지우기 → 안내 → 파일 업로드 후 중복 카드로 이동
    reset_general(page); page.wait_for_timeout(150)
    page.click("#xlQuickDupBtn"); page.wait_for_timeout(150)
    note_dup = page.inner_text("#xlQuickNote")
    check("🧹 중복 지우기 클릭 — '먼저 파일을 올려 주세요' + 중복 찾기 칸 이동 안내 · 파일 선택창은 안 띄움",
          "먼저 파일을 올려" in note_dup and "중복값 찾기" in note_dup, note_dup)
    upload_single(page, fa)
    page.wait_for_timeout(120)
    dup_nav = page.evaluate("""() => { const el = document.getElementById('xlDupCard'); const r = el.getBoundingClientRect();
      return { flash: el.classList.contains('flash-section'), inView: r.top < window.innerHeight && r.bottom > 0, scrollY: Math.round(window.scrollY) }; }""")
    check("파일을 올리면 ‘🔍 중복값 찾기 & 제거’ 칸으로 자동 이동 + 강조 표시",
          dup_nav["flash"] and dup_nav["inView"] and dup_nav["scrollY"] > 0, dup_nav)
    # 3) 합계·평균 내기 → 안내 → 파일 업로드 후 합계 카드로 이동
    reset_general(page); page.wait_for_timeout(150)
    page.click("#xlQuickSumBtn"); page.wait_for_timeout(150)
    note_sum = page.inner_text("#xlQuickNote")
    check("📊 합계·평균 내기 클릭 — '먼저 파일을 올려 주세요' + 합계·평균 칸 이동 안내",
          "먼저 파일을 올려" in note_sum and "합계·평균" in note_sum, note_sum)
    upload_single(page, fa)
    page.wait_for_timeout(120)
    sum_nav = page.evaluate("""() => { const el = document.getElementById('xlSumCard'); const r = el.getBoundingClientRect();
      return { flash: el.classList.contains('flash-section'), inView: r.top < window.innerHeight && r.bottom > 0, scrollY: Math.round(window.scrollY), hasRowCalc: !!document.getElementById('rowCalcSection'), hasColTotals: !!document.getElementById('colTotalsBtn') }; }""")
    check("파일을 올리면 ‘🧮 단순 계산 · 가로/세로 합계’ 칸으로 자동 이동 + 강조 · 세로 합계 버튼 포함",
          sum_nav["flash"] and sum_nav["inView"] and sum_nav["scrollY"] > 0 and sum_nav["hasRowCalc"] and sum_nav["hasColTotals"], sum_nav)

    # ---- 모바일 390px ----
    ctx2 = page.context.browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", is_mobile=True, has_touch=True, device_scale_factor=2)
    mp = ctx2.new_page()
    mp.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
    mp.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
    mp.goto(URL, wait_until="domcontentloaded")
    mp.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
    mp.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    m = mp.evaluate("""() => {
      const doc = document.documentElement;
      const ids = ['xlQuickMergeBtn', 'xlQuickDupBtn', 'xlQuickSumBtn'];
      const btns = ids.map(id => { const b = document.getElementById(id); const r = b.getBoundingClientRect();
        return { id: id, top: Math.round(r.top), bottom: Math.round(r.bottom), left: Math.round(r.left), right: Math.round(r.right), w: Math.round(r.width), h: Math.round(r.height),
          strongPx: parseFloat(getComputedStyle(b.querySelector('strong')).fontSize) }; });
      const b0 = document.getElementById('xlQuickMergeBtn');
      const c1 = getComputedStyle(b0.querySelector('strong')).color, c2 = getComputedStyle(b0).backgroundColor;
      const rgb = (s) => s.match(/\\d+/g).slice(0, 3).map(Number);
      const lum = (c) => { const a = c.map(v => { v /= 255; return v <= 0.03928 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4); }); return 0.2126 * a[0] + 0.7152 * a[1] + 0.0722 * a[2]; };
      const L1 = lum(rgb(c1)), L2 = lum(rgb(c2));
      const contrast = (Math.max(L1, L2) + 0.05) / (Math.min(L1, L2) + 0.05);
      return { overflow: doc.scrollWidth - doc.clientWidth, innerW: window.innerWidth, btns: btns, contrast: Math.round(contrast * 10) / 10,
        stacked: btns[1].top >= btns[0].bottom && btns[2].top >= btns[1].bottom,
        inView: btns.every(b => b.left >= -1 && b.right <= window.innerWidth + 1) };
    }""")
    check("모바일 390px — 가로 스크롤 0 (overflow 0) · 버튼 3개 화면 안 · 세로 1열 정렬 · 글씨 17px 이상",
          m["overflow"] == 0 and m["inView"] and m["stacked"] and all(b["strongPx"] >= 17 for b in m["btns"]) and all(b["h"] >= 60 for b in m["btns"]), m)
    check("모바일 390px — 제목 글씨 대비 4.5:1 이상 (넉넉한 대비)", m["contrast"] >= 4.5, m["contrast"])
    # 모바일에서 파일 불러온 뒤에도 가로 스크롤 0 · 새 레시피 버튼/영수증 카드 화면 안
    mp.set_input_files("#xlFileInput", str(fa))
    mp.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
    mp.wait_for_timeout(420)
    m2 = mp.evaluate("""() => {
      const doc = document.documentElement;
      const ids = ['recipeMergeChk', 'recipeExportBtn', 'recipeImportBtn', 'xlDiffReceipt', 'xlDiffConfirmChk', 'xlDlXlsxBtn'];
      const items = ids.map(id => { const el = document.getElementById(id); if (!el) return [id, false];
        const r = el.getBoundingClientRect(); return [id, r.width > 0 && r.left >= -1 && r.right <= window.innerWidth + 1]; });
      const bar = document.getElementById('recipeBar').getBoundingClientRect();
      return { overflow: doc.scrollWidth - doc.clientWidth, items: items, barIn: bar.left >= -1 && bar.right <= window.innerWidth + 1 };
    }""")
    check("모바일 390px — 작업 화면도 overflow 0 · 레시피 병합 체크/백업/불러오기 · 영수증 카드 · 다운로드 버튼 모두 화면 안",
          m2["overflow"] == 0 and m2["barIn"] and all(ok for _, ok in m2["items"]), m2)
    ctx2.close()


# ================================================================
# #10 유지 점검 — LICENSE · GA4 · README v25 · CHANGELOG v25 · qa.yml 16 suites
# ================================================================
@scenario(10, "유지 점검 — LICENSE All Rights Reserved · GA4·SEO·FAQ·JSON-LD·?tab=·푸터 + README v25 · CHANGELOG v25 · qa.yml 16 suites")
def sc10(page):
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
    check("v25 기능 코드 실재 — xlQuickActions · xlDiffReceipt · xlDiffModal · recipeMergeChk · recipeExportPayload · recipeImportText · xlComputeDiff · colTotals",
          all(t in src for t in ["xlQuickActions", "xlDiffReceipt", "xlDiffModal", "recipeMergeChk", "recipeExportPayload", "recipeImportText", "xlComputeDiff", "colTotals", "xlDetectMoneyColumns"]), "")
    check("v24·v23 핵심 보존 — xlSummaryMismatches · CSV_PURE_NUMBER_RE · csvBrokenReason · parseKoBigNumber · plainSummaryKind · xlApplyColFormulas · xlFix1904Btn · xlShareSummaryBtn",
          all(t in src for t in ["xlSummaryMismatches", "CSV_PURE_NUMBER_RE", "csvBrokenReason", "parseKoBigNumber", "plainSummaryKind", "xlApplyColFormulas", "xlFix1904Btn", "xlShareSummaryBtn"]), "")
    check("README — 배지 version-v25 · QA-16%20suites · v25 변경점 섹션 · v24 이력 유지 · 라이선스 배지",
          "version-v25" in readme and "QA-16%20suites" in readme and "v25" in readme and "v24" in readme
          and all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo", "assets/demo-excelssak.gif"]), "")
    check("CHANGELOG — '## v25' 최신 항목(맨 위) + v24·v23·v22·v1 이력 유지 + All Rights Reserved 문구",
          "## v25" in changelog and "## v24" in changelog and "## v23" in changelog and "## v1 " in changelog
          and changelog.index("## v25") < changelog.index("## v24") and "All Rights Reserved" in changelog
          and "test_v25_retention_pack.py" in changelog, "")
    steps = re.findall(r"run:\s*python\s+(test_\w+\.py)", yml)
    check("qa.yml — test_v25_retention_pack.py 스텝 추가 · 총 16개 스위트 실행",
          "python test_v25_retention_pack.py" in yml and len(steps) == 16 and "test_v24_claude_pack.py" in steps,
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
            page.on("download", lambda d: DL_EVENTS.append(d.suggested_filename))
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
        L.append("# 🧾 엑셀싹 v25 — 리텐션 TOP 3 + 실전 지저분한 파일 5종 원본 합계 1원 대조 리포트 (qa-v25-retention-pack)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({(BASE / 'index.html').stat().st_size:,} bytes, v25)")
        L.append("- 실행 방법: `python3 test_v25_retention_pack.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl/csv로 .xlsx·.csv 재검증, 모바일 390px 컨텍스트 포함.")
        tot = sum(len(o["checks"]) for o in outcomes)
        ok = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
        L.append(f"- **결과: 시나리오 {sum(1 for o in outcomes if all(c['ok'] for c in o['checks']))}/{len(outcomes)} PASS · 세부 체크 {ok}/{tot}**")
        L.append("")
        if FIXTURE_RESULTS:
            L.append("## 실전 지저분한 파일 5종 원본 합계 1원 대조 결과표")
            L.append("")
            L.append("| # | 파일 | 합계 열 | 기대 원본 합계 | 측정 합계 | 차이 | 판정 |")
            L.append("|---|---|---|---:|---:|---:|:---:|")
            for f in FIXTURE_RESULTS:
                diff = round(f["measured"] - f["expected"], 6)
                L.append(f"| {f['id']} | {f['name']} (`{f['file']}`) | {f['col']} | {f['expected']:,}원 | {int(f['measured']):,}원 | {int(diff):+d}원 | {'✅ 1원 일치' if f['ok'] and abs(diff) < 0.001 else '❌ 불일치'} |")
            L.append("")
        L.append("## v25 커버리지 요약")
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
        L.append("- 금액 열 자동 감지는 (1) 열 이름이 금액·매출·정산·판매·수강료·승인·청구·원가·비용·수입·지출·총액·단가·수수료·급여·시급·공급가·매입·사용액이고, (2) 번호·연락처·전화·수량·개수·건수·코드·일자·날짜·순번·비율·할인율·%·장수·매수·평균·합계/총계/소계 열이 아니며, (3) 비어 있지 않은 값의 60% 이상이 숫자일 때만 후보로 삼습니다. 이름이 특이한 금액 열은 상세 목록에 안 나올 수 있습니다(합계 비교는 안전하게 숫자만 사용).")
        L.append("- 저장 전 확인창은 기본 OFF(버튼 한 번으로 바로 저장 — 기존 자동 다운로드 흐름 유지). ‘저장 전에 바뀐 내용 확인창 띄우기’를 켜면 다운로드 클릭 시 모달이 먼저 열리고, 모달의 ‘다음부턴 바로 저장’을 체크하면 다시 OFF로 저장됩니다.")
        L.append("- 레시피의 ‘파일 합치기 포함’은 여러 파일을 함께 올렸을 때 앱이 불러오는 시점에 자동 병합(합계 행 제외)하는 동작을 레시피에 기억시키는 방식입니다. 단일 파일만 올리면 합칠 다른 파일이 없어 병합 단계는 안내 없이 통과하고 나머지 단계만 실행됩니다.")
        L.append("- 레시피 JSON 불러오기는 최대 200개 항목을 읽고 이름 30자·단계 5개·허용 단계만 남깁니다(모르는 단계는 버림). 파일 크기 1MB 초과는 거부합니다.")
        L.append("- 모바일 390px은 Chromium 헤드리스(is_mobile) 기준이며, 실제 iOS Safari·카카오톡 인앱 브라우저는 별도 확인이 필요합니다.")
        L.append("- 실전 파일 5종은 시나리오용으로 직접 만든 현실적인 지저분한 샘플입니다(실제 고객 파일 아님).")
        L.append("")
        (BASE / "qa-v25-retention-pack-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v25-retention-pack-report.md")

    print("\n===== v25 retention pack 결과 =====")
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
