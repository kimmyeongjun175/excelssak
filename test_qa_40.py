#!/usr/bin/env python3
"""doc-helper-web v6 — 40개 함정·예외 시나리오 전수 검증 (QA-40)

4개 탭 × 10개 = 40개 시나리오를 Playwright + Chromium headless + 실제 .xlsx/.csv 파일 업로드로 검증.
- 기대값은 시나리오 정의(plan.md)와 문서화된 규칙(README)에서 독립적으로 계산한다.
- 버그가 의심되면 index.html을 고치지 않고 기대값 vs 실제값 + 코드 원인을 기록한다.
- 결과 표는 work/doc-helper-web/qa-40-report.md 로 저장한다.
실행: python3 test_qa_40.py            (전체 40개 + 리포트 작성)
      python3 test_qa_40.py 01 02      (지정 시나리오만, 리포트 미작성)
"""
import csv
import io
import json
import math
import os
import re
import shutil
import socket
import struct
import subprocess
import sys
import tempfile
import time
import traceback
from datetime import date, datetime, timedelta
from pathlib import Path

# 헤드리스 Chromium이 요구하는 시스템 라이브러리(NSS 등) 경로
_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8770
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa40_"))

# ------------------------------------------------------------------
# 결과 기록 프레임워크
# ------------------------------------------------------------------
SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
GLOBAL_CHECKS = []


def scenario(no, tab, title):
    def deco(fn):
        SCENARIOS[no] = {"no": no, "tab": tab, "title": title, "fn": fn}
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    CUR["c0"] = len(CONSOLE_ERRORS)
    CUR["p0"] = len(PAGE_ERRORS)
    print(f"\n=== #{no} {SCENARIOS[no]['title']} ===")


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 1500:
        d = d[:1500] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "detail": d})
    print(("  PASS " if ok else "  FAIL ") + name + ((" — " + d) if d else ""))


def gcheck(name, ok, detail=""):
    d = str(detail)
    GLOBAL_CHECKS.append({"name": name, "ok": bool(ok), "detail": d})
    print(("PASS " if ok else "FAIL ") + "[전체] " + name + ((" — " + d) if d else ""))


# ------------------------------------------------------------------
# 파일 · 문자열 헬퍼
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
                c.data_type = "s"  # '='로 시작하는 문자열도 수식이 아닌 텍스트로 저장
    p = TMP / name
    wb.save(p)
    return p


def write_csv(name, rows, encoding="utf-8-sig"):
    p = TMP / name
    with open(p, "w", encoding=encoding, newline="") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(r)
    return p


def xl_rows(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet] if sheet else wb[wb.sheetnames[0]]
    out = []
    for row in ws.iter_rows():
        vals = [c.value for c in row]
        if any(v is not None for v in vals):
            out.append(vals)
    return out


def xl_ws(path, sheet=None):
    wb = openpyxl.load_workbook(path)
    return wb[wb.sheetnames[0]] if sheet is None else wb[sheet]


def read_csv_rows(path):
    data = Path(path).read_bytes()
    text = data.decode("utf-8-sig")
    return list(csv.reader(io.StringIO(text)))


def png_info(path):
    data = Path(path).read_bytes()
    sig = data[:8] == b"\x89PNG\r\n\x1a\n"
    w = h = 0
    if sig and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
    return sig, len(data), w, h


BAD_TEXT_RE = re.compile(r"\b(NaN|Infinity|undefined|null)\b")


def scan_bad(obj, path=""):
    out = []
    if isinstance(obj, str):
        if BAD_TEXT_RE.search(obj):
            out.append((path, obj))
    elif isinstance(obj, dict):
        for k, v in obj.items():
            out += scan_bad(v, path + "." + str(k))
    elif isinstance(obj, (list, tuple)):
        for i, v in enumerate(obj):
            out += scan_bad(v, path + f"[{i}]")
    return out


def trunc_utf8(s, max_bytes=150):
    out = ""
    for ch in s:
        if len((out + ch).encode("utf-8")) > max_bytes:
            break
        out += ch
    return out


def fmt_won(n):
    return f"{int(round(n)):,}"


def add_days(iso, days):
    d = date.fromisoformat(iso) + timedelta(days=days)
    return d.isoformat()


# ------------------------------------------------------------------
# 페이지 헬퍼
# ------------------------------------------------------------------
def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(str(val))
    el.dispatch_event("input")


def wait_note(page, note_id, substr, timeout=8000):
    page.wait_for_function(
        "([id, s]) => { const el = document.getElementById(id); return !!el && el.textContent.includes(s); }",
        arg=[note_id, substr], timeout=timeout,
    )


def wait_text_in(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def download(page, click_sel, tag=""):
    with page.expect_download(timeout=15000) as dl:
        page.click(click_sel)
    d = dl.value
    name = d.suggested_filename
    p = TMP / (f"dl_{int(time.time() * 1000)}_{tag}_" + name)
    d.save_as(str(p))
    return name, p


def table_rows(page, sel):
    return page.evaluate(
        """(sel) => Array.from(document.querySelectorAll(sel + ' tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim().replace(/\\s+/g, ' ')))""",
        sel,
    )


def table_headers(page, sel):
    return page.evaluate(
        """(sel) => Array.from(document.querySelectorAll(sel + ' thead th')).map(th => th.textContent.trim().replace(/\\s+/g, ' '))""",
        sel,
    )


def preview_cells(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#xlPreviewTable tbody tr')).map(tr => Array.from(tr.children).slice(1).map(td => td.textContent))"""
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
            badges: Array.from(tr.querySelectorAll('.badge')).map(b => ({ text: b.textContent.trim(), cls: b.className, title: b.getAttribute('title') || '' }))
        }))"""
    )


def acad_row(page, student, guardian=None):
    for r in acad_rows(page):
        if len(r["cells"]) > 2 and r["cells"][1].startswith(student) and (guardian is None or r["cells"][2] == guardian):
            return r
    return None


def acad_approve(page, student, guardian=None):
    return page.evaluate("""([name, guardian]) => {
        const tr = Array.from(document.querySelectorAll('#acadTable tbody tr')).find(tr => tr.children[1] && tr.children[1].textContent.trim().startsWith(name) && (guardian === null || tr.children[2].textContent.trim() === guardian));
        const b = tr && tr.querySelector('.acad-approve-btn');
        if (!b) return false;
        b.click();
        return true;
    }""", [student, guardian])


def store_pay_rows(page):
    return table_rows(page, "#storePayTable")


def store_day_rows(page):
    return table_rows(page, "#storeDayTable")


def store_inv_rows(page):
    return table_rows(page, "#storeInvTable")


def find_row(rows, col, value):
    for r in rows:
        if len(r) > col and r[col] == value:
            return r
    return None


# ------------------------------------------------------------------
# 🧹 1. 엑셀 정리 탭 (10개)
# ------------------------------------------------------------------
@scenario("01", "엑셀 정리", "EUC-KR 한글 CSV + 쉼표/줄바꿈/따옴표 포함 셀 왕복")
def sc01(page):
    reset_general(page)
    memo2 = '첫째 줄\n둘째 줄 "인용"'
    rows = [
        ["주문번호", "고객명", "메모", "금액"],
        ["A-1", "김철수", "안녕, 세상", "10000"],
        ["A-2", "이영희", memo2, "20000"],
        ["A-3", "박민수", "그냥 텍스트", "30000"],
    ]
    f = write_csv("euc_kr.csv", rows, encoding="euc-kr")
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "euc_kr.csv")
    page.wait_for_timeout(150)

    cells = preview_cells(page)
    check("EUC-KR 한글 디코딩: 3행 × 4열 · 파일명 표시", len(cells) == 3 and len(cells[0]) == 4 and page.inner_text("#xlFileName").strip() == "euc_kr.csv", cells)
    check("쉼표 포함 셀 보존: '안녕, 세상'", cells[0][2] == "안녕, 세상", repr(cells[0][2]))
    check("줄바꿈+이중따옴표 셀 보존", cells[1][2] == memo2, repr(cells[1][2]))
    check("일반 한글 셀 보존: '그냥 텍스트'", cells[2][2] == "그냥 텍스트", repr(cells[2][2]))

    # CSV 왕복
    name, path = download(page, "#xlDlCsvBtn", "01csv")
    check("CSV 다운로드 파일명 euc_kr_정리.csv · UTF-8 BOM", name == "euc_kr_정리.csv" and Path(path).read_bytes()[:3] == b"\xef\xbb\xbf", (name, Path(path).read_bytes()[:3]))
    got = read_csv_rows(path)
    exp = [[str(c) for c in r] for r in rows]
    check("CSV 왕복: 쉼표·줄바꿈·따옴표 셀까지 원본 4행 그대로", got == exp, {"got": got, "exp": exp})

    # XLSX 왕복
    page.evaluate("document.getElementById('toast').textContent = ''")
    name2, path2 = download(page, "#xlDlXlsxBtn", "01xlsx")
    xr = xl_rows(path2)
    exp2 = [[str(c) for c in r] for r in rows]
    got2 = [[("" if v is None else str(v)) for v in r] for r in xr]
    check("XLSX 다운로드 euc_kr_정리.xlsx · 왕복 4행 그대로", name2 == "euc_kr_정리.xlsx" and got2 == exp2, {"name": name2, "got": got2})


@scenario("02", "엑셀 정리", "전각 숫자·320,000원·#N/A·#DIV/0! 섞인 열 합계·평균·중앙값")
def sc02(page):
    reset_general(page)
    rows = [
        ["항목", "금액"],
        ["a", "320,000원"],
        ["b", 150000],
        ["c", "#N/A"],
        ["d", "#DIV/0!"],
        ["e", "２５００００"],  # 전각(full-width) 숫자 250000
        ["f", "80,000"],
        ["g", "50,000원"],
    ]
    f = write_xlsx("mixed_amounts.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "mixed_amounts.xlsx")
    page.wait_for_timeout(150)

    cells = preview_cells(page)
    check("엑셀 에러 문자열 #N/A · #DIV/0! 는 빈칸으로 정제", cells[2][1] == "" and cells[3][1] == "", [cells[2][1], cells[3][1]])
    check("빈칸 수 2칸 (에러 2셀만)", page.inner_text("#xlStatBlanks").strip() == "2", page.inner_text("#xlStatBlanks"))
    check("계산 열 기본 선택 = 금액 (B열)", page.input_value("#numColSel") == "1", page.input_value("#numColSel"))

    # 기대: 320000 + 150000 + 250000(전각) + 80000 + 50000 = 850000, n=5, 평균 170000, 중앙값 150000
    exp_sum, exp_cnt, exp_avg, exp_med = 850000, 5, 170000, 150000
    got = {
        "sum": page.inner_text("#calcSum").strip(), "avg": page.inner_text("#calcAvg").strip(),
        "median": page.inner_text("#calcMedian").strip(), "count": page.inner_text("#calcCount").strip(),
        "min": page.inner_text("#calcMin").strip(), "max": page.inner_text("#calcMax").strip(),
    }
    check("합계 850,000 · 숫자 5개 (전각 ２５００００ 포함)", got["sum"] == "850,000" and got["count"] == "5개",
          {"exp": "850,000 / 5개", "actual": got, "note": page.inner_text("#calcNote")})
    check("평균 170,000 · 중앙값 150,000", got["avg"] == fmt_won(exp_avg) and got["median"] == fmt_won(exp_med),
          {"exp": [fmt_won(exp_avg), fmt_won(exp_med)], "actual": [got["avg"], got["median"]]})
    check("최솟값 50,000 · 최댓값 320,000", got["min"] == "50,000" and got["max"] == "320,000", [got["min"], got["max"]])
    check("계산 안내 문구에 제외된 숫자 개수 표시", "숫자가 아닌 값" in page.inner_text("#calcNote"), page.inner_text("#calcNote"))


@scenario("03", "엑셀 정리", "광역지자체 변형 + 선두 [06236] 우편번호 + 괄호/쉼표/이중공백 주소 중복")
def sc03(page):
    reset_general(page)
    rows = [
        ["이름", "주소"],
        ["김A", "서울특별시 강남구 테헤란로 152, 8층 (역삼동)"],
        ["김B", "06236 서울시 강남구 테헤란로 152 8층"],
        ["김C", "[06236] 서울특별시 강남구 테헤란로 152 8층"],
        ["이D", "경기도  성남시   분당구  판교역로 235"],
        ["이E", "경기 성남시 분당구 판교역로 235, (삼평동)"],
        ["박F", "부산광역시 해운대구 센텀중앙로 79 5층"],
    ]
    f = write_xlsx("addr_norm.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "addr_norm.xlsx")
    page.wait_for_timeout(120)
    page.select_option("#dupModeSel", "addr")
    page.wait_for_timeout(100)
    check("주소 모드 전환 시 주소 열 자동 선택 (B열=1)", page.input_value("#dupColSel") == "1", page.input_value("#dupColSel"))
    page.click("#dupFindBtn")
    page.wait_for_timeout(150)

    summary = page.inner_text("#dupResult .dup-summary").replace("\n", " ")
    groups = page.eval_on_selector_all("#dupResult .dup-list li", "els => els.map(e => e.textContent.replace(/\\s+/g,' ').trim())")
    dup_rows = page.eval_on_selector_all("#xlPreviewTable tbody tr.dup-row", "els => els.length")
    check("중복 3건 · 2묶음 (서울 3건 묶음 + 경기 2건 묶음)", "중복 3건" in summary and "2묶음" in summary, summary)
    check("스마트 주소 모드 표시 · 노란색 5행 표시", "스마트 주소 정규화 기준" in summary and "노란색 5행" in summary and dup_rows == 5, (summary, dup_rows))
    check("묶음 목록: 3회 묶음 · 2회 묶음", len(groups) == 2 and "3회" in groups[0] and "2회" in groups[1], groups)
    check("다른 주소(부산) 1건은 미포함", all("부산" not in g for g in groups), groups)


@scenario("04", "엑셀 정리", "함정: 101동 201호 vs 101동 202호 다른 호수는 중복으로 묶이지 않아야")
def sc04(page):
    reset_general(page)
    rows = [
        ["이름", "주소"],
        ["김민수", "경기도 시흥시 배곧동 123-4 101동 201호"],
        ["김민수", "경기도 시흥시 배곧동 123-4 101동 202호"],
        ["김민수", "경기도 시흥시 배곧동 123-4 101동 201호"],
    ]
    f = write_xlsx("addr_unit_trap.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "addr_unit_trap.xlsx")
    page.wait_for_timeout(120)
    page.select_option("#dupModeSel", "addr")
    page.wait_for_timeout(100)
    page.click("#dupFindBtn")
    page.wait_for_timeout(150)
    summary = page.inner_text("#dupResult .dup-summary").replace("\n", " ")
    groups = page.eval_on_selector_all("#dupResult .dup-list li", "els => els.map(e => e.textContent.replace(/\\s+/g,' ').trim())")
    dup_idx = page.eval_on_selector_all("#xlPreviewTable tbody tr.dup-row td.row-num", "els => els.map(e => e.textContent.trim())")
    check("201호 2건만 중복 1건 · 1묶음", "중복 1건" in summary and "1묶음" in summary and len(groups) == 1 and "2회" in groups[0], (summary, groups))
    check("202호(2번째 행)는 중복에서 제외", dup_idx == ["1", "3"] and all("202" not in g for g in groups), {"dup_rows": dup_idx, "groups": groups})


@scenario("05", "엑셀 정리", "전화번호 변형 5종 + 앞자리 0 없는 숫자형 1012345678 처리")
def sc05(page):
    reset_general(page)
    raw = [" +82 10-1234-5678 ", "01012345678", "010.1234.5678", "0212345678", "031-123-4567", 1012345678, "010 9999 8888", "12345", "+82 10 5555 6666"]
    exp = ["010-1234-5678", "010-1234-5678", "010-1234-5678", "02-1234-5678", "031-123-4567", "010-1234-5678", "010-9999-8888", "12345", "010-5555-6666"]
    rows = [["연락처", "이름"]] + [[v, f"고객{i+1}"] for i, v in enumerate(raw)]
    f = write_xlsx("phones.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "phones.xlsx")
    page.wait_for_timeout(120)
    check("형식 통일 대상 열 기본 선택 = 연락처(A열)", page.input_value("#formatColSel") == "0", page.input_value("#formatColSel"))
    page.evaluate("document.getElementById('toast').textContent = ''")
    page.click("#fmtPhoneBtn")
    page.wait_for_timeout(150)
    got = [r[0] for r in preview_cells(page)]
    check("전화번호 9개 변환 결과 (휴대폰·서울·지역번호·+82·숫자형 0보정)", got == exp, {"exp": exp, "got": got})
    check("변환 칸 수 7칸 안내 (이미 통일 1 + 전화번호 아님 1 제외)", "7칸" in page.inner_text("#toast"), page.inner_text("#toast"))
    check("앞자리 0 없는 숫자형 1012345678 → 010-1234-5678", got[5] == "010-1234-5678", got[5])


@scenario("06", "엑셀 정리", "날짜 변형 5종 + 함정: 잘못된 날짜(2026-02-30 등)는 건드리지 않음")
def sc06(page):
    reset_general(page)
    raw = ["2026.12.01", "2026/1/5", "2026년 12월 28일", "26-12-03", 46022, "2026-02-30", "2026-13-01", "2026-12-31"]
    exp = ["2026-12-01", "2026-01-05", "2026-12-28", "2026-12-03", "2025-12-31", "2026-02-30", "2026-13-01", "2026-12-31"]
    rows = [["날짜", "비고"]] + [[v, f"r{i+1}"] for i, v in enumerate(raw)]
    f = write_xlsx("dates.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "dates.xlsx")
    page.wait_for_timeout(120)
    page.select_option("#formatColSel", "0")
    page.wait_for_timeout(80)
    page.evaluate("document.getElementById('toast').textContent = ''")
    page.click("#fmtDateBtn")
    page.wait_for_timeout(150)
    got = [r[0] for r in preview_cells(page)]
    check("날짜 변환: 2026.12.01·2026/1/5·2026년 12월 28일·26-12-03·시리얼 46022", got[:5] == exp[:5], {"exp": exp[:5], "got": got[:5]})
    check("함정: 2026-02-30 · 2026-13-01 잘못된 날짜는 원본 유지", got[5] == "2026-02-30" and got[6] == "2026-13-01", got[5:7])
    check("이미 ISO인 2026-12-31 유지 · 변환 칸 수 5칸", got[7] == "2026-12-31" and "5칸" in page.inner_text("#toast"), page.inner_text("#toast"))


@scenario("07", "엑셀 정리", "CSV 수식 인젝션(=CMD|..., +1+1, -2, @SUM) 이스케이프")
def sc07(page):
    reset_general(page)
    danger = ["=CMD|' /C calc'!A0", "+1+1", "-2", "@SUM(1+1)", '=HYPERLINK("http://x","클릭")', "\t=1+1"]
    rows = [["내용"]] + [[s] for s in danger] + [["정상"]]
    f = write_xlsx("formula_inject.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "formula_inject.xlsx")
    page.wait_for_timeout(120)
    check("업로드 직후 원문 셀 유지(앞에 ' 미부착)", [r[0] for r in preview_cells(page)] == danger + ["정상"], [r[0] for r in preview_cells(page)])

    name, path = download(page, "#xlDlCsvBtn", "07csv")
    got = read_csv_rows(path)
    # v24 #57: 문자열이 된 순수 음수('-2')는 아포스트로피 없이 그대로 — 수식성 값(=CMD·+1+1·@SUM·HYPERLINK·\t=1+1)만 ' 접두사
    exp = [["내용"]] + [[(s if s == "-2" else "'" + s)] for s in danger] + [["정상"]]
    check("CSV 다운로드: 수식성 5종은 앞에 ' 붙음 · 순수 음수 '-2'는 v24부터 그대로(-2)", got == exp, {"exp": exp, "got": got})
    check("CSV 일반 텍스트 '정상'은 그대로", got[-1][0] == "정상", got[-1][0])
    raw = Path(path).read_bytes().decode("utf-8-sig")
    check("CSV 원문에 =CMD·@SUM·HYPERLINK·+1+1가 수식 시작 형태로 남지 않음", "\n=CMD" not in raw and "\n+1+1" not in raw and "\n@SUM" not in raw and "\n=HYPERLINK" not in raw, raw[:120].replace("\r\n", " / "))


@scenario("08", "엑셀 정리", "완전히 빈 행·공백만 있는 행 + 상단 3줄 제목 행 자동 머리글 감지")
def sc08(page):
    reset_general(page)
    rows = [
        ["2026년 12월 주문 정리표"],
        ["작성일: 2026-12-29"],
        ["담당: 김명준"],
        ["", "   ", ""],
        ["주문번호", "고객명", "금액"],
        ["A-1", "김민수", 10000],
        ["", "       ", ""],
        ["A-2", "이서연", 20000],
        ["   ", "", "   "],
        ["A-3", "박지훈", 30000],
    ]
    f = write_xlsx("title3_rows.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "title3_rows.xlsx")
    page.wait_for_timeout(150)

    headers = [t["text"] for t in page.eval_on_selector_all("#xlPreviewTable thead th", "els => els.map(e => ({ text: e.textContent.trim() }))")][1:]
    sub = page.inner_text("#xlFileSub").strip()
    check("상단 3줄 제목 행 자동 머리글 감지 → 머리글 [주문번호, 고객명, 금액] · 3행 × 3열",
          headers == ["주문번호", "고객명", "금액"] and sub == "시트 1개 · 3행 × 3열",
          {"exp_headers": ["주문번호", "고객명", "금액"], "actual_headers": headers, "actual_sub": sub})
    # 빈 행(완전 공백 + 공백만 있는 행) 처리 — v7 머리글 자동 감지와 같은 규칙으로 업로드 단계에서 이미 제거됩니다
    page.evaluate("document.getElementById('toast').textContent = ''")
    page.click("#xlBlankRowsBtn")
    page.wait_for_timeout(150)
    toast = page.inner_text("#toast")
    rows_after = page.inner_text("#xlStatRows").strip()
    check("빈 행 자동 제거: 완전 공백 + 공백만 있는 행이 모두 제거되어 3행 유지", rows_after == "3" and "빈 행이 없습니다" in toast,
          {"toast": toast, "rows_after": rows_after})

    # 비교 파일 B 경로(readTableFile)에서는 머리글 자동 감지가 동작하는지 교차 확인
    accept_reset(page)
    page.wait_for_timeout(20)
    page.evaluate("document.getElementById('cmpFold').open = true")
    page.set_input_files("#cmpFileInput", str(f))
    wait_note(page, "cmpFileNote", "title3_rows.xlsx")
    page.wait_for_timeout(120)
    note = page.inner_text("#cmpFileNote").strip()
    check("(교차) 비교 파일 B 경로는 같은 파일에서 머리글 자동 감지 → 3행 × 3열", "(3행 × 3열)" in note, note)


@scenario("09", "엑셀 정리", "피벗 요약: 빈 그룹명 제외, 음수 환불 포함 합계·비중 100%")
def sc09(page):
    reset_general(page)
    rows = [
        ["구분", "금액", "비고"],
        ["식품", 120000, ""],
        ["", 50000, "빈 그룹명"],
        ["식품", -20000, "환불"],
        ["음료", 80000, ""],
        ["음료", 0, "0원"],
        ["   ", 10000, "공백 그룹명"],
        ["의류", 50000, ""],
        ["의류", -50000, "환불"],
        ["잡화", 30000, ""],
    ]
    f = write_xlsx("pivot_refund.xlsx", rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", "pivot_refund.xlsx")
    page.wait_for_timeout(150)
    page.evaluate("document.getElementById('pivotFold').open = true")
    page.select_option("#pivotKeySel", "0")
    page.select_option("#pivotKey2Sel", "-1")
    page.select_option("#pivotValSel", "1")
    page.wait_for_timeout(150)
    pr = table_rows(page, "#pivotResult table")

    exp_groups = {
        "식품": ["2", "100,000", "50,000", "47.6%"],
        "음료": ["2", "80,000", "40,000", "38.1%"],
        "잡화": ["1", "30,000", "30,000", "14.3%"],
        "의류": ["2", "0", "0", "0%"],
    }
    by = {r[0]: r[1:] for r in pr}
    check("빈 그룹명(빈칸·공백) 제외 → 4묶음", len(pr) == 4 and set(by.keys()) == set(exp_groups.keys()), [r[0] for r in pr])
    check("음수 환불 반영 합계: 식품 100,000 / 음료 80,000 / 의류 0 / 잡화 30,000",
          all(by.get(g, [None, None])[1] == v[1] for g, v in exp_groups.items()), by)
    check("건수·평균: 식품 50,000 · 음료 40,000(0원 포함 2건) · 의류 0", all(by.get(g, [None, None, None])[:3] == v[:3] for g, v in exp_groups.items()), by)
    check("비중 합계 100.0% (47.6 + 38.1 + 14.3 + 0)", round(sum(float(by[g][3].rstrip('%')) for g in by), 1) == 100.0, {g: by[g][3] for g in by})
    check("표 어디에도 NaN/Infinity 없음", not BAD_TEXT_RE.search(" ".join(" ".join(r) for r in pr)), pr)

    name, path = download(page, "#pivotDlXlsx", "09pivot")
    xr = xl_rows(path)
    check("피벗 .xlsx 다운로드 그룹별요약.xlsx · 합계 행(건수 7 · 합계 210,000 · 비중 100)",
          name == "그룹별요약.xlsx" and xr[0] == ["그룹", "건수", "합계", "평균", "비중(%)"]
          and xr[-2] == ["합계", 7, 210000, None, 100],
          {"name": name, "last": xr[-2] if len(xr) >= 2 else None})


@scenario("10", "엑셀 정리", "두 파일 비교: 공백/대소문자 차이, B만 있는 행, 빈 키 행 무시")
def sc10(page):
    reset_general(page)
    a_rows = [
        ["주문번호", "고객명", "금액"],
        ["A-001", "김", 10000],
        [" a-002 ", "이", 20000],
        ["A-003", "박", 30000],
        ["", "빈키", 0],
        ["   ", "공백키", 0],
        ["A-004", "최", 40000],
        ["A-005", "정", 50000],
    ]
    b_rows = [
        ["주문번호", "메모"],
        ["a-001 ", "공백·대소문자 차이"],
        ["A-002", "공백만 차이"],
        ["A-003", "동일"],
        ["A-999", "B에만 있음"],
        ["", "빈키"],
        ["B-001", "B에만 있음2"],
        ["A-005", "동일2"],
    ]
    fa = write_xlsx("compare_A.xlsx", a_rows)
    fb = write_xlsx("compare_B.xlsx", b_rows)
    page.set_input_files("#xlFileInput", str(fa))
    wait_text_in(page, "#xlFileName", "compare_A.xlsx")
    page.wait_for_timeout(150)
    page.evaluate("document.getElementById('cmpFold').open = true")
    page.set_input_files("#cmpFileInput", str(fb))
    wait_note(page, "cmpFileNote", "compare_B.xlsx")
    page.wait_for_timeout(120)
    page.select_option("#cmpASel", "0")
    page.select_option("#cmpBColSel", "0")
    if not page.is_checked("#cmpIgnoreSpace"):
        page.check("#cmpIgnoreSpace")
    page.click("#cmpRunBtn")
    page.wait_for_timeout(150)

    def stats():
        return (page.inner_text("#cmpStatCommon").strip(), page.inner_text("#cmpStatA").strip(), page.inner_text("#cmpStatB").strip())

    s1 = stats()
    check("공백·대소문자 무시 ON: 공통 4 · A만 1 · B만 2", s1 == ("4", "1", "2"), s1)
    rs = table_rows(page, "#cmpResult table")
    a_only = [r[1] for r in rs if r[0] == "A만"]
    b_only = [r[1] for r in rs if r[0] == "B만"]
    check("A만 = A-004 · B만 = A-999, B-001", a_only == ["A-004"] and sorted(b_only) == ["A-999", "B-001"], {"a_only": a_only, "b_only": b_only})
    check("빈 키 행(빈칸·공백)은 양쪽 모두 결과에서 무시", all(r[1] not in ("", "빈키", "공백키") for r in rs) and len(rs) == 7, [r[:2] for r in rs])

    page.uncheck("#cmpIgnoreSpace")
    page.click("#cmpRunBtn")
    page.wait_for_timeout(150)
    s2 = stats()
    check("공백·대소문자 무시 OFF: 공통 2 (A-003, A-005) · A만 3 · B만 4", s2 == ("2", "3", "4"), s2)

    name, path = download(page, "#cmpDlXlsx", "10cmp")
    wb = openpyxl.load_workbook(path)
    sr = xl_rows(path, "비교요약")
    check("비교 결과 .xlsx 두파일비교_결과.xlsx · 시트 4장 [비교요약,공통,A만,B만]",
          name == "두파일비교_결과.xlsx" and wb.sheetnames == ["비교요약", "공통", "A만", "B만"], (name, wb.sheetnames))
    check("비교요약 시트 수치 일치: 공통 2 · A만 3 · B만 4", sr[1][1] == 2 and sr[2][1] == 3 and sr[3][1] == 4, sr[:4])


# ------------------------------------------------------------------
# 📦 2. 셀러 주문통합·마진 탭 (10개)
# ------------------------------------------------------------------
def seller_map(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#sellerMapList select[data-seller-field]')).map(s => ({ file: Number(s.getAttribute('data-seller-file')), field: s.getAttribute('data-seller-field'), value: Number(s.value), text: (s.options[s.selectedIndex] ? s.options[s.selectedIndex].text : '') }))"""
    )


def seller_map_dict(page):
    return {(m["file"], m["field"]): m["value"] for m in seller_map(page)}


def seller_order_rows(page):
    return table_rows(page, "#sellerOrderTable")


def set_cost(page, key, value):
    page.evaluate(
        """([key, value]) => {
            const inp = Array.from(document.querySelectorAll('#sellerCostTable input[data-cost-product]')).find(i => i.getAttribute('data-cost-product') === key);
            if (!inp) throw new Error('cost input not found: ' + key);
            inp.value = String(value);
            inp.dispatchEvent(new Event('input', { bubbles: true }));
        }""",
        [key, value],
    )
    page.wait_for_timeout(90)


def cost_states(page):
    return page.evaluate(
        """() => Array.from(document.querySelectorAll('#sellerCostTable tbody tr')).map(tr => {
            const inp = tr.querySelector('input[data-cost-product]');
            const b = tr.querySelector('.js-cost-state');
            return { key: inp ? inp.getAttribute('data-cost-product') : '', badge: b ? b.textContent.trim() : '', placeholder: inp ? inp.placeholder : '', value: inp ? inp.value : '' };
        })"""
    )


@scenario("11", "셀러", "스마트스토어 + 쿠팡 + 11번가 3개 파일 동시 업로드(열 이름·순서 다름)")
def sc11(page):
    reset_seller(page)
    f1 = write_xlsx("스마트스토어_주문.xlsx", [
        ["주문번호", "주문일시", "주문자명", "수취인명", "수취인전화번호", "수취인주소", "상품명", "옵션정보", "수량", "결제금액", "배송메모"],
        ["2026122900001", "2026-12-29 10:12", "김명준", "김명준", "010-1234-5678", "경기도 시흥시 배곧동 123-4, 101호", "무선마우스", "블랙", 2, 38000, "문 앞에 놔주세요"],
        ["2026122900002", "2026-12-29 11:03", "이서연", "이서연", "010-2345-6789", "서울특별시 마포구 월드컵북로 12, 3층", "기계식키보드", "청축", 1, 89000, ""],
        ["2026122900003", "2026-12-29 13:40", "김명준", "박영희", "010-5555-6666", "부산광역시 해운대구 센텀중앙로 79 5층", "웹캠", "", 1, 32000, "선물"],
    ])
    f2 = write_xlsx("쿠팡_주문.xlsx", [
        ["주문ID", "배송받는분", "배송지", "연락처", "상품", "구매수량", "판매가", "매입단가"],
        ["1001-0001", "최유진", "대구광역시 수성구 동대구로 100", "010-6666-7777", "노트북거치대", 1, 24000, 11000],
        ["1001-0002", "정하윤", "서울특별시 송파구 올림픽로 300 12층", "010-7777-8888", "기계식키보드", 1, 99000, 52000],
    ])
    f3 = write_xlsx("11번가_주문.xlsx", [
        ["상품주문번호", "주문자", "휴대폰", "배송주소", "상품명", "선택옵션", "개수", "주문금액", "요청사항"],
        ["11-001", "한지민", "010-8888-9999", "인천광역시 연수구 송도과학로 32", "무선마우스", "화이트", 1, 19000, ""],
        ["11-002", "오세훈", "010-9999-0000", "경기도 성남시 분당구 판교역로 235", "USB허브", "", 2, 42000, "부재시 경비실"],
    ])
    page.set_input_files("#sellerFileInput", [str(f1), str(f2), str(f3)])
    wait_note(page, "sellerFileNote", "주문서 3개")
    page.wait_for_timeout(150)
    check("3개 파일 통합: 주문서 3개 · 7건을 한 표로", page.inner_text("#sellerFileNote").strip() == "주문서 3개 · 7건을 한 표로 합쳤습니다.", page.inner_text("#sellerFileNote"))
    check("통계: 주문 7건 · 파일 3개", page.inner_text("#sellerStatOrders").strip() == "7" and page.inner_text("#sellerStatFiles").strip() == "3", (page.inner_text("#sellerStatOrders"), page.inner_text("#sellerStatFiles")))

    md = seller_map_dict(page)
    exp_map = {
        (0, "orderNo"): 0, (0, "name"): 3, (0, "addr"): 5, (0, "phone"): 4, (0, "product"): 6, (0, "option"): 7, (0, "qty"): 8, (0, "amount"): 9, (0, "cost"): -1, (0, "memo"): 10,
        (1, "orderNo"): 0, (1, "name"): 1, (1, "addr"): 2, (1, "phone"): 3, (1, "product"): 4, (1, "option"): -1, (1, "qty"): 5, (1, "amount"): 6, (1, "cost"): 7, (1, "memo"): -1,
        (2, "orderNo"): 0, (2, "name"): 1, (2, "addr"): 3, (2, "phone"): 2, (2, "product"): 4, (2, "option"): 5, (2, "qty"): 6, (2, "amount"): 7, (2, "cost"): -1, (2, "memo"): 8,
    }
    bad = {f"{k[0]}:{k[1]}": {"exp": v, "got": md.get(k)} for k, v in exp_map.items() if md.get(k) != v}
    check("열 자동 인식: 3개 파일의 10개 열 매핑이 모두 정확", not bad, bad)

    orows = seller_order_rows(page)
    gift = next((r for r in orows if len(r) > 3 and r[2] == "2026122900003"), None)
    check("스마트스토어 선물 주문: 수취인은 '박영희'(주문자명 김명준이 아님)", gift is not None and gift[3] == "박영희", gift)
    check("통합 주문 7건 표시", len(orows) == 7, len(orows))

    rev = 343000
    cost = 147000
    fee = rev * 0.05
    ship = 7 * 2500
    vat = rev * 10 / 110
    profit = rev - fee - ship - cost - vat
    margin = profit / rev * 100
    got = {
        "rev": page.inner_text("#sellerCalcRevenue").strip(), "fee": page.inner_text("#sellerCalcFee").strip(),
        "ship": page.inner_text("#sellerCalcShip").strip(), "cost": page.inner_text("#sellerCalcCost").strip(),
        "vat": page.inner_text("#sellerCalcVat").strip(), "profit": page.inner_text("#sellerCalcProfit").strip(),
        "margin": page.inner_text("#sellerStatMargin").strip(),
    }
    exp = {"rev": fmt_won(rev), "fee": fmt_won(fee), "ship": fmt_won(ship), "cost": fmt_won(cost), "vat": fmt_won(vat), "profit": fmt_won(profit), "margin": f"{margin:.1f}"}
    check("매출·수수료·배송비·원가·부가세·순수익·마진율 정확 (쿠팡 매입단가 우선 + 나머지 건당 12,000원)", got == exp, {"exp": exp, "got": got})
    check("원가 안내: 원가 열 2건 + 1개당 원가 5건", "원가 열이 있는 주문 2건은 그 단가로" in page.inner_text("#sellerCostNote") and "나머지 5건은 위 ‘원가(1개당)’ × 수량으로 계산했습니다" in page.inner_text("#sellerCostNote"), page.inner_text("#sellerCostNote"))


@scenario("12", "셀러", "함정: 동일 수취인·표기차 주소는 합배송 vs 다른 호수(201/202)는 미합배송")
def sc12(page):
    reset_seller(page)
    f = write_xlsx("seller_addr_units.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["S-1", "김민수", "010-1111-2222", "경기도 시흥시 배곧동 123-4, 101동 201호", "무선마우스", 1, 30000],
        ["S-2", "김민수", "010-1111-2222", "경기도 시흥시 배곧동 1234 101동201호", "USB허브", 1, 20000],
        ["S-3", "김민수", "010-3333-4444", "경기도 시흥시 배곧동 123-4, 101동 202호", "마우스패드", 1, 12000],
        ["S-4", "이영희", "010-4444-5555", "서울특별시 강남구 테헤란로 152 8층", "웹캠", 1, 32000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "4건")
    page.wait_for_timeout(150)
    rows = seller_order_rows(page)
    badges = [r[9] for r in rows]
    check("표기차(123-4, 쉼표 vs 1234) 주소 2건은 합배송 후보로 묶임", badges[:2] == ["합배송 후보", "합배송 후보"], badges)
    check("함정: 101동 202호는 합배송 후보 아님(미합배송)", badges[2] == "—", badges[2] if len(badges) > 2 else None)
    check("합배송 1묶음 · 2건 50,000원 (김민수)", page.inner_text("#sellerStatDup").strip() == "2" and "1묶음" in page.inner_text("#sellerGroupSummary") and "50,000원" in page.inner_text("#sellerGroupList"), page.inner_text("#sellerGroupSummary"))
    check("추가 합배송 후보 0묶음 (202호는 전화 뒷4자리도 다름)", page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.length") == 0)
    check("절약 배송비 2,500원 (1건 절약)", "합배송 예상 절약 배송비 2,500원" in page.inner_text("#sellerShipSaving"), page.inner_text("#sellerShipSaving"))


@scenario("13", "셀러", "함정: 전화 뒷4자리 같지만 완전히 다른 지역 주소 → 추가 합배송 후보 아님")
def sc13(page):
    reset_seller(page)
    f = write_xlsx("seller_far_addr.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["T-1", "박영희", "010-7777-3333", "서울특별시 강남구 테헤란로 152 8층", "웹캠", 1, 32000],
        ["T-2", "박영희", "010-7777-3333", "부산광역시 해운대구 센텀중앙로 79 5층", "마우스패드", 1, 12000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "2건")
    page.wait_for_timeout(150)
    rows = seller_order_rows(page)
    check("전화 끝 3333 동일·다른 지역 → 합배송 후보 0", page.inner_text("#sellerStatDup").strip() == "0" and [r[9] for r in rows] == ["—", "—"], [r[9] for r in rows])
    check("추가 합배송 후보 0묶음 · 안내 문구 빈칸", page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.length") == 0 and page.evaluate("document.getElementById('sellerSimilarSaveNote').textContent.trim()") == "")
    check("절약 배송비 0원 (합배송 묶음 없음)", "합배송 예상 절약 배송비 0원" in page.inner_text("#sellerShipSaving"), page.inner_text("#sellerShipSaving"))


@scenario("14", "셀러", "함정: 전화 뒷4자리 + 주소 유사도 ≥85% 가족 주문 → 추가 합배송 후보 감지")
def sc14(page):
    reset_seller(page)
    f = write_xlsx("seller_family_sim.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["F-1", "김민수", "010-1234-5678", "경기도 시흥시 배곧동 123-4 101호", "무선마우스", 1, 30000],
        ["F-2", "김민수(가족)", "010-9999-5678", "경기도 시흥시 배곧동 123-4 101호", "USB허브", 1, 20000],
        ["F-3", "박영희", "010-2222-3333", "서울특별시 강남구 테헤란로 152 8층", "웹캠", 1, 32000],
        ["F-4", "박영희", "010-4444-3333", "서울특별시 강남구 테헤란로 152 9층", "마우스패드", 1, 12000],
        ["F-5", "이철수", "010-5555-0000", "부산광역시 해운대구 센텀중앙로 79 5층", "키보드", 1, 45000],
        ["F-6", "최영미", "010-6666-0000", "대구광역시 수성구 동대구로 100 3층", "거치대", 1, 18000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "6건")
    page.wait_for_timeout(150)
    sim = page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.map(e => e.textContent.replace(/\\s+/g,' ').trim())")
    rows = seller_order_rows(page)
    badges = [r[9] for r in rows]
    check("추가 합배송 후보 2묶음", len(sim) == 2, sim)
    check("후보 1: 김민수·김민수(가족) — 전화 끝 5678 · 주소 유사 100% · 2건 · 50,000원",
          len(sim) == 2 and "김민수 · 김민수(가족)" in sim[0] and "전화 끝 5678" in sim[0] and "주소 유사 100%" in sim[0] and "2건 · 50,000원" in sim[0], sim[0] if sim else None)
    check("후보 2: 박영희 8층↔9층 — 전화 끝 3333 · 주소 유사 93% · 2건 · 44,000원",
          len(sim) == 2 and "박영희" in sim[1] and "전화 끝 3333" in sim[1] and "주소 유사 93%" in sim[1] and "2건 · 44,000원" in sim[1], sim[1] if len(sim) == 2 else None)
    check("상태 배지: 추가 합배송 후보 4건 · 나머지 2건 —", badges == ["추가 합배송 후보", "추가 합배송 후보", "추가 합배송 후보", "추가 합배송 후보", "—", "—"], badges)
    check("확정 합배송 0 · 추가 후보 확정 시 최대 5,000원 더 절약 안내", page.inner_text("#sellerStatDup").strip() == "0" and "추가 합배송 후보 2묶음(4건) 확정 시 최대 5,000원 더 절약" in page.inner_text("#sellerSimilarSaveNote"), page.inner_text("#sellerSimilarSaveNote"))


@scenario("15", "셀러", "함정: 반품/취소 음수 금액(-35,000원) 포함 매출·순수익·부가세 정합성")
def sc15(page):
    reset_seller(page)
    f = write_xlsx("seller_returns.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["R-1", "김철수", "010-1111-0001", "서울시 중구 세종대로 1", "무선마우스", 2, "120,000원"],
        ["R-2", "이영희", "010-1111-0002", "서울시 중구 세종대로 2", "무선마우스", 1, "80,000원"],
        ["R-3", "박민수", "010-1111-0003", "서울시 중구 세종대로 3", "무선마우스", 1, "-35,000원"],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "3건")
    page.wait_for_timeout(150)
    rows = seller_order_rows(page)
    check("음수 금액 -35,000원 파싱 · 3건 모두 주문으로 포함", len(rows) == 3 and rows[2][8] == "-35,000", [r[8] for r in rows])
    rev = 120000 + 80000 - 35000
    fee = rev * 0.05
    ship = 3 * 2500
    cost = 4 * 12000
    vat = rev * 10 / 110
    profit = rev - fee - ship - cost - vat
    margin = profit / rev * 100
    got = {
        "rev": page.inner_text("#sellerCalcRevenue").strip(), "fee": page.inner_text("#sellerCalcFee").strip(),
        "ship": page.inner_text("#sellerCalcShip").strip(), "cost": page.inner_text("#sellerCalcCost").strip(),
        "vat": page.inner_text("#sellerCalcVat").strip(), "profit": page.inner_text("#sellerCalcProfit").strip(),
        "margin": page.inner_text("#sellerStatMargin").strip(),
    }
    exp = {"rev": fmt_won(rev), "fee": fmt_won(fee), "ship": fmt_won(ship), "cost": fmt_won(cost), "vat": fmt_won(vat), "profit": fmt_won(profit), "margin": f"{margin:.1f}"}
    check("매출 165,000 · 수수료 8,250 · 배송비 7,500 · 원가 48,000 · 부가세 15,000 · 순수익 86,250 · 마진 52.3%", got == exp, {"exp": exp, "got": got})
    ptable = table_rows(page, "#sellerProductTable")
    check("상품별 요약도 음수 반영: 무선마우스 3건 · 수량 4 · 매출 165,000 · 순수익 86,250",
          len(ptable) == 1 and ptable[0][1:4] == ["3", "4", "165,000"] and ptable[0][7] == "86,250", ptable)
    check("계산식 문구(v8): 매출 165,000원 − … = 예상 순이익 86,250원 · 세무 정산 아님",
          "매출 165,000원 − 수수료 8,250 − 배송비 7,500 − 원가 48,000 − 부가세 15,000 = 예상 순이익 86,250원" in page.inner_text("#sellerMarginNote") and "세무 정산 아님" in page.inner_text("#sellerMarginNote") and "진짜 순수익" not in page.inner_text('[data-panel="seller"]'), page.inner_text("#sellerMarginNote"))


@scenario("16", "셀러", "부가세 포함가 vs 별도가 + 수수료율 0% vs 12% + 원 단위 반올림(소수점 0건)")
def sc16(page):
    reset_seller(page)
    f = write_xlsx("seller_vat_fee.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["V-1", "홍길동", "010-2222-0001", "서울시 강남구 테헤란로 1", "상품A", 1, "12,345"],
        ["V-2", "홍길순", "010-2222-0002", "서울시 강남구 테헤란로 2", "상품A", 1, "23,457"],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "2건")
    page.wait_for_timeout(120)
    fill(page, "#sellerUnitCost", "1000")
    fill(page, "#sellerFeeRate", "0")
    page.wait_for_timeout(120)
    rev = 35802
    vat_a = rev * 10 / 110
    profit_a = rev - 0 - 5000 - 2000 - vat_a
    ga = {"rev": page.inner_text("#sellerCalcRevenue").strip(), "fee": page.inner_text("#sellerCalcFee").strip(), "ship": page.inner_text("#sellerCalcShip").strip(), "cost": page.inner_text("#sellerCalcCost").strip(), "vat": page.inner_text("#sellerCalcVat").strip(), "profit": page.inner_text("#sellerCalcProfit").strip()}
    ea = {"rev": "35,802", "fee": "0", "ship": "5,000", "cost": "2,000", "vat": fmt_won(vat_a), "profit": fmt_won(profit_a)}
    check("포함가·수수료 0%: 부가세 3,255 (3,254.7 반올림) · 순수익 25,547", ga == ea, {"exp": ea, "got": ga})
    check("포함가 금액 정합성: 매출 − 수수료 − 배송비 − 원가 − 부가세 = 순수익", 35802 - 0 - 5000 - 2000 - 3255 == 25547, (ga, page.inner_text("#sellerMarginNote")))

    fill(page, "#sellerFeeRate", "12")
    page.select_option("#sellerVatMode", "excluded")
    page.wait_for_timeout(150)
    fee_b = rev * 0.12
    vat_b = rev * 0.10
    profit_b = rev - fee_b - 5000 - 2000 - vat_b
    gb = {"rev": page.inner_text("#sellerCalcRevenue").strip(), "fee": page.inner_text("#sellerCalcFee").strip(), "ship": page.inner_text("#sellerCalcShip").strip(), "cost": page.inner_text("#sellerCalcCost").strip(), "vat": page.inner_text("#sellerCalcVat").strip(), "profit": page.inner_text("#sellerCalcProfit").strip(), "margin": page.inner_text("#sellerStatMargin").strip()}
    eb = {"rev": "35,802", "fee": fmt_won(fee_b), "ship": "5,000", "cost": "2,000", "vat": fmt_won(vat_b), "profit": fmt_won(profit_b), "margin": f"{profit_b/rev*100:.1f}"}
    check("별도가·수수료 12%: 수수료 4,296 · 부가세 3,580 · 순수익 20,926 · 마진 58.4%", gb == eb, {"exp": eb, "got": gb})
    check("별도가 금액 정합성: 35,802 − 4,296 − 5,000 − 2,000 − 3,580 = 20,926", 35802 - 4296 - 5000 - 2000 - 3580 == 20926)

    txt = " ".join(page.eval_on_selector_all("#sellerResult .calc-item strong, #sellerProductTable tbody td", "els => els.map(e => e.textContent.trim())"))
    money_cells = page.eval_on_selector_all("#sellerResult .calc-item strong, #sellerProductTable tbody td:nth-child(4), #sellerProductTable tbody td:nth-child(5), #sellerProductTable tbody td:nth-child(6), #sellerProductTable tbody td:nth-child(7), #sellerProductTable tbody td:nth-child(8)", "els => els.map(e => e.textContent.trim())")
    check("화면 금액에 소수점 0건 (원 단위 정수)", all("." not in t for t in money_cells), money_cells)

    name, path = download(page, "#sellerDlSettleXlsx", "16settle")
    wb = openpyxl.load_workbook(path)
    sr = xl_rows(path, "정산요약")
    pr = xl_rows(path, "상품별")
    check("정산 요약 .xlsx: 시트 3장 [정산요약,상품별,통합주문]", name == "셀러_정산요약.xlsx" and wb.sheetnames == ["정산요약", "상품별", "통합주문"], (name, wb.sheetnames))
    exp_rows = [
        ["항목", "금액(원)"], ["매출", 35802], ["수수료 (12%)", 4296], ["배송비", 5000], ["원가", 2000], ["부가세 (10%)", 3580], ["예상 순이익 (세무 정산 아님)", 20926], ["마진율(%)", "58.4"],
    ]
    check("정산요약 금액이 모두 정확한 정수 (매출 35,802 · 수수료 4,296 · 배송비 5,000 · 원가 2,000 · 부가세 3,580 · 순수익 20,926 · 마진 58.4)",
          sr[:8] == exp_rows, sr[:8])
    int_ok = all(isinstance(v, (int, float)) and float(v).is_integer() for row in sr[1:7] for v in row[1:2]) and all(isinstance(v, (int, float)) and float(v).is_integer() for row in pr[1:] for v in row[3:8])
    check("정산요약·상품별 금액 셀 전부 정수형 (소수점 0건)", int_ok, {"summary": sr[1:7], "product": pr[1:]})
    check("상품별 시트: 상품A 2건 · 수량 2 · 매출 35,802 · 원가 2,000 · 순수익 20,926 · 마진율 58.4", len(pr) == 2 and pr[1][:8] == ["상품A", 2, 2, 35802, 2000, 4296, 3580, 20926] and abs(float(pr[1][8]) - 58.4) < 1e-9, pr[1] if len(pr) > 1 else pr)


@scenario("17", "셀러", "옵션별 원가 + 상품명 폴백 + 원가 0원 명시 시 건당 원가로 덮어쓰지 않음")
def sc17(page):
    reset_seller(page)
    f = write_xlsx("seller_costmap.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션정보", "수량", "결제금액"],
        ["C-1", "김민수", "010-3000-0001", "서울시 마포구 월드컵북로 1", "무선마우스", "블랙", 2, 40000],
        ["C-2", "이서연", "010-3000-0002", "서울시 마포구 월드컵북로 2", "무선마우스", "화이트", 1, 20000],
        ["C-3", "박지훈", "010-3000-0003", "서울시 마포구 월드컵북로 3", "무선마우스", "레드", 1, 20000],
        ["C-4", "최유진", "010-3000-0004", "서울시 마포구 월드컵북로 4", "키보드", "", 1, 50000],
        ["C-5", "정하윤", "010-3000-0005", "서울시 마포구 월드컵북로 5", "마우스패드", "XL", 1, 5000],
        ["C-6", "강도윤", "010-3000-0006", "서울시 마포구 월드컵북로 6", "무선마우스", "", 1, 10000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "6건")
    page.wait_for_timeout(150)
    set_cost(page, "무선마우스 | 블랙", 8000)
    set_cost(page, "무선마우스", 5000)  # 옵션 없는 같은 상품 주문 행에서 상품명 공통 원가 입력
    set_cost(page, "무선마우스 | 레드", 0)  # 0원 명시
    set_cost(page, "키보드", 0)  # 0원 명시
    page.wait_for_timeout(120)
    cs = {c["key"]: c for c in cost_states(page)}
    check("옵션별 원가 적용: '무선마우스 | 블랙' → 원가표 적용(8000)", cs.get("무선마우스 | 블랙", {}).get("badge") == "원가표 적용" and cs.get("무선마우스 | 블랙", {}).get("value") == "8000", cs.get("무선마우스 | 블랙"))
    check("상품명 폴백: '무선마우스 | 화이트' → 공통 원가 적용 · placeholder '공통 5,000원'", cs.get("무선마우스 | 화이트", {}).get("badge") == "공통 원가 적용" and cs.get("무선마우스 | 화이트", {}).get("placeholder") == "공통 5,000원", cs.get("무선마우스 | 화이트"))
    check("0원 명시 옵션('무선마우스 | 레드') → 원가표 적용 · 값 0 (폴백·건당 원가로 덮어쓰지 않음)", cs.get("무선마우스 | 레드", {}).get("badge") == "원가표 적용" and cs.get("무선마우스 | 레드", {}).get("value") == "0", cs.get("무선마우스 | 레드"))
    check("0원 명시 상품('키보드') → 원가표 적용 · 값 0", cs.get("키보드", {}).get("badge") == "원가표 적용" and cs.get("키보드", {}).get("value") == "0", cs.get("키보드"))
    check("원가 미입력('마우스패드 | XL') → 1개당 원가(12,000원) 사용", cs.get("마우스패드 | XL", {}).get("badge") == "1개당 원가", cs.get("마우스패드 | XL"))

    cost = 8000 * 2 + 5000 * 1 + 0 * 1 + 0 * 1 + 12000 * 1 + 5000 * 1
    rev = 145000
    fee = rev * 0.05
    ship = 6 * 2500
    vat = rev * 10 / 110
    profit = rev - fee - ship - cost - vat
    g = {"rev": page.inner_text("#sellerCalcRevenue").strip(), "cost": page.inner_text("#sellerCalcCost").strip(), "profit": page.inner_text("#sellerCalcProfit").strip(), "margin": page.inner_text("#sellerStatMargin").strip()}
    e = {"rev": "145,000", "cost": fmt_won(cost), "profit": fmt_won(profit), "margin": f"{profit/rev*100:.1f}"}
    check("원가 합계 38,000 · 순수익 71,568 · 마진 49.4% (0원 원가 2건 반영)", g == e, {"exp": e, "got": g})
    check("원가 안내: 원가표 5건 + 1개당 원가 1건", "상품별 원가표 5건은 표의 원가로" in page.inner_text("#sellerCostNote") and "나머지 1건은 위 ‘원가(1개당)’ × 수량으로 계산했습니다" in page.inner_text("#sellerCostNote"), page.inner_text("#sellerCostNote"))
    saved = page.evaluate("() => { const s = JSON.parse(localStorage.getItem('doc-helper-settings-v1') || '{}'); return (s.seller && s.seller.costMap) || {}; }")
    check("localStorage costMap에 0원 원가까지 숫자 0으로 저장", saved.get("무선마우스 | 레드") == 0 and saved.get("키보드") == 0 and saved.get("무선마우스 | 블랙") == 8000 and saved.get("무선마우스") == 5000, saved)


@scenario("18", "셀러", "함정: 수량 0/빈칸 · 금액 0 · 150바이트 초과 긴 한글 상품명 CJ 양식 절단")
def sc18(page):
    reset_seller(page)
    long_prod = "가정용 초고속 무선 블루투스 듀얼 밴드 게이밍 마우스 충전식 인체공학 디자인 손목 보호 패드 세트 프리미엄 에디션 한정판 색상선택"
    assert len(long_prod.encode("utf-8")) > 150
    f = write_xlsx("seller_edge_qty.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션", "수량", "결제금액"],
        ["Q-1", "김민수", "010-4000-0001", "서울시 강남구 테헤란로 10", "무선마우스", "블랙", 0, 30000],
        ["Q-2", "이서연", "010-4000-0002", "서울시 강남구 테헤란로 20", "무선마우스", "화이트", "", 30000],
        ["Q-3", "박지훈", "010-4000-0003", "서울시 강남구 테헤란로 30", long_prod, "", 1, 0],
        ["Q-4", "최유진", "010-4000-0004", "서울시 강남구 테헤란로 40", "무선마우스", "블랙", 1, 25000],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "4건")
    page.wait_for_timeout(150)
    rows = seller_order_rows(page)
    qty_cells = [r[7] for r in rows]
    check("수량 0·빈칸 주문도 누락 없이 4건 · 수량은 1로 보정(0/NaN 없음)", len(rows) == 4 and qty_cells == ["1", "1", "1", "1"], qty_cells)
    check("금액 0원 주문(Q-3) 정상 유지 (매출 85,000 · 순수익 15,023)", page.inner_text("#sellerCalcRevenue").strip() == "85,000" and page.inner_text("#sellerCalcProfit").strip() == "15,023", (page.inner_text("#sellerCalcRevenue"), page.inner_text("#sellerCalcProfit")))
    panel_txt = page.inner_text('[data-panel="seller"]')
    check("셀러 화면·표 어디에도 NaN/Infinity/undefined 없음", not BAD_TEXT_RE.search(panel_txt), BAD_TEXT_RE.findall(panel_txt)[:3])

    page.select_option("#sellerCarrierSel", "cj")
    page.wait_for_timeout(100)
    name, path = download(page, "#sellerDlShipXlsx", "18cj")
    rows_x = xl_rows(path)
    q3 = next((r for r in rows_x if r and r[0] == "Q-3"), None)
    exp_tr = trunc_utf8(long_prod, 150)
    got_p = q3[6] if q3 else None
    check("CJ 양식 긴 한글 상품명 150바이트 이하로 절단", got_p is not None and got_p == exp_tr and len(got_p.encode("utf-8")) <= 150 and len(got_p.encode("utf-8")) > 145,
          {"exp_len": len(exp_tr.encode('utf-8')), "got_len": len(got_p.encode('utf-8')) if got_p else None, "eq": got_p == exp_tr})
    check("절단이 한글 글자 중간을 자르지 않음(유효 UTF-8 · 원문 접두사)", got_p is not None and long_prod.startswith(got_p), (got_p or "")[-12:])
    q1 = next((r for r in rows_x if r and r[0] == "Q-1"), None)
    check("CJ 양식 품목명 '무선마우스 블랙' · 내품수량 1 (수량 0 보정)", q1 is not None and q1[6] == "무선마우스 블랙" and q1[7] == 1, q1)


@scenario("19", "셀러", "CJ·로젠·한진 .xlsx 다운로드 후 openpyxl 열 이름·순서·앞자리 0 서식(@) 확인")
def sc19(page):
    reset_seller(page)
    f = write_xlsx("carrier_orders.xlsx", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "옵션", "수량", "결제금액", "배송메모"],
        ["00123", "김민수", "010-1234-5678", "서울시 강남구 테헤란로 1", "무선마우스", "블랙", 1, 30000, "문앞"],
        ["ORD-2", "이서연", "02-123-4567", "서울시 강남구 테헤란로 2", "키보드", "", 2, 50000, "경비실"],
        ["ORD-3", "박지훈", "+82 10-5555-6666", "부산광역시 해운대구 센텀중앙로 79 5층", "웹캠", "", 1, 32000, ""],
    ])
    page.set_input_files("#sellerFileInput", str(f))
    wait_note(page, "sellerFileNote", "3건")
    page.wait_for_timeout(150)

    # CJ
    page.select_option("#sellerCarrierSel", "cj")
    page.wait_for_timeout(80)
    name, path = download(page, "#sellerDlShipXlsx", "19cj")
    ws = xl_ws(path)
    cj_rows = xl_rows(path)
    cj_headers = ["고객주문번호", "받는분성명", "받는분전화번호", "받는분기타연락처", "받는분우편번호", "받는분주소(전체, 분할)", "품목명", "내품수량", "배송메세지1"]
    exp_cj = [
        ["00123", "김민수", "010-1234-5678", None, None, "서울시 강남구 테헤란로 1", "무선마우스 블랙", 1, "문앞"],
        ["ORD-2", "이서연", "02-123-4567", None, None, "서울시 강남구 테헤란로 2", "키보드", 2, "경비실"],
        ["ORD-3", "박지훈", "010-5555-6666", None, None, "부산광역시 해운대구 센텀중앙로 79 5층", "웹캠", 1, None],
    ]
    check("CJ .xlsx: 파일명 · 헤더 9열 순서 1:1 일치", name == "CJ대한통운_CNPLUS_대량발송.xlsx" and cj_rows[0] == cj_headers, (name, cj_rows[0] if cj_rows else None))
    check("CJ .xlsx: 3건 행 값 일치 (전화 010 형식 · +82 → 010 변환 포함)", cj_rows[1:] == exp_cj, cj_rows[1:])
    check("CJ .xlsx: 주문번호 00123 · 전화번호 셀 텍스트 서식 '@' (앞자리 0 유지)", ws["A2"].value == "00123" and ws["A2"].number_format == "@" and ws["C2"].value == "010-1234-5678" and ws["C2"].number_format == "@", (ws["A2"].value, ws["A2"].number_format, ws["C2"].value, ws["C2"].number_format))
    check("CJ .xlsx: 내품수량 숫자 셀은 '@' 아님 (General)", ws["H2"].value == 1 and ws["H2"].number_format == "General", (ws["H2"].value, ws["H2"].number_format))

    # 로젠·한진
    page.select_option("#sellerCarrierSel", "logen")
    page.wait_for_timeout(80)
    name, path = download(page, "#sellerDlShipXlsx", "19logen")
    ws = xl_ws(path)
    lg_rows = xl_rows(path)
    lg_headers = ["주문번호", "수하인명", "수하인전화", "수하인핸드폰", "수하인주소", "품목명", "수량", "배송메세지"]
    exp_lg = [
        ["00123", "김민수", None, "010-1234-5678", "서울시 강남구 테헤란로 1", "무선마우스 블랙", 1, "문앞"],
        ["ORD-2", "이서연", "02-123-4567", None, "서울시 강남구 테헤란로 2", "키보드", 2, "경비실"],
        ["ORD-3", "박지훈", None, "010-5555-6666", "부산광역시 해운대구 센텀중앙로 79 5층", "웹캠", 1, None],
    ]
    check("로젠·한진 .xlsx: 파일명 · 헤더 8열 순서 일치", name == "로젠한진_대량발송.xlsx" and lg_rows[0] == lg_headers, (name, lg_rows[0] if lg_rows else None))
    check("로젠·한진 .xlsx: 휴대폰은 수하인핸드폰 · 유선(02)은 수하인전화로 분리", lg_rows[1:] == exp_lg, lg_rows[1:])
    check("로젠·한진 .xlsx: 주문번호·핸드폰·유선전화 '@' 서식", ws["A2"].number_format == "@" and ws["D2"].number_format == "@" and ws["C3"].value == "02-123-4567" and ws["C3"].number_format == "@", (ws["A2"].number_format, ws["D2"].number_format, ws["C3"].number_format))

    # 범용
    page.select_option("#sellerCarrierSel", "generic")
    page.wait_for_timeout(80)
    name, path = download(page, "#sellerDlShipXlsx", "19gen")
    ws = xl_ws(path)
    gen_rows = xl_rows(path)
    gen_headers = ["받는사람", "전화번호", "주소", "상품명", "옵션", "수량", "주문번호", "배송메모", "출처", "합배송/중복"]
    check("범용 .xlsx: 파일명 · 헤더 10열 순서 일치", name == "통합발송_양식.xlsx" and gen_rows[0] == gen_headers, (name, gen_rows[0] if gen_rows else None))
    check("범용 .xlsx: 1행 값(출처=carrier_orders.xlsx · 합배송/중복 빈칸) · 주문번호/전화번호 '@'",
          gen_rows[1] == ["김민수", "010-1234-5678", "서울시 강남구 테헤란로 1", "무선마우스", "블랙", 1, "00123", "문앞", "carrier_orders.xlsx", None]
          and ws["G2"].number_format == "@" and ws["B2"].number_format == "@",
          gen_rows[1] if len(gen_rows) > 1 else None)


@scenario("20", "셀러", "리포트 카드 Canvas PNG 생성 + NaN/undefined 텍스트 없음")
def sc20(page):
    # #19의 셀러 데이터를 그대로 사용
    model = page.evaluate("() => { const m = window.__docHelper.reportModel('seller'); return m ? JSON.parse(JSON.stringify(m)) : null; }")
    bad = scan_bad(model)
    check("reportModel('seller') 생성 · 제목·통계 8개·섹션 포함", model is not None and "셀러 주문통합" in model.get("title", "") and len(model.get("stats", [])) == 8 and len(model.get("sections", [])) >= 2,
          model.get("title") if model else None)
    check("리포트 모델 문자열에 NaN/undefined/Infinity/null 0건", len(bad) == 0, bad[:3])
    check("모델 수치가 #19 데이터와 일치 (주문 3건 · 매출 112,000원)", any(s["value"] == "3건" for s in model["stats"]) and any(s["value"] == "112,000원" for s in model["stats"]), [s["value"] for s in model["stats"]])

    page.evaluate("""() => {
        if (!window.__fillPatched) {
            window.__fillPatched = true;
            window.__origFillText = CanvasRenderingContext2D.prototype.fillText;
            CanvasRenderingContext2D.prototype.fillText = function(text) { window.__drawn.push(String(text)); return window.__origFillText.apply(this, arguments); };
        }
        window.__drawn = [];
    }""")
    name, path = download(page, "#sellerReportPng", "20card")
    sig, size, w, h = png_info(path)
    drawn = page.evaluate("() => window.__drawn.slice()")
    today_js = page.evaluate("(() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); })()")
    check("PNG 파일명 report-card-YYYY-MM-DD.png · PNG 시그니처 · 10KB 초과", name == f"report-card-{today_js}.png" and sig and size > 10240, (name, sig, size))
    check("리포트 카드 2x 해상도 (폭 1600px · 높이 1000px 초과)", w == 1600 and h > 1000, (w, h))
    check("Canvas에 실제 그려진 텍스트에 NaN/undefined/Infinity 없음", len(drawn) > 10 and not any(BAD_TEXT_RE.search(t) for t in drawn), [t for t in drawn if BAD_TEXT_RE.search(t)][:3])
    check("Canvas에 제목·워터마크·주요 수치가 그려짐", any("셀러 주문통합" in t for t in drawn) and any("엑셀싹 · 내 기기 로컬 처리" in t for t in drawn) and "112,000원" in drawn, {"title": drawn[:2], "has_watermark": any("내 기기 로컬 처리" in t for t in drawn)})
    check("#20 동안 콘솔 오류 0 · pageerror 0", len(CONSOLE_ERRORS) == CUR["c0"] and len(PAGE_ERRORS) == CUR["p0"], (CONSOLE_ERRORS[CUR["c0"]:], PAGE_ERRORS[CUR["p0"]:]))


# ------------------------------------------------------------------
# 🏫 3. 학원·PT 청구·미납 탭 (10개)
# ------------------------------------------------------------------
def upload_students(page, path, expect_count):
    page.set_input_files("#acadFileInput", str(path))
    wait_note(page, "acadFileNote", f"{expect_count}명")
    page.wait_for_timeout(150)


def upload_bank(page, path):
    page.set_input_files("#acadBankInput", str(path))
    wait_note(page, "acadBankNote", path.name if hasattr(path, "name") else str(path))
    page.wait_for_timeout(150)


def acad_stat(page, id_):
    return page.inner_text("#" + id_).strip()


def acad_fuzzy_badge(row):
    for b in row["badges"]:
        if "유사매칭" in b["text"]:
            return b
    return None


def bank_title_rows(title1, title2, title3, header, *data_rows):
    return [[title1], [title2], [title3], ["", "", "", "", "", ""], header] + list(data_rows)


@scenario("21", "학원", "상단 제목 3줄 + 빈 줄 섞인 국민·신한·우리·카카오 은행 .xlsx 헤더 자동 인식")
def sc21(page):
    reset_academy(page)
    st = write_xlsx("acad_bank_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-2222-1111", 300000, 0],
        ["박지훈", "박미경", "010-3333-4444", 300000, 0],
        ["최유진", "최수진", "010-4444-5555", 350000, 0],
        ["강도윤", "강현주", "010-6666-7777", 300000, 0],
    ])
    upload_students(page, st, 4)
    specs = [
        ("kb_bank.xlsx", ["거래일시", "적요", "보낸분/받는분", "입금(원)", "출금(원)", "잔액"], ["2026-12-26 10:00", "이체", "이정은", 300000, 0, 1000000],
         "자동 인식한 열 — 입금일시 ← 거래일시 · 입금자명 ← 보낸분/받는분 · 입금액 ← 입금(원) · 적요 ← 적요", "300,000", "김서연"),
        ("shinhan_bank.xlsx", ["거래일", "적요", "찾으신금액", "맡기신금액", "잔액", "기재내용"], ["2026-12-26", "타행IB", 0, 300000, 1000000, "박미경"],
         "자동 인식한 열 — 입금일시 ← 거래일 · 입금자명 ← 기재내용 · 입금액 ← 맡기신금액 · 적요 ← 적요", "300,000", "박지훈"),
        ("woori_bank.xlsx", ["거래일시", "적요", "입금액", "출금액", "잔액", "기재내용"], ["2026-12-27 09:00", "수강료", 350000, 0, 2000000, "최수진"],
         "자동 인식한 열 — 입금일시 ← 거래일시 · 입금자명 ← 기재내용 · 입금액 ← 입금액 · 적요 ← 적요", "350,000", "최유진"),
        ("kakao_bank.xlsx", ["거래일시", "구분", "거래금액", "잔액", "메모"], ["2026-12-28 12:00", "입금", 300000, 500000, "강현주"],
         "자동 인식한 열 — 입금일시 ← 거래일시 · 입금자명 ← 메모 · 입금액 ← 거래금액", "300,000", "강도윤"),
    ]
    for fn, header, data, exp_map, exp_paid, exp_student in specs:
        f = write_xlsx(fn, bank_title_rows("거래내역 안내문", "계좌번호: 123-456-789012", "조회기간: 2026-12-01 ~ 2026-12-31", header, data))
        upload_bank(page, f)
        note = page.inner_text("#acadBankNote").strip()
        mp = page.inner_text("#acadBankMapNote").strip()
        row = acad_row(page, exp_student)
        status = row["cells"][10] if row else None
        check(f"{fn}: 제목 3줄+빈 줄 건너뛰고 입금 1건 인식", note == f"{fn} · 입금 1건", note)
        check(f"{fn}: 열 자동 인식 안내 일치", mp == exp_map, {"exp": exp_map, "got": mp})
        check(f"{fn}: {exp_student} 입금 {exp_paid} 완납", acad_stat(page, "acadStatPaid") == exp_paid and status is not None and status.startswith("완납"), (acad_stat(page, "acadStatPaid"), status))


@scenario("22", "학원", "함정: 은행 내역에 출금/수수료/마이너스 행이 섞여 있을 때 입금으로 잘못 매칭되지 않음")
def sc22(page):
    reset_academy(page)
    st = write_xlsx("acad_withdraw_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-1111-0001", 300000, 0],
        ["박지훈", "박미경", "010-1111-0002", 300000, 0],
    ])
    upload_students(page, st, 2)
    f = write_xlsx("bank_woori2.xlsx", [
        ["거래일시", "적요", "입금액", "출금액", "잔액", "기재내용"],
        ["2026-12-26 10:00", "타행IB", "", 300000, 1000000, "이정은"],
        ["2026-12-26 11:00", "수수료", "", 1000, 999000, "수수료"],
        ["2026-12-26 12:00", "이체", "-300000", "", 699000, "박미경"],
        ["2026-12-26 13:00", "수강료", "300000", "", 999000, "박미경"],
        ["2026-12-26 14:00", "출금", "", 50000, 949000, "이정은"],
    ])
    upload_bank(page, f)
    r1 = acad_row(page, "김서연")
    r2 = acad_row(page, "박지훈")
    check("우리형: 출금·수수료·마이너스 입금 행 4개 제외 → 입금 1건", page.inner_text("#acadBankNote").strip() == "bank_woori2.xlsx · 입금 1건", page.inner_text("#acadBankNote"))
    check("출금자 '이정은'은 입금으로 매칭되지 않아 김서연 미납 유지", r1["cells"][9] == "0" and r1["cells"][10].startswith("미납"), r1["cells"][9:11])
    check("정상 입금 '박미경'만 매칭 → 박지훈 완납 · 입금 300,000 · 미수금 300,000 · 미납 1명",
          r2["cells"][10].startswith("완납") and acad_stat(page, "acadStatPaid") == "300,000" and acad_stat(page, "acadStatUnpaid") == "300,000" and acad_stat(page, "acadStatMiss") == "1",
          (r2["cells"][10], acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss")))

    f2 = write_xlsx("bank_kakao2.xlsx", [
        ["거래일시", "구분", "거래금액", "잔액", "메모"],
        ["2026-12-28 12:00", "출금", 300000, 500000, "이정은"],
        ["2026-12-28 13:00", "입금", 300000, 800000, "이정은"],
        ["2026-12-28 14:00", "출금", -10000, 790000, "수수료"],
    ])
    upload_bank(page, f2)
    r1 = acad_row(page, "김서연")
    r2 = acad_row(page, "박지훈")
    check("카카오형: 구분=출금(양수 300,000)·음수 출금 행 제외 → 입금 1건만 인식", page.inner_text("#acadBankNote").strip() == "bank_kakao2.xlsx · 입금 1건", page.inner_text("#acadBankNote"))
    check("카카오형: 입금 행만 이정은→김서연 완납 · 박지훈 미납 유지",
          r1["cells"][10].startswith("완납") and r2["cells"][9] == "0" and r2["cells"][10].startswith("미납") and acad_stat(page, "acadStatPaid") == "300,000",
          (r1["cells"][10], r2["cells"][10], acad_stat(page, "acadStatPaid")))


@scenario("23", "학원", "결석 이월 vs 차감 모드 전환 시 청구액 정확한 차이")
def sc23(page):
    reset_academy(page)
    st = write_xlsx("acad_absent_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-1111-2222", 320000, 3],
        ["박지훈", "박미경", "010-3333-4444", 300000, 2],
        ["최유진", "최수진", "010-4444-5555", 350000, 0],
    ])
    upload_students(page, st, 3)
    r1 = acad_row(page, "김서연")
    check("이월 모드(기본): 청구 320,000 유지 · 이월 3회", r1["cells"][8] == "320,000" and r1["cells"][6] == "3" and acad_stat(page, "acadStatBill") == "970,000", r1["cells"][4:9])
    check("이월 안내 문구", "결석은 이월로 처리해 이번 달 청구는 그대로입니다" in page.inner_text("#acadBillNote"), page.inner_text("#acadBillNote"))
    page.select_option("#acadAbsentMode", "deduct")
    page.wait_for_timeout(180)
    r1 = acad_row(page, "김서연")
    r2 = acad_row(page, "박지훈")
    r3 = acad_row(page, "최유진")
    check("차감 모드: 김서연 320,000 − (40,000×3) = 200,000 · 이월 0", r1["cells"][8] == "200,000" and r1["cells"][6] == "0", r1["cells"][4:9])
    check("차감 모드: 박지훈 300,000 − (37,500×2) = 225,000 · 최유진 350,000 유지", r2["cells"][8] == "225,000" and r3["cells"][8] == "350,000", (r2["cells"][8], r3["cells"][8]))
    check("차감 모드: 청구 총액 775,000 (970,000 − 120,000 − 75,000)", acad_stat(page, "acadStatBill") == "775,000", acad_stat(page, "acadStatBill"))
    check("차감 안내 문구 (총 8회차 기준 회당 단가)", "결석은 총 8회차 기준 회당 단가로 차감했습니다" in page.inner_text("#acadBillNote"), page.inner_text("#acadBillNote"))
    page.select_option("#acadAbsentMode", "carry")
    page.wait_for_timeout(180)
    check("이월 모드로 되돌리기 → 청구 총액 970,000 · 이월 3회 복귀", acad_stat(page, "acadStatBill") == "970,000" and acad_row(page, "김서연")["cells"][6] == "3", (acad_stat(page, "acadStatBill"), acad_row(page, "김서연")["cells"][6]))


@scenario("24", "학원", "형제 할인(같은 보호자 연락처 3명 → 첫째 0%, 둘째·셋째 할인) + 형제 1통 문자 합산")
def sc24(page):
    reset_academy(page)
    st = write_xlsx("acad_siblings.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-2222-1111", 300000, 1],
        ["김서준", "이정은", "01022221111", 280000, 0],
        ["김서아", "이정은", "010 2222 1111", 320000, 2],
        ["박지훈", "박미경", "010-3333-4444", 300000, 0],
    ])
    upload_students(page, st, 4)
    r1 = acad_row(page, "김서연")
    r2 = acad_row(page, "김서준")
    r3 = acad_row(page, "김서아")
    r4 = acad_row(page, "박지훈")
    check("첫째 김서연: 형제할인 0원 · 청구 300,000", r1["cells"][7] == "0" and r1["cells"][8] == "300,000", r1["cells"][4:9])
    check("둘째 김서준: 형제할인 28,000 (10%) · 청구 252,000", r2["cells"][7] == "28,000" and r2["cells"][8] == "252,000", r2["cells"][4:9])
    check("셋째 김서아: 형제할인 32,000 (10%) · 청구 288,000 · 결석 2 이월", r3["cells"][7] == "32,000" and r3["cells"][8] == "288,000" and r3["cells"][6] == "2", r3["cells"][4:9])
    check("단독 박지훈: 형제할인 0 · 청구 300,000", r4["cells"][7] == "0" and r4["cells"][8] == "300,000", r4["cells"][4:9])
    sib_badges = [any(b["text"] == "형제" for b in r["badges"]) for r in (r1, r2, r3, r4)]
    check("형제 배지: 3명에게 표시 · 단독 1명은 없음", sib_badges == [True, True, True, False], sib_badges)
    check("청구 총액 1,140,000", acad_stat(page, "acadStatBill") == "1,140,000", acad_stat(page, "acadStatBill"))

    msgs = page.eval_on_selector_all("#acadMsgList .msg", "els => els.map(e => e.textContent.replace(/\\s+/g, ' ').trim())")
    check("문자 목록 2통 (형제 3명 1통 합산 + 박지훈 1통)", len(msgs) == 2, len(msgs))
    check("형제 1통: 수신 010-2222-1111 · 이정은 · 840,000원 · 형제 3명 합산 · 김서연·김서준·김서아",
          len(msgs) == 2 and "010-2222-1111" in msgs[0] and "이정은" in msgs[0] and "840,000원" in msgs[0] and "형제 3명 합산" in msgs[0]
          and "김서연·김서준·김서아 학생 이번 달 수강료는 840,000원입니다. (결석 3회 · 이월 3회 반영)" in msgs[0], msgs[0] if msgs else None)
    check("박지훈 1통: 300,000원 · 결석 0회 · 이월 0회", len(msgs) == 2 and "박지훈 학생 이번 달 수강료는 300,000원입니다. (결석 0회 · 이월 0회 반영)" in msgs[1], msgs[1] if len(msgs) == 2 else None)

    name, path = download(page, "#acadDlSmsXlsx", "24sms")
    xr = xl_rows(path)
    ws = xl_ws(path)
    check("문자용 .xlsx: 대진PT_알리고_문자발송.xlsx · 헤더 3열 · 2통", name == "대진PT_알리고_문자발송.xlsx" and xr[0] == ["수신번호", "이름", "문자내용"] and len(xr) == 3, (name, xr[0] if xr else None, len(xr)))
    check("형제 1통 수신번호·이름·내용 확인 · 수신번호 '@' 서식", xr[1][0] == "010-2222-1111" and xr[1][1] == "이정은" and "김서연·김서준·김서아" in xr[1][2] and "840,000원" in xr[1][2] and ws["A2"].number_format == "@", xr[1] if len(xr) > 1 else None)

    # 추가 함정: 같은 번호인데 한 명은 +82 국가번호 표기로 입력된 형제
    st2 = write_xlsx("acad_siblings_82.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["박서연", "한미라", "+82 10-3333-4444", 300000, 0],
        ["박서준", "한미라", "010-3333-4444", 200000, 0],
    ])
    upload_students(page, st2, 2)
    a = acad_row(page, "박서연")
    b = acad_row(page, "박서준")
    check("추가 함정: 보호자 연락처 '+82 10-3333-4444'와 '010-3333-4444'는 같은 번호 → 형제로 묶여 둘째 할인 20,000",
          a is not None and b is not None and a["cells"][7] == "0" and b["cells"][7] == "20,000" and b["cells"][8] == "180,000",
          {"박서연": a["cells"][3:9] if a else None, "박서준": b["cells"][3:9] if b else None})


@scenario("25", "학원", "함정: 동명이인(서로 다른 연락처, 같은 이름) 입금 매칭 오배분 여부")
def sc25(page):
    reset_academy(page)
    st = write_xlsx("acad_dupname_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김민수", "이정은", "010-1000-0001", 300000, 0],
        ["김민수", "박미경", "010-1000-0002", 350000, 0],
    ])
    upload_students(page, st, 2)
    b1 = write_xlsx("acad_dupname_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 10:00", "김민수", 350000, "12월 수강료"],
    ])
    upload_bank(page, b1)
    r1 = acad_row(page, "김민수", "이정은")
    r2 = acad_row(page, "김민수", "박미경")
    check("함정(v8): 동명이인 2명 중 '김민수' 350,000 입금 → 청구 350,000인 박미경 학생을 '확인 대기'로 제시(자동 완납 안 함)",
          r2 is not None and "확인 대기" in r2["cells"][10] and r1["cells"][10].startswith("미납") and acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatUnpaid") == "650,000",
          {"이정은(청구300,000)": r1["cells"][9:11] if r1 else None, "박미경(청구350,000)": r2["cells"][9:11] if r2 else None, "paid": acad_stat(page, "acadStatPaid"), "unpaid": acad_stat(page, "acadStatUnpaid")})
    check("동명이인 확인 대기: 배지 툴팁 '동명이인 · 청구액 일치' + [승인→완납] 버튼 + 요약에 동명이인 확인 필요",
          r2 is not None and "승인→완납" in r2["cells"][10] and any("동명이인 · 청구액 일치" in b["title"] for b in r2["badges"])
          and "동명이인 확인 필요 1건" in page.inner_text("#acadMatchSummary") and "확인 대기 1건" in page.inner_text("#acadMatchSummary"),
          {"r2_badges": [b["text"] + '|' + b["title"] for b in r2["badges"]] if r2 else None, "summary": page.inner_text("#acadMatchSummary")})
    ok_approve = acad_approve(page, "김민수", "박미경")
    page.wait_for_timeout(150)
    r1 = acad_row(page, "김민수", "이정은")
    r2 = acad_row(page, "김민수", "박미경")
    check("박미경 행 [승인→완납] 후: 박미경 완납 350,000 · 이정은 미납 유지 · 입금 350,000 · 미수금 300,000",
          ok_approve and r2["cells"][10].startswith("완납") and "유사매칭" in r2["cells"][10] and r1["cells"][10].startswith("미납")
          and acad_stat(page, "acadStatPaid") == "350,000" and acad_stat(page, "acadStatUnpaid") == "300,000",
          {"approved": ok_approve, "r1": r1["cells"][9:11] if r1 else None, "r2": r2["cells"][9:11] if r2 else None, "paid": acad_stat(page, "acadStatPaid")})

    b2 = write_xlsx("acad_dupname_bank2.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 10:00", "이정은", 300000, ""],
        ["2026-12-27 10:05", "박미경", 350000, ""],
    ])
    upload_bank(page, b2)
    r1 = acad_row(page, "김민수", "이정은")
    r2 = acad_row(page, "김민수", "박미경")
    check("(정상 경로) 보호자 이름 입금은 각각 정확히 매칭 → 둘 다 완납 650,000",
          r1["cells"][10].startswith("완납") and r2["cells"][10].startswith("완납") and acad_stat(page, "acadStatPaid") == "650,000", (r1["cells"][10], r2["cells"][10], acad_stat(page, "acadStatPaid")))


@scenario("26", "학원", "입금자명 김민수어머님 / 김민수 맘 / 김민수님 — 키워드 제거 후 정확 매칭")
def sc26(page):
    reset_academy(page)
    st = write_xlsx("acad_kw_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김민수", "박영수", "010-2000-0001", 300000, 0],
        ["이서연", "김미라", "010-2000-0002", 320000, 0],
        ["박지훈", "최수진", "010-2000-0003", 280000, 0],
    ])
    upload_students(page, st, 3)
    b = write_xlsx("acad_kw_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "김민수어머님", 300000, ""],
        ["2026-12-27 09:10", "이서연 맘", 320000, ""],
        ["2026-12-27 09:20", "박지훈님", 280000, ""],
    ])
    upload_bank(page, b)
    rows = acad_rows(page)
    sts = [r["cells"][10] for r in rows]
    check("김민수어머님 → 김민수 완납 · 이서연 맘 → 이서연 완납 · 박지훈님 → 박지훈 완납",
          len(rows) == 3 and all(s.startswith("완납") for s in sts), sts)
    check("입금 900,000 · 미수금 0 · 미납 0명 · 정확 일치라 유사매칭 배지 없음",
          acad_stat(page, "acadStatPaid") == "900,000" and acad_stat(page, "acadStatUnpaid") == "0" and acad_stat(page, "acadStatMiss") == "0" and all(acad_fuzzy_badge(r) is None for r in rows),
          (acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss")))
    check("매칭 요약: 입금 3건 중 3건 매칭 · 미납·부분납 0명", "3건 매칭" in page.inner_text("#acadMatchSummary") and "미납·부분납 0명" in page.inner_text("#acadMatchSummary"), page.inner_text("#acadMatchSummary"))


@scenario("27", "학원", "1글자 오타(윤서야→윤서아) vs 2글자 오타 OFF(미매칭) / ON(유사매칭)")
def sc27(page):
    reset_academy(page)
    st = write_xlsx("acad_typo_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["윤서아", "윤정아", "010-3000-0001", 320000, 0],
        ["김서연", "이정은", "010-3000-0002", 310000, 0],
        ["박지훈", "박미경", "010-3000-0003", 300000, 0],
    ])
    upload_students(page, st, 3)
    b1 = write_xlsx("acad_typo1_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "윤서야", 320000, "수강료"],
    ])
    upload_bank(page, b1)
    r = acad_row(page, "윤서아")
    check("1글자 오타 윤서야→윤서아 v8: 자동 완납 대신 '확인 대기' — 입금 0 · 미납 2명", acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatMiss") == "2" and "확인 대기" in r["cells"][10] and "승인→완납" in r["cells"][10], (acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatMiss"), r["cells"][10]))
    pb = next((b for b in r["badges"] if b["text"] == "확인 대기"), None)
    check("1글자 오타 확인 대기 배지 + 툴팁 '이름 1글자 차이'(실제 입금자명 윤서야 · 차이 0원)", pb is not None and "이름 1글자 차이" in pb["title"] and "실제 입금자명: 윤서야" in pb["title"] and "차이: 0원" in pb["title"], pb)
    acad_approve(page, "윤서아")
    page.wait_for_timeout(150)
    r = acad_row(page, "윤서아")
    fb = acad_fuzzy_badge(r) if r else None
    check("윤서아 [승인→완납] 후: 입금 320,000 완납 + '유사매칭(확인 권장)' 배지", acad_stat(page, "acadStatPaid") == "320,000" and r["cells"][10].startswith("완납") and fb is not None and "이름 1글자 차이" in fb["title"], (acad_stat(page, "acadStatPaid"), r["cells"][10], fb))

    fill(page, "#acadAmountTol", "0")  # 5차 금액 근사 매칭이 섞이지 않게 허용오차 0
    page.wait_for_timeout(150)
    b2 = write_xlsx("acad_typo2_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 10:00", "김소현", 310000, "수강료"],
    ])
    upload_bank(page, b2)
    r = acad_row(page, "김서연")
    check("2글자 오타(김소현→김서연, 거리 2) OFF(기본): 미매칭 · 입금 0 · 미납 3명",
          acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatUnpaid") == "930,000" and acad_stat(page, "acadStatMiss") == "3" and r["cells"][10].startswith("미납") and acad_fuzzy_badge(r) is None,
          (acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss"), r["cells"][10]))
    check("2글자 오타 OFF: 매칭 안 된 입금 1건 표시", "매칭 안 된 입금 1건" in page.inner_text("#acadMatchSummary"), page.inner_text("#acadMatchSummary"))

    page.check("#acadTypo2Chk")
    page.wait_for_timeout(220)
    r = acad_row(page, "김서연")
    pb = next((b for b in r["badges"] if b["text"] == "확인 대기"), None) if r else None
    check("2글자 오타 옵션 ON: 김소현→김서연 4차 패스 '확인 대기' — 자동 완납 안 함(입금 0 · 미납 2명)", acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatMiss") == "2" and "확인 대기" in r["cells"][10], (acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatMiss"), r["cells"][10]))
    check("2글자 오타 확인 대기 툴팁 '실제 입금자명: 김소현 · 입금액: 310,000원 · 이름 2글자 차이'", pb is not None and "실제 입금자명: 김소현" in pb["title"] and "입금액: 310,000원" in pb["title"] and "이름 2글자 차이" in pb["title"], pb)
    acad_approve(page, "김서연")
    page.wait_for_timeout(150)
    r = acad_row(page, "김서연")
    fb = acad_fuzzy_badge(r) if r else None
    check("김서연 [승인→완납] 후: 입금 310,000 완납 · 유사매칭 배지", acad_stat(page, "acadStatPaid") == "310,000" and r["cells"][10].startswith("완납") and fb is not None and "이름 1글자 차이" not in fb["title"] and "이름 2글자 차이" in fb["title"], (acad_stat(page, "acadStatPaid"), r["cells"][10], fb))
    page.uncheck("#acadTypo2Chk")
    page.wait_for_timeout(220)
    check("2글자 오타 OFF로 되돌리면 다시 미매칭", acad_stat(page, "acadStatPaid") == "0", acad_stat(page, "acadStatPaid"))
    fill(page, "#acadAmountTol", "1000")
    page.wait_for_timeout(120)


@scenario("28", "학원", "허용 오차 ±1,000원: -500원 차이 → 유사매칭(확인 권장), -1,500원 차이 → 부분납(미수금)")
def sc28(page):
    reset_academy(page)
    st = write_xlsx("acad_tol_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["윤서아", "윤정아", "010-4000-0001", 320000, 0],
        ["김서연", "이정은", "010-4000-0002", 300000, 0],
    ])
    upload_students(page, st, 2)
    b1 = write_xlsx("acad_near1.xlsx", [["입금일시", "입금자명", "입금액", "적요"], ["2026-12-27 09:00", "윤정아", 319500, "수강료"]])
    upload_bank(page, b1)
    r = acad_row(page, "윤서아")
    pb = next((b for b in r["badges"] if b["text"] == "확인 대기"), None) if r else None
    check("-500원 차이(319,500 vs 320,000) v8: 확인 대기 — 자동 완납 안 함(입금 0 · 미납 1명) · 툴팁 '차이: -500원 · 금액 차이 ±500원 이내'",
          acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatMiss") == "1" and "확인 대기" in r["cells"][10]
          and pb is not None and "차이: -500원" in pb["title"] and "금액 차이 ±500원 이내" in pb["title"], (acad_stat(page, "acadStatPaid"), r["cells"][10], pb))
    check("매칭 요약에 '확인 대기 1건' 표시", "확인 대기 1건" in page.inner_text("#acadMatchSummary"), page.inner_text("#acadMatchSummary"))
    acad_approve(page, "윤서아")
    page.wait_for_timeout(150)
    r = acad_row(page, "윤서아")
    fb = acad_fuzzy_badge(r) if r else None
    check("윤서아 [승인→완납] 후: 입금 319,500 · 미수금 300,500 · 부분납 319,500원 + '유사매칭(확인 권장)' 배지",
          acad_stat(page, "acadStatPaid") == "319,500" and acad_stat(page, "acadStatUnpaid") == "300,500" and r["cells"][10].startswith("부분납 319,500원")
          and fb is not None and fb["text"] == "유사매칭(확인 권장)" and "차이: -500원" in fb["title"] and "금액 차이 ±500원 이내" in fb["title"],
          (acad_stat(page, "acadStatPaid"), acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss"), r["cells"][10], fb))

    b2 = write_xlsx("acad_near2.xlsx", [["입금일시", "입금자명", "입금액", "적요"], ["2026-12-27 09:00", "윤정아", 318500, "수강료"]])
    upload_bank(page, b2)
    r = acad_row(page, "윤서아")
    check("-1,500원 차이(318,500 vs 320,000): 유사매칭 아님 · 부분납 · 미수금 1,500",
          acad_fuzzy_badge(r) is None and r["cells"][10].startswith("부분납") and acad_stat(page, "acadStatUnpaid") == "301,500" and acad_stat(page, "acadStatMiss") == "2",
          (acad_fuzzy_badge(r), r["cells"][10], acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss")))

    b3 = write_xlsx("acad_near3.xlsx", [["입금일시", "입금자명", "입금액", "적요"], ["2026-12-27 09:00", "홍길동", 319500, "수강료"]])
    upload_bank(page, b3)
    r = acad_row(page, "윤서아")
    pb = next((b for b in r["badges"] if b["text"] == "확인 대기"), None) if r else None
    check("이름 불일치 + 금액 -500원(후보 1명) v8: 확인 대기 — 자동 완납 안 함 · 툴팁 '이름 불일치 · 금액 근사 일치'",
          pb is not None and "이름 불일치 · 금액 근사 일치" in pb["title"] and "실제 입금자명: 홍길동" in pb["title"] and "차이: -500원" in pb["title"] and acad_stat(page, "acadStatPaid") == "0" and "확인 대기" in r["cells"][10],
          (pb, acad_stat(page, "acadStatPaid"), r["cells"][10]))
    acad_approve(page, "윤서아")
    page.wait_for_timeout(150)
    r = acad_row(page, "윤서아")
    fb = acad_fuzzy_badge(r) if r else None
    check("홍길동 입금 [승인→완납] 후: 부분납 319,500 · 유사매칭 배지 '이름 불일치 · 금액 근사 일치'",
          acad_stat(page, "acadStatPaid") == "319,500" and fb is not None and "이름 불일치 · 금액 근사 일치" in fb["title"], (fb, acad_stat(page, "acadStatPaid")))


@scenario("29", "학원", "함정: 2명이 정확히 같은 청구액 + 이름 불일치 입금 1건 → 5차 패스가 아무에게나 잘못 배분하지 않음")
def sc29(page):
    reset_academy(page)
    st = write_xlsx("acad_ambig_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["강하늘", "정미숙", "010-5000-0001", 300000, 0],
        ["오세훈", "한정은", "010-5000-0002", 300000, 0],
    ])
    upload_students(page, st, 2)
    b = write_xlsx("acad_ambig_bank.xlsx", [["입금일시", "입금자명", "입금액", "적요"], ["2026-12-27 09:00", "홍길동", 300000, "12월"]])
    upload_bank(page, b)
    rows = acad_rows(page)
    sts = [r["cells"][10] for r in rows]
    check("동일 청구액 2명 + 이름 불일치 300,000 입금 → 5차 패스 후보 2명이므로 미매칭(아무에게도 배분 안 함)",
          sts == ["미납", "미납"] and all(r["cells"][9] == "0" for r in rows) and acad_stat(page, "acadStatPaid") == "0" and acad_stat(page, "acadStatUnpaid") == "600,000" and acad_stat(page, "acadStatMiss") == "2",
          {"statuses": sts, "paid_cells": [r["cells"][9] for r in rows], "paid": acad_stat(page, "acadStatPaid"), "unpaid": acad_stat(page, "acadStatUnpaid")})
    check("매칭 요약: 입금 1건 중 0건 매칭 · 매칭 안 된 입금 1건", "입금 1건 중 0건 매칭" in page.inner_text("#acadMatchSummary") and "매칭 안 된 입금 1건" in page.inner_text("#acadMatchSummary"), page.inner_text("#acadMatchSummary"))


@scenario("30", "학원", "미수금 전용 알리고/뿌리오 .xlsx 생성 + 완납자 제외 미납·부분납만 포함")
def sc30(page):
    reset_academy(page)
    st = write_xlsx("acad_unpaid_students.xlsx", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김서연", "이정은", "010-6111-0001", 300000, 0],
        ["김서준", "이정은", "010-6111-0001", 280000, 0],
        ["박지훈", "박미경", "010-6111-0002", 300000, 0],
        ["최유진", "최수진", "010-6111-0003", 350000, 0],
    ])
    upload_students(page, st, 4)
    b = write_xlsx("acad_unpaid_bank.xlsx", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2026-12-27 09:00", "이정은", 350000, ""],
        ["2026-12-27 09:30", "박미경", 300000, ""],
    ])
    upload_bank(page, b)
    r_김서연 = acad_row(page, "김서연")
    r_김서준 = acad_row(page, "김서준")
    r_박지훈 = acad_row(page, "박지훈")
    r_최유진 = acad_row(page, "최유진")
    check("형제 부분납 분배: 이정은 350,000 → 김서연 완납 300,000 · 김서준 부분납 50,000 (미납 202,000)",
          r_김서연["cells"][10].startswith("완납") and r_김서준["cells"][9] == "50,000" and r_김서준["cells"][10].startswith("부분납"), (r_김서연["cells"][9:11], r_김서준["cells"][9:11]))
    check("박지훈 완납 · 최유진 미납 350,000 · 미수금 552,000 · 미납 2명",
          r_박지훈["cells"][10].startswith("완납") and r_최유진["cells"][10].startswith("미납") and acad_stat(page, "acadStatUnpaid") == "552,000" and acad_stat(page, "acadStatMiss") == "2" and acad_stat(page, "acadStatPaid") == "650,000",
          (r_박지훈["cells"][10], r_최유진["cells"][10], acad_stat(page, "acadStatUnpaid"), acad_stat(page, "acadStatMiss"), acad_stat(page, "acadStatPaid")))
    note = page.inner_text("#acadUnpaidSmsNote").strip()
    check("미수금 문자 안내: 2명 · 2통 · 알리고 파일명", "미수금 2명 · 2통" in note and "대진PT_미수금_알리고_문자발송.xlsx" in note, note)

    msg1 = "[대진PT] 이정은 어머님, 김서준 학생 수강료 202,000원이 아직 입금 확인되지 않았습니다. 확인 부탁드립니다."
    msg2 = "[대진PT] 최수진 어머님, 최유진 학생 수강료 350,000원이 아직 입금 확인되지 않았습니다. 확인 부탁드립니다."
    name, path = download(page, "#acadDlUnpaidSmsXlsx", "30aligo")
    xr = xl_rows(path)
    ws = xl_ws(path)
    check("알리고 .xlsx: 파일명 · 헤더 ['수신번호','이름','문자내용'] · 2통만", name == "대진PT_미수금_알리고_문자발송.xlsx" and xr[0] == ["수신번호", "이름", "문자내용"] and len(xr) == 3, (name, xr[0] if xr else None, len(xr)))
    check("알리고 2통: 부분납 김서준(이정은, 202,000원) · 미납 최유진(최수진, 350,000원) — 완납자 제외",
          xr[1] == ["010-6111-0001", "이정은", msg1] and xr[2] == ["010-6111-0003", "최수진", msg2], xr[1:])
    all_txt = json.dumps(xr, ensure_ascii=False)
    check("완납자(김서연·박지훈·박미경) 이름이 미수금 파일에 없음", all(k not in all_txt for k in ["박지훈", "박미경", "김서연"]), all_txt[:200])
    check("알리고 수신번호 셀 텍스트 서식 '@'", ws["A2"].number_format == "@", ws["A2"].number_format)

    page.select_option("#acadSmsFormatSel", "ppurio")
    page.wait_for_timeout(150)
    note2 = page.inner_text("#acadUnpaidSmsNote").strip()
    name, path = download(page, "#acadDlUnpaidSmsXlsx", "30ppurio")
    xr = xl_rows(path)
    ws = xl_ws(path)
    check("뿌리오 전환: 안내 파일명 변경 · 다운로드 파일명 대진PT_미수금_뿌리오_문자발송.xlsx", "대진PT_미수금_뿌리오_문자발송.xlsx" in note2 and name == "대진PT_미수금_뿌리오_문자발송.xlsx", (note2, name))
    check("뿌리오 .xlsx: 헤더 ['이름','휴대폰번호','문자내용'] · 2통 내용 동일 · 휴대폰번호 '@'",
          xr[0] == ["이름", "휴대폰번호", "문자내용"] and xr[1] == ["이정은", "010-6111-0001", msg1] and xr[2] == ["최수진", "010-6111-0003", msg2] and ws["B2"].number_format == "@",
          xr[:2])


# ------------------------------------------------------------------
# 🏪 4. 매장 재고·발주·급여 탭 (10개)
# ------------------------------------------------------------------
def upload_store_sales(page, path, count):
    page.set_input_files("#storeSalesInput", str(path))
    wait_note(page, "storeFileNote", f"{path.name} ({count}건)")
    page.wait_for_timeout(150)


def upload_store_stock(page, path, count):
    page.set_input_files("#storeStockInput", str(path))
    wait_note(page, "storeFileNote", f"{path.name} ({count}개")
    page.wait_for_timeout(150)


def upload_store_att(page, path, count):
    page.set_input_files("#storeAttInput", str(path))
    wait_note(page, "storeFileNote", f"{path.name} ({count}건)")
    page.wait_for_timeout(150)


def pay_row(page, name):
    for r in store_pay_rows(page):
        if r and r[0] == name:
            return r
    return None


def inv_row(page, product):
    for r in store_inv_rows(page):
        if len(r) > 1 and r[1] == product:
            return r
    return None


def today_iso(page):
    return page.evaluate("(() => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth()+1).padStart(2,'0') + '-' + String(d.getDate()).padStart(2,'0'); })()")


def norm_none(row):
    return ["" if v is None else v for v in row]


ATT_HEAD = ["이름", "날짜", "출근", "퇴근", "휴게(분)"]


@scenario("31", "매장", "함정: 자정 넘김 야간근무 22:00~04:00 · 휴게 60분 → 근무 5.0h / 야간 5.0h")
def sc31(page):
    reset_store(page)
    f = write_xlsx("att_night1.xlsx", [ATT_HEAD, ["김야간", "2026-12-07", "22:00", "04:00", 60]])
    upload_store_att(page, f, 1)
    row = pay_row(page, "김야간")
    exp = ["김야간", "1", "5.0", "53,500", "0", "26,750", "80,250", "8,016", "72,234"]
    check("v8 급여표: 근무 5.0h · 야간가산 26,750(10,700×0.5×5h) · 지급 80,250 · 공제 8,016(9.99%) · 실지급 72,234", row == exp, {"exp": exp, "got": row})
    day = next((r for r in store_day_rows(page) if r and r[0] == "김야간"), None)
    check("일별 상세: 근무 5.0h · 야간 5.0h · 일급(추정) 80,250", day == ["김야간", "2026-12-07", "5.0h", "5.0h", "80,250"], day)
    check("통계: 총 근무시간 5.0 · 지급 총액 80,250 · 실지급 총액 72,234", page.inner_text("#storeStatHours").strip() == "5.0" and page.inner_text("#storeStatGross").strip() == "80,250" and page.inner_text("#storeStatNet").strip() == "72,234", (page.inner_text("#storeStatHours"), page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet")))


@scenario("32", "매장", "함정: 주간+야간 걸침 18:00~02:00 · 휴게 60분 → 근무 7.0h / 야간 비례 차감 3.5h")
def sc32(page):
    reset_store(page)
    f = write_xlsx("att_night2.xlsx", [ATT_HEAD, ["박걸침", "2026-12-07", "18:00", "02:00", 60]])
    upload_store_att(page, f, 1)
    row = pay_row(page, "박걸침")
    exp = ["박걸침", "1", "7.0", "74,900", "0", "18,725", "93,625", "9,353", "84,272"]
    check("v8 급여표: 근무 7.0h · 야간가산 18,725 (7h 중 야간 3.5h) · 지급 93,625 · 실지급 84,272", row == exp, {"exp": exp, "got": row})
    day = next((r for r in store_day_rows(page) if r and r[0] == "박걸침"), None)
    check("일별 상세: 근무 7.0h · 야간 3.5h (4h 야간에서 휴게 60분×240/480=30분 비례 차감) · 일급 93,625", day == ["박걸침", "2026-12-07", "7.0h", "3.5h", "93,625"], day)


@scenario("33", "매장", "함정: 주 14.5시간(15시간 미만) → 주휴수당 0원 · 주 15.0시간 → 주휴수당 발생 경계값")
def sc33(page):
    reset_store(page)
    f = write_xlsx("att_holiday.xlsx", [
        ATT_HEAD,
        ["김미만", "2026-12-07", "09:00", "16:15", ""],
        ["김미만", "2026-12-08", "09:00", "16:15", ""],
        ["박이상", "2026-12-07", "09:00", "14:00", ""],
        ["박이상", "2026-12-08", "09:00", "14:00", ""],
        ["박이상", "2026-12-09", "09:00", "14:00", ""],
    ])
    upload_store_att(page, f, 5)
    r_under = pay_row(page, "김미만")
    r_over = pay_row(page, "박이상")
    exp_under = ["김미만", "2", "14.5", "155,150", "0", "0", "155,150", "15,499", "139,651"]
    exp_over = ["박이상", "3", "15.0", "160,500", "32,100", "0", "192,600", "19,240", "173,360"]
    check("v8 주 14.5시간(435분×2): 근무 14.5h · 주휴수당 0원 · 지급 155,150", r_under == exp_under, {"exp": exp_under, "got": r_under})
    check("v8 주 15.0시간(300분×3): 주휴수당 32,100원 (15/40×8h×10,700) · 지급 192,600", r_over == exp_over, {"exp": exp_over, "got": r_over})
    check("경계값 통계: 총 근무 29.5h · 지급 347,750 · 실지급 313,011", page.inner_text("#storeStatHours").strip() == "29.5" and page.inner_text("#storeStatGross").strip() == "347,750" and page.inner_text("#storeStatNet").strip() == "313,011", (page.inner_text("#storeStatHours"), page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet")))


@scenario("34", "매장", "v8: 기본 4대보험 9.99% · 3.3% 경고 · 공제 없음 3모드 전환 + 4대보험 숨김 토글")
def sc34(page):
    reset_store(page)
    f = write_xlsx("att_paytype.xlsx", [ATT_HEAD, ["최공제", "2026-12-07", "09:00", "18:00", 60]])
    upload_store_att(page, f, 1)
    opts = page.eval_on_selector("#storePayType", "el => Array.from(el.options).map(o => o.value + ':' + o.textContent.trim())")
    check("v8 급여 형태 3모드 옵션 순서(4ins 기본·33·none)", len(opts) == 3 and opts[0].startswith("4ins:") and opts[1].startswith("33:") and opts[2].startswith("none:"), opts)
    r = pay_row(page, "최공제")
    exp_ins = ["최공제", "1", "8.0", "85,600", "0", "0", "85,600", "8,551", "77,049"]
    check("기본 4대보험 9.99%: 공제 8,551 (85,600×9.99% 내림) · 실지급 77,049", r == exp_ins, {"exp": exp_ins, "got": r})
    check("기본(4대보험): 요율 칸 표시·활성화 · 안내 문구 · 3.3% 경고 숨김", page.is_visible("#storeInsField") is True and page.is_disabled("#storeInsRate") is False and "4대보험 9.99%" in page.inner_text("#storePayNote") and page.is_hidden("#storePay33Warn"), (page.is_visible("#storeInsField"), page.is_disabled("#storeInsRate"), page.inner_text("#storePayNote")))
    check("v8 2027 기준 배지·요율 구성 안내", "2027년 최저임금 기준" in page.inner_text("#storeWageYearBadge") and "고용노동부 고시 제2026-60호" in page.inner_text("#storeWageYearBadge") and "국민연금 5.0%" in page.inner_text("#storeInsBreakdown") and "고용보험 2.0% 인상안" in page.inner_text("#storeInsBreakdown"), page.inner_text("#storeInsBreakdown"))

    page.select_option("#storePayType", "33")
    page.wait_for_timeout(180)
    r = pay_row(page, "최공제")
    exp33 = ["최공제", "1", "8.0", "85,600", "0", "0", "85,600", "2,824", "82,776"]
    check("3.3% 원천징수: 공제 2,824 (85,600×3.3% 내림) · 실지급 82,776", r == exp33, {"exp": exp33, "got": r})
    check("3.3% 모드: 4대보험 요율 칸 숨김·비활성 + 프리랜서 경고 표시", page.is_visible("#storeInsField") is False and page.is_disabled("#storeInsRate") is True and page.inner_text("#storePayNote").strip().startswith("3.3% 원천징수") and page.is_visible("#storePay33Warn") and "일반 아르바이트·근로자는 3.3% 적용 시 법적 분쟁 소지가 있습니다. (프리랜서 계약 전용)" in page.inner_text("#storePay33Warn"), (page.is_visible("#storeInsField"), page.is_disabled("#storeInsRate"), page.inner_text("#storePayNote"), page.inner_text("#storePay33Warn")[:80]))

    page.select_option("#storePayType", "4ins")
    page.wait_for_timeout(180)
    r = pay_row(page, "최공제")
    check("4대보험 복귀: 공제 8,551 · 실지급 77,049 · 3.3% 경고 숨김", r == exp_ins and page.is_hidden("#storePay33Warn"), r)
    fill(page, "#storeInsRate", "10")
    page.wait_for_timeout(150)
    r = pay_row(page, "최공제")
    check("4대보험 요율 10% 변경 → 공제 8,560 · 실지급 77,040", r is not None and r[7] == "8,560" and r[8] == "77,040", r)

    page.select_option("#storePayType", "none")
    page.wait_for_timeout(180)
    r = pay_row(page, "최공제")
    exp_none = ["최공제", "1", "8.0", "85,600", "0", "0", "85,600", "0", "85,600"]
    check("공제 없음 모드: 공제 0 · 실지급 85,600", r == exp_none, {"exp": exp_none, "got": r})
    check("공제 없음 모드: 요율 칸 숨김·비활성 + 안내 문구", page.is_visible("#storeInsField") is False and page.is_disabled("#storeInsRate") is True and page.inner_text("#storePayNote").strip().startswith("공제 없음"), (page.is_visible("#storeInsField"), page.is_disabled("#storeInsRate"), page.inner_text("#storePayNote")))


@scenario("35", "매장", "함정: 출근=퇴근(0시간) 또는 휴게>근무시간(음수 방지 → 0시간)")
def sc35(page):
    reset_store(page)
    f = write_xlsx("att_zero.xlsx", [
        ATT_HEAD,
        ["김제로", "2026-12-07", "09:00", "09:00", 0],
        ["박휴게", "2026-12-07", "09:00", "14:00", 600],
    ])
    upload_store_att(page, f, 2)
    r_zero = pay_row(page, "김제로")
    r_brk = pay_row(page, "박휴게")
    exp = ["0.0", "0", "0", "0", "0", "0", "0"]
    check("함정: 출근=퇴근(09:00~09:00) → 근무 0.0h · 지급 0 (자정 넘김으로 24h 처리하지 않아야)",
          r_zero is not None and r_zero[2:] == exp,
          {"exp": ["0.0", "0", "0", "0", "0", "0", "0"], "got": r_zero[2:] if r_zero else None, "full_row": r_zero})
    check("휴게(600분) > 근무(5h) → 음수 없이 0.0h · 지급 0", r_brk is not None and r_brk[2:] == exp, {"exp": exp, "got": r_brk[2:] if r_brk else None})
    all_cells = " ".join(" ".join(r) for r in store_pay_rows(page) + store_day_rows(page))
    check("표 어디에도 음수(-금액) 없음", re.search(r"(^|\s)-\d", all_cells) is None, re.findall(r"\S*\s-\d[\d,]*", all_cells)[:3])
    check("총 근무시간 0.0 · 지급 총액 0 · 실지급 0", page.inner_text("#storeStatHours").strip() == "0.0" and page.inner_text("#storeStatGross").strip() == "0" and page.inner_text("#storeStatNet").strip() == "0", (page.inner_text("#storeStatHours"), page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet")))


@scenario("36", "매장", "함정: 재고 0 품절 · 최근 판매 0 악성 재고 — 0으로 나누기 Infinity/NaN 없음")
def sc36(page):
    reset_store(page)
    sales = write_xlsx("sales_zero.xlsx", [
        ["판매일", "상품명", "옵션", "판매수량"],
        ["2026-12-01", "품절상품A", "FREE", 5],
        ["2026-12-15", "품절상품A", "FREE", 5],
        ["2026-12-20", "과재고B", "M", 10],
        ["2026-12-30", "신상품C", "L", 3],
    ])
    stock = write_xlsx("stock_zero.xlsx", [
        ["상품명", "옵션", "재고"],
        ["품절상품A", "FREE", 0],
        ["과재고B", "M", 100],
        ["신상품C", "L", 5],
        ["악성상품D", "XL", 50],
    ])
    upload_store_sales(page, sales, 4)
    upload_store_stock(page, stock, 4)
    today = today_iso(page)
    check("판매 기간 자동 30일 · 머리글 정상", page.input_value("#storeDays") == "30", page.input_value("#storeDays"))
    a = inv_row(page, "품절상품A")
    b = inv_row(page, "과재고B")
    c = inv_row(page, "신상품C")
    d = inv_row(page, "악성상품D")
    check("재고 0 품절: 품절상품A — 판매 10 · 일평균 0.33 · 재고 0 · 소진 0일 · 품절예상 오늘 · 추천 6 · 상태 품절",
          a is not None and a[1:] == ["품절상품A", "FREE", "10", "0.33", "0", "0일", today, "6", "품절"], a)
    check("과재고B: 소진 300일(>90) → 악성 재고 · 추천 0 · 품절예상 오늘+300",
          b is not None and b[1:] == ["과재고B", "M", "10", "0.33", "100", "300일", add_days(today, 300), "0", "악성 재고"], b)
    check("신상품C: 소진 50일 → 정상 · 추천 0", c is not None and c[1:] == ["신상품C", "L", "3", "0.10", "5", "50일", add_days(today, 50), "0", "정상"], c)
    check("최근 판매 0 악성상품D: 일평균 0.00 · 소진일 — · 품절예상 — · 추천 0 · 상태 악성 재고", d is not None and d[1:] == ["악성상품D", "XL", "0", "0.00", "50", "—", "—", "0", "악성 재고"], d)
    check("통계: 상품·옵션 4개 · 품절임박·품절 1개 · 악성 재고 2개 · 추천 발주 6개",
          (page.inner_text("#storeStatSku").strip(), page.inner_text("#storeStatSoon").strip(), page.inner_text("#storeStatBad").strip(), page.inner_text("#storeStatOrder").strip()) == ("4", "1", "2", "6"),
          (page.inner_text("#storeStatSku"), page.inner_text("#storeStatSoon"), page.inner_text("#storeStatBad"), page.inner_text("#storeStatOrder")))
    html = page.evaluate("document.getElementById('storeInvResult').innerHTML")
    check("표 HTML 어디에도 NaN/Infinity/undefined 없음", not BAD_TEXT_RE.search(html), BAD_TEXT_RE.findall(html)[:3])

    name, path = download(page, "#storeDlOrderXlsx", "36order")
    xr = xl_rows(path)
    xa = next((r for r in xr if len(r) > 1 and r[1] == "품절상품A"), None)
    xd = next((r for r in xr if len(r) > 1 and r[1] == "악성상품D"), None)
    check("발주 추천 .xlsx: 헤더 10열 · 품절상품A [1, 판매10, 0.33, 재고0, 0일, 오늘, 추천6, 품절]",
          name == "발주추천.xlsx" and xr[0] == ["순위", "상품", "옵션", "판매량", "일평균", "재고", "소진일수", "품절 예상일", "추천 발주", "상태"]
          and xa is not None and norm_none(xa) == [1, "품절상품A", "FREE", 10, 0.33, 0, 0, today, 6, "품절"], xa)
    check("발주 추천 .xlsx: 악성상품D 소진일수 공백 · 품절예상 '—' · 추천 0 · 악성 재고",
          xd is not None and norm_none(xd) == [4, "악성상품D", "XL", 0, 0, 50, "", "—", 0, "악성 재고"], xd)
    all_x = json.dumps([[("" if v is None else v) for v in r] for r in xr], ensure_ascii=False)
    check("발주 추천 .xlsx 값에 NaN/Infinity 없음", not BAD_TEXT_RE.search(all_x), all_x[:120])


@scenario("37", "매장", "리드타임·안전재고 변경 시 추천 발주 수량 정확도 + 음수 발주 없음")
def sc37(page):
    reset_store(page)
    sales = write_xlsx("sales_reorder.xlsx", [
        ["판매일", "상품명", "옵션", "판매수량"],
        ["2026-12-01", "테스트상품", "FREE", 10],
        ["2026-12-15", "테스트상품", "FREE", 20],
        ["2026-12-30", "테스트상품", "FREE", 30],
    ])
    stock = write_xlsx("stock_reorder.xlsx", [
        ["상품명", "옵션", "재고"],
        ["테스트상품", "FREE", 5],
        ["여유상품", "FREE", 100],
    ])
    upload_store_sales(page, sales, 3)
    upload_store_stock(page, stock, 2)
    def rec():
        a = inv_row(page, "테스트상품")
        b = inv_row(page, "여유상품")
        return (a[8] if a else None, b[8] if b else None, page.inner_text("#storeStatOrder").strip())
    check("기본(리드 10·여유 7): 판매 60/30일=일 2 → ceil(2×17−5)=29 · 여유상품 0 · 합계 29", rec() == ("29", "0", "29"), rec())
    fill(page, "#storeLead", "20")
    page.wait_for_timeout(150)
    check("리드타임 20일: ceil(2×27−5)=49 · 합계 49", rec() == ("49", "0", "49"), rec())
    fill(page, "#storeSafety", "10")
    page.wait_for_timeout(150)
    check("여유 재고 10일분: ceil(2×30−5)=55 · 합계 55", rec() == ("55", "0", "55"), rec())
    check("안내 문구: 최근 30일 판매 기준 · 입고까지 20일 · 여유 재고 10일분", page.inner_text("#storeInvNote").strip() == "최근 30일 판매 기준 · 입고까지 20일 · 여유 재고 10일분", page.inner_text("#storeInvNote"))
    fill(page, "#storeLead", "0")
    fill(page, "#storeSafety", "0")
    page.wait_for_timeout(150)
    check("리드·여유 0으로 내려도 음수 발주 없음 → 0 · 합계 0", rec() == ("0", "0", "0"), rec())


@scenario("38", "매장", "상단 제목 2줄 붙은 POS .xlsx 자동 머리글 인식 + 음수 반품 판매 건")
def sc38(page):
    reset_store(page)
    sales = write_xlsx("pos_sales.xlsx", [
        ["POS 매출 상세"],
        ["매장: 시흥점", "조회기간: 2026-12-01 ~ 2026-12-30"],
        ["판매일자", "상품명", "옵션", "판매수량"],
        ["2026-12-01", "에어포스 1", "250", 5],
        ["2026-12-15", "에어포스 1", "250", 4],
        ["2026-12-30", "에어포스 1", "250", -3],
        ["2026-12-10", "볼캡", "FREE", 2],
    ])
    stock = write_xlsx("pos_stock.xlsx", [["상품명", "옵션", "재고"], ["에어포스 1", "250", 1], ["볼캡", "FREE", 10]])
    upload_store_sales(page, sales, 4)
    check("제목 2줄 건너뛰고 POS 머리글 자동 인식 → 판매 4건 · 기간 30일", "4건" in page.inner_text("#storeFileNote") and page.input_value("#storeDays") == "30", (page.inner_text("#storeFileNote"), page.input_value("#storeDays")))
    upload_store_stock(page, stock, 2)
    today = today_iso(page)
    a = inv_row(page, "에어포스 1")
    b = inv_row(page, "볼캡")
    check("음수 반품 반영: 에어포스 1 250 판매량 6 (5+4−3) · 일평균 0.20 · 재고 1 · 소진 5일 · 추천 3 · 품절임박",
          a is not None and a[1:] == ["에어포스 1", "250", "6", "0.20", "1", "5일", add_days(today, 5), "3", "품절임박"], a)
    check("볼캡: 판매 2 · 일평균 0.07 · 재고 10 · 소진 150일 → 악성 재고 · 추천 0",
          b is not None and b[1:] == ["볼캡", "FREE", "2", "0.07", "10", "150일", add_days(today, 150), "0", "악성 재고"], b)
    check("통계: 상품·옵션 2개 · 품절임박 1개 · 악성 1개 · 추천 발주 3개",
          (page.inner_text("#storeStatSku").strip(), page.inner_text("#storeStatSoon").strip(), page.inner_text("#storeStatBad").strip(), page.inner_text("#storeStatOrder").strip()) == ("2", "1", "1", "3"),
          (page.inner_text("#storeStatSku"), page.inner_text("#storeStatSoon"), page.inner_text("#storeStatBad"), page.inner_text("#storeStatOrder")))


@scenario("39", "매장", "급여대장 3시트 .xlsx openpyxl 검증 (수식/NaN/undefined/Infinity 0건)")
def sc39(page):
    reset_store(page)
    f = write_xlsx("att_payroll.xlsx", [
        ATT_HEAD,
        ["김하늘", "2026-12-07", "09:00", "18:00", 60],
        ["김하늘", "2026-12-08", "09:00", "18:00", 60],
        ["박야간", "2026-12-07", "22:00", "04:00", 60],
    ])
    upload_store_att(page, f, 3)
    r1 = pay_row(page, "김하늘")
    r2 = pay_row(page, "박야간")
    exp1 = ["김하늘", "2", "16.0", "171,200", "34,240", "0", "205,440", "20,523", "184,917"]
    exp2 = ["박야간", "1", "5.0", "53,500", "0", "26,750", "80,250", "8,016", "72,234"]
    check("v8 화면 급여표: 김하늘(16h·주휴 34,240·지급 205,440·실지급 184,917)", r1 == exp1, {"exp": exp1, "got": r1})
    check("v8 화면 급여표: 박야간(5h·야간 26,750·지급 80,250·실지급 72,234)", r2 == exp2, {"exp": exp2, "got": r2})
    check("통계: 총 근무 21.0h · 지급 285,690 · 실지급 257,151 + 월 60시간 미만 4대보험 경고(#storeUnder60Warn · #storePayNote)",
          page.inner_text("#storeStatHours").strip() == "21.0" and page.inner_text("#storeStatGross").strip() == "285,690" and page.inner_text("#storeStatNet").strip() == "257,151"
          and page.is_visible("#storeUnder60Warn") and "월 60시간 미만" in page.inner_text("#storeUnder60Warn") and "고용보험 3개월 이상" in page.inner_text("#storeUnder60Warn") and "국민연금 기준" in page.inner_text("#storeUnder60Warn")
          and "월 60시간 미만" in page.inner_text("#storePayNote"),
          (page.inner_text("#storeStatHours"), page.inner_text("#storeStatGross"), page.inner_text("#storeStatNet"), page.inner_text("#storePayNote")[-80:]))

    name, path = download(page, "#storeDlPayXlsx", "39pay")
    wb = openpyxl.load_workbook(path)
    check("급여대장.xlsx · 시트 3장 [급여요약, 일별상세, 계산조건]", name == "급여대장.xlsx" and wb.sheetnames == ["급여요약", "일별상세", "계산조건"], (name, wb.sheetnames))
    sr = xl_rows(path, "급여요약")
    exp_sum = [
        ["이름", "근무일", "근무시간", "기본급", "주휴수당", "야간가산", "지급합계", "공제", "실지급"],
        ["김하늘", 2, 16, 171200, 34240, 0, 205440, 20523, 184917],
        ["박야간", 1, 5, 53500, 0, 26750, 80250, 8016, 72234],
        ["합계", "", 21, 224700, 34240, 26750, 285690, 28539, 257151],
        ["단시간 근무 주의", "월 60시간 미만 단시간 근무자는 4대보험 공제 대상이 다를 수 있음 (고용보험 3개월 이상·국민연금 기준 등 별도 확인 필요)", "", "", "", "", "", "", ""],
        ["주의", "2027년 기준 간이 계산 · 연장·휴일 가산수당 미계산 · 주휴수당 소정근로 개근 조건 별도 확인 · 세무·노무 신고 전 재확인", "", "", "", "", "", "", ""],
    ]
    check("v8 급여요약 시트: 개인 2행 + 합계 + 단시간 주의 + 주의(연장·휴일 가산수당 미계산) 행 수치 정확", [norm_none(r) for r in sr] == exp_sum, [norm_none(r) for r in sr])
    dr = xl_rows(path, "일별상세")
    exp_day = [
        ["이름", "날짜", "근무시간", "야간시간"],
        ["김하늘", "2026-12-07", 8, 0],
        ["박야간", "2026-12-07", 5, 5],
        ["김하늘", "2026-12-08", 8, 0],
    ]
    check("일별상세 시트: 날짜·이름 순 3행 (김하늘 8/0 · 박야간 5/5 · 김하늘 8/0)", dr == exp_day, dr)
    cr = xl_rows(path, "계산조건")
    exp_cond = [
        ["항목", "값"],
        ["기준 연도", "2027년 기준 (시급 10,700원 = 2027년 최저임금, 고용노동부 고시 제2026-60호)"],
        ["시급", 10700],
        ["급여형태", "4대보험 (근로자 부담) — 기본"],
        ["4대보험 요율(%)", 9.99],
        ["4대보험 요율 구성(2027)", "국민연금 5.0% + 건강보험 3.595% + 장기요양 0.4997% + 고용보험 0.9% = 9.9947% → 9.99% (고용보험 2.0% 인상안 미확정) — 총지급 × 요율 간이 계산"],
        ["사업장 규모", "5인 이상"],
        ["야간가산", "적용 (22~06시 0.5배 가산)"],
        ["주휴수당", "적용 (주 15시간 이상 · 개근 조건 별도 확인)"],
        ["단시간 근무 주의", "월 60시간 미만 단시간 근무자는 4대보험 공제 대상이 다를 수 있음 (고용보험 3개월 이상·국민연금 기준 등 별도 확인 필요) — 이 파일은 근무시간과 관계없이 입력한 요율을 일괄 공제합니다"],
        ["주의", "연장·휴일 가산수당 미계산 — 5인 이상 사업장은 연장·휴일수당 별도 계산 필요. 이 파일은 참고용이며 세무·노무 신고 전 재확인하세요."],
    ]
    check("v8 계산조건 시트: 기준 연도 2027 · 시급 10,700 · 4대보험 9.99% · 사업장 규모 · 단시간 주의 · 주의 행", cr == exp_cond, cr)

    formula_cells = []
    bad_cells = []
    nonfinite = []
    for sn in wb.sheetnames:
        ws = wb[sn]
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f" or (isinstance(c.value, str) and c.value.startswith("=")):
                    formula_cells.append(f"{sn}!{c.coordinate}={c.value!r}")
                if isinstance(c.value, str) and BAD_TEXT_RE.search(c.value):
                    bad_cells.append(f"{sn}!{c.coordinate}={c.value!r}")
                if isinstance(c.value, (int, float)) and not isinstance(c.value, bool) and not math.isfinite(c.value):
                    nonfinite.append(f"{sn}!{c.coordinate}={c.value!r}")
    check("전 시트 수식 셀 0건", len(formula_cells) == 0, formula_cells[:3])
    check("전 시트 NaN/undefined/Infinity/null 문자열 0건", len(bad_cells) == 0, bad_cells[:3])
    check("전 시트 비유한 숫자(inf/nan) 0건", len(nonfinite) == 0, nonfinite[:3])


@scenario("40", "매장", "리포트 카드 PNG 생성 + 콘솔 오류/pageerror 0건 확인")
def sc40(page):
    reset_store(page)
    page.click("#storeSampleBtn")
    page.wait_for_selector("#storePayResult:not([hidden])")
    page.wait_for_selector("#storeInvResult:not([hidden])")
    page.wait_for_timeout(250)
    model = page.evaluate("() => { const m = window.__docHelper.reportModel('store'); return m ? JSON.parse(JSON.stringify(m)) : null; }")
    bad = scan_bad(model)
    vals = [s["value"] for s in (model or {}).get("stats", [])]
    check("reportModel('store') 생성 · 통계 8개", model is not None and len(model.get("stats", [])) == 8 and "매장 재고·발주" in model.get("title", ""), (model or {}).get("title"))
    check("리포트 모델에 NaN/undefined/Infinity 0건", len(bad) == 0, bad[:3])
    check("v8 샘플 기준 수치: 상품·옵션 8개 · 알바 급여 총액 1,223,010원 · 실지급 합계 1,100,833원", all(x in vals for x in ["8개", "1,223,010원", "1,100,833원"]), vals)

    page.evaluate("() => { window.__drawn = []; if (!window.__fillPatched) { window.__fillPatched = true; window.__origFillText = CanvasRenderingContext2D.prototype.fillText; CanvasRenderingContext2D.prototype.fillText = function(text) { window.__drawn.push(String(text)); return window.__origFillText.apply(this, arguments); }; } }")
    name, path = download(page, "#storeReportPng", "40card")
    sig, size, w, h = png_info(path)
    drawn = page.evaluate("() => window.__drawn.slice()")
    today = today_iso(page)
    check("PNG 파일명 report-card-YYYY-MM-DD.png · PNG 시그니처 · 10KB 초과", name == f"report-card-{today}.png" and sig and size > 10240, (name, sig, size))
    check("리포트 카드 2x 해상도 (폭 1600px · 높이 1000px 초과)", w == 1600 and h > 1000, (w, h))
    check("Canvas에 그려진 텍스트에 NaN/undefined/Infinity 없음", len(drawn) > 10 and not any(BAD_TEXT_RE.search(t) for t in drawn), [t for t in drawn if BAD_TEXT_RE.search(t)][:3])
    check("Canvas에 제목·워터마크·주요 수치가 그려짐", any("매장 재고·발주" in t for t in drawn) and any("엑셀싹 · 내 기기 로컬 처리" in t for t in drawn) and "1,223,010원" in drawn, {"head": drawn[:2], "wm": any("내 기기 로컬 처리" in t for t in drawn)})
    check("#40 동안 콘솔 오류 0 · pageerror 0", len(CONSOLE_ERRORS) == CUR["c0"] and len(PAGE_ERRORS) == CUR["p0"], (CONSOLE_ERRORS[CUR["c0"]:], PAGE_ERRORS[CUR["p0"]:]))


# ------------------------------------------------------------------
# 메인 실행
# ------------------------------------------------------------------
def write_report(path, outcomes, selected_all):
    lines = []
    lines.append("# 🧪 40개 함정 시뮬레이션 전수 검증 결과 (엑셀싹 · doc-helper-web v11 · index.html)")
    lines.append("")
    lines.append(f"- 실행 스크립트: `work/doc-helper-web/test_qa_40.py` (Playwright + Chromium headless + 실제 `.xlsx`/`.csv` 업로드)")
    lines.append(f"- 실행 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} · 대상 파일: `work/doc-helper-web/index.html` (엑셀싹 v11 — 제미나이 v10 리뷰 최종 패치 5개 + 음수 수량 원가 왜곡 방어 + 극악 함정 15개 검증)")
    total_sc = len(outcomes)
    pass_sc = sum(1 for o in outcomes if o["ok"])
    fail_sc = total_sc - pass_sc
    total_sub = sum(len(o["checks"]) for o in outcomes)
    pass_sub = sum(1 for o in outcomes for c in o["checks"] if c["ok"])
    lines.append(f"- **시나리오 결과: {total_sc}개 중 {pass_sc} PASS / {fail_sc} FAIL** · 세부 체크 {total_sub}개 중 {pass_sub} 통과")
    g_ok = sum(1 for g in GLOBAL_CHECKS if g["ok"])
    lines.append(f"- 전체 점검: {g_ok}/{len(GLOBAL_CHECKS)} 통과 (콘솔 오류·pageerror·서버 종료)")
    lines.append("")
    lines.append("## 📋 40개 시나리오 결과표")
    lines.append("")
    lines.append("| # | 탭 | 시나리오 | 결과 | 세부 | 콘솔/pageerror |")
    lines.append("|---|---|---|---|---|---|")
    for o in outcomes:
        cnt_ok = sum(1 for c in o["checks"] if c["ok"])
        err_txt = f"{o['console_delta']} / {o['pageerror_delta']}"
        lines.append(f"| #{o['no']} | {o['tab']} | {o['title']} | {'✅ PASS' if o['ok'] else '❌ FAIL'} | {cnt_ok}/{len(o['checks'])} | {err_txt} |")
    lines.append("")
    lines.append("## ❌ 실패 시나리오 상세 (기대값 vs 실제값)")
    fails = [o for o in outcomes if not o["ok"]]
    if not fails:
        lines.append("- 없음 (40개 전부 통과)")
    for o in fails:
        lines.append(f"### #{o['no']} {o['title']}")
        for c in o["checks"]:
            if not c["ok"]:
                lines.append(f"- ❌ **{c['name']}**")
                lines.append(f"  - 실제: {c['detail']}")
        lines.append("")
    lines.append("## 🔎 전체 세부 체크 내역")
    for o in outcomes:
        lines.append("")
        lines.append(f"### #{o['no']} {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            lines.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    lines.append("")
    lines.append("## 🌐 전체 점검")
    for g in GLOBAL_CHECKS:
        lines.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — {g['detail']}" if g['detail'] else ""))
    lines.append("")
    Path(path).write_text("\n".join(lines), encoding="utf-8")


def main():
    wanted = [a for a in sys.argv[1:] if a in SCENARIOS]
    run_all = len(wanted) == 0
    nos = sorted(SCENARIOS.keys()) if run_all else sorted(set(wanted))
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
            gcheck("SheetJS CDN 로드 성공 · 앱 초기화 완료", ready is True, ready)
            if ready is not True:
                raise RuntimeError("SheetJS 로드 실패")

            for no in nos:
                sc = SCENARIOS[no]
                begin(no)
                try:
                    sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
                checks = CUR["checks"]
                ok = len(checks) > 0 and all(c["ok"] for c in checks)
                outcomes.append({
                    "no": no, "tab": sc["tab"], "title": sc["title"], "ok": ok,
                    "checks": [dict(c) for c in checks],
                    "console_delta": len(CONSOLE_ERRORS) - CUR["c0"],
                    "pageerror_delta": len(PAGE_ERRORS) - CUR["p0"],
                })
                print(f"--- #{no}: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")

            if run_all and "40" in nos and outcomes:
                o40 = outcomes[-1]
                check_ok = (o40["console_delta"] == 0 and o40["pageerror_delta"] == 0)
                gcheck("#40 시점 콘솔 오류 0 · pageerror 0", check_ok, (o40["console_delta"], o40["pageerror_delta"]))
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
    print(f"\n===== 시나리오 {len(outcomes)}개: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']} {o['title']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all and len(outcomes) == 40:
        write_report(BASE / "qa-40-report.md", outcomes, True)
        (TMP / "qa40_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-40-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
