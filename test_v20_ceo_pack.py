#!/usr/bin/env python3
"""엑셀싹 v20 — 사장님 TOP 5 + 추가 함정 #11~#20 실측 (test_v20_ceo_pack)

Playwright + Chromium으로 실제 화면을 조작하며 v20에서 새로 넣은 것을 하나하나 실측한다.
  1) 버그 5종 — ₩·￦·$ 통화기호 · 회계 음수((15,000)·△15,000) · % 파싱(할인율/비중 계산기)
  2) 동의어 머리글 병합 — 이름↔고객명↔성함 · 연락처↔전화번호↔휴대폰 · 매출↔금액↔결제금액 · 배송지↔주소
  3) 17자리 송장번호 XML 원문 복원 + openpyxl 실측
  4) CSV \\n=EVIL() · '  =TRIM()' 개행/공백 선행 수식 인젝션 방어
  5) 원본 행 수(30) · 빈 행 제거 수(2) 감사 기록 + 정리_리포트 '숫자 아님·빈 열' 경고
  6) 열 계산기 — 단가×수량(빈 열 자동 매칭) · ÷(0 나누기 방어) · +/− · 부동소수점 0.1+0.2 · 비중(%) · 할인율 적용
  7) 세로 합계·평균 행 원클릭 삽입 · 실행 취소 · .xlsx/.tsv 반영 · 시트명 sanitize/중복
  8) 함정 #11 병합 셀 · #12 숨김 행/열 · #13 전각 영문·숫자 · #14 NBSP/제로폭 공백 · #19 수식 결과 없음
  9) 함정 #20 15MB 초과 파일 사전 확인창

결과: work/doc-helper-web/qa-v20-ceo-pack-report.md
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
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8831
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v20_ceo_"))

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


def write_xlsx(name, rows, sheet="Sheet1", text_formula_guard=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    if text_formula_guard:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value[:1] in ("=", "+", "-", "@", "\t", "\r", "\n"):
                    c.data_type = "s"
    p = TMP / name
    wb.save(p)
    return p


def patch_xlsx_raw_value(path, sheet_xml, addr, raw):
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_xml:
                s = data.decode("utf-8")
                s2 = re.sub(r'(<c r="%s"[^>]*>\s*<v>)[^<]+(</v>)' % addr, r'\g<1>%s\g<2>' % raw, s)
                assert s2 != s
                data = s2.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)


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


def report_rows(path):
    wb = openpyxl.load_workbook(path)
    if "정리_리포트" not in wb.sheetnames:
        return wb, []
    ws = wb["정리_리포트"]
    return wb, [[("" if c.value is None else c.value) for c in r] for r in ws.iter_rows()]


def rp(rows, label):
    for r in rows:
        if r and str(r[0]).strip() == label:
            return r[1] if len(r) > 1 else ""
    return None


def rp_all(rows, label):
    return [r[1] if len(r) > 1 else "" for r in rows if r and str(r[0]).strip() == label]


# ================================================================
# #1 통화기호 · 회계 음수 · % 파싱
# ================================================================
@scenario(1, "₩·￦·$ 통화기호 · 회계 음수((15,000)·△15,000) · % 파싱")
def sc01(page):
    f = write_xlsx("v20_money.xlsx", [
        ["항목", "금액", "할인율"],
        ["통화1", "₩12,500", "10%"],
        ["통화2", "￦3,000", "0.15"],
        ["달러", "$1,200", "5%"],
        ["괄호음수", "(15,000)", ""],
        ["삼각음수", "△15,000", ""],
        ["원단위", "10,000원", ""],
    ], sheet="금액")
    upload_single(page, f)
    st = state_xl(page)
    d = st["data"]
    check("업로드 — ₩·₩(￦ 반각화)·$·괄호·△·원 값이 원문 그대로 보존",
          d[0][1] == "₩12,500" and d[1][1] == "₩3,000" and d[2][1] == "$1,200" and d[3][1] == "(15,000)" and d[4][1] == "△15,000",
          [r[1] for r in d])
    parsed = page.evaluate("""() => { const p = window.__docHelper.parseIntLike; return ['₩12,500','￦3,000','$1,200','(15,000)','△15,000','▲2,000','10,000원','-3,000','10%'].map(p); }""")
    check("parseIntLike — ₩12500 · ￦3000 · $1200 · (15,000)=-15000 · △15,000=-15000 · ▲2,000=-2000 · 10,000원=10000 · -3,000=-3000 · 10%는 null(합계에 안 섞임)",
          parsed == [12500, 3000, 1200, -15000, -15000, -2000, 10000, -3000, None], parsed)
    pct = page.evaluate("""() => { const p = window.__docHelper.parsePercentLike; return ['10%', 0.15, '5%', '0', 10, '', '무료'].map(p); }""")
    check("parsePercentLike — '10%'→10 · 0.15→15 · '5%'→5 · '0'→0 · 10→10 · 빈칸/‘무료’→null",
          pct == [10, 15, 5, 0, 10, None, None], pct)
    # 단순 계산(금액): 12500+3000+1200-15000-15000+10000 = -3300
    page.select_option("#numColSel", "1"); page.wait_for_timeout(120)
    calc = page.evaluate("() => ({sum: calcSum.textContent, count: calcCount.textContent, note: calcNote.textContent})")
    check("단순 계산 ‘금액’ — 숫자 6개 합 -3,300 (통화기호·회계 음수 모두 반영)",
          calc["count"] == "6개" and calc["sum"] == "-3,300", calc)
    # 할인율(%) 열: '10%'는 parseIntLike로 못 읽어도 퍼센트 계산기로는 읽힘 → 단순 계산은 '숫자 없음' 안내 그대로(퍼센트는 합계 제외)
    page.select_option("#numColSel", "2"); page.wait_for_timeout(120)
    calc2 = page.evaluate("() => calcNote.textContent")
    check("‘할인율’ 열은 합계 계산에서 ‘10%’·‘5%’를 숫자로 더하지 않음(숫자 1개만 사용, 5개 제외) 안내", "숫자가 아닌 값 5개" in str(calc2), calc2)
    # 열 계산기 할인율 적용: 금액 × (1 − 할인율%) — 빈칸 할인율은 0%
    reset_general(page)
    upload_single(page, f)
    page.select_option("#colCalcModeSel", "discount"); page.wait_for_timeout(60)
    page.select_option("#pctAmtSel", "1")
    page.select_option("#pctRateSel", "2"); page.wait_for_timeout(60)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(220)
    st2 = state_xl(page)
    d2 = st2["data"]
    # 통화1: 12500*0.9=11250 · 통화2: 3000*0.85=2550 · 달러: 1200*0.95=1140 · 괄호: -15000 · 삼각: -15000 · 원단위: 10000
    check("할인율 적용 — ‘10%’·‘0.15’(소수 비율)·‘5%’ 모두 읽어 11250 · 2550 · 1140 · 할인율 빈칸은 0%로 -15000 · 10000",
          len(st2["headers"]) == 4 and st2["headers"][3] == "할인적용금액" and d2[0][3] == 11250 and d2[1][3] == 2550
          and d2[2][3] == 1140 and d2[3][3] == -15000 and d2[4][3] == -15000 and d2[5][3] == 10000,
          {"h": st2["headers"], "v": [r[3] for r in d2]})


# ================================================================
# #2 동의어 머리글 병합
# ================================================================
@scenario(2, "동의어 머리글 병합 — 이름↔고객명↔성함 · 연락처↔전화번호↔휴대폰 · 매출↔금액↔결제금액")
def sc02(page):
    f1 = write_xlsx("1월.xlsx", [["이름", "연락처", "매출"], ["김민수", "010-1111-2222", 10000], ["이서연", "010-2222-3333", 20000]], sheet="1월")
    f2 = write_xlsx("2월.xlsx", [["고객명", "전화번호", "금액"], ["김민수", "010-1111-2222", 10000], ["박지훈", "010-3333-4444", 15000]], sheet="2월")
    f3 = write_xlsx("3월.xlsx", [["성함", "휴대폰", "결제금액"], ["김민수", "010-1111-2222", 10000], ["최유진", "010-4444-5555", 25000]], sheet="3월")
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(f1), str(f2), str(f3)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=20000)
    page.wait_for_timeout(250)
    st = state_xl(page)
    check("3개 파일 병합 — 머리글 [원본 파일, 이름, 연락처, 매출] 4열로 통합 (이름·고객명·성함 / 연락처·전화번호·휴대폰 / 매출·금액·결제금액)",
          st["headers"] == ["원본 파일", "이름", "연락처", "매출"] and st["rows"] == 6, st["headers"])
    check("병합 직후 — 2월 김민수·3월 김민수 행이 같은 이름·연락처·금액 열에 정확히 들어감",
          st["data"][2] == ["2월.xlsx", "김민수", "010-1111-2222", 10000] and st["data"][4] == ["3월.xlsx", "김민수", "010-1111-2222", 10000],
          st["data"])
    check("단계 로그에 ‘동의어 열 통합’ — 고객명 → 이름 · 전화번호 → 연락처 · 금액 → 매출",
          any("동의어 열 통합" in s and "고객명 → 이름" in s and "전화번호 → 연락처" in s and "금액 → 매출" in s for s in st["steps"]),
          st["steps"])
    page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(420)
    st2 = state_xl(page)
    check("스마트스토어 프리셋 — 통합된 덕분에 2월·3월 김민수(같은 행)도 중복으로 잡혀 6행 → 4행 · 중복 2행 제거",
          st2["rows"] == 4 and st2["dupRemoved"] == 2, {"rows": st2["rows"], "dup": st2["dupRemoved"]})
    # 한 파일 안에 같은 뜻의 열 두 개(금액·매출)는 합치지 않고 따로 둔다
    f4 = write_xlsx("4월.xlsx", [["금액", "매출"], [100, 200]], sheet="4월")
    f5 = write_xlsx("5월.xlsx", [["금액", "매출"], [300, 400]], sheet="5월")
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(f4), str(f5)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=20000)
    page.wait_for_timeout(220)
    st3 = state_xl(page)
    check("한 파일 안에 ‘금액’·‘매출’이 둘 다 있으면 합치지 않고 두 열로 보존(값 손실 0) — [원본 파일, 금액, 매출]",
          st3["headers"] == ["원본 파일", "금액", "매출"] and st3["data"][0] == ["4월.xlsx", 100, 200] and len(st3["data"]) == 2,
          st3)


# ================================================================
# #3 17자리 송장번호 XML 원문 복원
# ================================================================
@scenario(3, "17자리 송장번호 — XML <v> 원문 복원 (12345678901234567)")
def sc03(page):
    f = write_xlsx("v20_long.xlsx", [["송장번호", "상품", "수량"], [12345678901234567, "가방", 1], [12345, "신발", 2]], sheet="송장")
    patch_xlsx_raw_value(f, "xl/worksheets/sheet1.xml", "A2", "12345678901234567")
    upload_single(page, f)
    st = state_xl(page)
    check("업로드 직후 — A2가 문자열 ‘12345678901234567’ (끝자리 …570으로 뭉개지지 않음)", st["data"][0][0] == "12345678901234567" and isinstance(st["data"][0][0], str), st["data"][0])
    check("일반 숫자(12345)는 그대로 숫자 유지", st["data"][1][0] == 12345, st["data"][1])
    page.click('#recipePresets [data-preset="invoice"]'); page.wait_for_timeout(400)
    _, out = download(page, "#xlDlXlsxBtn", "long")
    wb = openpyxl.load_workbook(out)
    ws = wb.worksheets[0]
    c = ws.cell(row=2, column=1)
    check("openpyxl 실측 — A2 ‘12345678901234567’ 문자열 · 서식 ‘@’ (정밀도 100% 보존)",
          str(c.value) == "12345678901234567" and c.data_type == "s" and c.number_format == "@", (c.value, c.data_type, c.number_format))


# ================================================================
# #4 CSV 수식 인젝션 — 개행·공백 선행
# ================================================================
@scenario(4, "CSV 수식 인젝션 — \\n=EVIL() · '  =TRIM()' · 탭 선행")
def sc04(page):
    f = write_xlsx("v20_inject.xlsx", [["메모", "값"],
                                        ["\n=EVIL()", 1],
                                        ["  =TRIM(A1)", 2],
                                        ["\t=1+1", 3],
                                        ["+1-1+cmd", 4],
                                        ["안전한 글", 5]], sheet="메모", text_formula_guard=True)
    upload_single(page, f)
    _, cpath = download(page, "#xlDlCsvBtn", "inject")
    rows = list(csv.reader(io.StringIO(cpath.read_text(encoding="utf-8-sig"))))
    vals = [r[0] for r in rows[1:]]
    print("CSV 셀:", [repr(v) for v in vals])
    check("정리 전 원본 CSV — \\n=EVIL() 앞에 ' 부착 · '  =TRIM(A1)'도 ' 부착 · \\t=1+1 · +1-1+cmd 모두 ' 부착 · 안전한 글은 그대로",
          all(v.startswith("'") for v in vals[:4]) and len(vals) == 5 and vals[4] == "안전한 글", vals)
    check("CSV에 수식(=·+·-·@)으로 시작하는 셀 0개 (개행·공백 뒤 포함)", all(not re.match(r"^[\s]*[=+\-@]", v) for v in vals), vals)
    # TSV 복사 — 개행은 공백으로 바뀌고 ' 부착
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(250)
    tsv = page.evaluate("async () => await navigator.clipboard.readText()")
    tl = [ln.split("\t")[0] for ln in tsv.split("\n")]
    check("TSV 복사 — \\n=EVIL()는 한 줄 안에 ‘ '=EVIL()’로 무력화(셀 안 줄바꿈 0) · 7줄",
          len(tsv.split("\n")) == 7 and tl[1] == "' =EVIL()" or tl[1].startswith("'"), tl[:4])


# ================================================================
# #5 원본 행 수·빈 행 제거 감사 기록 + 리포트 경고
# ================================================================
@scenario(5, "원본 행 수 30 · 빈 행 제거 2 감사 기록 + 정리_리포트 ‘숫자 아님·빈 열’ 경고")
def sc05(page):
    rows = [["항목", "금액", "비고"]]
    for i in range(30):
        if i in (5, 17):
            rows.append(["", "", ""])
        elif i == 9:
            rows.append(["배", "무료", ""])
        else:
            rows.append([f"사과{i}", 1000 + i * 100, ""])
    # 데이터 30행(빈 행 2 포함) — 원본 30행 · 빈 행 제거 2 · 비운 뒤 28행
    f = write_xlsx("v20_audit.xlsx", rows, sheet="정산")
    upload_single(page, f)
    st = state_xl(page)
    check("업로드 — 화면 28행(빈 행 2 자동 제거) · 원본 행 수 30 · 빈 행 제거 수 2 · 원본 열 3",
          st["rows"] == 28 and st["origRows"] == 30 and st["blankRemoved"] == 2 and st["origCols"] == 3,
          {"rows": st["rows"], "orig": st["origRows"], "blank": st["blankRemoved"]})
    page.click("#xlBlankRowsBtn"); page.wait_for_timeout(160)
    t = toast_text(page)
    check("빈 행 삭제 버튼 — ‘빈 행이 없습니다. (불러올 때 자동으로 뺀 빈 행 2행은 …)’ 안내",
          "빈 행이 없습니다" in t and "자동" in t and "2행" in t, t)
    page.click("#xlTrimBtn"); page.wait_for_timeout(140)
    page.click("#dupFindBtn"); page.wait_for_timeout(160)
    if not page.is_disabled("#dupDelBtn"):
        page.click("#dupDelBtn"); page.wait_for_timeout(180)
    _, out = download(page, "#xlDlXlsxBtn", "audit")
    wb, rep = report_rows(out)
    amb = str(rp(rep, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    exs = rp_all(rep, "· 확인 예시")
    check("정리_리포트 — 원본 행 수 30 · 결과 행 수 28 · 빈 행 제거 수 2 (28/0 오기록 수정)",
          rp(rep, "원본 행 수") == 30 and rp(rep, "결과 행 수") == 28 and rp(rep, "빈 행 제거 수") == 2,
          {k: rp(rep, k) for k in ["원본 행 수", "결과 행 수", "빈 행 제거 수"]})
    check("정리_리포트 경고 — ‘숫자 아님 1칸’(‘무료’) + ‘빈 열 1개’(비고) · 확인 예시에 금액·비고 표시",
          "숫자 아님 1칸" in amb and "빈 열 1개" in amb and any("숫자 아님" in str(x) and "금액" in str(x) for x in exs)
          and any("빈 열" in str(x) and "비고" in str(x) for x in exs), {"amb": amb, "ex": exs})
    # 음수·회계 음수도 리포트에 안 잡히는지(정상 숫자로 인식)
    f2 = write_xlsx("v20_neg.xlsx", [["항목", "금액"], ["a", "(15,000)"], ["b", "△2,000"], ["c", "₩5,000"]], sheet="음수")
    upload_single(page, f2)
    _, out2 = download(page, "#xlDlXlsxBtn", "neg")
    _, rep2 = report_rows(out2)
    amb2 = str(rp(rep2, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    check("회계 음수·₩ 값이 있는 표는 리포트에 ‘숫자 아님’ 경고 0 (‘애매한 0건’)", "애매한 0건" in amb2, amb2)


# ================================================================
# #6 열 계산기 — × ÷ + - · 부동소수점 · 0 나누기 · 0 합계
# ================================================================
@scenario(6, "열 계산기 — ÷(0 나누기 방어) · +/− · 0.1+0.2=0.3 · 새 열 자동 이름")
def sc06(page):
    f = write_xlsx("v20_colcalc.xlsx", [
        ["항목", "A", "B"], ["r1", 10, 2], ["r2", 5, 0], ["r3", 9, 3], ["r4", 0.1, 0.2],
    ], sheet="계산")
    upload_single(page, f)
    page.select_option("#colCalcASel", "1")
    page.select_option("#colCalcOpSel", "/")
    page.select_option("#colCalcBSel", "2"); page.wait_for_timeout(80)
    note = page.inner_text("#colCalcNote")
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(220)
    st = state_xl(page)
    check("÷ — 안내에 ‘0으로 나누는 칸은 빈칸으로 둡니다’ · 새 열 ‘A÷B’ 추가 · 10/2=5 · 5/0 빈칸 · 9/3=3",
          "0으로 나누는 칸은 빈칸" in note and st["headers"] == ["항목", "A", "B", "A÷B"]
          and st["data"][0][3] == 5 and st["data"][1][3] == "" and st["data"][2][3] == 3 and st["data"][3][3] == 0.5,
          {"h": st["headers"], "v": [r[3] for r in st["data"]]})
    check("0으로 나누기 방어 — NaN·Infinity 없음 · 토스트에 ‘0으로 나누는 1칸은 빈칸으로’ 안내 · 기록 3칸",
          "0으로 나누는 1칸" in toast_text(page) and st["ec"]["colCalc"] == 3, (toast_text(page), st["ec"]))
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(200)
    # + 연산: A+B → 새 열 'A+B' · 0.1+0.2=0.3
    page.select_option("#colCalcOpSel", "+"); page.wait_for_timeout(60)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(220)
    st2 = state_xl(page)
    check("+ — 새 열 ‘A+B’ · r4 0.1+0.2=0.3 (부동소수점 쓰레기 자릿수 0)",
          st2["headers"][3] == "A+B" and st2["data"][3][3] == 0.3 and str(st2["data"][3][3]) == "0.3",
          {"v": [r[3] for r in st2["data"]]})
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(200)
    # − 연산
    page.select_option("#colCalcOpSel", "-"); page.wait_for_timeout(60)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(200)
    st3 = state_xl(page)
    check("− — ‘A-B’ 열: 8 · 5 · 6 · -0.1", st3["headers"][3] == "A−B" and [r[3] for r in st3["data"]] == [8, 5, 6, -0.1], st3["headers"])
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(200)
    # 가로 합계에서도 0.1+0.2 = 0.3
    if not page.is_checked("#rowCalcSumChk"):
        page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn"); page.wait_for_timeout(220)
    st4 = state_xl(page)
    # r4: avg (0.3)/2=0.15 · sum 0.3
    check("가로 합계 — r4 A+B 합 0.3 · 평균 0.15 (부동소수점 오차 없음)",
          st4["data"][3][3] == 0.15 and st4["data"][3][4] == 0.3, st4["data"][3])
    # 합계 0인 열은 비중(%) 계산 거부
    f2 = write_xlsx("v20_zero_sum.xlsx", [["항목", "값"], ["r1", 0], ["r2", 0]], sheet="영")
    upload_single(page, f2)
    page.select_option("#colCalcModeSel", "share"); page.wait_for_timeout(60)
    page.select_option("#pctShareSel", "1"); page.wait_for_timeout(60)
    page.click("#colCalcApplyBtn"); page.wait_for_timeout(200)
    st5 = state_xl(page)
    check("합계가 0인 열 비중(%) — 계산 거부 · ‘합계가 0이라 비중(%)을 계산할 수 없습니다’ 오류 · 열 추가 0 · NaN 없음",
          "합계가 0" in toast_text(page) and len(st5["headers"]) == 2 and all("NaN" not in str(c) for r in st5["data"] for c in r),
          {"toast": toast_text(page), "h": st5["headers"]})


# ================================================================
# #7 세로 합계·평균 행 + 시트명 sanitize/중복
# ================================================================
@scenario(7, "세로 합계·평균 행 삽입 · 실행 취소 · 시트명 31자/금지문자/중복")
def sc07(page):
    f = write_xlsx("v20_totals.xlsx", [["품목", "수량", "단가", "금액"], ["사과", 2, 1000, 2000], ["배", 3, 2000, 6000]], sheet="정리_리포트")
    upload_single(page, f)
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    st = state_xl(page)
    d = st["data"]
    check("합계·평균 행 — 2행 추가(4행) · ‘📊 합계’ 행 [수량 5 · 단가 3,000 · 금액 8,000] · ‘📊 평균’ 행 [2.5 · 1,500 · 4,000]",
          st["rows"] == 4 and d[2][0] == "📊 합계" and d[2][1] == 5 and d[2][2] == 3000 and d[2][3] == 8000
          and d[3][0] == "📊 평균" and d[3][1] == 2.5 and d[3][2] == 1500 and d[3][3] == 4000,
          {"sum": d[2], "avg": d[3]})
    check("합계 행 추가 — 단계 로그 ‘세로 합계·평균 행 추가 — 3개 숫자 열 · 합계·평균 2행’ · 기록 6칸(3개 숫자 열×2행)",
          any("세로 합계·평균 행 추가" in s and "3개 숫자 열" in s for s in st["steps"]) and st["ec"]["colCalc"] == 6,
          {"steps": st["steps"], "ec": st["ec"]})
    page.click("#colTotalsBtn"); page.wait_for_timeout(160)
    check("두 번 누르면 — ‘이미 표 맨 아래에 합계·평균 행이 있습니다’ 안내 · 행 증가 0",
          "이미" in toast_text(page) and state_xl(page)["rows"] == 4, toast_text(page))
    page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); }")
    page.keyboard.press("Control+z"); page.wait_for_timeout(240)
    st_u = state_xl(page)
    check("Ctrl+Z 1번 — 2행 삭제되어 2행 원복 · 기록 0", st_u["rows"] == 2 and st_u["ec"]["colCalc"] == 0, (st_u["rows"], st_u["ec"]))
    page.click("#colTotalsBtn"); page.wait_for_timeout(220)
    # 다운로드 — 시트 이름이 ‘정리_리포트’인 파일이어도 데이터 시트는 ‘정리결과’로 비켜서 충돌 없음 + 합계 행 포함
    name, out = download(page, "#xlDlXlsxBtn", "totals")
    wb = openpyxl.load_workbook(out)
    ws = wb.worksheets[0]
    vals = [[c.value for c in r] for r in ws.iter_rows()]
    # v21: 합계·평균 행은 진짜 엑셀 수식(=SUM/AVERAGE)로 저장되므로 캐시 값은 data_only=True로 확인합니다
    wb_cache = openpyxl.load_workbook(out, data_only=True)
    vals_cache = [[c.value for c in r] for r in wb_cache.worksheets[0].iter_rows()]
    check("다운로드 — 시트 [정리결과, 정리_리포트] (데이터 시트명 충돌 회피) · 5줄(머리글+2행+합계·평균)에 합계·평균 행 반영",
          wb.sheetnames == ["정리결과", "정리_리포트"] and len(vals) == 5 and vals[3][0] == "📊 합계" and vals[4][0] == "📊 평균"
          and vals_cache[3][3] == 8000, {"sheets": wb.sheetnames, "last": vals[2:], "cache": vals_cache[3:5]})
    sn = page.evaluate("""() => { const s = window.__docHelper.safeSheetName; const out = s('매출/정산:2026*?[x]\\\\y' + '가'.repeat(40)); return { out, len: out.length, bad: /[\\\\\\/\\[\\]:*?]/.test(out) }; }""")
    check("시트명 sanitize — 금지 문자(:*?/\\[]) 제거·공백 정리 · 31자 이하로 자름",
          sn["len"] <= 31 and sn["len"] > 0 and not sn["bad"], sn)
    check("시트명이 모두 공백/금지문자면 ‘정리결과’로 대체",
          page.evaluate("() => window.__docHelper.safeSheetName('///***:::???') ") == "정리결과", "")


# ================================================================
# #8 함정 #11~#14 · #19 — 병합 셀 · 숨긴 행/열 · 전각 · NBSP/ZWSP · 수식 결과 없음
# ================================================================
@scenario(8, "병합 셀 · 숨긴 행/열 · 전각 영문/숫자 · NBSP/제로폭 · 수식 결과 없음(<f>만)")
def sc08(page):
    # --- #11 병합 셀 ---
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "병합"
    ws.append(["이름", "금액", "메모"])
    ws.append(["그룹A", 1000, "x"])
    ws.append([None, 2000, "y"])
    ws.merge_cells("A2:A3")
    p = TMP / "v20_merged.xlsx"; wb.save(p)
    upload_single(page, p)
    st = state_xl(page)
    notice = page.inner_text("#xlDataNotice")
    check("#11 병합 셀 — A2:A3 병합을 좌상단 값 ‘그룹A’로 펼쳐 두 행 모두 채움 · 안내 배너 ‘병합된 셀 1개’ 표시",
          st["data"][1][0] == "그룹A" and "병합된 셀 1개" in notice and not page.evaluate("document.getElementById('xlDataNotice').hidden"),
          {"row2": st["data"][1], "notice": notice})
    # --- #12 숨긴 행/열 ---
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "숨김"
    ws.append(["이름", "금액", "메모"])
    ws.append(["김철수", 1000, "a"])
    ws.append(["퇴사자", 9000, "숨김행"])
    ws.append(["이영희", 2000, "b"])
    ws.row_dimensions[3].hidden = True
    ws.column_dimensions["C"].hidden = True
    p2 = TMP / "v20_hidden.xlsx"; wb.save(p2)
    upload_single(page, p2)
    st2 = state_xl(page)
    notice2 = page.inner_text("#xlDataNotice")
    check("#12 숨긴 행·열 — ‘숨긴 행 1개 · 숨긴 열 1개’ 안내 · 데이터는 3행 그대로 포함(퇴사자 행·메모 열 보존)",
          "숨긴 행 1개" in notice2 and "숨긴 열 1개" in notice2 and st2["rows"] == 3 and st2["data"][1][0] == "퇴사자" and st2["headers"] == ["이름", "금액", "메모"],
          {"rows": st2["rows"], "notice": notice2})
    # --- #13 전각 영문/숫자 + #14 NBSP/ZWSP ---
    f3 = write_xlsx("v20_fullwidth.xlsx", [
        ["코드", "이름", "금액"],
        ["Ａ－１００１", "김\u00a0철수", "１０，０００"],
        ["A-1001", "김철수\u200b", "10,000"],
    ], sheet="전각")
    upload_single(page, f3)
    st3 = state_xl(page)
    check("#13 전각 → 반각 — ‘Ａ－１００１’→‘A-1001’ · ‘１０，０００’→‘10,000’ (전각 영문까지)",
          st3["data"][0][0] == "A-1001" and st3["data"][0][2] == "10,000", st3["data"][0])
    check("#14 NBSP·제로폭 제거 — ‘김\\u00a0철수’·‘김철수\\u200b’ 모두 ‘김철수’로 정리",
          st3["data"][0][1] == "김철수" and st3["data"][1][1] == "김철수", [r[1] for r in st3["data"]])
    page.click("#dupFindBtn"); page.wait_for_timeout(200)
    dup_text = page.inner_text("#dupResult")
    check("#13·#14 덕분에 전각/반각·NBSP/제로폭 차이이던 두 행이 같은 행 중복으로 잡힘(1건)",
          "중복 1건" in dup_text and state_xl(page)["ec"].get("trim", 0) == 0, dup_text[:120])
    # --- #19 수식 결과(<v>) 없는 수식 셀 ---
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "수식"
    ws.append(["항목", "수량", "단가", "합계"])
    ws.append(["사과", 2, 1000, "=B2*C2"])
    ws.append(["배", 3, 2000, "=B3*C3"])
    p4 = TMP / "v20_formula.xlsx"; wb.save(p4)
    zin = zipfile.ZipFile(p4)
    xml = zin.read("xl/worksheets/sheet1.xml").decode("utf-8")
    has_f = "<f>" in xml
    upload_single(page, p4)
    st4 = state_xl(page)
    notice4 = page.inner_text("#xlDataNotice")
    check("#19 수식만 있고 결과 값(<v>)이 없는 파일 — ‘계산 결과가 저장되지 않은 수식 셀 2칸 … 엑셀에서 한 번 열어 저장’ 안내",
          has_f and "수식 셀 2칸" in notice4 and "엑셀에서 한 번 열어 저장" in notice4, {"notice": notice4, "has_f": has_f})
    check("#19 수식 칸 값은 빈칸 그대로(거짓 계산값을 만들지 않음) · 콘솔 오류 0", st4["data"][0][3] == "" and len(CONSOLE_ERRORS) == 0, st4["data"])


# ================================================================
# #9 함정 #20 — 15MB 초과 파일 사전 확인
# ================================================================
@scenario(9, "15MB 초과 파일 — 불러오기 전 확인창 · 취소하면 안 읽음")
def sc09(page):
    big = TMP / "v20_huge.csv"
    line = "주문번호,고객명,금액\n"
    with open(big, "w", encoding="utf-8") as fh:
        fh.write(line)
        chunk = "A-0001,홍길동,10000\n" * 5000
        for _ in range(170):  # 약 18.7MB
            fh.write(chunk)
    size_mb = round(big.stat().st_size / 1048576, 1)
    reset_general(page)
    d0 = len(DIALOGS)
    page.set_input_files("#xlFileInput", str(big))
    page.wait_for_timeout(500)
    t = toast_text(page)
    check("#20 15MB 초과(약 %.1fMB) — 확인창 표시 후 취소하면 ‘큰 파일 불러오기를 취소했습니다’ · 작업 화면 안 열림" % size_mb,
          len(DIALOGS) == d0 + 1 and "아주 큽니다" in DIALOGS[-1] and "취소했습니다" in t and not page.is_visible("#workView"),
          {"dialogs": DIALOGS[-1:], "toast": t})
    big.unlink()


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
        L.append("# 🧊 엑셀싹 v20 — 사장님 TOP 5 + 추가 함정 #11~#20 실측 리포트 (qa-v20-ceo-pack)")
        L.append("")
        L.append(f"- 실행 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (KST) · 대상: `work/doc-helper-web/index.html` ({ (BASE / 'index.html').stat().st_size:,} bytes, v20)")
        L.append("- 실행 방법: `python3 test_v20_ceo_pack.py` — Playwright Chromium으로 실제 업로드·클릭·다운로드, openpyxl로 .xlsx 재검증.")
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
        L.append("- 17자리 정밀도 복원은 **파일 XML에 17자리 원문이 실제로 들어있는 경우**에만 가능합니다. openpyxl처럼 저장 단계에서 과학표기(1.234567890123457e+16)로 뭉개 저장한 파일은 이미 원문이 없어 복원할 수 없습니다(같은 한계는 Excel도 15자리까지만 정밀 저장).")
        L.append("- 숨긴 행·열(#12)은 자동 제외하지 않고 **개수 안내 후 그대로 포함**합니다(의도치 않은 데이터 삭제 방지). 빼려면 표에서 직접 지우면 됩니다.")
        L.append("- 병합 셀(#11)은 좌상단 값을 범위 전체에 채우는 방식이라, 세로로 병합된 셀은 아래 행에도 같은 값이 반복됩니다(합계·중복 계산을 막기 위해 자동 합산하지 않음).")
        L.append("- 15MB 초과(#20)는 Web Worker 분리 대신 **확인창 안내**로 막았습니다. 50,000행 초과는 불러온 뒤 토스트로 안내합니다.")
        L.append("")
        (BASE / "qa-v20-ceo-pack-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")
        print("리포트 작성:", BASE / "qa-v20-ceo-pack-report.md")

    print("\n===== v20 CEO pack 결과 =====")
    allok = True
    for o in outcomes:
        okc = sum(1 for c in o["checks"] if c["ok"])
        bad = [c["name"] for c in o["checks"] if not c["ok"]]
        print(f"  #{o['no']:02d} {okc}/{len(o['checks'])}" + ((" FAIL: " + "; ".join(bad)) if bad else ""))
        allok = allok and not bad
    return 0 if allok else 1


if __name__ == "__main__":
    sys.exit(main())
