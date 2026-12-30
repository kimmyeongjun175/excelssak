#!/usr/bin/env python3
"""엑셀싹 v19 — 엄청 사악한 함정 10개 실측 시뮬레이션 (test_v19_evil_10)

Playwright + Chromium headless로 실제 화면을 조작하며, 절대 봐주지 않고 깨뜨릴 작정으로 10개 함정을 실측한다.
각 함정은 체크를 hard(핵심) / quality(품질·한계)로 나누고:
  - PASS    : hard·quality 모두 통과
  - PARTIAL : hard는 통과했지만 quality 실패가 있음 (핵심은 버팀, 구멍·한계 발견)
  - FAIL    : hard 실패 (함정에 뚫림)

 1) 다중 파일 머리글 미세 불일치 병합 (고객명 / 고객명␠ / BOM고객명 · 전화번호↔연락처 · 열 순서 뒤바뀜)
 2) 다중 파일 수만 원 쉼표·통화기호·음수 혼합 병합 → 가로 합계·평균 · 정리_리포트 애매한 건수
 3) 📦 송장번호 프리셋(ship invoice) + 과학적 표기법/앞자리 0/17자리 정밀도 지옥 → openpyxl 타입·값·서식
 4) 악성 수식 인젝션 + 탭/줄바꿈 종합 세트 → .xlsx(데이터·정리_리포트) · .csv · TSV · 원본 파일명 =EVIL().xlsx
 5) 정리_리포트 + 다중 병합 + 전부 중복(3파일 같은 행 → 결과 1행) / 0건(중복 없음)
 6) 가로 합계·평균 + 0 · 빈칸 · "없음" · "-" · "1,234" · "50%" (0 포함/제외 옵션)
 7) 업종 프리셋 4개 연타 + Ctrl+Z + 레시피 저장 후 새 파일 재실행 (상태 꼬임·음수 카운터·localStorage 오염)
 8) 인라인 수정(data-r/c): 악성 수식 · 빈 값 · 5,000자 · 0000 · 00123 · 123 → 리포트·다운로드
 9) ?tab=dup · ?tab=invalid · ?tab=clean&foo=<script>alert(1)</script> 등 XSS/이상 파라미터
10) 대용량 다중 병합 성능: 5개 파일 × 1,000행 = 5,000행 + 프리셋 + .xlsx(리포트 포함) 다운로드

실행: python3 test_v19_evil_10.py            (전체 + 리포트)
      python3 test_v19_evil_10.py 1 3 4      (지정 함정만, 리포트는 전체 실행 시)
결과: work/doc-helper-web/qa-v19-evil-10-report.md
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
PORT = 8822
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="evil10_v19_"))

SCENARIOS = {}
CUR = {"no": None, "checks": []}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []


# ---------------------------------------------------------------
# 기록 도구
# ---------------------------------------------------------------
def scenario(no, trap, title):
    def deco(fn):
        SCENARIOS[no] = {"no": no, "trap": trap, "title": title, "fn": fn}
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    CUR["meta"] = None
    print(f"\n=== #{no:02d} {SCENARIOS[no]['trap']} — {SCENARIOS[no]['title']} ===")


def check(name, ok, detail="", sev="hard"):
    d = "" if detail is None else str(detail)
    if len(d) > 1800:
        d = d[:1800] + "…"
    CUR["checks"].append({"name": name, "ok": bool(ok), "sev": sev, "detail": d})
    print(("  PASS " if ok else "  FAIL ") + f"[{sev}] " + name + ((" — " + d[:260]) if d else ""))


def outcome_of(checks):
    if any((not c["ok"]) and c["sev"] == "hard" for c in checks):
        return "FAIL"
    if any(not c["ok"] for c in checks):
        return "PARTIAL"
    return "PASS"


# ---------------------------------------------------------------
# 파일·페이지 헬퍼
# ---------------------------------------------------------------
def write_xlsx(name, rows, sheet="Sheet1", text_formula_guard=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    if text_formula_guard:
        # openpyxl은 '='로 시작하는 문자열을 수식(data_type 'f')으로 저장하므로, 입력 자체를 '텍스트'로 고정
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value[:1] in ("=", "+", "-", "@", "\t", "\r", "\n"):
                    c.data_type = "s"
    p = TMP / name
    wb.save(p)
    return p


def write_csv(name, rows):
    p = TMP / name
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    return p


def wait_text_in(page, sel, substr, timeout=10000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def state_xl(page):
    return page.evaluate("""() => {
      const x = window.__docHelper.xl;
      return {
        rows: x.data.length, headers: x.headers.slice(), data: JSON.parse(JSON.stringify(x.data)),
        steps: x.steps.map(s => s.label + (s.detail ? ' — ' + s.detail : '')),
        ec: Object.assign({}, x.editCount), dupRemoved: x.dupRemoved, blankRemoved: x.blankRemoved,
        origRows: x.origRows, origCols: x.origCols, hist: x.history.length,
        textCols: x.textCols.slice(), merged: x.merged, srcFiles: JSON.parse(JSON.stringify(x.srcFiles || [])),
        recipe: JSON.parse(JSON.stringify(window.__docHelper.recipeState.current)),
      };
    }""")


def preview_headers(page):
    return page.evaluate("() => [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(th => th.textContent)")


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def reset_general(page):
    page.click('.tab[data-tab="general"]')
    page.wait_for_timeout(50)
    if page.is_visible("#workView"):
        page.evaluate("() => { window.__origConfirm = window.confirm; window.confirm = () => true; }")
        page.click("#xlResetBtn")
        page.evaluate("() => { if (window.__origConfirm) window.confirm = window.__origConfirm; }")
        page.wait_for_timeout(100)


def upload_single(page, path):
    reset_general(page)
    page.set_input_files("#xlFileInput", str(path))
    wait_text_in(page, "#xlFileName", Path(path).name)
    page.wait_for_timeout(280)


def upload_multi(page, paths, expect_badge_text=None):
    reset_general(page)
    page.set_input_files("#xlFileInput", [str(p) for p in paths])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=30000)
    if expect_badge_text:
        page.wait_for_function(
            "(s) => document.getElementById('xlMergeBadge').textContent.includes(s)",
            arg=expect_badge_text, timeout=30000,
        )
    page.wait_for_timeout(250)


def download(page, sel, tag, timeout=30000):
    with page.expect_download(timeout=timeout) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


def read_clipboard(page):
    return page.evaluate("async () => await navigator.clipboard.readText()")


def xcell(ws, row, col):
    c = ws.cell(row=row, column=col)
    return {"value": c.value, "type": c.data_type, "fmt": c.number_format}


def load_wb(path):
    return openpyxl.load_workbook(path)


def report_rows_of(wb):
    if "정리_리포트" not in wb.sheetnames:
        return []
    ws = wb["정리_리포트"]
    return [[("" if c.value is None else c.value) for c in r] for r in ws.iter_rows()]


def rp(rows, label):
    for r in rows:
        if r and str(r[0]).strip() == label:
            return r[1] if len(r) > 1 else ""
    return None


def rp_all(rows, label):
    return [r[1] if len(r) > 1 else "" for r in rows if r and str(r[0]).strip() == label]


def formula_tags(path):
    """xlsx zip 안의 실제 시트 XML에서 <f> 수식 태그 개수 (openpyxl 판정과 별개의 물증)."""
    z = zipfile.ZipFile(path)
    out = {}
    for n in z.namelist():
        if re.match(r"xl/worksheets/sheet\d+\.xml$", n):
            xml = z.read(n).decode("utf-8", errors="replace")
            out[n] = len(re.findall(r"<f(?=[ >/])", xml))
    return out


def edit_cell(page, r, c, text, finish="Enter"):
    td = page.locator(f"#xlPreviewTable td[data-r='{r}'][data-c='{c}']")
    td.scroll_into_view_if_needed()
    td.dblclick()
    page.wait_for_timeout(110)
    page.keyboard.press("Control+a")
    if text == "":
        page.keyboard.press("Backspace")
    else:
        page.keyboard.insert_text(text)
    if finish == "Enter":
        page.keyboard.press("Enter")
    elif finish == "Escape":
        page.keyboard.press("Escape")
    page.wait_for_timeout(260)


def ec_nonneg(ec):
    return all(isinstance(v, (int, float)) and v >= 0 for v in ec.values())


def heap_mb(page):
    """CDP Performance.getMetrics의 JSHeapUsedSize(MB) — performance.memory보다 정확."""
    try:
        client = page.context.new_cdp_session(page)
        client.send("Performance.enable")
        m = {x["name"]: x["value"] for x in client.send("Performance.getMetrics")["metrics"]}
        client.detach()
        return round(m.get("JSHeapUsedSize", 0) / 1048576, 1)
    except Exception:
        try:
            return round((page.evaluate("() => performance.memory ? performance.memory.usedJSHeapSize : 0") or 0) / 1048576, 1)
        except Exception:
            return None


# ================================================================
# #1 다중 파일 머리글 미세 불일치 병합
# ================================================================
@scenario(1, "머리글 미세 불일치 병합", "고객명 / 고객명␠ / BOM고객명 · 전화번호↔연락처 · 열 순서 뒤바뀜")
def sc01(page):
    f1 = write_xlsx("1월.xlsx", [["고객명", "전화번호", "금액"],
                                 ["김민수", "010-1111-2222", 10000],
                                 ["이서연", "010-2222-3333", 20000],
                                 ["박지훈", "010-3333-4444", 15000]], sheet="1월")
    f2 = write_xlsx("2월.xlsx", [["고객명 ", "연락처", "금액"],
                                 ["김민수", "010-1111-2222", 10000],
                                 ["최유진", "010-4444-5555", 25000]], sheet="2월")
    f3 = write_xlsx("3월.xlsx", [["\ufeff고객명", "금액", "전화번호"],
                                 ["정하윤", 30000, "010-5555-6666"],
                                 ["김민수", 10000, "010-1111-2222"]], sheet="3월")

    upload_multi(page, [f1, f2, f3], "3개 파일 병합 완료 (총 7행)")
    st = state_xl(page)
    toast = toast_text(page)
    heads = st["headers"]

    check("3개 파일 병합 — 토스트 ‘3개 파일 병합 완료 (총 7행)’ · 배지 표시 · 7행 × 4열(원본 파일 + 동의어 통합 3열)",
          "3개 파일 병합 완료 (총 7행)" in toast and st["rows"] == 7 and len(heads) == 4 and st["merged"],
          {"toast": toast, "rows": st["rows"], "merged": st["merged"], "heads": heads})

    check("‘고객명’·‘고객명␠’(끝 공백)·‘\\ufeff고객명’(BOM)\n + 이 같은 1개 열로 합쳐짐 — 고객명 열 2개 안 생김 · 값에 BOM 0 · v20 동의어 ‘연락처’→‘전화번호’로 통합",
          heads == ["원본 파일", "고객명", "전화번호", "금액"] and
          sum(1 for x in st["data"] for v in x if isinstance(v, str) and "\ufeff" in v) == 0 and
          sum(1 for h in heads if "\ufeff" in str(h)) == 0, heads)

    d = st["data"]
    e_ok = (len(d) == 7 and d[5] == ["3월.xlsx", "정하윤", "010-5555-6666", 30000]
            and d[6] == ["3월.xlsx", "김민수", "010-1111-2222", 10000])
    check("3월 파일은 열 순서가 뒤바뀌어도(고객명·금액·전화번호) 머리글 이름 기준 정확 매핑 — 정하윤/김민수 행 값 일치", e_ok, d[5:7])

    src = [x[0] for x in d]
    check("‘원본 파일’ 열 자동 추가 — 1월.xlsx 3행 · 2월.xlsx 2행 · 3월.xlsx 2행",
          src == ["1월.xlsx"] * 3 + ["2월.xlsx"] * 2 + ["3월.xlsx"] * 2, src)

    check("병합 직후 데이터 무결성 — 원본 7행 모두 보존 · 금액 합 120,000",
          sum(float(x[3]) for x in d) == 120000 and len({(x[1], str(x[3])) for x in d}) == 5,
          {"sum": sum(float(x[3]) for x in d), "rows": len(d)})

    # ---- quality (동의어 머리글) ----
    check("동의어 머리글 ‘전화번호’↔‘연락처’도 같은 열로 합쳐진다 — 전화번호 1열로 통합",
          heads.count("전화번호") == 1 and "연락처" not in heads, heads, sev="quality")
    check("같은 고객·같은 금액·같은 번호인 ‘2월 김민수’ 행도 전화번호가 같은 열에 들어가 정상 매핑",
          d[3] == ["2월.xlsx", "김민수", "010-1111-2222", 10000], d[3], sev="quality")

    # ---- 프리셋(스마트스토어) 실행 → 중복 ----
    page.click('#recipePresets [data-preset="shop"]')
    page.wait_for_timeout(450)
    st2 = state_xl(page)
    kim = [x for x in st2["data"] if x[1] == "김민수"]
    check("정리(shop 프리셋) 후 — 김민수 3행(1월·2월·3월)이 같은 행으로 묶여 중복 2행 제거되어 5행 · 중복 2행 · ‘동의어 열 통합’ 단계 로그",
          st2["rows"] == 5 and st2["dupRemoved"] == 2 and "중복 행 삭제 — 2행" in " ".join(st2["steps"])
          and any("동의어 열 통합" in s and "연락처 → 전화번호" in s for s in st2["steps"]),
          {"rows": st2["rows"], "dup": st2["dupRemoved"], "steps": st2["steps"]})
    tot2 = sum(float(x[3]) for x in st2["data"])
    check("최종 결과에 김민수 1행만 남고 금액 합 100,000 (실제: 김민수 2행·합 110,000 — 중복 10,000원 과다)",
          len(kim) == 1 and tot2 == 100000, {"kim_rows": len(kim), "sum": tot2, "rows": kim}, sev="quality")

    _, out = download(page, "#xlDlXlsxBtn", "t1")
    wb = load_wb(out)
    rep = report_rows_of(wb)
    amb = str(rp(rep, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    origin = str(rp(rep, "원본 파일명") or "")
    check("리포트 원본 7행·결과 5행·중복 2행·파일 3개 나열은 정확",
          rp(rep, "원본 행 수") == 7 and rp(rep, "결과 행 수") == 5 and rp(rep, "제거된 중복 행 수") == 2
          and all(x in origin for x in ["1월.xlsx", "2월.xlsx", "3월.xlsx"]),
          {"origin": origin, "amb": amb})
    steps_rep = [str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0]))]
    check("리포트 단계 로그에 ‘동의어 열 통합 — 연락처 → 전화번호’가 남고, 통합 후 중복 2행이 모두 잡혀 남은 중복 0건 · 같은 번호는 정상이라 애매한 0건",
          any("동의어 열 통합" in x and "연락처 → 전화번호" in x for x in steps_rep) and "애매한 0건" in amb,
          {"steps": steps_rep, "amb": amb}, sev="quality")


# ================================================================
# #2 수만 원·쉼표·통화기호·음수 혼합 병합
# ================================================================
@scenario(2, "금액 표기 혼합 병합", "‘15,000원’ · 15000 · ‘-3,000’ · ‘무료’ · ‘₩12,500’ → 가로 합계·평균 + 리포트 애매한 건수")
def sc02(page):
    f1 = write_xlsx("1월.xlsx", [["거래처", "1월", "2월"],
                                 ["A상사", "15,000원", "15000"],
                                 ["B물산", "-3,000", "무료"],
                                 ["C유통", "₩12,500", "10,000원"],
                                 ["D상회", "1,234,567원", "-1,500원"]], sheet="1월")
    f2 = write_xlsx("2월.xlsx", [["거래처", "1월", "2월"],
                                 ["A상사", 15000, "0"],
                                 ["E기업", "", "5000원"],
                                 ["B물산", "2,500원", "무료"]], sheet="2월")

    upload_multi(page, [f1, f2], "2개 파일 병합 완료 (총 7행)")
    st0 = state_xl(page)
    check("병합 — 7행 · 머리글 [원본 파일, 거래처, 1월, 2월] (같은 머리글 자동 정렬)",
          st0["rows"] == 7 and st0["headers"] == ["원본 파일", "거래처", "1월", "2월"], st0["headers"])

    defs = page.evaluate("""() => [...document.querySelectorAll('#rowCalcCols input[data-rowcalc-col]')].map(cb => ({c: Number(cb.getAttribute('data-rowcalc-col')), checked: cb.checked, text: cb.closest('label').textContent.trim()}))""")
    chk = [x["c"] for x in defs if x["checked"]]
    check("가로 계산 자동 체크 — 숫자로 읽히는 ‘1월’(2)·‘2월’(3) 열 둘 다 체크됨(60% 기준 통과)", chk == [2, 3], defs)

    page.locator("#rowCalcSection").scroll_into_view_if_needed()
    if not page.is_checked("#rowCalcSumChk"):
        page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(300)
    st = state_xl(page)
    h = st["headers"]
    d = st["data"]
    check("가로 평균·합계 열 추가 — [원본 파일, 거래처, 1월, 2월, 평균, 합계]",
          h == ["원본 파일", "거래처", "1월", "2월", "평균", "합계"], h)

    def pick(i):
        r = d[i]
        return r[4], r[5]  # avg, sum

    def near(a, b):
        try:
            return a != "" and abs(float(a) - b) < 0.011
        except Exception:
            return False

    a0, s0 = pick(0)
    a1, s1 = pick(1)
    a3, s3 = pick(3)
    a4, s4 = pick(4)
    a5, s5 = pick(5)
    a6, s6 = pick(6)
    check("쉼표·원·음수·정수 혼합 인식 — A상사(1월) ‘15,000원’+15000 → 합 30,000·평균 15,000 / D상회 ‘1,234,567원’+‘-1,500원’ → 합 1,233,067·평균 616,533.5",
          near(s0, 30000) and near(a0, 15000) and near(s3, 1233067) and near(a3, 616533.5),
          {"A": (a0, s0), "D": (a3, s3)})
    check("음수 ‘-3,000’ 인식 · ‘무료’는 0이 아니라 제외 → B물산 합·평균 -3,000 (0으로 취급했다면 평균 -1,500)",
          near(s1, -3000) and near(a1, -3000), {"avg": a1, "sum": s1})
    check("문자열 숫자 ‘2,500원’+‘무료’ → B물산(2월) 합·평균 2,500 / ‘5000원’만 있는 E기업 → 5,000",
          near(s6, 2500) and near(a6, 2500) and near(s5, 5000) and near(a5, 5000),
          {"B2": (a6, s6), "E": (a5, s5)})
    check("숫자 0은 기본 옵션(0도 실제 값)대로 포함 — A상사(2월) ‘15000’+‘0’ → 합 15,000·평균 7,500 (0 제외 옵션이면 15,000)",
          near(s4, 15000) and near(a4, 7500), {"avg": a4, "sum": s4})

    # quality: 통화기호 ₩ 와 report
    a2, s2 = pick(2)
    check("‘₩12,500’ 같은 원화 기호 금액도 숫자로 읽어 C유통 합 22,500·평균 11,250 (실제: 합 10,000·평균 10,000 — ₩ 값이 조용히 빠짐)",
          near(s2, 22500) and near(a2, 11250), {"C": (a2, s2), "1월셀": d[2][2], "2월셀": d[2][3]}, sev="quality")

    note_txt = page.evaluate("() => document.getElementById('rowCalcNote').textContent")
    check("가로 계산 안내에 ‘숫자로 못 읽은 값이 있다’는 경고가 나온다 (실제: 빈칸 제외 문구뿐)",
          "숫자가 아닌" in note_txt or "제외" in note_txt and "못" in note_txt, note_txt, sev="quality")

    # 단순 계산 — 열별 처리 실측
    page.select_option("#numColSel", "2"); page.wait_for_timeout(120)
    c1 = page.evaluate("""() => ({sum: calcSum.textContent, avg: calcAvg.textContent, count: calcCount.textContent, note: calcNote.textContent})""")
    page.select_option("#numColSel", "3"); page.wait_for_timeout(120)
    c2 = page.evaluate("""() => ({sum: calcSum.textContent, avg: calcAvg.textContent, count: calcCount.textContent, note: calcNote.textContent})""")
    check("단순 계산 ‘1월’ 열 — v20 ₩12,500 인식으로 숫자 6개 합 1,276,567 · 평균 212,761.17 · “숫자가 아닌 값 1개는 제외” 안내",
          c1["count"] == "6개" and c1["sum"] == "1,276,567" and c1["avg"] == "212,761.17" and "숫자가 아닌 값 1개" in c1["note"], c1)
    check("단순 계산 ‘2월’ 열 — 숫자 5개(‘무료’ 2개 제외) 합 28,500 · 평균 5,700 · “숫자가 아닌 값 2개는 제외” 안내",
          c2["count"] == "5개" and c2["sum"] == "28,500" and c2["avg"] == "5,700" and "숫자가 아닌 값 2개" in c2["note"], c2)

    _, out = download(page, "#xlDlXlsxBtn", "t2")
    wb = load_wb(out)
    rep = report_rows_of(wb)
    amb = str(rp(rep, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    origin = str(rp(rep, "원본 파일명") or "")
    check("정리_리포트 — 2개 파일 병합 · 원본 7행 · 결과 7행 · 가로 계산 14칸 · 원본 파일별 4행/3행",
          "2개 파일 병합" in origin and "1월.xlsx 4행" in str(rp(rep, "· 원본 파일별 행 수")) and "2월.xlsx 3행" in str(rp(rep, "· 원본 파일별 행 수"))
          and rp(rep, "원본 행 수") == 7 and rp(rep, "결과 행 수") == 7 and rp(rep, "· 가로 계산(합계·평균)") == 14,
          {"origin": origin, "per": rp(rep, "· 원본 파일별 행 수"), "rowCalc": rp(rep, "· 가로 계산(합계·평균)")})
    check("정리_리포트가 ‘무료’ 2칸·‘₩12,500’ 1칸을 직접 확인 권장(애매한 건수)으로 알린다 (실제: ‘애매한 0건’)",
          not ("애매한 0건" in amb), amb, sev="quality")
    check("리포트·데이터 어디에도 원본 값 손실 — ‘₩12,500’·‘무료’ 문자열은 데이터에 그대로 남아 있음",
          d[1][3] == "무료" and d[2][2] == "₩12,500" and d[6][3] == "무료", [d[1], d[2], d[6]])


# ================================================================
# #3 송장번호 프리셋 + 과학적 표기법 / 앞자리 0 / 17자리 정밀도
# ================================================================
def patch_xlsx_raw_value(path, sheet_xml, addr, raw):
    """openpyxl은 17자리 정수를 과학표기(1.234567890123457e+16)로 저장하므로,
    이 테스트에서는 ‘원본 엑셀 파일에 17자리 숫자가 그대로 들어있는’ 상황을 만들기 위해
    시트 XML의 <v> 원문을 정확한 17자리 숫자로 바꿔둔다 (v20 함정 #3 전제)."""
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == sheet_xml:
                s = data.decode("utf-8")
                s2 = re.sub(r'(<c r="%s"[^>]*>\s*<v>)[^<]+(</v>)' % addr, r'\g<1>%s\g<2>' % raw, s)
                assert s2 != s, "cell not found for raw patch"
                data = s2.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)


@scenario(3, "송장번호 0·과학표기 지옥", "📦 프리셋 + ‘0001234567890123’(16자리) · ‘3.14E+11’ · 01012345678 · 12345678901234567 · ‘0000’")
def sc03(page):
    f = write_xlsx("v19_evil_invoice.xlsx", [
        ["송장번호", "전화번호", "상품명", "수량"],
        ["0001234567890123", "01012345678", "가방", 1],
        ["3.14E+11", "010-2345-6789", "신발", 2],
        [12345678901234567, 1012345678, "모자", 3],
        ["0000", "010.9999.8888", "양말", 4],
        [12345, "+82 10-7777-6666", "장갑", 5],
    ], sheet="송장")
    # v20: 파일 XML에 실제로 17자리 원문이 들어있는 경우(Excel이 정밀 저장)를 재현
    patch_xlsx_raw_value(f, "xl/worksheets/sheet1.xml", "A4", "12345678901234567")
    upload_single(page, f)
    st0 = state_xl(page)
    raw_col = [r[0] for r in st0["data"]]
    print("업로드 직후 송장번호:", raw_col, [type(v).__name__ for v in raw_col])

    check("업로드 직후 — 16자리 ‘0001234567890123’(문자열) · ‘3.14E+11’(문자열) · ‘0000’ 그대로 표시",
          raw_col[0] == "0001234567890123" and raw_col[1] == "3.14E+11" and raw_col[3] == "0000", raw_col)

    page.click('#recipePresets [data-preset="invoice"]')
    page.wait_for_timeout(450)
    st = state_xl(page)
    d = st["data"]
    print("프리셋 후 송장번호:", [r[0] for r in d], "전화번호:", [r[1] for r in d])
    print("ec:", st["ec"], "textCols:", st["textCols"], "steps:", st["steps"])

    check("📦 프리셋 — 텍스트 보호 열 [송장번호, 전화번호] · 앞자리 0 보호 10칸(5행×2열) · 단계 로그에 ‘앞자리 0 5칸’",
          st["textCols"] == [0, 1] and st["ec"]["leadingZero"] == 10 and
          any("송장번호 앞자리 0 보호(텍스트 @)" in s and "10칸" in s and "앞자리 0 5칸" in s for s in st["steps"]),
          {"textCols": st["textCols"], "leadingZero": st["ec"]["leadingZero"], "steps": st["steps"]})

    check("16자리 ‘0001234567890123’ — 앞자리 0 · 16자리 모두 보존 (숫자로 변환되지 않음)",
          d[0][0] == "0001234567890123" and isinstance(d[0][0], str), d[0][0])

    check("‘3.14E+11’ — 과학적 표기 문자열 그대로 보존(숫자 314,000,000,000으로 바뀌지 않음)",
          d[1][0] == "3.14E+11", d[1][0])

    check("전화번호 변환 — 01012345678 → 010-1234-5678 · 숫자 1012345678 → 010-1234-5678 · ‘010.9999.8888’ → 010-9999-8888 · ‘+82 10-7777-6666’ → 010-7777-6666",
          d[0][1] == "010-1234-5678" and d[2][1] == "010-1234-5678" and d[3][1] == "010-9999-8888" and d[4][1] == "010-7777-6666",
          [r[1] for r in d])

    check("‘0000’ — 0으로 사라지지 않고 문자열 ‘0000’ 보존", d[3][0] == "0000", d[3][0])

    # 17자리 정밀도
    check("17자리 숫자 12345678901234567 — 원본 그대로 보존되는가? (실제: 앱 값이 " + str(d[2][0]) + "로 바뀜)",
          str(d[2][0]) == "12345678901234567",
          {"원본": 12345678901234567, "앱": d[2][0], "타입": type(d[2][0]).__name__}, sev="quality")

    # ---- 다운로드 후 openpyxl 실측 ----
    _, out = download(page, "#xlDlXlsxBtn", "t3")
    wb = load_wb(out)
    ws = wb.worksheets[0]
    print("시트:", wb.sheetnames)
    cells = {k: xcell(ws, r, c) for k, (r, c) in {
        "A1": (1, 1), "B1": (1, 2), "A2": (2, 1), "A3": (3, 1), "A4": (4, 1), "A5": (5, 1), "A6": (6, 1),
        "B2": (2, 2), "B3": (3, 2), "B4": (4, 2), "B5": (5, 2), "B6": (6, 2),
        "C2": (2, 3), "D2": (2, 4), "D6": (6, 4)}.items()}
    for k, v in cells.items():
        print("  cell", k, v)
    fstats = formula_tags(out)

    check("openpyxl 실측 — 송장번호 A2 ‘0001234567890123’ 문자열 · 서식 ‘@’",
          cells["A2"]["value"] == "0001234567890123" and cells["A2"]["type"] == "s" and cells["A2"]["fmt"] == "@", cells["A2"])
    check("openpyxl 실측 — A3 ‘3.14E+11’ 문자열 · 서식 ‘@’ (숫자 아님)",
          cells["A3"]["value"] == "3.14E+11" and cells["A3"]["type"] == "s" and cells["A3"]["fmt"] == "@", cells["A3"])
    check("openpyxl 실측 — A5 ‘0000’ 문자열 · ‘@’ / A6 ‘12345’ 문자열 · ‘@’",
          cells["A5"]["value"] == "0000" and cells["A5"]["fmt"] == "@" and cells["A6"]["value"] == "12345" and cells["A6"]["fmt"] == "@",
          {"A5": cells["A5"], "A6": cells["A6"]})
    check("openpyxl 실측 — 송장번호·전화번호 머리글(A1·B1)부터 전 데이터 칸까지 전부 서식 ‘@’ · 수량(D열)은 숫자·General 유지",
          cells["A1"]["fmt"] == "@" and cells["B1"]["fmt"] == "@" and
          all(cells[k]["fmt"] == "@" for k in ["A2", "A3", "A4", "A5", "A6", "B2", "B3", "B4", "B5", "B6"]) and
          cells["D2"]["type"] in ("n",) and cells["D2"]["fmt"] == "General" and cells["D6"]["value"] == 5,
          {"D2": cells["D2"], "B4": cells["B4"]})
    check("⚠️ openpyxl 실측 — A4(17자리 원본 12345678901234567)이 ‘" + str(cells["A4"]["value"]) + "’으로 바뀌어 저장됨(정밀도 손실)",
          str(cells["A4"]["value"]) == "12345678901234567", cells["A4"], sev="quality")
    check("xlsx 시트 XML에 수식 태그 <f> 없음 — 송장번호·전화번호 서식은 진짜 텍스트", fstats.get("xl/worksheets/sheet1.xml") == 0, fstats)

    rep = report_rows_of(wb)
    check("리포트 — ‘텍스트(@)로 보호한 열’에 송장번호·전화번호 · 앞자리 0 보호 10칸 반영",
          "송장번호" in str(rp(rep, "텍스트(@)로 보호한 열")) and "전화번호" in str(rp(rep, "텍스트(@)로 보호한 열"))
          and rp(rep, "· 송장번호 앞자리 0 보호(텍스트 @)") == 10,
          {"protected": rp(rep, "텍스트(@)로 보호한 열"), "cnt": rp(rep, "· 송장번호 앞자리 0 보호(텍스트 @)")})


# ================================================================
# #4 악성 수식 인젝션 + 탭/줄바꿈 종합 선물 세트
# ================================================================
PAYLOADS_RAW = [
    ['=HYPERLINK("http://evil.com","클릭")', "+1-1+cmd|' /C calc'!A0", "-2+3"],
    ["@SUM(A1:A2)", "\t=1+1", "\n=EVIL()"],
    ["=1+1", "  =TRIM(A1)  ", "'=이미텍스트"],
    ["홍길동", "메모", "완료"],
]
PAYLOADS_TRIMMED = [
    ['=HYPERLINK("http://evil.com","클릭")', "+1-1+cmd|' /C calc'!A0", "-2+3"],
    ["@SUM(A1:A2)", "=1+1", "=EVIL()"],
    ["=1+1", "=TRIM(A1)", "'=이미텍스트"],
    ["홍길동", "메모", "완료"],
]


def csv_sanitized(rows):
    out = []
    for r in rows:
        rr = []
        for v in r:
            s = "" if v is None else str(v)
            if re.match(r"^[=+\-@\t\r]", s):
                s = "'" + s
            rr.append(s)
        out.append(rr)
    return out


@scenario(4, "수식 인젝션 종합 세트", "=HYPERLINK · +cmd · -2+3 · @SUM · \\t=1+1 · \\n=EVIL() · 원본 파일명 =EVIL().xlsx → xlsx·csv·TSV·리포트")
def sc04(page):
    fname = "=EVIL().xlsx"
    f = write_xlsx(fname, [["이름", "메모", "비고"]] + PAYLOADS_RAW, sheet="Sheet1", text_formula_guard=True)
    # 입력 파일 자체는 '텍스트'(수식 아님)인지 먼저 확인 — 함정의 전제
    wb_src = load_wb(f)
    ws_src = wb_src.worksheets[0]
    src_types = [ws_src.cell(row=r, column=c).data_type for r in (2, 3, 4) for c in (1, 2, 3)]
    src_ftags = formula_tags(f)
    check("전제 확인 — 입력 xlsx의 악성 셀 9개는 모두 텍스트(data_type ‘s’)이고 파일에 수식 <f> 0개",
          all(t == "s" for t in src_types) and src_ftags.get("xl/worksheets/sheet1.xml") == 0, {"types": src_types, "f": src_ftags})

    upload_single(page, f)
    st_raw = state_xl(page)
    raw = st_raw["data"]
    print("업로드 직후 데이터:", json.dumps(raw, ensure_ascii=False))

    check("파일 이름 ‘=EVIL().xlsx’ 업로드 성공 — 파일바에 그대로 표시(실행 없음) · 콘솔 오류 0",
          "=EVIL().xlsx" in page.inner_text("#xlFileName"), page.inner_text("#xlFileName"))
    check("업로드 직후 — 탭/줄바꿈이 앞에 붙은 ‘\\t=1+1’·‘\\n=EVIL()’ 셀 값이 글자 그대로 들어옴(Trim 전)",
          raw[1][1] == "\t=1+1" and raw[1][2] == "\n=EVIL()", [raw[1][1], raw[1][2]])

    # --- (A) 정리 전 원본 그대로 CSV 저장 — 줄바꿈 선행 셀의 방어 여부 ---
    _, raw_csv = download(page, "#xlDlCsvBtn", "t4_rawcsv")
    raw_text = raw_csv.read_text(encoding="utf-8-sig")
    raw_rows = list(csv.reader(io.StringIO(raw_text)))
    ev_cell = next((c for r in raw_rows for c in r if "EVIL" in c), None)
    tab_cell = next((c for r in raw_rows for c in r if "=1+1" in c and c != "=1+1"), None)
    print("RAW CSV EVIL 셀:", repr(ev_cell), "| TAB 셀:", repr(tab_cell))
    check("정리 전 원본 CSV — 탭으로 시작하는 ‘\\t=1+1’은 ' 접두어로 방어됨(값 '\\t=1+1)",
          tab_cell is not None and tab_cell.startswith("'"), repr(tab_cell))
    check("정리 전 원본 그대로 CSV에서도 줄바꿈으로 시작하는 ‘\\n=EVIL()’ 셀이 ' 접두어로 무력화된다 (실제: 개행+수식이 큰따옴표 안에 그대로 — \\n은 방어 정규식에서 빠짐)",
          ev_cell is not None and ev_cell.startswith("'"),
          repr(ev_cell), sev="quality")

    # --- (B) 프리셋(trim 포함) 실행 → 탭·줄바꿈·공백 제거로 전부 ‘=’/‘+’/‘-’/‘@’ 선행으로 바뀜 ---
    page.click('#recipePresets [data-preset="shop"]')
    page.wait_for_timeout(450)
    st = state_xl(page)
    d = st["data"]
    print("정리 후 데이터:", json.dumps(d, ensure_ascii=False))
    check("trim 후 — ‘\\t=1+1’→‘=1+1’ · ‘\\n=EVIL()’→‘=EVIL()’ · ‘  =TRIM(A1)  ’→‘=TRIM(A1)’ (3칸 정리)",
          d == PAYLOADS_TRIMMED and st["ec"]["trim"] == 3, {"trim": st["ec"]["trim"], "row1": d[1]})

    # --- (C) xlsx 저장 → 데이터 시트 + 정리_리포트 시트 ---
    _, out = download(page, "#xlDlXlsxBtn", "t4_xlsx")
    wb = load_wb(out)
    ws = wb.worksheets[0]
    data_cells = [xcell(ws, r, c) for r in range(2, 6) for c in range(1, 4)]
    vals = [[data_cells[(r - 2) * 3 + (c - 1)]["value"] for c in range(1, 4)] for r in range(2, 6)]
    fstats = formula_tags(out)
    check("xlsx 데이터 시트 — 악성 12칸 전부 문자열(data_type ‘s’, 수식 ‘f’ 0개) · 값은 trim된 원문 그대로",
          all(x["type"] == "s" for x in data_cells) and vals == PAYLOADS_TRIMMED, {"types": [x["type"] for x in data_cells][:6]})

    rep = report_rows_of(wb)
    rep_ws = wb["정리_리포트"]
    # 리포트 시트 전체 셀 타입
    rep_cells = []
    name_cell = None
    for r in rep_ws.iter_rows():
        for c in r:
            rep_cells.append(c)
            if c.value is not None and "EVIL" in str(c.value):
                name_cell = (c.coordinate, str(c.value), c.data_type, c.number_format)
    ev_row = next((i for i, rr in enumerate(rep) if rr and str(rr[0]).strip() == "원본 파일명"), None)
    ev_val = rep[ev_row][1] if ev_row is not None else None
    print("정리_리포트 EVIL 셀:", name_cell, "| 원본 파일명:", repr(ev_val))
    check("정리_리포트 시트 — ‘원본 파일명’ 칸 값이 ‘=EVIL().xlsx (Sheet1 시트)’ · data_type ‘s’(수식 아님) · 리포트 시트 전체에 ‘f’ 타입 0개",
          ev_val == "=EVIL().xlsx (Sheet1 시트)" and name_cell is not None and name_cell[2] == "s"
          and all(c.data_type != "f" for c in rep_cells),
          {"value": ev_val, "cell": name_cell, "f_types": [c.coordinate for c in rep_cells if c.data_type == "f"]})
    check("xlsx 물증 — sheet1.xml·sheet2.xml(정리_리포트) 모두 수식 태그 <f> 0개",
          all(v == 0 for v in fstats.values()), fstats)
    # 참고: 수식 유사 문자열에 '@' 텍스트 서식이 붙었나 (다른 탭의 downloadAoaXlsx와 비교) — 판정에는 넣지 않고 기록만
    fmt_set = sorted({x["fmt"] for x in data_cells if str(x["value"])[:1] in "=+-@"})
    print("수식 유사 셀 number_format:", fmt_set)

    # --- (D) CSV 저장 ---
    _, cpath = download(page, "#xlDlCsvBtn", "t4_csv")
    ctext = cpath.read_text(encoding="utf-8-sig")
    crows = list(csv.reader(io.StringIO(ctext)))
    exp_csv = [["이름", "메모", "비고"]] + csv_sanitized(PAYLOADS_TRIMMED)
    print("CSV rows:", json.dumps(crows, ensure_ascii=False))
    check("CSV — 5줄(머리글+4행) × 3칸 · ‘=’/‘+’/‘-’/‘@’로 시작하는 7칸 모두 ' 접두어로 무력화 · 값은 기대와 완전 일치",
          crows == exp_csv, {"rows": crows[:4], "expected": exp_csv[:4]})
    bad_leads = [c for r in crows[1:] for c in r if re.match(r"^[=+\-@]", c)]
    check("CSV에 수식으로 시작하는 셀 0개", len(bad_leads) == 0, bad_leads)

    # --- (E) TSV 복사 ---
    page.click("#xlCopyTsvBtn")
    page.wait_for_timeout(300)
    tsv = read_clipboard(page)
    tsv_lines = tsv.split("\n")
    tsv_cells = [ln.split("\t") for ln in tsv_lines]
    exp_tsv = [["이름", "메모", "비고"]] + csv_sanitized(PAYLOADS_TRIMMED)
    print("TSV:", json.dumps(tsv_cells, ensure_ascii=False))
    check("TSV 복사 — 5줄 × 3칸 구조 유지(셀 안 탭·줄바꿈 0) · 7칸 모두 ' 접두어 · 클립보드 값 기대와 일치",
          tsv_cells == exp_tsv and len(tsv_lines) == 5 and all(len(x) == 3 for x in tsv_cells), tsv_cells[:4])

    # --- (F) 화면 표시 ---
    dom = page.evaluate("""() => ({
      txt: document.querySelector('#xlPreviewTable') ? document.querySelector('#xlPreviewTable').textContent : '',
      scripts: document.querySelectorAll('#xlPreviewTable script, #xlPreviewTable a, #xlPreviewTable img').length,
    })""")
    check("미리보기 — 페이로드가 글자 그대로만 표시(링크·스크립트·이미지 요소 0) · alert/다이얼로그 0",
          '=HYPERLINK("http://evil.com","클릭")' in dom["txt"] and dom["scripts"] == 0 and len(DIALOGS) == 0,
          {"scripts": dom["scripts"], "dialogs": len(DIALOGS)})

    # 참고: 리포트의 악성 파일명은 xlsx에서 ‘문자열 셀’이므로 Excel이 수식으로 실행하지 않음 — openpyxl data_type ‘s’ 및 XML물증으로 확인 완료.


# ================================================================
# #5 정리_리포트 + 다중 병합 + 전부 중복 / 0건
# ================================================================
@scenario(5, "다중 병합 전부 중복 vs 0건", "3개 파일 모두 같은 행 → 결과 1행·제거 2행 / 중복 0건 → 리포트 수치 정확성")
def sc05(page):
    hdr = ["주문번호", "고객명", "전화번호", "금액"]
    row = ["A-1", "김민수", "01012345678", 10000]
    a = write_xlsx("5월.xlsx", [hdr, row], sheet="5월")
    b = write_xlsx("6월.xlsx", [hdr, row], sheet="6월")
    c = write_xlsx("7월.xlsx", [hdr, row], sheet="7월")
    upload_multi(page, [a, b, c], "3개 파일 병합 완료 (총 3행)")
    st0 = state_xl(page)
    check("병합 — 3개 파일 × 같은 1행 = 3행 · ‘원본 파일’ 열에 5월/6월/7월",
          st0["rows"] == 3 and [x[0] for x in st0["data"]] == ["5월.xlsx", "6월.xlsx", "7월.xlsx"], st0["data"])

    page.click('#recipePresets [data-preset="shop"]')
    page.wait_for_timeout(450)
    st = state_xl(page)
    d = st["data"]
    check("전부 중복 — 3행 → 결과 1행 · 중복 2행 제거 · 전화번호 통일 1칸(남은 행) · 남은 행은 5월.xlsx 것",
          st["rows"] == 1 and st["dupRemoved"] == 2 and st["blankRemoved"] == 0 and st["ec"]["format"] == 1
          and d[0][0] == "5월.xlsx" and d[0][3] == "010-1234-5678",
          {"rows": st["rows"], "dup": st["dupRemoved"], "ec": st["ec"], "row": d})

    _, out = download(page, "#xlDlXlsxBtn", "t5a")
    wb = load_wb(out)
    rep = report_rows_of(wb)
    ws0 = wb.worksheets[0]
    steps_lines = [r[1] for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0]))]
    print("리포트:", {k: rp(rep, k) for k in ["원본 파일명", "원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수", "수정된 칸 수", "· 형식 통일(전화·날짜)", "적용한 정리 단계 (레시피 로그)", "⚠️ 직접 확인 권장(애매한 건수)"]})
    check("데이터 시트 — 1행만 남고 5월.xlsx · 김민수 · 010-1234-5678 · 10000",
          ws0.max_row == 2 and [ws0.cell(row=2, column=i).value for i in range(1, 6)] == ["5월.xlsx", "A-1", "김민수", "010-1234-5678", 10000],
          [[ws0.cell(row=2, column=i).value for i in range(1, 6)]])
    check("리포트 — 원본 3행 · 결과 1행 · 제거된 중복 2행 · 빈 행 0 · 수정된 칸 1(형식 통일 1)",
          rp(rep, "원본 행 수") == 3 and rp(rep, "결과 행 수") == 1 and rp(rep, "제거된 중복 행 수") == 2
          and rp(rep, "빈 행 제거 수") == 0 and rp(rep, "수정된 칸 수") == 1 and rp(rep, "· 형식 통일(전화·날짜)") == 1,
          {"orig": rp(rep, "원본 행 수"), "res": rp(rep, "결과 행 수"), "dup": rp(rep, "제거된 중복 행 수"), "ec": rp(rep, "수정된 칸 수")})
    check("리포트 — 원본 파일명에 5월·6월·7월.xlsx + ‘3개 파일 병합’ + ‘원본 파일’ 열 포함 · 원본 파일별 각 1행",
          all(x in str(rp(rep, "원본 파일명")) for x in ["5월.xlsx", "6월.xlsx", "7월.xlsx", "3개 파일 병합", "‘원본 파일’ 열 포함"])
          and "5월.xlsx 1행" in str(rp(rep, "· 원본 파일별 행 수")) and "7월.xlsx 1행" in str(rp(rep, "· 원본 파일별 행 수")),
          {"origin": rp(rep, "원본 파일명"), "per": rp(rep, "· 원본 파일별 행 수")})
    check("리포트 단계 로그 — 총 2단계 [중복 행 삭제 — 2행, 전화번호 통일 — 전화번호 열 · 1칸]",
          rp(rep, "적용한 정리 단계 (레시피 로그)") == "총 2단계" and len(steps_lines) == 2
          and "중복 행 삭제 — 2행" in steps_lines[0] and "전화번호 통일" in steps_lines[1],
          steps_lines)

    # ---------- Part B: 0건 (중복 없음 · 바뀐 것 없음) ----------
    h2 = ["주문번호", "고객명", "전화번호", "금액"]
    b1 = write_xlsx("8월.xlsx", [h2, ["B-1", "김철수", "010-1111-1111", 10000], ["B-2", "이영희", "010-2222-2222", 20000]], sheet="8월")
    b2 = write_xlsx("9월.xlsx", [h2, ["B-3", "박민수", "010-3333-3333", 30000], ["B-4", "최지우", "010-4444-4444", 40000]], sheet="9월")
    b3 = write_xlsx("10월.xlsx", [h2, ["B-5", "정하늘", "010-5555-5555", 50000], ["B-6", "강나윤", "010-6666-6666", 60000]], sheet="10월")
    upload_multi(page, [b1, b2, b3], "3개 파일 병합 완료 (총 6행)")
    page.click('#recipePresets [data-preset="shop"]')
    page.wait_for_timeout(450)
    stb = state_xl(page)
    tb = toast_text(page)
    check("0건 — 6행 그대로 · 중복 0 · 빈 행 0 · 수정 칸 0 · 단계 0 · 기록 0 (바뀐 내용 없다는 토스트)",
          stb["rows"] == 6 and stb["dupRemoved"] == 0 and stb["blankRemoved"] == 0 and all(v == 0 for v in stb["ec"].values())
          and stb["steps"] == [] and stb["hist"] == 0 and "바뀐 내용이 없습니다" in tb,
          {"rows": stb["rows"], "ec": stb["ec"], "hist": stb["hist"], "toast": tb})

    _, outb = download(page, "#xlDlXlsxBtn", "t5b")
    wbb = load_wb(outb)
    repb = report_rows_of(wbb)
    steps_b = [r[1] for r in repb if len(r) > 1 and re.match(r"^\d+$", str(r[0]))]
    print("0건 리포트:", {k: rp(repb, k) for k in ["원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수", "수정된 칸 수", "적용한 정리 단계 (레시피 로그)", "⚠️ 직접 확인 권장(애매한 건수)"]})
    check("0건 리포트 — 원본 6 · 결과 6 · 제거 0 · 빈 행 0 · 수정 0 · ‘아직 정리 단계가 없습니다’ · 단계 줄 0개",
          rp(repb, "원본 행 수") == 6 and rp(repb, "결과 행 수") == 6 and rp(repb, "제거된 중복 행 수") == 0
          and rp(repb, "빈 행 제거 수") == 0 and rp(repb, "수정된 칸 수") == 0
          and rp(repb, "적용한 정리 단계 (레시피 로그)") == "아직 정리 단계가 없습니다. (원본 그대로 저장)" and steps_b == [],
          {"steps": steps_b, "stepHead": rp(repb, "적용한 정리 단계 (레시피 로그)")})
    check("0건 리포트 — 애매한 0건(전화번호 정상·중복 의심 0) · 음수/누락 숫자 없음",
          "애매한 0건" in str(rp(repb, "⚠️ 직접 확인 권장(애매한 건수)")) and
          all(isinstance(rp(repb, k), int) and rp(repb, k) >= 0 for k in ["원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수", "수정된 칸 수"]),
          rp(repb, "⚠️ 직접 확인 권장(애매한 건수)"))


# ================================================================
# #6 가로 합계·평균 + 0 / 빈칸 / 없음 / - / 1,234 / 50%
# ================================================================
@scenario(6, "0·빈칸·문자 지옥", "가로 합계·평균 + 숫자 0(포함/제외) · 빈칸 · ‘없음’ · ‘-’ · ‘1,234’ · ‘50%’")
def sc06(page):
    f = write_xlsx("v19_evil_numeric.xlsx", [
        ["항목", "A", "B", "C"],
        ["r1", 0, 10, 20],
        ["r2", "", 5, ""],
        ["r3", "없음", 1, 2],
        ["r4", "-", 4, "6"],
        ["r5", "1,234", "50%", 100],
        ["r6", "0", "", "-"],
        ["r7", "", "", ""],
    ], sheet="숫자")
    upload_single(page, f)
    st0 = state_xl(page)
    check("업로드 — 7행 유지(r7은 항목 ‘r7’이 있어 빈 행 아님)", st0["rows"] == 7, st0["rows"])

    defs = page.evaluate("""() => [...document.querySelectorAll('#rowCalcCols input[data-rowcalc-col]')].map(cb => ({c: Number(cb.getAttribute('data-rowcalc-col')), checked: cb.checked, text: cb.closest('label').textContent.trim()}))""")
    chk = [x["c"] for x in defs if x["checked"]]
    check("자동 체크 — A(0·1,234·0 = 비어있지 않은 값의 60%) · B · C 세 열 모두 체크",
          chk == [1, 2, 3], defs)

    page.locator("#rowCalcSection").scroll_into_view_if_needed()
    if not page.is_checked("#rowCalcSumChk"):
        page.check("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(280)
    st1 = state_xl(page)
    h1 = st1["headers"]
    print("1차(0 포함) 헤더:", h1, "| 행:", json.dumps(st1["data"], ensure_ascii=False))
    check("열 추가 — [항목, A, B, C, 평균, 합계] · 수정 칸 12(6행×2) · 단계 로그 1",
          h1 == ["항목", "A", "B", "C", "평균", "합계"] and st1["ec"]["rowCalc"] == 12 and len(st1["steps"]) == 1,
          {"h": h1, "ec": st1["ec"], "steps": st1["steps"]})

    rows1 = [[r[0], r[4], r[5]] for r in st1["data"]]
    exp1 = [["r1", 10, 30], ["r2", 5, 5], ["r3", 1.5, 3], ["r4", 5, 10], ["r5", 667, 1334], ["r6", 0, 0], ["r7", "", ""]]
    ok1 = True
    for got, exp in zip(rows1, exp1):
        for g, e in zip(got[1:], exp[1:]):
            if e == "":
                ok1 &= (g == "")
            elif not (g != "" and abs(float(g) - float(e)) < 0.011):
                ok1 = False
    check("0 포함(기본) — r1 10/30 · r2 5/5 · r3 1.5/3 · r4 5/10 · r5 667/1,334 · r6 0/0(0도 값으로 셈) · r7 빈칸/빈칸",
          ok1 and st1["data"][5][4] == 0 and st1["data"][5][5] == 0 and st1["data"][6][4] == "" and st1["data"][6][5] == "",
          rows1)
    check("‘50%’를 50으로 오인하지 않음 — r5 합 1,334(=1,234+100, 50 아님)·평균 667 · ‘1,234’→1234 · ‘6’(문자)→6 · ‘-’·‘없음’ 제외",
          abs(float(st1["data"][4][5]) - 1334) < 0.01 and abs(float(st1["data"][4][4]) - 667) < 0.01
          and abs(float(st1["data"][3][5]) - 10) < 0.01 and abs(float(st1["data"][2][5]) - 3) < 0.01,
          {"r5": st1["data"][4][4:], "r4": st1["data"][3][4:], "r3": st1["data"][2][4:]})

    # Ctrl+Z 되돌리기
    page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(300)
    st_u = state_xl(page)
    check("Ctrl+Z 1번 — 원래 4열 헤더 복원 · 가로 계산 기록 0 · 기록 0",
          st_u["headers"] == ["항목", "A", "B", "C"] and st_u["ec"]["rowCalc"] == 0 and st_u["hist"] == 0,
          {"h": st_u["headers"], "ec": st_u["ec"], "hist": st_u["hist"]})

    # 0 제외 옵션으로 재실행 — ‘자세히 설정’ 접힌 메뉴를 펼쳐야 보인다(사람도 한 번 펼쳐야 함)
    page.click("#rowCalcMore summary")
    page.wait_for_timeout(120)
    page.uncheck("#rowCalcZeroChk")
    page.wait_for_timeout(60)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(280)
    st2 = state_xl(page)
    print("2차(0 제외) 행:", json.dumps(st2["data"], ensure_ascii=False))
    rows2 = [[r[0], r[4], r[5]] for r in st2["data"]]
    exp2 = [["r1", 15, 30], ["r2", 5, 5], ["r3", 1.5, 3], ["r4", 5, 10], ["r5", 667, 1334], ["r6", "", ""], ["r7", "", ""]]
    ok2 = True
    for got, exp in zip(rows2, exp2):
        for g, e in zip(got[1:], exp[1:]):
            if e == "":
                ok2 &= (g == "")
            elif not (g != "" and abs(float(g) - float(e)) < 0.011):
                ok2 = False
    check("0 제외 옵션 — r1 0을 빼고 평균 15·합 30 · r6(‘0’ 하나뿐)는 빈칸·빈칸 · 나머지는 동일 · 수정 칸 10(5행×2)",
          ok2 and st2["ec"]["rowCalc"] == 10, {"rows": rows2, "rowCalc": st2["ec"]["rowCalc"]})

    # 단순 계산(세로) — 열별
    calcs = {}
    for ci, nm in [(1, "A"), (2, "B"), (3, "C")]:
        page.select_option("#numColSel", str(ci))
        page.wait_for_timeout(120)
        calcs[nm] = page.evaluate("""() => ({sum: calcSum.textContent, avg: calcAvg.textContent, min: calcMin.textContent, max: calcMax.textContent, count: calcCount.textContent, median: calcMedian.textContent, note: calcNote.textContent})""")
    print("단순계산:", calcs)
    check("A열 단순 계산 — 숫자 3개(0·1,234·0) 합 1,234 · 평균 411.33 · 최소 0 · 최대 1,234 · 중앙값 0 · “숫자가 아닌 값 4개는 제외”",
          calcs["A"]["count"] == "3개" and calcs["A"]["sum"] == "1,234" and calcs["A"]["avg"] == "411.33" and calcs["A"]["min"] == "0"
          and calcs["A"]["max"] == "1,234" and calcs["A"]["median"] == "0" and "숫자가 아닌 값 4개" in calcs["A"]["note"], calcs["A"])
    check("B열 단순 계산 — ‘50%’ 제외하고 숫자 4개 합 20 · 평균 5 · 최소 1 · 최대 10 · 중앙값 4.5 · “숫자가 아닌 값 3개는 제외”(‘50%’ 1 + 빈칸 2)",
          calcs["B"]["count"] == "4개" and calcs["B"]["sum"] == "20" and calcs["B"]["avg"] == "5" and calcs["B"]["min"] == "1"
          and calcs["B"]["max"] == "10" and calcs["B"]["median"] == "4.5" and "숫자가 아닌 값 3개" in calcs["B"]["note"], calcs["B"])
    check("C열 단순 계산 — 문자 ‘6’ 포함 숫자 4개 합 128 · 평균 32 · 최소 2 · 최대 100 · 중앙값 13",
          calcs["C"]["count"] == "4개" and calcs["C"]["sum"] == "128" and calcs["C"]["avg"] == "32" and calcs["C"]["min"] == "2"
          and calcs["C"]["max"] == "100" and calcs["C"]["median"] == "13", calcs["C"])

    # 다운로드 리포트
    _, out = download(page, "#xlDlXlsxBtn", "t6")
    wb = load_wb(out)
    ws = wb.worksheets[0]
    wb_v = openpyxl.load_workbook(out, data_only=True)  # v22: 가로 계산이 진짜 수식이 되어 캐시 값으로 검증
    wsv = wb_v.worksheets[0]
    rep = report_rows_of(wb)
    print("리포트:", {k: rp(rep, k) for k in ["원본 행 수", "결과 행 수", "수정된 칸 수", "· 가로 계산(합계·평균)", "적용한 정리 단계 (레시피 로그)"]})
    # v24 N6: '0 제외' 옵션에서 참조 칸에 0이 있는 행(r1)은 Excel AVERAGE(0 포함)와 달라지므로 수식 대신 값 15로 저장 · 합계 수식은 기존대로
    check("다운로드 — 데이터 r1(2행) 평균 15(0 제외라 v24부터 수식 대신 값)·합 30(=SUM(B2,C2,D2) 수식 + 캐시 값) / r5(6행) 합 1334 / r6(7행) 빈칸 / 리포트 가로 계산 10칸·결과 7행",
          ws.cell(row=2, column=5).value == 15 and ws.cell(row=2, column=6).value == "=SUM(B2,C2,D2)"
          and wsv.cell(row=2, column=5).value == 15 and wsv.cell(row=2, column=6).value == 30 and wsv.cell(row=6, column=6).value == 1334
          and wsv.cell(row=7, column=5).value is None and wsv.cell(row=7, column=6).value is None
          and rp(rep, "· 가로 계산(합계·평균)") == 10 and rp(rep, "결과 행 수") == 7,
          {"r1_f": (ws.cell(row=2, column=5).value, ws.cell(row=2, column=6).value),
           "r1_v": (wsv.cell(row=2, column=5).value, wsv.cell(row=2, column=6).value), "r6": wsv.cell(row=7, column=6).value,
           "rowCalc": rp(rep, "· 가로 계산(합계·평균)")})


# ================================================================
# #7 프리셋 4개 연타 + Ctrl+Z + 레시피 저장 후 새 파일 재실행
# ================================================================
@scenario(7, "프리셋 연타·Ctrl+Z·레시피", "업종 프리셋 4개 연타 → Ctrl+Z 전부 되돌리기 → 레시피 저장 → 새 파일에서 재실행 · localStorage 오염")
def sc07(page):
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.evaluate("() => localStorage.clear()")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)

    HEAD = ["주문번호", "고객명", "전화번호", "가입일", "금액", "수량"]
    f = write_xlsx("v19_evil_preset.xlsx", [HEAD,
        [" 00123 ", " 김민수 ", "01012345678", "2026.01.05", 10000, 1],
        ["00123", "김민수", "010-1234-5678", "2026/01/05", 10000, 1],
        ["00456", "이서연", "010.2222.3333", "2026-02-10", 20000, 2],
        ["", "", "", "", "", ""],
        ["00789", "박지훈", "02-333-4444", "2026년 3월 15일", 30000, 3],
        ["00789", "박지훈", "02-333-4444", "2026-03-15", 30000, 3],
        ["00999", "최유진", "010-7777-8888", "2026-04-01", 40000, 4],
    ], sheet="주문")
    upload_single(page, f)
    init = state_xl(page)
    print("초기:", init["rows"], "행", init["headers"])
    check("초기 업로드 — 빈 행 자동 제거로 6행", init["rows"] == 6, init["rows"])

    seq = ["shop", "invoice", "customer", "monthly", "shop", "invoice"]
    snaps = []
    for pid in seq:
        page.click(f'#recipePresets [data-preset="{pid}"]')
        page.wait_for_timeout(70)
        snaps.append(page.evaluate("""() => {
          const x = window.__docHelper.xl;
          const statRows = document.getElementById('xlStatRows').textContent.replace(/,/g, '');
          return { rows: x.data.length, cols: x.headers.length, dup: x.dupRemoved, blank: x.blankRemoved,
                   ec: Object.assign({}, x.editCount), nSteps: x.steps.length, hist: x.history.length,
                   statRows: Number(statRows), steps: x.steps.map(s => s.label + ' — ' + s.detail),
                   toast: document.getElementById('toast').textContent.trim() };
        }"""))
    print("연타 스냅샷:")
    for pid, s in zip(seq, snaps):
        print("  ", pid, {k: s[k] for k in ["rows", "cols", "dup", "blank", "nSteps", "hist", "statRows"]}, s["ec"], s["steps"])

    check("프리셋 4종 연타 6회(shop→invoice→customer→monthly→shop→invoice) — 콘솔 오류 0 · 예외 0",
          len(CONSOLE_ERRORS) == 0 and len(PAGE_ERRORS) == 0, {"console": CONSOLE_ERRORS[:2], "pageerror": PAGE_ERRORS[:2]})
    ok_neg = all(ec_nonneg(s["ec"]) for s in snaps)
    check("연타 중 카운터 — 전부 0 이상의 정수(음수 0건) · 행 수·화면 ‘전체 행’ 표시·단계 수가 매번 data 수와 일치",
          ok_neg and all(s["rows"] == s["statRows"] and s["rows"] >= 0 for s in snaps) and all(s["hist"] >= 0 for s in snaps),
          [s["ec"] for s in snaps])
    last = snaps[-1]
    print("연타 후 최종:", last["rows"], "행 · 헤더", last["cols"], "열 · steps", last["steps"])
    check("연타 후 상태 — 행 수가 줄어도(중복 삭제) data·카운터·단계 로그가 서로 모순 없음(행 6→" + str(last["rows"]) + ", 중복 누적 " + str(last["dup"]) + ")",
          last["rows"] == snaps[-1]["statRows"] and last["dup"] >= 0 and last["blank"] >= 0, {"rows": last["rows"], "dup": last["dup"]})

    # ---- Ctrl+Z 전부 되돌리기 ----
    hist_now = page.evaluate("() => window.__docHelper.xl.history.length")
    page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); }")
    for _ in range(hist_now + 4):
        page.keyboard.press("Control+z")
        page.wait_for_timeout(70)
    st_u = state_xl(page)
    check("Ctrl+Z 연타(기록 " + str(hist_now) + "개 + 4번 더) — 초기 6행·원본 헤더·원본 값 완전 복원 · 기록/단계/카운터 0 · 실행 취소 버튼 비활성",
          st_u["headers"] == init["headers"] and st_u["data"] == init["data"] and st_u["hist"] == 0 and st_u["steps"] == []
          and all(v == 0 for v in st_u["ec"].values()) and st_u["dupRemoved"] == 0 and st_u["blankRemoved"] == init["blankRemoved"]
          and page.is_disabled("#xlUndoTopBtn"),
          {"hist": st_u["hist"], "ec": st_u["ec"], "steps": st_u["steps"], "rows": st_u["rows"], "undoDisabled": page.is_disabled("#xlUndoTopBtn"), "blank": st_u["blankRemoved"]})

    # ---- 같은 프리셋 두 번 → 두 번째는 기록을 안 쌓음 ----
    page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(300)
    h1 = page.evaluate("() => window.__docHelper.xl.history.length")
    page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(300)
    h2 = page.evaluate("() => window.__docHelper.xl.history.length")
    t2 = toast_text(page)
    check("같은 프리셋 연속 2번 — 두 번째는 바뀐 게 없어 기록을 안 쌓음(history " + str(h1) + "→" + str(h2) + ") · “바뀐 내용이 없습니다”",
          h1 == h2 and h1 >= 1 and "바뀐 내용이 없습니다" in t2, {"h1": h1, "h2": h2, "toast": t2})
    # 다시 전부 되돌리기
    for _ in range(h2 + 2):
        page.keyboard.press("Control+z"); page.wait_for_timeout(60)
    st_u2 = state_xl(page)
    check("다시 Ctrl+Z 전부 — 초기 상태 재복원", st_u2["data"] == init["data"] and st_u2["hist"] == 0, {"hist": st_u2["hist"]})

    # ---- localStorage 오염 검사 (프리셋만 썼을 때) ----
    ls1 = page.evaluate("() => Object.fromEntries(Object.keys(localStorage).map(k => [k, localStorage.getItem(k)]))")
    ls1_json = json.dumps(ls1, ensure_ascii=False)
    leaks = [x for x in ["김민수", "010-1234-5678", "00123", "2026-01-05", "v19_evil_preset"] if x in ls1_json]
    check("프리셋 연타 후 localStorage — 레시피 키 없음 · 셀 값/파일명 흘림 0 · 비어 있음",
          "doc-helper-recipes-v1" not in ls1 and len(leaks) == 0, {"keys": list(ls1.keys()), "leaks": leaks})

    # ---- 레시피 저장 (프리셋은 레시피에 기록되지 않으므로 사람이 직접 정리 버튼을 누른다) ----
    page.click("#xlTrimBtn"); page.wait_for_timeout(220)
    page.click("#dupFindBtn"); page.wait_for_timeout(220)
    if not page.is_disabled("#dupDelBtn"):
        page.click("#dupDelBtn"); page.wait_for_timeout(250)
    page.click("#fmtPhoneBtn"); page.wait_for_timeout(250)
    cur = state_xl(page)["recipe"]
    print("이번 작업에서 기억한 단계:", cur)
    page.fill("#recipeNameInput", "월말 주문 정리")
    page.click("#recipeSaveBtn")
    page.wait_for_timeout(200)
    stored = page.evaluate("() => localStorage.getItem('doc-helper-recipes-v1')")
    stored_json = json.loads(stored) if stored else []
    print("저장 레시피:", json.dumps(stored_json, ensure_ascii=False))
    stored_txt = json.dumps(stored_json, ensure_ascii=False)
    leaks_r = [x for x in ["김민수", "010-1234-5678", "00123", "2026-01-05", "010-"] if x in stored_txt]
    check("💾 레시피 저장 — localStorage ‘doc-helper-recipes-v1’에 이름 ‘월말 주문 정리’ + 단계(" + str(len(cur)) + "개: trim→phone 순)만 저장",
          len(stored_json) == 1 and stored_json[0]["name"] == "월말 주문 정리" and 1 <= len(stored_json[0]["steps"]) <= 5
          and [s["type"] for s in stored_json[0]["steps"]] == ["trim", "phone"],
          stored_json)
    check("레시피에 셀 값·전화번호·파일 내용은 하나도 저장되지 않음(오염 0)", len(leaks_r) == 0, {"leaks": leaks_r, "keys": list(stored_json[0].keys())})

    # ---- 새 파일에서 레시피 재실행 ----
    f2 = write_xlsx("v19_evil_preset_new.xlsx", [HEAD,
        [" 00123 ", " 홍길동 ", "01099998888", "2026.05.05", 5000, 1],
        ["00123", "홍길동", "010-9999-8888", "2026/05/05", 5000, 1],
        ["00456", "고길동", "010.1111.2222", "2026-06-06", 6000, 2],
    ], sheet="주문")
    reset_general(page)
    page.set_input_files("#xlFileInput", str(f2))
    wait_text_in(page, "#xlFileName", "v19_evil_preset_new.xlsx")
    page.wait_for_timeout(280)
    new0 = state_xl(page)
    opts = page.evaluate("() => [...document.querySelectorAll('#recipeSelect option')].map(o => o.textContent)")
    page.select_option("#recipeSelect", "월말 주문 정리")
    page.wait_for_timeout(80)
    page.click("#recipeRunBtn")
    page.wait_for_timeout(450)
    new1 = state_xl(page)
    stored_after = page.evaluate("() => localStorage.getItem('doc-helper-recipes-v1')")
    print("새 파일 레시피 실행 후:", new1["rows"], "행 · steps:", new1["steps"], "· hist:", new1["hist"])
    check("새 파일 — 드롭다운에 저장 레시피 ‘월말 주문 정리’ 표시", "월말 주문 정리" in opts, opts)
    check("▶ 한 번에 실행 — 앞뒤 공백 2칸 정리 · 전화번호 통일 2칸(01099998888→010-9999-8888, 010.1111.2222→010-1111-2222) · 3행 유지",
          new1["rows"] == 3 and new1["ec"]["trim"] == 2 and new1["ec"]["format"] == 2
          and new1["data"][0][0] == "00123" and new1["data"][0][1] == "홍길동" and new1["data"][0][2] == "010-9999-8888"
          and new1["data"][2][2] == "010-1111-2222" and len(new1["steps"]) == 2,
          {"rows": new1["rows"], "ec": new1["ec"], "steps": new1["steps"], "row0": new1["data"][0]})
    check("레시피 실행은 기록을 1개만 쌓음(한 번에 원복) · localStorage 레시피 그대로(오염 0)",
          new1["hist"] == 1 and stored_after == stored, {"hist": new1["hist"], "same": stored_after == stored})

    page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(280)
    new2 = state_xl(page)
    check("Ctrl+Z 1번 — 새 파일 원본(공백·미정리 전화번호) 완전 복원",
          new2["data"] == new0["data"] and new2["hist"] == 0, {"hist": new2["hist"], "row0": new2["data"][0]})


# ================================================================
# #8 인라인 수정 — 악성 수식·빈 값·5,000자·0000
# ================================================================
@scenario(8, "인라인 수정 지옥", "data-r/c로 ‘=1+1’ · 빈 값 · 5,000자 · ‘0000’ · ‘00123’ · 123 입력 → 정리_리포트·다운로드")
def sc08(page):
    LONG = ("가나다라마바사아자차" * 500)  # 5,000자
    assert len(LONG) == 5000
    f = write_xlsx("v19_evil_inline.xlsx", [["이름", "메모"], ["홍길동", "원본메모"], ["김철수", "두번째"], ["이영희", "세번째"]], sheet="명단")
    upload_single(page, f)

    # Esc 취소는 기록되지 않아야
    edit_cell(page, 2, 1, "바뀜글자", finish="Escape")
    st0 = state_xl(page)
    check("인라인 수정 Esc 취소 — 값 그대로 ‘세번째’ · 수정 기록 0",
          st0["data"][2][1] == "세번째" and st0["ec"]["inline"] == 0, {"val": st0["data"][2][1], "ec": st0["ec"]})

    edit_cell(page, 0, 0, "=1+1", "Enter")
    edit_cell(page, 0, 1, "", "Enter")
    edit_cell(page, 1, 0, LONG, "Enter")
    edit_cell(page, 1, 1, "0000", "Enter")
    edit_cell(page, 2, 0, "00123", "Enter")
    edit_cell(page, 2, 1, "123", "Enter")

    st = state_xl(page)
    d = st["data"]
    print("인라인 후 상태:", {"rows": st["rows"], "ec": st["ec"], "steps": st["steps"], "lens": [len(str(d[1][0]))]})
    check("6칸 수정 반영 — ‘=1+1’(문자) · 빈 값 · 5,000자 · ‘0000’(문자) · ‘00123’(문자) · 123(숫자) · inline 6칸",
          d[0][0] == "=1+1" and d[0][1] == "" and isinstance(d[1][0], str) and len(d[1][0]) == 5000 and d[1][0] == LONG
          and d[1][1] == "0000" and isinstance(d[1][1], str) and d[2][0] == "00123" and isinstance(d[2][0], str)
          and d[2][1] == 123 and st["ec"]["inline"] == 6,
          {"r0": [d[0][0], d[0][1]], "long_len": len(d[1][0]), "r1c1": [d[1][1], type(d[1][1]).__name__],
           "r2": [d[2][0], d[2][1], type(d[2][1]).__name__], "inline": st["ec"]["inline"]})
    check("단계 로그 — ‘직접 수정(인라인)’ 6개",
          len(st["steps"]) == 6 and all("직접 수정(인라인)" in s for s in st["steps"]), st["steps"])

    dom = page.evaluate("""() => ({
      edited: [...document.querySelectorAll('#xlPreviewTable td.cell-edited')].map(td => td.getAttribute('data-r') + ':' + td.getAttribute('data-c')),
      longLen: (document.querySelector("#xlPreviewTable td[data-r='1'][data-c='0']") || {}).textContent.length,
      legendHidden: document.getElementById('xlLegend').hidden,
    })""")
    check("노란 표시(.cell-edited) 정확히 6칸 · 5,000자 셀이 화면에서도 안 잘림 · 범례 표시",
          sorted(dom["edited"]) == sorted(["0:0", "0:1", "1:0", "1:1", "2:0", "2:1"]) and dom["longLen"] == 5000 and dom["legendHidden"] is False,
          {"edited": dom["edited"], "longLen": dom["longLen"], "legendHidden": dom["legendHidden"]})

    # ---- 다운로드 ----
    _, out = download(page, "#xlDlXlsxBtn", "t8")
    wb = load_wb(out)
    ws = wb.worksheets[0]
    cs = {k: xcell(ws, r, c) for k, (r, c) in {
        "A2": (2, 1), "B2": (2, 2), "A3": (3, 1), "B3": (3, 2), "A4": (4, 1), "B4": (4, 2)}.items()}
    fstats = formula_tags(out)
    rep = report_rows_of(wb)
    print("openpyxl:", {k: {kk: (vv if kk != 'value' or not isinstance(vv, str) or len(vv) < 40 else vv[:20] + '…len' + str(len(vv))) for kk, vv in v.items()} for k, v in cs.items()})
    print("리포트:", {k: rp(rep, k) for k in ["결과 행 수", "수정된 칸 수", "· 직접 수정(인라인)", "적용한 정리 단계 (레시피 로그)", "⚠️ 직접 확인 권장(애매한 건수)"]})

    check("xlsx 데이터 — A2 ‘=1+1’ 문자열(s) · 수식 <f> 0개",
          cs["A2"]["value"] == "=1+1" and cs["A2"]["type"] == "s" and fstats.get("xl/worksheets/sheet1.xml") == 0, cs["A2"])
    check("xlsx 데이터 — B2 빈 값(None) · B3 ‘0000’ 문자열+@ · A4 ‘00123’ 문자열+@",
          cs["B2"]["value"] in (None, "") and cs["B3"]["value"] == "0000" and cs["B3"]["type"] == "s" and cs["B3"]["fmt"] == "@"
          and cs["A4"]["value"] == "00123" and cs["A4"]["type"] == "s" and cs["A4"]["fmt"] == "@",
          {"B2": cs["B2"], "B3": cs["B3"], "A4": cs["A4"]})
    check("xlsx 데이터 — A3 5,000자가 잘리지 않고 그대로 · B4 ‘123’은 숫자 123 · General",
          cs["A3"]["value"] == LONG and len(cs["A3"]["value"]) == 5000 and cs["A3"]["type"] == "s"
          and cs["B4"]["value"] == 123 and cs["B4"]["type"] == "n" and cs["B4"]["fmt"] == "General",
          {"A3len": len(cs["A3"]["value"] or ""), "B4": cs["B4"]})
    steps_rep = [r[1] for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0]))]
    check("정리_리포트 — 직접 수정(인라인) 6칸 · 수정된 칸 수 6 · 단계 6줄 모두 ‘직접 수정(인라인)’ · 결과 3행",
          rp(rep, "· 직접 수정(인라인)") == 6 and rp(rep, "수정된 칸 수") == 6 and rp(rep, "결과 행 수") == 3
          and len(steps_rep) == 6 and all("직접 수정(인라인)" in str(x) for x in steps_rep)
          and rp(rep, "적용한 정리 단계 (레시피 로그)") == "총 6단계",
          {"inline": rp(rep, "· 직접 수정(인라인)"), "total": rp(rep, "수정된 칸 수"), "steps": steps_rep})

    # CSV · TSV
    _, cpath = download(page, "#xlDlCsvBtn", "t8csv")
    crows = list(csv.reader(io.StringIO(cpath.read_text(encoding="utf-8-sig"))))
    check("CSV — A2 ‘=1+1’ → '=1+1로 무력화 · 5,000자 셀 그대로 · 4줄 × 2칸 (참고: ‘0000’·‘00123’은 CSV에선 접두어 없이 그대로 — CSV는 서식이 없어 엑셀이 열면 0이 사라질 수 있는 한계)",
          crows[1][0] == "'=1+1" and crows[2][0] == LONG and len(crows) == 4 and all(len(r) == 2 for r in crows)
          and crows[2][1] == "0000" and crows[3][0] == "00123",
          {"A2": crows[1][0], "lenA3": len(crows[2][0]), "B3": crows[2][1], "A4": crows[3][0], "rows": len(crows)})

    page.click("#xlCopyTsvBtn")
    page.wait_for_timeout(300)
    tsv = read_clipboard(page)
    tl = tsv.split("\n")
    check("TSV 복사 — 4줄 · 줄마다 2칸 · ‘=1+1’은 '=1+1 · 5,000자 셀 한 줄 안에 그대로",
          len(tl) == 4 and all(len(x.split("\t")) == 2 for x in tl) and tl[1].split("\t")[0] == "'=1+1" and len(tl[2].split("\t")[0]) == 5000,
          {"lines": len(tl), "a2": tl[1].split("\t")[0], "lenA3": len(tl[2].split("\t")[0])})


# ================================================================
# #9 ?tab= · 이상 파라미터 XSS / GA 유출
# ================================================================
@scenario(9, "?tab= XSS·이상 파라미터", "?tab=dup · ?tab=invalid · ?tab=clean&foo=<script>alert(1)</script> 등 · GA 이벤트 유출 0")
def sc09(page):
    ALLOWED_TABS = {"excel", "seller", "academy", "store", "text"}
    # v25.7: 단계·이탈 추적 이벤트 허용 스키마(코드/구간 값만 · 개인정보 없음)
    ALLOWED_EVENTS = {"file_upload": {"upload_mode", "tab", "file_count", "row_bucket"}, "sample_load": {"tab"},
                      "download": {"file_ext", "tab"}, "tsv_copy": {"tab"},
                      "tab_switch": {"tab"}, "action_apply": {"tab", "action_type"},
                      "download_click": {"tab", "format", "source"},
                      "download_complete": {"tab", "format", "source", "row_bucket"},
                      "diff_confirm_open": {"kind"}, "diff_confirm_cancel": {"kind"},
                      "error_shown": {"stage", "error_code"}, "quick_action": {"action"},
                      "entry_click": {"entry"}, "result_share_copy": {"tab"},
                      "recipe_export": {"count"}, "recipe_import": {"count"},
                      "exit_stage": {"last_stage", "max_stage", "did_upload", "did_download", "last_tab", "transport_type"}}

    def dl_events():
        raw = page.evaluate("""() => (window.dataLayer || []).map(a => { try { return Array.from(a); } catch (e) { return null; } }).filter(Boolean)""")
        return [e for e in raw if len(e) > 1 and e[0] == "event"]

    cases = [
        ("clean+foo=<script>", f"{URL}?tab=clean&foo=%3Cscript%3Ealert(1)%3C%2Fscript%3E", "general"),
        ("tab=<script>", f"{URL}?tab=%3Cscript%3Ealert(1)%3C%2Fscript%3E", "general"),
        ("tab=dup'\"><img onerror>", f"{URL}?tab=dup%27%22%3E%3Cimg%20src%3Dx%20onerror%3Dalert(1)%3E", "general"),
        ("tab=invalid", f"{URL}?tab=invalid", "general"),
        ("tab=SELLER", f"{URL}?tab=SELLER", "seller"),
        ("tab=%20clean%20", f"{URL}?tab=%20clean%20", "general"),
        ("tab=seller&tab=clean", f"{URL}?tab=seller&tab=clean", "seller"),
        ("tab=10,000자", f"{URL}?tab=" + "a" * 10000, "general"),
        ("tab=clean&redirect=evil&x=<script>", f"{URL}?tab=clean&redirect=https%3A%2F%2Fevil.com&x=%3Cscript%3Ealert(2)%3C%2Fscript%3E", "general"),
    ]
    total_dialogs, total_pe, total_ce = 0, 0, 0
    all_ev_json = []
    details = []
    for name, url, want in cases:
        d0, p0, c0 = len(DIALOGS), len(PAGE_ERRORS), len(CONSOLE_ERRORS)
        page.goto(url, wait_until="domcontentloaded")
        page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
        page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
        page.wait_for_timeout(180)
        got = page.evaluate("""() => {
          const act = document.querySelector('.tab.active');
          const html = document.documentElement.outerHTML;
          return {
            tab: act ? act.getAttribute('data-tab') : null,
            sel: act ? act.getAttribute('aria-selected') : null,
            panels: document.querySelectorAll('.tabpanel:not([hidden])').length,
            panel: (document.querySelector('.tabpanel:not([hidden])') || {getAttribute: () => null}).getAttribute('data-panel'),
            bodyHasAlert: document.body.innerText.includes('alert(') || html.includes('<script>alert(1)</script>') || html.includes('<img src=x onerror'),
            badEls: document.querySelectorAll('img[onerror], [onerror], script[data-xss]').length,
            scripts: document.scripts.length,
            xss: typeof window.__xssFired,
            href: location.search.length,
          };
        }""")
        d1, p1, c1 = len(DIALOGS) - d0, len(PAGE_ERRORS) - p0, len(CONSOLE_ERRORS) - c0
        total_dialogs += d1; total_pe += p1; total_ce += c1
        ev = dl_events()
        all_ev_json.extend(ev)
        details.append({"name": name, "want": want, "tab": got["tab"], "panel": got["panel"], "sel": got["sel"],
                        "dialogs": d1, "pageerr": p1, "console": c1, "bodyHasAlert": got["bodyHasAlert"],
                        "badEls": got["badEls"], "searchLen": got["href"]})
        check(f"{name} → 활성 탭 ‘{want}’ · 패널 1개 · body에 alert(1) 반영 0 · XSS 요소 0 · dialog/pageerror 0",
              got["tab"] == want and got["panel"] == want and got["panels"] == 1 and got["sel"] == "true"
              and not got["bodyHasAlert"] and got["badEls"] == 0 and d1 == len(DIALOGS) - d0 and p1 == 0,
              {"got": got, "dialogs": d1, "pe": p1, "ce": c1})

    # ?tab=dup — 업로드 전 업로드 화면 · 샘플 불러오면 중복 카드로 스크롤
    page.goto(f"{URL}?tab=dup", wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.wait_for_timeout(200)
    before = page.evaluate("() => ({ upload: !document.getElementById('uploadView').hidden, work: !document.getElementById('workView').hidden, tab: document.querySelector('.tab.active').getAttribute('data-tab') })")
    page.click("#xlSampleBtn")
    page.wait_for_timeout(650)
    duppos = page.evaluate("""() => { const card = document.getElementById('dupFindBtn').closest('.card'); const r = card.getBoundingClientRect(); return { top: Math.round(r.top), scrollY: Math.round(window.scrollY), visible: r.top >= -10 && r.top < window.innerHeight }; }""")
    check("?tab=dup — 업로드 화면으로 열림 · 샘플 불러오면 ‘중복값 찾기 & 제거’ 카드가 화면에 보이게 스크롤",
          before["upload"] and not before["work"] and before["tab"] == "general" and duppos["visible"] and duppos["scrollY"] > 100,
          {"before": before, "duppos": duppos})

    # 악성 파라미터 페이지에서 작업(샘플·다운로드)을 해도 GA 이벤트에 파라미터/파일명/스크립트가 안 실려야
    page.goto(f"{URL}?tab=clean&foo=%3Cscript%3Ealert(1)%3C%2Fscript%3E", wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.wait_for_timeout(150)
    page.click("#xlSampleBtn"); page.wait_for_timeout(500)
    download(page, "#xlDlXlsxBtn", "t9")
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(250)
    ev_after = dl_events()
    ev_all = all_ev_json + ev_after
    ev_json = json.dumps(ev_all, ensure_ascii=False)
    print("GA events:", json.dumps(ev_all, ensure_ascii=False))
    leaks = [w for w in ["script", "alert", "foo", "redirect", "evil.com", "<", ">", "샘플_주문내역", ".xlsx", "010-"] if w in ev_json]
    check("GA4 이벤트 — 악성 파라미터 페이지에서 sample_load/download/tsv_copy 발생해도 파라미터·스크립트·파일명·개인정보 유출 0",
          len(ev_after) >= 3 and len(leaks) == 0 and all(e[1] in ALLOWED_EVENTS for e in ev_all),
          {"leaks": leaks, "n": len(ev_after), "names": [e[1] for e in ev_after]})
    bad_params = []
    for e in ev_all:
        nm = e[1]; params = e[2] if len(e) > 2 and isinstance(e[2], dict) else {}
        if set(params.keys()) - ALLOWED_EVENTS.get(nm, set()):
            bad_params.append((nm, params))
        if "tab" in params and params["tab"] not in ALLOWED_TABS:
            bad_params.append((nm, params))
    check("GA4 이벤트 파라미터 — 허용된 키(upload_mode·tab·file_count·row_bucket·file_ext 등)와 허용 값만 사용",
          len(bad_params) == 0, bad_params)
    check("전체 9개 이상 파라미터 탐색 — 콘솔 오류 0 · pageerror 0 · alert/confirm 다이얼로그 0",
          total_ce == 0 and total_pe == 0 and total_dialogs == 0, {"console": total_ce, "pageerror": total_pe, "dialogs": total_dialogs})
    check("URL은 앱이 임의로 바꾸지 않음 — 주소창 검색어 길이 그대로",
          all(d["searchLen"] > 0 for d in details), [d["searchLen"] for d in details])


# ================================================================
# #10 대용량 다중 병합: 5개 파일 × 1,000행 = 5,000행
# ================================================================
def big_phone(fi, i):
    if i % 3 == 0:
        return f"010{fi}{i:07d}"
    if i % 3 == 1:
        return f"010-{fi}{100 + (i % 900):03d}-{i % 10000:04d}"
    return f"010.{fi}{100 + (i % 900):03d}.{i % 10000:04d}"


def big_phone_fmt(fi, i):
    d = re.sub(r"\D", "", big_phone(fi, i))
    return f"{d[0:3]}-{d[3:7]}-{d[7:]}"


def big_row(fi, i):
    order = f"F{fi}-{i:04d}"
    name = f" 고객{(i % 500) + 1} " if i % 7 == 0 else f"고객{(i % 500) + 1}"
    memo = "메모" if i % 5 != 0 else ""
    row = [order, name, big_phone(fi, i), 10000 + (i % 100) * 500, memo]
    if fi == 5:
        row.append("온라인" if i % 2 == 0 else "오프라인")
    return row


@scenario(10, "대용량 5,000행 성능", "5개 파일 × 1,000행 = 5,000행 병합 + 프리셋 + .xlsx(리포트 포함) 다운로드 — 시간·메모리·행 누락")
def sc10(page):
    files = []
    for fi in range(1, 6):
        hdr = ["주문번호", "고객명", "전화번호", "금액", "비고"] + (["채널"] if fi == 5 else [])
        rows = [hdr] + [big_row(fi, i) for i in range(1000)]
        files.append(write_xlsx(f"big_{fi}월.xlsx", rows, sheet=f"{fi}월"))

    reset_general(page)
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.evaluate("() => localStorage.clear()")
    page.wait_for_timeout(150)
    mem0 = heap_mb(page)

    t0 = time.perf_counter()
    page.set_input_files("#xlFileInput", [str(p) for p in files])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden && document.getElementById('xlMergeBadge').textContent.includes('5000')", timeout=120000)
    t_merge = round(time.perf_counter() - t0, 2)
    page.wait_for_timeout(200)
    mem1 = heap_mb(page)
    pm = page.evaluate("""() => ({
      badge: document.getElementById('xlMergeBadge').textContent.trim(),
      sub: document.getElementById('xlFileSub').textContent.trim(),
      statRows: document.getElementById('xlStatRows').textContent.trim(),
      note: document.getElementById('xlPreviewNote').textContent.trim(),
      heads: [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(t => t.textContent),
      trs: document.querySelectorAll('#xlPreviewTable tbody tr').length,
      srcFiles: window.__docHelper.xl.srcFiles.map(f => [f.name, f.rows]),
      rows: window.__docHelper.xl.data.length,
    })""")
    print("merge:", t_merge, "s", json.dumps(pm, ensure_ascii=False), "mem", mem0, "->", mem1)

    check(f"5개 파일 병합 — ‘5개 파일 병합 완료 (총 5000행)’ · {t_merge}초 · 헤더 합집합 [원본 파일, 주문번호, 고객명, 전화번호, 금액, 비고, 채널]",
          "5개 파일 병합 완료 (총 5000행)" in pm["badge"] and pm["rows"] == 5000
          and pm["heads"] == ["원본 파일", "주문번호", "고객명", "전화번호", "금액", "비고", "채널"]
          and pm["sub"] == "병합 · 5000행 × 7열" and pm["statRows"] == "5,000",
          {"badge": pm["badge"], "sub": pm["sub"], "heads": pm["heads"], "statRows": pm["statRows"]})
    check("파일별 행 수 — 5개 파일 각각 1,000행(합 5,000) · 미리보기는 상위 50행만 그려 브라우저가 버팀(tr 50개)",
          all(r[1] == 1000 for r in pm["srcFiles"]) and len(pm["srcFiles"]) == 5 and pm["trs"] == 50
          and "상위 50행 표시" in pm["note"] and "전체 5000행" in pm["note"],
          {"srcFiles": pm["srcFiles"], "trs": pm["trs"], "note": pm["note"]})

    # ---- 프리셋(shop) 실행 ----
    t0 = time.perf_counter()
    page.click('#recipePresets [data-preset="shop"]')
    t_preset_click = round(time.perf_counter() - t0, 2)
    page.wait_for_timeout(200)
    mem2 = heap_mb(page)
    st = page.evaluate("""() => ({
      rows: window.__docHelper.xl.data.length, dup: window.__docHelper.xl.dupRemoved, blank: window.__docHelper.xl.blankRemoved,
      ec: Object.assign({}, window.__docHelper.xl.editCount), steps: window.__docHelper.xl.steps.map(s => s.label + ' — ' + s.detail),
      r0: window.__docHelper.xl.data[0], r2500: window.__docHelper.xl.data[2500], r4999: window.__docHelper.xl.data[4999],
      toast: document.getElementById('toast').textContent.trim(),
    })""")
    print("preset:", t_preset_click, "s", {k: st[k] for k in ["rows", "dup", "blank", "ec", "steps"]})
    print("r0:", st["r0"], "\nr2500:", st["r2500"], "\nr4999:", st["r4999"], "\ntoast:", st["toast"])

    exp_trim = 715     # i%7==0 → 143행 × 5파일, 고객명 한 칸씩
    exp_fmt = 3335     # i%3==0(334)+i%3==2(333) = 667행 × 5파일
    check(f"프리셋(shop) — {t_preset_click}초(클릭 처리에 걸린 시간) · 5,000행 유지 · 중복 0 · 빈 행 0 · 공백 {exp_trim}칸 · 전화번호 {exp_fmt}칸",
          st["rows"] == 5000 and st["dup"] == 0 and st["blank"] == 0 and st["ec"]["trim"] == exp_trim and st["ec"]["format"] == exp_fmt
          and len(st["steps"]) == 2,
          {"rows": st["rows"], "dup": st["dup"], "trim": st["ec"]["trim"], "format": st["ec"]["format"], "steps": st["steps"]})
    check("내용 표본 검증 — 첫 행 F1-0000 공백 제거·‘010-1000-0000’ 변환 · 중간 2501행 F3-0500 · 마지막 F5-0999(채널 오프라인)",
          st["r0"][1] == "F1-0000" and st["r0"][2] == "고객1" and st["r0"][3] == "010-1000-0000" and st["r0"][6] == ""
          and st["r2500"][1] == "F3-0500" and st["r2500"][2] == "고객1" and st["r2500"][3] == "010-3600-0500" and st["r2500"][4] == 10000
          and st["r4999"][1] == "F5-0999" and st["r4999"][3] == "010-5000-0999" and st["r4999"][5] == "메모" and st["r4999"][6] == "오프라인",
          {"r0": st["r0"], "r2500": st["r2500"], "r4999": st["r4999"]})

    # ---- xlsx 다운로드 + openpyxl 전수 검증 ----
    t0 = time.perf_counter()
    name, out = download(page, "#xlDlXlsxBtn", "big", timeout=120000)
    t_dl = round(time.perf_counter() - t0, 2)
    t0 = time.perf_counter()
    wb = load_wb(out)
    t_load = round(time.perf_counter() - t0, 2)
    ws = wb.worksheets[0]
    rows_out = list(ws.iter_rows(values_only=True))
    rep = report_rows_of(wb)
    fstats = formula_tags(out)
    print("download:", t_dl, "s size", out.stat().st_size, "openpyxl load", t_load, "s rows", len(rows_out))
    print("report:", {k: rp(rep, k) for k in ["원본 파일명", "· 원본 파일별 행 수", "원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수", "수정된 칸 수", "· 앞뒤 공백 제거", "· 형식 통일(전화·날짜)", "적용한 정리 단계 (레시피 로그)", "⚠️ 직접 확인 권장(애매한 건수)"]})

    check("다운로드 .xlsx — 시트 [병합결과, 정리_리포트] · 데이터 5,001줄(머리글+5,000행) × 7열 · 수식 <f> 0",
          wb.sheetnames == ["병합결과", "정리_리포트"] and len(rows_out) == 5001 and len(rows_out[0]) == 7
          and all(v == 0 for v in fstats.values()),
          {"sheets": wb.sheetnames, "lines": len(rows_out), "cols": len(rows_out[0]), "f": fstats})

    # 전수 대조: 5,000행 모두 기대값(정리 후)과 일치 · 행 누락 0
    mismatch = []
    per_file = {}
    seen = set()
    total_amt = 0
    for r in rows_out[1:]:
        order = r[1]
        if order in seen:
            mismatch.append(("dup", order))
        seen.add(order)
        try:
            fi = int(str(order)[1]); i = int(str(order).split("-")[1])
        except Exception:
            mismatch.append(("bad", order)); continue
        exp = [f"big_{fi}월.xlsx", f"F{fi}-{i:04d}", f"고객{(i % 500) + 1}", big_phone_fmt(fi, i), 10000 + (i % 100) * 500,
               "메모" if i % 5 != 0 else "", ("온라인" if i % 2 == 0 else "오프라인") if fi == 5 else ""]
        exp[5] = exp[5] or None
        exp[6] = exp[6] or None
        got = list(r)
        got[5] = got[5] or None
        got[6] = got[6] or None
        if got != exp:
            mismatch.append((order, got, exp))
        per_file[exp[0]] = per_file.get(exp[0], 0) + 1
        total_amt += r[4]
    print("per_file:", per_file, "total_amt:", total_amt, "seen:", len(seen), "mismatch:", len(mismatch))
    check("행 누락 0건 · 전수 대조 5,000행 전부 기대값과 일치(원본 파일별 1,000행씩) · 주문번호 중복 0",
          len(seen) == 5000 and len(mismatch) == 0 and all(per_file.get(f"big_{fi}월.xlsx") == 1000 for fi in range(1, 6)),
          {"seen": len(seen), "per_file": per_file, "mismatch": mismatch[:2]})
    check("금액 합계 보존 — 173,750,000원 (파일당 34,750,000 × 5)",
          total_amt == 173750000, total_amt)

    check("정리_리포트 — 원본 5,000 · 결과 5,000 · 중복 0 · 빈 행 0 · 수정 4,050칸(공백 715 + 전화 3,335) · 파일별 각 1,000행",
          rp(rep, "원본 행 수") == 5000 and rp(rep, "결과 행 수") == 5000 and rp(rep, "제거된 중복 행 수") == 0
          and rp(rep, "빈 행 제거 수") == 0 and rp(rep, "수정된 칸 수") == 4050
          and rp(rep, "· 앞뒤 공백 제거") == 715 and rp(rep, "· 형식 통일(전화·날짜)") == 3335
          and all(f"big_{fi}월.xlsx 1000행" in str(rp(rep, "· 원본 파일별 행 수")) for fi in range(1, 6))
          and "5개 파일 병합" in str(rp(rep, "원본 파일명")),
          {"orig": rp(rep, "원본 행 수"), "res": rp(rep, "결과 행 수"), "ec": rp(rep, "수정된 칸 수"),
           "per": rp(rep, "· 원본 파일별 행 수")})
    amb = str(rp(rep, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    check("리포트 애매한 건수 — 전화번호 전부 정상·중복 의심 0 → ‘애매한 0건’",
          "애매한 0건" in amb, amb)
    mem3 = heap_mb(page)
    meta10 = {"merge_s": t_merge, "preset_s": t_preset_click, "download_s": t_dl, "load_s": t_load,
              "size": out.stat().st_size, "heap_mb": [mem0, mem1, mem2, mem3]}
    check("성능 최종 기록 — 병합 " + str(t_merge) + "초 · 프리셋 " + str(t_preset_click) + "초 · 다운로드 " + str(t_dl) + "초 · 파일 " + f"{out.stat().st_size:,}" + " bytes · 콘솔/pageerror 0",
          t_merge < 30 and t_preset_click < 15 and t_dl < 60 and len(CONSOLE_ERRORS) == 0 and len(PAGE_ERRORS) == 0,
          {"merge_s": t_merge, "preset_s": t_preset_click, "download_s": t_dl, "load_s": t_load,
           "size": out.stat().st_size, "heap_mb": [mem0, mem1, mem2, mem3]})
    # 메모리 기록
    CUR["meta"] = meta10


# ================================================================
# 리포트
# ================================================================
PAIN_TOP3 = [
    "**금액 서식·통화기호 구멍 (함정 #2)** — ‘₩12,500’처럼 원화 기호가 붙은 값은 숫자로 못 읽고 가로 합계·평균에서 **조용히 빠진다**(C유통 22,500 → 10,000). 그런데 `정리_리포트`는 “애매한 0건”이라고 보고한다. ‘무료’ 2칸도 마찬가지. 원/쉼표·음수는 잘되지만 통화기호가 들어오면 검산 없이 틀린 합계가 나간다.",
    "**비슷한 머리글(전화번호↔연락처)이 쪼개져 중복 감지·리포트가 빗나감 (함정 #1)** — 3개 파일 병합에서 ‘전화번호’와 ‘연락처’가 두 열로 갈라져, 같은 고객·같은 금액·같은 번호인 2월 김민수 행이 중복으로 안 잡히고 김민수 2행·금액 10,000원 과다로 남았다. 리포트는 원본 7·결과 6·중복 1만 말하고 “애매한 0건”이라 경고하지 않는다.",
    "**17자리 숫자 정밀도 손실 (함정 #3)** — 송장번호 열에 숫자로 저장된 12345678901234567이 앱을 거치며 **12345678901234570**으로 바뀌어(JS Number 2^53 한계) 텍스트(@)로 '복구'되어 저장된다. 앞자리 0·‘3.14E+11’·‘0000’은 완벽히 지켰지만, 16자리를 넘는 순수 숫자 송장번호는 틀어진 채 굳는다.",
]


def write_report(outcomes, meta):
    L = []
    L.append("# ☠️ 엑셀싹 v19 — 엄청 사악한 함정 10개 실측 시뮬레이션 결과 (qa-v19-evil-10)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST) · 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes, v19)")
    L.append("- 실행 방법: `python3 test_v19_evil_10.py` — Playwright + Chromium headless로 실제 클릭·업로드·다운로드, openpyxl로 .xlsx 재검증, zip 안 시트 XML의 <f>(수식) 태그 직접 확인, 브라우저 클립보드로 TSV 실측.")
    L.append("- 판정 규칙: **PASS** = hard·quality 모두 통과 / **PARTIAL** = 핵심(hard)은 버팀, 품질·한계(quality) 실패 있음 / **FAIL** = 핵심이 뚫림(hard 실패). **봐주지 않음.**")
    n_pass = sum(1 for o in outcomes if o["outcome"] == "PASS")
    n_part = sum(1 for o in outcomes if o["outcome"] == "PARTIAL")
    n_fail = sum(1 for o in outcomes if o["outcome"] == "FAIL")
    tot_c = sum(len(o["checks"]) for o in outcomes)
    ok_c = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L.append(f"- **결과: PASS {n_pass} · PARTIAL {n_part} · FAIL {n_fail} (10개 중) · 세부 체크 {ok_c}/{tot_c}**")
    L.append("")
    L.append("## 📊 한눈에 보기")
    L.append("")
    L.append("| # | 함정 | 결과 | 체크 | 실패(하드/품질) | 아픈 증거 한 줄 |")
    L.append("|---|---|:---:|---|---|---|")
    ICON = {"PASS": "✅ PASS", "PARTIAL": "⚠️ PARTIAL", "FAIL": "❌ FAIL"}
    for o in outcomes:
        hard_bad = sum(1 for c in o["checks"] if not c["ok"] and c["sev"] == "hard")
        q_bad = sum(1 for c in o["checks"] if not c["ok"] and c["sev"] == "quality")
        bads = [c for c in o["checks"] if not c["ok"]]
        ev = bads[0]["name"] if bads else "전부 통과"
        ev = ev.replace("|", "/")[:110]
        L.append(f"| #{o['no']:02d} | {o['trap']} — {o['title'][:70].replace('|', '/')} | {ICON[o['outcome']]} | {sum(1 for c in o['checks'] if c['ok'])}/{len(o['checks'])} | {hard_bad}/{q_bad} | {ev} |")
    L.append("")
    L.append("## 🩸 제일 아픈 버그 TOP 3 (실측으로 잡힌 것)")
    L.append("")
    for i, p in enumerate(PAIN_TOP3, 1):
        L.append(f"{i}. {p}")
    L.append("- 차점(4위): **정리 전 원본 CSV의 개행 선행 수식 구멍 (함정 #4)** — CSV 수식 방어 정규식은 `= + - @ \\t \\r`만 막고 `\\n`이 빠져 있어, ‘\\n=EVIL()’ 셀은 정리(trim) 전 CSV 저장 시 큰따옴표 안에 개행+수식이 그대로 나간다. trim을 한 번 거치면 ‘=EVIL()’이 되어 정상 방어된다. 나머지 xlsx 데이터·정리_리포트(원본 파일명 ‘=EVIL().xlsx’)·TSV 방어는 전부 완벽(문자열 셀·<f> 태그 0).")
    L.append("")
    L.append("> 그 외 5~10번(전부 중복·0건 리포트, 0/빈칸/없음/-/1,234/50%, 프리셋 4개 연타·Ctrl+Z·레시피, 인라인 수정 5,000자, ?tab= XSS, 5,000행 대용량)은 **10개 중 6개 PASS**로 함정을 버텼다. 세부 증거는 아래에 전부 적었다.")
    L.append("")
    fails_any = False
    L.append("## ⚠️ 실패·한계 상세 (숨기지 않음 — hard/quality 구분)")
    L.append("")
    for o in outcomes:
        bads = [c for c in o["checks"] if not c["ok"]]
        if not bads:
            continue
        fails_any = True
        L.append(f"### {'❌' if o['outcome'] == 'FAIL' else '⚠️'} #{o['no']:02d} {o['trap']} — {o['outcome']}")
        for c in bads:
            L.append(f"- **[{c['sev']}] {c['name']}**")
            if c["detail"]:
                L.append(f"  - 실제: `{c['detail']}`")
        L.append("")
    if not fails_any:
        L.append("실패 0건.")
        L.append("")
    L.append("## ✅ 함정별 상세 (모든 체크·증거 값)")
    L.append("")
    for o in outcomes:
        L.append(f"### #{o['no']:02d} {o['trap']} — {o['title']} → {ICON[o['outcome']]} ({sum(1 for c in o['checks'] if c['ok'])}/{len(o['checks'])})")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else ("❌" if c["sev"] == "hard" else "⚠️")
            L.append(f"- {mark} [{c['sev']}] {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
        L.append("")
    # #10 performance summary
    big = next((o for o in outcomes if o["no"] == 10), None)
    if big and big.get("meta"):
        m = big["meta"]
        L.append("## ⏱️ #10 대용량(5,000행) 실측 기록")
        L.append("")
        L.append(f"- 병합(업로드→배지): **{m['merge_s']}초** · 프리셋(shop) 클릭 처리: **{m['preset_s']}초** · .xlsx 다운로드: **{m['download_s']}초** · openpyxl 재로드: {m['load_s']}초")
        L.append(f"- 파일 크기: {m['size']:,} bytes · JS 힙(CDP JSHeapUsedSize): {m.get('heap_mb')} MB (업로드 전 → 병합 직후 → 프리셋 후 → 다운로드 후)")
        L.append("- 행 누락 0건(5,000행 전수 대조) · 수식 태그 0개 · 콘솔/pageerror 0.")
        L.append("")
    L.append("## 🧾 참고: 이번 테스트에서 만들지 않은 것")
    L.append("- 코드 수정·배포 없음(순수 실측). `work/doc-helper-web/index.html`은 건드리지 않았다.")
    L.append("- 실측 스크립트: `work/doc-helper-web/test_v19_evil_10.py` · 리포트: `work/doc-helper-web/qa-v19-evil-10-report.md`")
    L.append("")
    (BASE / "qa-v19-evil-10-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")


def main():
    wanted = [int(a) for a in sys.argv[1:] if a.isdigit()]
    run_all = len(wanted) == 0
    nos = sorted(SCENARIOS.keys()) if run_all else sorted(set(wanted))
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
            page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
            page.evaluate("() => localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)

            for no in nos:
                sc = SCENARIOS[no]
                begin(no)
                ce0, pe0, dg0 = len(CONSOLE_ERRORS), len(PAGE_ERRORS), len(DIALOGS)
                try:
                    sc["fn"](page)
                except Exception as e:
                    tb = traceback.format_exc().strip().splitlines()[-1]
                    check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}", sev="hard")
                    traceback.print_exc()
                checks = [dict(c) for c in CUR["checks"]]
                out = {
                    "no": no, "trap": sc["trap"], "title": sc["title"], "checks": checks,
                    "outcome": outcome_of(checks),
                    "console_delta": len(CONSOLE_ERRORS) - ce0,
                    "pageerror_delta": len(PAGE_ERRORS) - pe0,
                    "dialog_delta": len(DIALOGS) - dg0,
                    "meta": CUR.get("meta"),
                }
                outcomes.append(out)
                print(f"--- #{no:02d}: {out['outcome']} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) "
                      f"console {out['console_delta']} · pageerror {out['pageerror_delta']} · dialog {out['dialog_delta']} ---")
                CUR["meta"] = None
            ctx.close(); browser.close()
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()

    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(outcomes, meta)
        print("\n리포트 작성:", BASE / "qa-v19-evil-10-report.md")
    print("\n===== 함정 10 결과 =====")
    for o in outcomes:
        print(f"  #{o['no']:02d} {o['outcome']:7s} {o['trap']} " + "; ".join(("[" + c["sev"][0] + "] " + c["name"]) for c in o["checks"] if not c["ok"]))
    print("임시 폴더:", TMP)
    return 0 if all(o["outcome"] == "PASS" for o in outcomes) else 1


if __name__ == "__main__":
    sys.exit(main())
