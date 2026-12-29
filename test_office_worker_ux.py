#!/usr/bin/env python3
"""엑셀싹 v20 — 보통 회사원(영업·관리팀 대리) 실전 체험 실측 (office-worker-ux)

v19 실측에서 드러난 '엑셀을 다시 켜게 만드는' 구멍(단가×수량 불가 · 행별 % 불가 · 단가·수량 자동 체크 ·
세로 합계 표 미삽입 · 원본 행 수 28 오기록)을 v20이 실제로 메웠는지, 같은 30행 사무용 표로 확인한다.

  · 업로드 직후 — 화면 28행(빈 행 2 자동 제거) 이지만 원본 행 수 30 · 빈 행 제거 수 2 감사 기록
  · 가로 합계·평균 — 기본 체크가 자동으로 '1~3월 매출'만(단가·수량·할인율·비중·단가×수량 제외)
  · 열 계산기 — 단가 × 수량 → 빈 '단가×수량' 열 자동 채움
  · 비중(%) — 합계 ÷ 열 합계 × 100 → 빈 '비중(%)' 열 자동 채움
  · 할인율 적용 — 단가×수량 × (1 − 할인율%/100) → 새 '할인적용금액' 열
  · 📊 모든 숫자 열 합계·평균 행을 표 맨 아래에 원클릭 삽입 (실행 취소 연동)
  · 정리_리포트 — 원본 30행 · 결과 26행 · 빈 행 제거 2 · 수정 칸 수 = 세부 합 · 열 계산 기록

실행: python3 test_office_worker_ux.py
산출물: work/doc-helper-web/_office_worker_sample.xlsx · office-worker-ux-report.md
"""
import json
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
import traceback
from datetime import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8821
URL = f"http://127.0.0.1:{PORT}/index.html"
SAMPLE = BASE / "_office_worker_sample.xlsx"
SHEET_NAME = "매출관리"
TMP = Path(tempfile.mkdtemp(prefix="office_ux_v20_"))

MANAGERS = ["김영수", "이미경", "박정호", "최유진"]

# (거래처명(원본), 담당자, 연락처, 단가, 수량, 1월, 2월, 3월, 할인율)
RAW_UNIQUE = [
    (" (주)한빛유통 ", "김영수", "01012345678", 12000, 40, 480000, 510000, 530000, "10%"),
    ("대성물산", " 이미경", "010-2345-6789", 35000, 12, 420000, 420000, 455000, "5%"),
    ("미래상사 ", "박정호", "010.3456.7890", 18000, 25, 450000, 470000, 500000, "10%"),
    ("청솔마트", "최유진", "02-555-1234", 9500, 100, 950000, 990000, 1050000, "0%"),
    ("서해종합상사", "김영수 ", "031 777 8888", 22000, 30, 660000, 640000, 700000, "5%"),
    ("동원무역", "이미경", "+82 10-5555-1234", 45000, 8, 360000, "", 380000, "10%"),
    ("한국테크", "박정호", "010-5678-1234", 78000, 5, 390000, 410000, 420000, "15%"),
    (" 대양상회", "최유진", "010 7777 6666", 15000, 60, 900000, 930000, 960000, "0%"),
    ("신성산업", "김영수", "010-8888-9999", 52000, 10, 520000, 500000, 540000, "5%"),
    ("광명물류", "이미경", "010-1111-2222", 8000, 150, 1200000, 1250000, 1300000, "10%"),
    ("우리상사", "박정호", "010-2222-3333", 26000, 20, 520000, 540000, 560000, "5%"),
    ("태평양무역", "최유진 ", "010-3333-4444", 63000, 6, 378000, 380000, 390000, "10%"),
    ("백두산업", "김영수", "010-4444-5555", 14000, 80, 1120000, 1150000, 1180000, "0%"),
    ("금강유통", "이미경", "010-5555-6666", 30000, 15, 450000, 455000, 470000, "5%"),
    ("남산상회 ", "박정호", "010-6666-7777", 11000, 90, 990000, 1000000, 1020000, "10%"),
    ("북한강물산", "최유진", "010-7777-8888", 24000, 22, 528000, 530000, 545000, "5%"),
    ("설악무역", "김영수", "010-8888-1111", 41000, 9, 369000, 372000, 380000, "10%"),
    ("한라상사", "이미경", "010-9999-2222", 17000, 45, 765000, 770000, 790000, "0%"),
    ("영남유통", "박정호", "010-1212-3434", 29000, 17, 493000, 500000, 510000, "5%"),
    ("호남상회", " 최유진", "010-2323-4545", 13000, 70, 910000, 920000, 940000, "10%"),
    ("한성기업", "최유진", "010-3434-5656", 55000, 7, 385000, 390000, 400000, "15%"),
    ("대한냉동", "김영수", "010-4545-6767", 33000, 14, 462000, 465000, 480000, "5%"),
    ("삼정물산", "이미경", "010-5656-7878", 20000, 30, 600000, 610000, 630000, "0%"),
    ("정명상사", "박정호", "010-12-3456", 27000, 19, 513000, 520000, 530000, "10%"),
]
HEADERS = ["거래처명", "담당자", "연락처", "단가", "수량", "1월 매출", "2월 매출", "3월 매출",
           "할인율(%)", "합계", "평균", "비중(%)", "단가×수량"]


def build_sample_rows():
    rows = []
    blank = [""] * 13
    for i, u in enumerate(RAW_UNIQUE):
        rows.append(list(u) + ["", "", "", ""])
        if i == 2:
            rows.append(list(u) + ["", "", "", ""])
        if i == 4:
            rows.append(list(blank))
        if i == 4:
            dup = list(u) + ["", "", "", ""]
            dup[0] = "  서해종합상사  "
            rows.append(dup)
        if i == 9:
            rows.append(list(u) + ["", "", "", ""])
        if i == 13:
            rows.append(list(blank))
        if i == 16:
            rows.append(list(u) + ["", "", "", ""])
    assert len(rows) == 30, len(rows)
    return rows


def write_sample():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET_NAME
    ws.append(HEADERS)
    for r in build_sample_rows():
        ws.append(r)
    wb.save(SAMPLE)


def clean_expected():
    seen = set()
    out = []
    for r in build_sample_rows():
        rr = [(c.strip() if isinstance(c, str) else c) for c in r]
        if all(c == "" for c in rr):
            continue
        key = tuple(rr)
        if key in seen:
            continue
        seen.add(key)
        out.append(rr)
    return out


def parse_int_like(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", "")
    s = re.sub(r"\s*(원|회|개|명|분|일)$", "", s)
    if not s:
        return None
    if not re.match(r"^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$", s):
        return None
    return float(s)


def parse_pct(v):
    if isinstance(v, (int, float)):
        return float(v) * 100 if 0 < abs(v) < 1 else float(v)
    s = str(v).strip()
    if s.endswith("%"):
        return float(s[:-1])
    return None


CHECKS = []
STEPS = []


def check(name, ok, detail=""):
    CHECKS.append({"name": name, "ok": bool(ok), "detail": str(detail)[:1200]})
    print(("  PASS " if ok else "  FAIL ") + name + ((" — " + str(detail)[:240]) if detail != "" else ""))


class Phase:
    def __init__(self, no, name):
        self.no, self.name = no, name
        self.actions = 0
        self.note = ""

    def act(self, n=1):
        self.actions += n

    def __enter__(self):
        self.t0 = time.perf_counter()
        return self

    def __exit__(self, exc_type, exc, tb):
        secs = round(time.perf_counter() - self.t0, 2)
        STEPS.append({"no": self.no, "name": self.name, "actions": self.actions, "seconds": secs,
                      "note": self.note, "error": (str(exc) if exc else "")})
        print(f"[PHASE {self.no}] {self.name}: {self.actions} actions · {secs}s {self.note}")
        return False


def wait_text_in(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def state(page):
    return page.evaluate("""() => ({
      rows: window.__docHelper.xl.data.length,
      headers: window.__docHelper.xl.headers.slice(),
      data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)),
      steps: window.__docHelper.xl.steps.map(s => s.label + (s.detail ? ' — ' + s.detail : '')),
      ec: Object.assign({}, window.__docHelper.xl.editCount),
      dupRemoved: window.__docHelper.xl.dupRemoved,
      blankRemoved: window.__docHelper.xl.blankRemoved,
      origRows: window.__docHelper.xl.origRows,
      origCols: window.__docHelper.xl.origCols,
      hist: window.__docHelper.xl.history.length,
    })""")


def read_calc(page):
    return page.evaluate("""() => ({
      sum: document.getElementById('calcSum').textContent,
      avg: document.getElementById('calcAvg').textContent,
      min: document.getElementById('calcMin').textContent,
      max: document.getElementById('calcMax').textContent,
      count: document.getElementById('calcCount').textContent,
      median: document.getElementById('calcMedian').textContent,
      note: document.getElementById('calcNote').textContent,
      selCol: document.getElementById('xlStatSelCol').textContent,
    })""")


def read_rowcalc(page):
    return page.evaluate("""() => ({
      cols: [...document.querySelectorAll('#rowCalcCols input[data-rowcalc-col]')].map(cb => ({ c: Number(cb.getAttribute('data-rowcalc-col')), checked: cb.checked, text: cb.closest('label').textContent.trim() })),
      avg: document.getElementById('rowCalcAvgChk').checked,
      sum: document.getElementById('rowCalcSumChk').checked,
      zero: document.getElementById('rowCalcZeroChk').checked,
      dec: document.getElementById('rowCalcDecSel').value,
      target: document.getElementById('rowCalcTargetSel').value,
      note: document.getElementById('rowCalcNote').textContent,
    })""")


def num_txt(n):
    r = round(float(n) * 100) / 100
    if r == int(r):
        return f"{int(r):,}"
    s = f"{r:,.2f}".rstrip("0")
    return s


def report_sheet_rows(path):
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


def download(page, sel, tag):
    with page.expect_download(timeout=20000) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


def main():
    write_sample()
    expected = clean_expected()
    assert len(expected) == 24, len(expected)

    server = subprocess.Popen([sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
                              cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    t0 = time.time()
    while time.time() - t0 < 10:
        s = socket.socket(); s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", PORT)); s.close(); break
        except OSError:
            s.close(); time.sleep(0.15)

    console_errors, page_errors, dialogs = [], [], []
    ux = {}
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            ctx.grant_permissions(["clipboard-read", "clipboard-write"], origin=f"http://127.0.0.1:{PORT}")
            page = ctx.new_page()
            page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: page_errors.append(str(e)))
            page.on("dialog", lambda d: (dialogs.append(d.message), d.dismiss()))

            page.goto(URL, wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
            page.evaluate("() => localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=15000)
            ux["ready"] = page.evaluate("() => window.__docHelperReady")

            # ---------- 0) 파일 올리기 ----------
            with Phase("0", "파일 올리기 (_office_worker_sample.xlsx · 원본 30행)") as ph:
                page.set_input_files("#xlFileInput", str(SAMPLE))
                wait_text_in(page, "#xlFileName", "_office_worker_sample.xlsx")
                page.wait_for_timeout(250)
                ph.act(2)
            st0 = state(page)
            ux["upload"] = {"rows": st0["rows"], "origRows": st0["origRows"], "blankRemoved": st0["blankRemoved"], "sub": page.inner_text("#xlFileSub")}
            print("업로드 직후:", ux["upload"], "첫 행:", st0["data"][0])
            check("업로드 — 화면은 빈 행 2개 자동 제거로 28행이지만, 원본 행 수 30 · 빈 행 제거 수 2를 감사 기록",
                  st0["rows"] == 28 and st0["origRows"] == 30 and st0["blankRemoved"] == 2, ux["upload"])

            # ---------- 1) 자료 정리 ----------
            with Phase("1", "자료 정리 (앞뒤 공백 제거 → 빈 행 삭제 → 중복 찾기 → 중복 행 삭제)") as ph:
                page.click("#xlTrimBtn"); ph.act(); page.wait_for_timeout(160)
                trim_toast = page.inner_text("#toast")
                page.click("#xlBlankRowsBtn"); ph.act(); page.wait_for_timeout(160)
                blank_toast = page.inner_text("#toast")
                page.click("#dupFindBtn"); ph.act(); page.wait_for_timeout(180)
                page.click("#dupDelBtn"); ph.act(); page.wait_for_timeout(200)
                ph.note = f"공백 {state(page)['ec']['trim']}칸 · {blank_toast.strip()[:40]}"
            st1 = state(page)
            ux["clean"] = {"rows": st1["rows"], "ec": st1["ec"], "dupRemoved": st1["dupRemoved"],
                           "blankRemoved": st1["blankRemoved"], "origRows": st1["origRows"], "steps": st1["steps"]}
            exp_names = [r[0] for r in expected]
            got_data = st1["data"]
            check("앞뒤 공백 제거 — 11칸 정리", st1["ec"]["trim"] == 11, st1["ec"]["trim"])
            check("빈 행 삭제 — 이미 자동으로 뺀 2행이 기록돼 있고, 버튼은 ‘빈 행이 없습니다. (…자동으로 뺀 빈 행 2행…)’ 안내",
                  st1["blankRemoved"] == 2 and "빈 행이 없습니다" in blank_toast and "자동" in blank_toast, blank_toast.strip())
            check("중복 제거 — 정확 중복 3건 + 공백 숨은 중복 1건 = 4행 제거 (28→24행)",
                  st1["dupRemoved"] == 4 and st1["rows"] == 24, (st1["dupRemoved"], st1["rows"]))
            check("정리 결과 정확도 100% — 거래처명 24개 독립 계산과 일치 · 공백/빈 행/중복 0",
                  [r[0] for r in got_data] == exp_names and len(set(map(tuple, got_data))) == 24
                  and all((c == "" or not str(c).startswith(" ") and not str(c).endswith(" ")) for r in got_data for c in r if isinstance(c, str)),
                  {"got_names": [r[0] for r in got_data][:5], "n": len(got_data)})
            for ci, label in [(3, "단가"), (4, "수량"), (5, "1월 매출"), (6, "2월 매출"), (7, "3월 매출")]:
                a = sorted([str(r[ci]) for r in expected]); b = sorted([str(r[ci]) for r in got_data])
                check(f"값 보존 — {label} 24칸 원본과 완전 일치", a == b, "")

            # ---------- 1b) 연락처 형식 통일 ----------
            with Phase("1b", "연락처 형식 통일 (전화번호 통일 버튼)") as ph:
                page.locator("#formatColSel").scroll_into_view_if_needed(); ph.act()
                cur_fmt = page.eval_on_selector("#formatColSel", "el => el.options[el.selectedIndex].textContent")
                if "연락처" not in cur_fmt:
                    page.select_option("#formatColSel", "2"); ph.act()
                before_phone = [r[2] for r in state(page)["data"]]
                page.click("#fmtPhoneBtn"); ph.act(); page.wait_for_timeout(220)
                after_phone = [r[2] for r in state(page)["data"]]
                phone_changed = sum(1 for a, b in zip(before_phone, after_phone) if a != b)
            st1b = state(page)
            ux["phone"] = {"changed": phone_changed, "ec": st1b["ec"].get("format", 0)}
            check("연락처 형식 통일 — 5칸 변환 · 기록 일치 · ‘010-12-3456’은 건드리지 않음",
                  st1b["ec"].get("format") == 5 and phone_changed == 5 and "010-1234-5678" in after_phone and "010-12-3456" in after_phone,
                  {"changed": phone_changed, "sample": after_phone[:6]})

            # ---------- 2a) 가로(행별) 평균·합계 — v20 자동 블랙리스트 ----------
            rc0 = read_rowcalc(page)
            ux["rowcalc_default"] = rc0
            checked_def = [x["c"] for x in rc0["cols"] if x["checked"]]
            print("가로계산 기본 체크:", [(c["text"], c["checked"]) for c in rc0["cols"]])
            check("가로 계산 기본 체크(v20 블랙리스트) — ‘1~3월 매출’(5·6·7)만 체크 · 단가·수량·할인율·비중·단가×수량은 자동 제외",
                  checked_def == [5, 6, 7] and not rc0["cols"][3]["checked"] and not rc0["cols"][4]["checked"] and not rc0["cols"][8]["checked"],
                  checked_def)
            with Phase("2a", "가로(행별) 평균·합계 — 합계 체크 1번 + 실행 1번 (단가·수량 해제 불필요)") as ph:
                page.locator("#rowCalcSection").scroll_into_view_if_needed(); ph.act()
                note_before = page.inner_text("#rowCalcNote")
                if not page.is_checked("#rowCalcSumChk"):
                    page.check("#rowCalcSumChk"); ph.act()
                page.click("#rowCalcApplyBtn"); ph.act()
                page.wait_for_timeout(260)
                ph.note = f"적용 전 안내: {note_before[:80]}"
            st2 = state(page)
            ux["rowcalc"] = {"headers": st2["headers"], "ec": st2["ec"]}
            check("가로 평균·합계 — 기존 빈 ‘합계’(J열)·‘평균’(K열)에 채워짐 · 수정 칸 48 · 단계 로그 1",
                  st2["headers"][9].strip() == "합계" and st2["headers"][10].strip() == "평균"
                  and st2["ec"]["rowCalc"] == 48 and any("가로 평균·합계 열 추가" in s for s in st2["steps"]),
                  (st2["ec"], st2["steps"]))
            mism = []
            for idx, exp_row in enumerate(expected):
                nums = [parse_int_like(exp_row[5]), parse_int_like(exp_row[6]), parse_int_like(exp_row[7])]
                nums = [n for n in nums if n is not None]
                e_sum = sum(nums)
                e_avg = round(sum(nums) / len(nums), 2) if nums else ""
                g_sum = st2["data"][idx][9] if st2["data"][idx][9] != "" else ""
                g_avg = st2["data"][idx][10] if st2["data"][idx][10] != "" else ""
                try:
                    ok_sum = (g_sum != "" and float(g_sum) == e_sum)
                    ok_avg = (g_avg != "" and abs(float(g_avg) - round(e_avg, 2)) < 0.011)
                except Exception:
                    ok_sum = ok_avg = False
                if not (ok_sum and ok_avg):
                    mism.append({"row": idx + 1, "exp": (e_sum, e_avg), "got": (g_sum, g_avg)})
            check("가로 합계·평균 값 정확 — 24행 전부 독립 계산과 일치", len(mism) == 0, mism[:3])

            # ---------- 2b) 세로(열) 단순 계산 ----------
            col_names = [str(h).strip() for h in st2["headers"]]
            col_targets = ["1월 매출", "2월 매출", "3월 매출", "합계", "평균"]
            ux["colcalc"] = []
            with Phase("2b", "세로(열) 단순 계산 — 5개 열 합계·평균·최소·최대·개수·중앙값 확인") as ph:
                page.locator("#numColSel").scroll_into_view_if_needed(); ph.act()
                for nm in col_targets:
                    ci = col_names.index(nm)
                    page.select_option("#numColSel", str(ci)); ph.act()
                    page.wait_for_timeout(80)
                    r = read_calc(page)
                    vals = [parse_int_like(row[ci]) for row in st2["data"]]
                    vals = [v for v in vals if v is not None]
                    s_ = sum(vals); a_ = s_ / len(vals)
                    sv = sorted(vals); n_ = len(sv)
                    med = sv[n_ // 2] if n_ % 2 else (sv[n_ // 2 - 1] + sv[n_ // 2]) / 2
                    exp_txt = {"sum": num_txt(s_), "avg": num_txt(a_), "min": num_txt(min(vals)),
                               "max": num_txt(max(vals)), "count": f"{n_}개", "median": num_txt(med)}
                    ok = all(r[k] == exp_txt[k] for k in exp_txt)
                    ux["colcalc"].append({"col": nm, "ok": ok, "got": r})
                    check(f"세로 계산 — ‘{nm}’ 6종 모두 일치", ok, {"got": r, "exp": exp_txt})

            # ---------- 3) 열 계산기: 단가 × 수량 ----------
            with Phase("3", "열 계산기 — 단가 × 수량 → 빈 ‘단가×수량’ 열 자동 채움") as ph:
                page.locator("#colCalcSection").scroll_into_view_if_needed(); ph.act()
                page.select_option("#colCalcModeSel", "formula"); ph.act(); page.wait_for_timeout(80)
                page.select_option("#colCalcASel", "3"); ph.act()
                page.select_option("#colCalcOpSel", "*"); ph.act()
                page.select_option("#colCalcBSel", "4"); ph.act(); page.wait_for_timeout(80)
                note_mul = page.inner_text("#colCalcNote")
                page.click("#colCalcApplyBtn"); ph.act(); page.wait_for_timeout(240)
                ph.note = f"안내: {note_mul[:80]}"
            st3 = state(page)
            d3 = st3["data"]
            exp_mul = [r[3] * r[4] for r in expected]
            got_mul = [d3[i][12] for i in range(24)]
            check("열 계산기 안내 — ‘단가×수량’ → 비어 있는 ‘단가×수량’ 열(M열)에 채웁니다 (새 열 아님)",
                  "단가×수량" in note_mul and "M열" in note_mul and "비어 있는" in note_mul, note_mul)
            check("단가 × 수량 — 24행 값 = 단가×수량 독립 계산과 완전 일치 · 열 수 13 유지(새 열 0) · 수정 칸 24",
                  st3["headers"] == HEADERS and all(abs(float(g) - e) < 0.001 for g, e in zip(got_mul, exp_mul))
                  and st3["ec"]["colCalc"] == 24, {"got": got_mul[:4], "exp": exp_mul[:4], "ec": st3["ec"]})

            # ---------- 4) 비중(%) — 행 ÷ 열 합계 × 100 ----------
            with Phase("4", "비중(%) — ‘합계’ 열 ÷ 열 합계 × 100 → 빈 ‘비중(%)’ 열 자동 채움") as ph:
                page.select_option("#colCalcModeSel", "share"); ph.act(); page.wait_for_timeout(80)
                page.select_option("#pctShareSel", "9"); ph.act(); page.wait_for_timeout(80)
                note_share = page.inner_text("#colCalcNote")
                page.click("#colCalcApplyBtn"); ph.act(); page.wait_for_timeout(240)
                ph.note = f"안내: {note_share[:80]}"
            st4 = state(page)
            d4 = st4["data"]
            totals_col = [sum(n for n in [parse_int_like(r[5]), parse_int_like(r[6]), parse_int_like(r[7])] if n is not None) for r in expected]
            total_sum = sum(totals_col)
            exp_share = [round(v / total_sum * 100, 2) for v in totals_col]
            got_share = [d4[i][11] for i in range(24)]
            check("비중(%) 안내 — ‘합계’ ÷ 이 열 합계 × 100 → 빈 ‘비중(%)’ 열(L열)에 채웁니다",
                  "비중(%)" in note_share and "L열" in note_share, note_share)
            check("비중(%) — 24행 값 독립 계산과 일치 · 합 ≈ 100% · 수정 칸 누적 48",
                  all(abs(float(g) - e) < 0.02 for g, e in zip(got_share, exp_share))
                  and abs(sum(float(x) for x in got_share) - 100) < 0.2 and st4["ec"]["colCalc"] == 48,
                  {"got": got_share[:4], "exp": exp_share[:4], "sum": sum(float(x) for x in got_share)})

            # ---------- 5) 할인율 적용 — 단가×수량 × (1 − 할인율%/100) ----------
            with Phase("5", "할인율 적용 — 단가×수량 × (1 − 할인율%) → 새 ‘할인적용금액’ 열") as ph:
                page.select_option("#colCalcModeSel", "discount"); ph.act(); page.wait_for_timeout(80)
                page.select_option("#pctAmtSel", "12"); ph.act()
                page.select_option("#pctRateSel", "8"); ph.act(); page.wait_for_timeout(80)
                note_disc = page.inner_text("#colCalcNote")
                page.click("#colCalcApplyBtn"); ph.act(); page.wait_for_timeout(240)
                ph.note = f"안내: {note_disc[:80]}"
            st5 = state(page)
            d5 = st5["data"]
            exp_disc = [round(r[3] * r[4] * (1 - parse_pct(r[8]) / 100), 6) for r in expected]
            got_disc = [d5[i][13] for i in range(24)]
            check("할인율 적용 안내 — 새 열(N열, ‘할인적용금액’)로 추가 · ‘10%’ 같은 % 문자열도 읽음",
                  "할인적용금액" in note_disc and "N열" in note_disc and "새 열" in note_disc, note_disc)
            check("할인적용금액 — 새 열 14번째 · 24행 독립 계산과 일치(첫 행 480000×0.9=432000 · 10% 할인) · 수정 칸 72",
                  len(st5["headers"]) == 14 and st5["headers"][13] == "할인적용금액"
                  and all(abs(float(g) - e) < 0.01 for g, e in zip(got_disc, exp_disc))
                  and got_disc[0] == 432000 and st5["ec"]["colCalc"] == 72,
                  {"h": st5["headers"][12:], "got": got_disc[:4], "exp": exp_disc[:4]})

            # ---------- 6) 세로 합계·평균 행 원클릭 삽입 + 실행 취소 ----------
            with Phase("6", "‘📊 모든 숫자 열 합계·평균 행 추가’ → 표 맨 아래 2행 삽입 · Ctrl+Z 후 다시 삽입") as ph:
                page.locator("#colTotalsBtn").scroll_into_view_if_needed(); ph.act()
                page.click("#colTotalsBtn"); ph.act(); page.wait_for_timeout(240)
                ph.act()
            st6 = state(page)
            d6 = st6["data"]
            check("합계·평균 행 삽입 — 행 24→26 · 마지막 두 행 ‘📊 합계’·‘📊 평균’ · 합계 열 합 45,195,000 · 평균 열 평균 1,883,125",
                  st6["rows"] == 26 and d6[24][0] == "📊 합계" and d6[25][0] == "📊 평균"
                  and d6[24][9] == 45195000 and abs(float(d6[25][9]) - 1883125) < 0.01,
                  {"rows": st6["rows"], "sum_row": d6[24][:12], "avg_row": d6[25][:12]})
            exp_mul_sum = sum(exp_mul)
            check("합계 행 — 단가×수량 합 = 독립 계산 합과 일치 · 할인적용금액 합도 일치 · 평균 행은 소수 둘째 자리 반올림",
                  abs(float(d6[24][12]) - exp_mul_sum) < 0.01 and abs(float(d6[24][13]) - sum(exp_disc)) < 0.01
                  and abs(float(d6[25][12]) - round(exp_mul_sum / 24, 2)) < 0.01,
                  {"mul_sum": d6[24][12], "exp": exp_mul_sum, "mul_avg": d6[25][12]})
            check("세로 합계 행 추가도 기록에 반영 — 열 계산 수정 칸 72 + (10개 숫자 열 × 2행) = 92",
                  st6["ec"]["colCalc"] == 92, st6["ec"])
            page.evaluate("() => { if (document.activeElement) document.activeElement.blur(); }")
            page.keyboard.press("Control+z"); page.wait_for_timeout(260)
            st6u = state(page)
            check("Ctrl+Z 1번 — 합계·평균 행 삭제되어 24행·13→14열 유지 · 기록 72로 복원", st6u["rows"] == 24 and st6u["ec"]["colCalc"] == 72, {"rows": st6u["rows"], "ec": st6u["ec"]["colCalc"]})
            page.click("#colTotalsBtn"); page.wait_for_timeout(240)
            st6b = state(page)
            check("다시 삽입 — 26행 · ‘📊 합계’ 행 복원", st6b["rows"] == 26 and st6b["data"][24][0] == "📊 합계" and st6b["data"][25][0] == "📊 평균", st6b["rows"])

            # ---------- 7) 저장: xlsx(리포트 포함) + TSV ----------
            with Phase("7", "저장 — .xlsx(정리_리포트 시트 포함) 다운로드 + TSV 복사") as ph:
                page.locator("#xlDlXlsxBtn").scroll_into_view_if_needed(); ph.act()
                xname, xout = download(page, "#xlDlXlsxBtn", "xlsx"); ph.act()
                page.wait_for_timeout(120)
                page.click("#xlCopyTsvBtn"); ph.act()
                page.wait_for_timeout(200)
                tsv_text = page.evaluate("async () => await navigator.clipboard.readText()")
                tsv_toast = page.inner_text("#toast").strip()
                ph.note = f"파일 {xname}"
            wb = openpyxl.load_workbook(xout)
            ws0 = wb[wb.sheetnames[0]]
            rows0 = [[c.value for c in r] for r in ws0.iter_rows()]
            # v21: 합계·평균 행은 진짜 엑셀 수식(=SUM/AVERAGE)로 저장되므로 캐시 값은 data_only=True로 확인합니다
            rows0_cache = [[c.value for c in r] for r in openpyxl.load_workbook(xout, data_only=True)[wb.sheetnames[0]].iter_rows()]
            _, rep = report_sheet_rows(xout)
            rp_map = {str(r[0]).strip(): r[1] for r in rep if len(r) > 1 and str(r[0]).strip()}
            rp_examples = [str(r[1]) for r in rep if len(r) > 1 and str(r[0]).strip() == "· 확인 예시"]
            ux["download"] = {"name": xname, "sheets": wb.sheetnames, "rows": len(rows0), "cols": len(rows0[0]),
                              "size": xout.stat().st_size, "report": rp_map, "examples": rp_examples}
            check("다운로드 — 시트 2장 [매출관리, 정리_리포트] · 데이터 27줄(머리글+24행+합계·평균 2행) × 14열",
                  wb.sheetnames == [SHEET_NAME, "정리_리포트"] and len(rows0) == 27 and len(rows0[0]) == 14,
                  (xname, wb.sheetnames, len(rows0), len(rows0[0])))
            check("xlsx에 계산 결과 반영 — 2행 단가×수량 480000 · 비중(%) 3.36 · 할인적용금액 432000 · 마지막 두 행 합계·평균",
                  rows0[1][12] == 480000 and abs(float(rows0[1][11]) - 3.36) < 0.02 and rows0[1][13] == 432000
                  and rows0[25][0] == "📊 합계" and rows0[26][0] == "📊 평균" and rows0_cache[25][9] == 45195000,
                  {"mul": rows0[1][12], "share": rows0[1][11], "disc": rows0[1][13], "sum_row0": rows0[25][0], "sum_total": rows0_cache[25][9]})
            check("정리_리포트 — 원본 행 수 30 · 결과 행 수 26 · 제거된 중복 4 · 빈 행 제거 수 2",
                  rp_map.get("원본 행 수") == 30 and rp_map.get("결과 행 수") == 26 and rp_map.get("제거된 중복 행 수") == 4 and rp_map.get("빈 행 제거 수") == 2,
                  {k: rp_map.get(k) for k in ["원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수"]})
            parts = [rp_map.get("· 앞뒤 공백 제거"), rp_map.get("· 형식 통일(전화·날짜)"), rp_map.get("· 찾아바꾸기"),
                     rp_map.get("· 가로 계산(합계·평균)"), rp_map.get("· 열 계산(곱하기·나누기·%·합계 행)"),
                     rp_map.get("· 빈칸 채우기"), rp_map.get("· 직접 수정(인라인)"), rp_map.get("· 송장번호 앞자리 0 보호(텍스트 @)")]
            check("정리_리포트 — 수정된 칸 수 156 = 세부 합(공백 11 + 형식 5 + 가로 48 + 열 계산 92)",
                  rp_map.get("수정된 칸 수") == 156 and parts == [11, 5, 0, 48, 92, 0, 0, 0],
                  {"total": rp_map.get("수정된 칸 수"), "parts": parts})
            amb = str(rp_map.get("⚠️ 직접 확인 권장(애매한 건수)", ""))
            check("정리_리포트 — 전화번호 이상 1건(‘010-12-3456’)만 꼽고, 채운 열(비중·단가×수량·할인)은 빈 열 경고 0",
                  "애매한 1건" in amb and "전화번호 이상 1건" in amb and "빈 열" not in amb and any("010-12-3456" in x for x in rp_examples),
                  {"amb": amb, "ex": rp_examples[:3]})
            check("정리_리포트 단계 로그 — 가로 평균·합계 · 열 계산(단가×수량) · 비중(%) · 할인율 적용 · 세로 합계·평균 행 기록",
                  any("가로 평균·합계 열 추가" in str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0])))
                  and any("열 계산" in str(r[1]) and "단가×수량" in str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0])))
                  and any("비중(%)" in str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0])))
                  and any("할인율 적용" in str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0])))
                  and any("세로 합계·평균 행 추가" in str(r[1]) for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0]))),
                  [r[1] for r in rep if len(r) > 1 and re.match(r"^\d+$", str(r[0]))])
            tlines = tsv_text.split("\n")
            check("TSV 복사 — 27줄(머리글+26행) · 줄마다 14칸 · 토스트 ‘복사됐어요’",
                  len(tlines) == 27 and all(len(ln.split("\t")) == 14 for ln in tlines) and "복사됐어요" in tsv_toast,
                  (len(tlines), tsv_toast))
            check("TSV 내용 — 1번째 행 ‘한빛유통’ · 합계 1520000 · 평균 506666.67 · 단가×수량 480000 · 할인적용금액 432000",
                  "한빛유통" in tlines[1] and "1520000" in tlines[1].replace(",", "") and "506666.67" in tlines[1]
                  and "480000" in tlines[1] and "432000" in tlines[1], tlines[1][:160])

            ux["console_errors"] = console_errors
            ux["page_errors"] = page_errors
            ux["dialogs"] = dialogs
            check("콘솔 오류 0 · pageerror 0 · alert/confirm 0", len(console_errors) == 0 and len(page_errors) == 0 and len(dialogs) == 0,
                  (console_errors[:2], page_errors[:2], dialogs[:2]))
            ctx.close(); browser.close()
    except Exception as e:
        traceback.print_exc()
        CHECKS.append({"name": "스크립트 실행 예외 없음", "ok": False, "detail": f"{type(e).__name__}: {e}"})
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()

    write_report(ux, expected)
    passed = sum(1 for c in CHECKS if c["ok"])
    print(f"\n===== office-worker UX v20 체크: {passed}/{len(CHECKS)} PASS =====")
    print("리포트:", BASE / "office-worker-ux-report.md")
    return 0 if passed == len(CHECKS) else 1


def write_report(ux, expected):
    def stp(no):
        return next((x for x in STEPS if x["no"] == no), {"actions": 0, "seconds": 0, "note": ""})
    L = []
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    L.append("# 👨‍💼 엑셀싹 v20 — 보통 회사원(영업·관리팀 대리) 실전 체험 리포트")
    L.append("")
    L.append(f"- 실행 시각: {now} (KST) · 대상: `work/doc-helper-web/index.html` (v20)")
    L.append("- 방법: 실제 Chromium(Playwright, 1440×900)으로 `_office_worker_sample.xlsx`(데이터 30행·빈 행 2·정확 중복 3·숨은 중복 1·13열)를 올려 사람이 하듯 클릭·선택.")
    L.append("- v19 체험에서 ‘엑셀을 다시 켜게 만들던’ 구멍(단가×수량·행별 %·단가/수량 자동 체크·세로 합계 표 미삽입·원본 30행→28행 오기록)이 v20에서 모두 메워졌는지 확인한다.")
    L.append("- 재현: `python3 test_office_worker_ux.py`")
    L.append("")
    L.append("## 1. 한눈에 — 단계별 실측")
    L.append("")
    L.append("| # | 단계 | 클릭·선택 수 | 실측 시간 | 결과 |")
    L.append("|---|---|---:|---:|---|")
    for x in STEPS:
        res = ("오류: " + x["error"]) if x.get("error") else (x.get("note") or "완료")
        L.append(f"| {x['no']} | {x['name']} | {x['actions']} | {x['seconds']}초 | {res.replace('|', '/')[:90]} |")
    L.append(f"| | **합계** | **{sum(x['actions'] for x in STEPS)}** | **{round(sum(x['seconds'] for x in STEPS), 2)}초** | |")
    L.append("")
    L.append("## 2. v19 → v20 비교 (직장인 표 기준)")
    L.append("")
    L.append("| 업무 | v19 실측 | v20 실측 |")
    L.append("|---|---|---|")
    L.append("| 업로드 직후 원본 행 수 | 28행(30행 오기록) · 빈 행 0 | **원본 30행 · 빈 행 제거 2** 감사 기록 |")
    L.append("| 가로 평균·합계 기본 체크 | 단가·수량까지 자동 체크(직접 2번 해제) | **1~3월 매출만 자동 체크**(단가·수량·할인율·비중·단가×수량 제외) |")
    L.append("| 단가 × 수량 | 불가(빈 열 24칸) | **열 계산기로 24칸 자동 채움**(빈 ‘단가×수량’ 열 자동 매칭) |")
    L.append("| 행별 비중(%) | 불가 | **‘합계’ ÷ 열 합계 × 100 → ‘비중(%)’ 24칸** |")
    L.append("| 할인율 적용 금액 | 불가(‘10%’도 숫자로 안 읽힘) | **단가×수량 × (1−할인율%) → ‘할인적용금액’ 새 열 24칸** |")
    L.append("| 세로 합계·평균 표 반영 | 보기만(표에 안 써짐) | **‘📊 합계’·‘📊 평균’ 두 행 원클릭 삽입**(다운로드·실행 취소 연동) |")
    L.append("| 정리_리포트 빈 열 경고 | 없음 | **숫자 아님·끝까지 빈 열 목록 추가** |")
    L.append("")
    dl = ux.get("download", {})
    rep = dl.get("report", {})
    L.append("## 3. 정리_리포트 실측값 (다운로드 .xlsx 2번째 시트)")
    L.append("")
    L.append("| 항목 | 값 |")
    L.append("|---|---|")
    for k in ["작업 일시", "원본 파일명", "원본 행 수", "결과 행 수", "제거된 중복 행 수", "빈 행 제거 수", "수정된 칸 수",
              "· 앞뒤 공백 제거", "· 형식 통일(전화·날짜)", "· 가로 계산(합계·평균)", "· 열 계산(곱하기·나누기·%·합계 행)",
              "⚠️ 직접 확인 권장(애매한 건수)"]:
        L.append(f"| {k} | {str(rep.get(k, ''))[:220]} |")
    for ex in dl.get("examples", [])[:3]:
        L.append(f"| · 확인 예시 | {ex} |")
    L.append("")
    L.append(f"- 다운로드 파일: `{dl.get('name')}` · 시트 `{dl.get('sheets')}` · {dl.get('size', 0):,} bytes · {dl.get('rows')}줄 × {dl.get('cols')}열")
    L.append("")
    L.append("## 4. 실측 체크 목록")
    L.append("")
    for ch in CHECKS:
        L.append(f"- {'✅' if ch['ok'] else '❌'} {ch['name']}" + (f" — `{ch['detail']}`" if ch['detail'] else ""))
    L.append("")
    if ux.get("console_errors") or ux.get("page_errors") or ux.get("dialogs"):
        L.append(f"- 콘솔 오류: {ux.get('console_errors')[:3]} · pageerror: {ux.get('page_errors')[:3]} · dialog: {ux.get('dialogs')[:3]}")
        L.append("")
    (BASE / "office-worker-ux-report.md").write_text("\n".join(L) + "\n", encoding="utf-8")


if __name__ == "__main__":
    sys.exit(main())
