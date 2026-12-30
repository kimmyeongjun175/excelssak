#!/usr/bin/env python3
"""엑셀싹 v19 — 실전 신뢰·다중 파일 병합·바이럴 준비 패키지 (test_v19_growth_pack)

Playwright + Chromium headless 로 실제 화면을 조작하며 검증한다.
1) 📄 정리_리포트 시트 — .xlsx 2번째 시트 자동 첨부(기본 ON) · 작업 일시 · 원본 파일명 · 행 수 · 중복/빈행 제거 ·
   수정 칸 수(공백·형식·찾아바꾸기·가로계산·빈칸·인라인·앞자리 0 보호) · ⚠️ 직접 확인 권장(애매한 건수) · 적용한 정리 단계 로그
   · 체크 끄면 데이터 시트만 · openpyxl로 2번째 시트 실제 값 검증
2) ⚡ 업종별 원클릭 레시피 프리셋 4개 UI + 🛍️ 스마트스토어·주문 중복 정리 실행 · 실행 취소 1번 전체 원복 ·
   저장 레시피(doc-helper-recipes-v1, 최대 20개)와 공존
3) 📦 송장번호 앞자리 0 복구(텍스트 @ 보호 — openpyxl number_format 실측 · 리포트 반영) ·
   👥 고객 명단 깔끔 정리(전화·날짜·중복) · 🧮 월별 표 가로 합계·평균(자동 숫자 열 · 실행 취소)
4) 📚 다중 파일 병합 — 1월.xlsx · 2월.xlsx · 3월.csv(열 차이 포함) 머리글 합집합 · 원본 파일 열(기본 ON/끄기) ·
   토스트 “3개 파일 병합 완료 (총 N행)” · 배지 · 정리 후 다운로드 · 리포트에 전체 파일명 + 원본 파일 열 여부 ·
   드래그&드롭 다중 · 1개 파일은 기존과 100% 동일
5) 🔗 ?tab= 바로가기 — clean · seller · store · dup · text (+academy·general·잘못된 값) 즉시 진입
6) 📊 GA4 커스텀 이벤트 4개(file_upload · sample_load · download · tsv_copy) — mock gtag + dataLayer 실측 ·
   파일명·파일 내용 절대 미전송 · gtag 없어도 앱 영향 0
7) 📱 모바일 390px — 가로 스크롤 0 · 프리셋 4개 화면 안 · 탭으로 프리셋 실행 · 정리_리포트 체크 표시
전체 점검 — 스크린샷 2장(preview-v19-merge-report.png · preview-v19-presets-mobile.png) · 콘솔/pageerror/dialog 0 ·
qa.yml 9개 스위트 · README/CHANGELOG v19 · ?tab 공유 링크표 · LICENSE(All Rights Reserved) · SEO/GA4 보존
결과: work/doc-helper-web/qa-v19-growth-pack-report.md
실행: python3 test_v19_growth_pack.py            (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_v19_growth_pack.py 1 3 5      (지정 시나리오만)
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
from datetime import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8807
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_v19_"))

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []

REPORT_SHEET = "정리_리포트"
PRESET_LABELS = [
    ("shop", "스마트스토어·주문 중복 정리"),
    ("invoice", "송장번호 앞자리 0 복구"),
    ("customer", "고객 명단 깔끔 정리"),
    ("monthly", "월별 표 가로 합계·평균"),
]

# ---------- 시나리오 1: 정리_리포트 ----------
REPORT_SHEET_ROWS = [
    ["주문번호", "고객명", "전화번호", "주문일", "금액"],
    ["A-1", " 김민수 ", "01012345678", "2026.12.01", 10000],
    ["A-2", "이서연", "010-2222-3333", "2026/12/02", 20000],
    ["A-2", "이서연", "010-2222-3333", "2026/12/02", 20000],
    ["A-3", "박지훈", "010-3333-4444", "2026-13-45", 30000],
    ["A-4", "최수연", "010-12-34", "2026.12.04", 15000],
]

# ---------- 시나리오 3: 프리셋 ----------
INVOICE_ROWS = [
    ["송장번호", "전화번호", "상품", "수량"],
    ["00123", "01012345678", "가", 1],
    [" 00456 ", "010-2222-3333", "나", 2],
    ["00789", "010.3333.4444", "다", 3],
]
CUSTOMER_ROWS = [
    ["고객명", "전화번호", "가입일", "메모"],
    [" 김민수 ", "01012345678", "2026.01.05", "a"],
    ["이서연", "010-2222-3333", "2026/02/10", "b"],
    ["이서연", "010-2222-3333", "2026/02/10", "b"],
    ["박지훈", "02-333-4444", "2026년 3월 15일", "c"],
]
MONTHLY_ROWS = [
    ["항목", "1월", "2월", "3월"],
    ["매출", 100, 200, 300],
    ["비용", 50, 60, 70],
    ["이익", 30, 40, 50],
]

# ---------- 시나리오 4: 다중 병합 ----------
JAN_ROWS = [
    ["주문번호", "고객명", "금액"],
    ["A-1", " 김민수 ", 10000],
    ["A-2", "이서연", 20000],
]
FEB_ROWS = [
    ["주문번호", "고객명", "금액", "비고"],
    ["A-1", "김민수", 10000, ""],
    ["A-3", "박지훈", 30000, "메모"],
    ["A-4", "최유진", 40000, ""],
]
MAR_ROWS = [
    ["주문번호", "고객명", "금액", "배송지"],
    ["A-5", "정하윤", 50000, "서울"],
    ["A-6", "강도윤", 60000, "경기"],
]

SMALL_ROWS = [
    ["이름", "전화번호", "금액"],
    ["김철수", "010-1111-1111", 30000],
    ["이영희", "010-2222-2222", 40000],
]
MOBILE_ROWS = [
    ["고객명", "전화번호", "가입일"],
    [" 김민수 ", "01012345678", "2026.01.05"],
    ["이서연", "010-2222-3333", "2026/02/10"],
    ["이서연", "010-2222-3333", "2026/02/10"],
    ["박지훈", "010-3333-4444", "2026-03-15"],
]


def scenario(no, title, trap):
    def deco(fn):
        SCENARIOS[no] = {"no": no, "title": title, "trap": trap, "fn": fn}
        return fn
    return deco


def begin(no):
    CUR["no"] = no
    CUR["checks"] = []
    CUR["c0"] = len(CONSOLE_ERRORS)
    CUR["p0"] = len(PAGE_ERRORS)
    CUR["d0"] = len(DIALOGS)
    title = SCENARIOS[no]["title"] if no in SCENARIOS else SCENARIOS_EXTRA[no]["title"]
    print(f"\n=== #{no:02d} {title} ===")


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


# ---------------- 파일 · 페이지 헬퍼 ----------------
def write_xlsx(name, rows, sheet="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for row in rows:
        ws.append(row)
    p = TMP / name
    wb.save(p)
    return p


def write_csv(name, rows):
    p = TMP / name
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        csv.writer(f).writerows(rows)
    return p


def xlsx_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    return ws, [[c.value for c in r] for r in ws.iter_rows()]


def report_rows(path):
    wb = openpyxl.load_workbook(path)
    if REPORT_SHEET not in wb.sheetnames:
        return wb, []
    ws = wb[REPORT_SHEET]
    return wb, [[("" if c.value is None else c.value) for c in r] for r in ws.iter_rows()]


def rp(rows, label):
    """리포트 시트에서 라벨(첫 칸)에 해당하는 값(둘째 칸)을 반환."""
    for r in rows:
        if r and str(r[0]).strip() == label:
            return r[1] if len(r) > 1 else ""
    return None


def rp_list(rows, label):
    return [r[1] if len(r) > 1 else "" for r in rows if r and str(r[0]).strip() == label]


def wait_text_in(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def go_general(page):
    page.click('.tab[data-tab="general"]')
    page.wait_for_timeout(60)


def accept_reset(page):
    page.evaluate("() => { window.__origConfirm = window.confirm; window.confirm = () => true; }")
    page.click("#xlResetBtn")
    page.evaluate("() => { if (window.__origConfirm) window.confirm = window.__origConfirm; }")
    page.wait_for_timeout(90)


def reset_general(page):
    go_general(page)
    if page.is_visible("#workView"):
        accept_reset(page)
    page.wait_for_timeout(40)


def upload_xlsx(page, rows, name, sheet="Sheet1"):
    reset_general(page)
    f = write_xlsx(name, rows, sheet)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", name)
    page.wait_for_timeout(300)
    return f


def preview_rows(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable tbody tr')].map(tr => [...tr.children].slice(1).map(td => td.textContent))"
    )


def preview_headers(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(th => th.textContent)"
    )


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def hide_toast(page):
    page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); }")


def download(page, sel, tag):
    with page.expect_download(timeout=15000) as dl:
        page.click(sel)
    d = dl.value
    name = d.suggested_filename
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + name)
    d.save_as(str(out))
    return name, out


def edit_cell(page, r, c, new_text, finish="Enter"):
    td = page.locator(f"#xlPreviewTable td[data-r='{r}'][data-c='{c}']")
    td.scroll_into_view_if_needed()
    td.dblclick()
    page.wait_for_timeout(90)
    page.keyboard.press("Control+a")
    page.keyboard.type(new_text)
    if finish == "Enter":
        page.keyboard.press("Enter")
    elif finish == "Escape":
        page.keyboard.press("Escape")
    page.wait_for_timeout(220)


def go_text_tab(page):
    page.click('.tab[data-tab="text"]')
    page.wait_for_timeout(80)


def install_ga_mock(page):
    page.evaluate("() => { window.__ga = []; window.gtag = function(){ window.__ga.push(Array.prototype.slice.call(arguments)); }; }")


def ga_events(page):
    return page.evaluate("() => window.__ga || []")


def download_safe(page, sel, tag):
    with page.expect_download(timeout=15000) as dl:
        page.click(sel)
    d = dl.value
    out = TMP / (f"dl_{time.time_ns()}_{tag}_" + d.suggested_filename)
    d.save_as(str(out))
    return d.suggested_filename, out


# ================================================================
# v19 시나리오
# ================================================================
@scenario(1, "📄 정리_리포트 시트 — 2번째 시트 자동 첨부(기본 ON) · 항목 실측 · 체크 끄면 데이터만", "정리_리포트")
def sc01(page):
    upload_xlsx(page, REPORT_SHEET_ROWS, "v19_report.xlsx", sheet="주문")
    box = page.evaluate("""() => {
      const chk = document.getElementById('xlReportSheetChk');
      const wrap = document.getElementById('xlReportSheetWrap');
      const box = chk ? chk.closest('.dl-box') : null;
      return { exists: !!chk, checked: !!(chk && chk.checked), label: wrap ? wrap.textContent.trim() : '', inXlsxBox: !!(box && box.querySelector('#xlDlXlsxBtn')) };
    }""")
    check("‘정리_리포트 시트 포함’ 체크박스가 .xlsx 저장 칸에 있고 기본 체크(ON)", box["exists"] and box["checked"] and box["inXlsxBox"] and "정리_리포트" in box["label"], box)

    page.click("#xlTrimBtn"); page.wait_for_timeout(140)
    page.click("#dupFindBtn"); page.wait_for_timeout(140)
    page.click("#dupDelBtn"); page.wait_for_timeout(160)
    page.select_option("#formatColSel", "2"); page.click("#fmtPhoneBtn"); page.wait_for_timeout(160)
    page.select_option("#formatColSel", "3"); page.click("#fmtDateBtn"); page.wait_for_timeout(160)
    edit_cell(page, 0, 1, "김민수(수정)", "Enter")

    st = page.evaluate("() => ({ steps: window.__docHelper.xl.steps.map(s => s.label), ec: window.__docHelper.xl.editCount, dup: window.__docHelper.xl.dupRemoved, blank: window.__docHelper.xl.blankRemoved, rows: window.__docHelper.xl.data.length })")
    check("정리 후 — 결과 4행 · 중복 1행 제거 · 수정 칸 기록(공백·형식·인라인)", st["rows"] == 4 and st["dup"] == 1 and st["ec"]["trim"] == 1 and st["ec"]["format"] == 4 and st["ec"]["inline"] == 1, st)

    name, out = download(page, "#xlDlXlsxBtn", "report_on")
    wb, rows = report_rows(out)
    check("다운로드 파일명 v19_report_정리.xlsx · 시트 2장 [주문, 정리_리포트]", name == "v19_report_정리.xlsx" and wb.sheetnames == ["주문", REPORT_SHEET], (name, wb.sheetnames))
    check("2번째 시트 제목 ‘🧹 엑셀싹 정리 리포트’ · 머리글 [항목, 내용]", rows and str(rows[0][0]).startswith("🧹 엑셀싹 정리 리포트") and rows[1][:2] == ["항목", "내용"], rows[:2])
    ts = str(rp(rows, "작업 일시") or "")
    check("작업 일시 YYYY-MM-DD HH:MM:SS 형식", bool(re.match(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$", ts)), ts)
    check("원본 파일명 = v19_report.xlsx (주문 시트)", "v19_report.xlsx" in str(rp(rows, "원본 파일명")) and "주문" in str(rp(rows, "원본 파일명")), rp(rows, "원본 파일명"))
    check("원본 행 수 5 · 결과 행 수 4 · 제거된 중복 행 수 1 · 빈 행 제거 수 0",
          rp(rows, "원본 행 수") == 5 and rp(rows, "결과 행 수") == 4 and rp(rows, "제거된 중복 행 수") == 1 and rp(rows, "빈 행 제거 수") == 0,
          (rp(rows, "원본 행 수"), rp(rows, "결과 행 수"), rp(rows, "제거된 중복 행 수"), rp(rows, "빈 행 제거 수")))
    total = rp(rows, "수정된 칸 수")
    parts = [rp(rows, "· 앞뒤 공백 제거"), rp(rows, "· 형식 통일(전화·날짜)"), rp(rows, "· 찾아바꾸기"), rp(rows, "· 가로 계산(합계·평균)"), rp(rows, "· 빈칸 채우기"), rp(rows, "· 직접 수정(인라인)"), rp(rows, "· 송장번호 앞자리 0 보호(텍스트 @)")]
    check("수정된 칸 수 = 세부 합(6) · 항목별 [1, 4, 0, 0, 0, 1, 0]", total == 6 and parts == [1, 4, 0, 0, 0, 1, 0], (total, parts))
    amb = str(rp(rows, "⚠️ 직접 확인 권장(애매한 건수)") or "")
    check("⚠️ 직접 확인 권장 — ‘애매한 2건은 사람이 직접 확인하세요’ · 전화번호 1 · 날짜 1 · ‘노란색’ 안내",
          "애매한 2건은 사람이 직접 확인하세요" in amb and "전화번호 이상 1건" in amb and "날짜 이상 1건" in amb and "노란색" in amb, amb)
    ex = rp_list(rows, "· 확인 예시")
    check("확인 예시에 ‘010-12-34’(전화번호) · ‘2026-13-45’(날짜) 포함", any("010-12-34" in str(x) for x in ex) and any("2026-13-45" in str(x) for x in ex), ex)
    steps_head = str(rp(rows, "적용한 정리 단계 (레시피 로그)") or "")
    step_rows = [str(r[1]) for r in rows if r and re.match(r"^\d+$", str(r[0]))]
    check("적용한 정리 단계 — 총 5단계 · 공백→중복→전화→날짜→직접 수정 순서 로그", steps_head == "총 5단계" and len(step_rows) == 5 and "앞뒤 공백 제거" in step_rows[0] and "중복 행 삭제" in step_rows[1] and "전화번호 통일" in step_rows[2] and "날짜 통일" in step_rows[3] and "직접 수정(인라인)" in step_rows[4], step_rows)
    data = [[("" if v is None else v) for v in r] for r in xlsx_rows(out)[1]]
    check("1번째 시트(데이터)는 그대로 — 김민수(수정) · 010-1234-5678 · 중복 1행 삭제로 4행",
          len(data) == 5 and data[1][1] == "김민수(수정)" and data[1][2] == "010-1234-5678" and data[3][3] == "2026-13-45", data)

    # 체크 끄면 데이터 시트만
    page.uncheck("#xlReportSheetChk"); page.wait_for_timeout(100)
    name2, out2 = download(page, "#xlDlXlsxBtn", "report_off")
    wb2 = openpyxl.load_workbook(out2)
    check("체크를 끄면 시트 1장(데이터만) — [주문]", wb2.sheetnames == ["주문"], wb2.sheetnames)
    page.check("#xlReportSheetChk"); page.wait_for_timeout(80)

    # 빈 행 제거 수도 리포트에 반영(샘플 데이터 — 업로드 시 빈 행이 유지되는 경로)
    reset_general(page)
    page.click("#xlSampleBtn"); page.wait_for_timeout(420)
    page.click("#xlBlankRowsBtn"); page.wait_for_timeout(160)
    _, out3 = download(page, "#xlDlXlsxBtn", "report_blank")
    _, rows3 = report_rows(out3)
    check("샘플에서 빈 행 삭제 2행 → 리포트 ‘빈 행 제거 수’ 2 · ‘결과 행 수’ 12",
          rp(rows3, "빈 행 제거 수") == 2 and rp(rows3, "결과 행 수") == 12 and rp(rows3, "원본 행 수") == 14,
          (rp(rows3, "빈 행 제거 수"), rp(rows3, "결과 행 수"), rp(rows3, "원본 행 수")))
    check("정리 단계 로그에 ‘빈 행 삭제 — 2행’", any("빈 행 삭제" in str(r[1]) and "2행" in str(r[1]) for r in rows3), [r for r in rows3 if len(r) > 1 and "빈 행 삭제" in str(r[1])])


@scenario(2, "⚡ 업종별 원클릭 프리셋 4개 UI · 🛍️ 스마트스토어 실행 · 실행 취소 1번 원복 · 저장 레시피 공존", "프리셋 4개+Undo")
def sc02(page):
    # 저장된 사용자 레시피를 미리 하나 넣어 두고 공존 확인
    saved = [{"name": "내가 저장한 레시피", "steps": [{"type": "trim"}], "at": "2026-12-29T00:00:00.000Z"}]
    page.evaluate("(v) => localStorage.setItem('doc-helper-recipes-v1', v)", json.dumps(saved, ensure_ascii=False))
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    go_general(page)
    page.click("#xlSampleBtn"); page.wait_for_timeout(450)

    ui = page.evaluate("""() => {
      const box = document.getElementById('recipePresets');
      const btns = [...document.querySelectorAll('#recipePresets [data-preset]')];
      const r = box ? box.getBoundingClientRect() : null;
      return {
        box: !!box, label: box ? box.querySelector('.recipe-presets-label').textContent.trim() : '',
        items: btns.map(b => ({ id: b.getAttribute('data-preset'), text: b.textContent.trim(), title: b.getAttribute('title') || '', visible: b.getClientRects().length > 0, inBar: !!b.closest('#recipeBar') })),
        right: r ? Math.round(r.right) : 0,
        select: [...document.querySelectorAll('#recipeSelect option')].map(o => o.textContent),
        runDisabled: document.getElementById('recipeRunBtn').disabled,
      };
    }""")
    check("⚡ 내 작업 레시피(#recipeBar) 안에 ‘업종별 원클릭 레시피’ 프리셋 4개 표시", ui["box"] and "업종별 원클릭 레시피" in ui["label"] and len(ui["items"]) == 4 and all(b["visible"] and b["inBar"] for b in ui["items"]), ui["items"])
    check("프리셋 4개 이름(40~60대 쉬운 한글) — 스마트스토어·송장번호·고객 명단·월별 표",
          [b["id"] for b in ui["items"]] == [p[0] for p in PRESET_LABELS] and all(lbl in ui["items"][i]["text"] for i, (_, lbl) in enumerate(PRESET_LABELS)),
          [b["text"] for b in ui["items"]])
    check("프리셋 버튼마다 단계 설명 tooltip(title) 포함", all(len(b["title"]) > 10 and "→" in b["title"] for b in ui["items"]), [b["title"] for b in ui["items"]])
    check("기존 저장 레시피(doc-helper-recipes-v1)가 드롭다운에 그대로 — 공존 · 실행 버튼 활성", ui["select"] == ["내가 저장한 레시피"] and not ui["runDisabled"], ui["select"])

    before = page.evaluate("() => ({ rows: window.__docHelper.xl.data.length, data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), edited: window.__docHelper.xl.edited.size })")
    page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(420)
    t = toast_text(page)
    after = page.evaluate("""() => ({
      rows: window.__docHelper.xl.data.length, hist: window.__docHelper.xl.history.length,
      steps: window.__docHelper.xl.steps.map(s => s.label), dup: window.__docHelper.xl.dupRemoved, blank: window.__docHelper.xl.blankRemoved,
      ec: window.__docHelper.xl.editCount, current: window.__docHelper.recipeState.current.length,
      stored: localStorage.getItem('doc-helper-recipes-v1'),
    })""")
    check("🛍️ 스마트스토어 프리셋 — 14행 → 8행(빈 행 2 · 중복 4 삭제)", before["rows"] == 14 and after["rows"] == 8 and after["blank"] == 2 and after["dup"] == 4, (before["rows"], after["rows"], after["blank"], after["dup"]))
    check("적용 단계 순서 — 앞뒤 공백 제거 → 빈 행 삭제 → 중복 행 삭제 → 전화번호 통일", after["steps"] == ["앞뒤 공백 제거", "빈 행 삭제", "중복 행 삭제", "전화번호 통일"], after["steps"])
    check("전화번호가 010-1234-5678 형식으로 통일(연락처 6칸 · 공백 5칸)", after["ec"]["format"] == 6 and after["ec"]["trim"] >= 5, after["ec"])
    check("토스트에 프리셋 이름·단계·실행 취소 안내", "스마트스토어·주문 중복 정리" in t and "완료" in t and "실행 취소 1번" in t, t)
    check("프리셋 실행은 저장 레시피를 건드리지 않음 — current 0단계 · localStorage 그대로", after["current"] == 0 and json.loads(after["stored"]) == saved, (after["current"], after["stored"]))

    # 실행 취소 1번으로 전체 원복
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(280)
    undo = page.evaluate("() => ({ rows: window.__docHelper.xl.data.length, data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), steps: window.__docHelper.xl.steps.length, dup: window.__docHelper.xl.dupRemoved, blank: window.__docHelper.xl.blankRemoved, ec: window.__docHelper.xl.editCount, edited: window.__docHelper.xl.edited.size, hist: window.__docHelper.xl.history.length })")
    check("실행 취소 1번 → 14행·원본 데이터 완전 원복 · 기록/노란표시 0",
          undo["rows"] == 14 and undo["data"] == before["data"] and undo["steps"] == 0 and undo["dup"] == 0 and undo["blank"] == 0 and all(v == 0 for v in undo["ec"].values()) and undo["edited"] == 0 and undo["hist"] == 0, undo)

    # 저장 레시피는 그대로 실행 가능
    page.select_option("#recipeSelect", "내가 저장한 레시피"); page.wait_for_timeout(80)
    page.click("#recipeRunBtn"); page.wait_for_timeout(300)
    run = page.evaluate("() => ({ steps: window.__docHelper.xl.steps.map(s => s.label), stored: JSON.parse(localStorage.getItem('doc-helper-recipes-v1')) })")
    check("저장 레시피 ‘▶ 한 번에 실행’도 여전히 정상 동작(공백 제거 기록)", run["steps"] == ["앞뒤 공백 제거"] and run["stored"] == saved, run)


@scenario(3, "📦 송장번호 앞자리 0 복구(@ 서식) · 👥 고객 명단 정리 · 🧮 월별 표 가로 합계·평균 + 실행 취소", "프리셋 3종 실동작")
def sc03(page):
    # ---- 📦 invoice ----
    upload_xlsx(page, INVOICE_ROWS, "v19_invoice.xlsx", sheet="송장")
    page.click('#recipePresets [data-preset="invoice"]'); page.wait_for_timeout(420)
    inv = page.evaluate("() => ({ data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), textCols: window.__docHelper.xl.textCols, steps: window.__docHelper.xl.steps.map(s => s.label), ec: window.__docHelper.xl.editCount })")
    check("📦 송장번호 프리셋 — ‘00123’·‘00456’·‘00789’ 앞자리 0 보존 유지(문자열)", [r[0] for r in inv["data"]] == ["00123", "00456", "00789"], [r[0] for r in inv["data"]])
    check("전화번호 통일(010-1234-5678 · 010-3333-4444) · 텍스트 보호 열 [송장번호, 전화번호]",
          inv["data"][0][1] == "010-1234-5678" and inv["data"][2][1] == "010-3333-4444" and inv["textCols"] == [0, 1], (inv["data"], inv["textCols"]))
    check("단계 로그 — 공백 제거 → 송장번호 앞자리 0 보호(텍스트 @) → 전화번호 통일 · 보호 6칸",
          inv["steps"] == ["앞뒤 공백 제거", "송장번호 앞자리 0 보호(텍스트 @)", "전화번호 통일"] and inv["ec"]["leadingZero"] == 6, (inv["steps"], inv["ec"]))
    inv_toast = toast_text(page)
    check("토스트 — ‘송장번호 앞자리 0 복구’ 완료 안내", "송장번호 앞자리 0 복구" in inv_toast and "완료" in inv_toast, inv_toast)

    _, inv_out = download(page, "#xlDlXlsxBtn", "invoice")
    ws = openpyxl.load_workbook(inv_out).worksheets[0]
    cells = [[(c.value, c.number_format) for c in row] for row in ws.iter_rows()]
    check("openpyxl 실측 — 송장번호 A2 ‘00123’ 텍스트(@) · B2 ‘010-1234-5678’ 텍스트(@)", cells[1][0] == ("00123", "@") and cells[1][1] == ("010-1234-5678", "@"), cells[1][:2])
    check("openpyxl 실측 — 머리글 A1/B1도 텍스트(@) · 일반 열 ‘가’/숫자 1은 General 유지", cells[0][0][1] == "@" and cells[0][1][1] == "@" and cells[1][2][1] == "General" and cells[1][3][1] == "General", (cells[0][:2], cells[1][2:]))
    _, inv_rep = report_rows(inv_out)
    check("리포트 — ‘텍스트(@)로 보호한 열’에 송장번호·전화번호 · 앞자리 0 보호 6 반영",
          "송장번호" in str(rp(inv_rep, "텍스트(@)로 보호한 열")) and "전화번호" in str(rp(inv_rep, "텍스트(@)로 보호한 열")) and rp(inv_rep, "· 송장번호 앞자리 0 보호(텍스트 @)") == 6,
          (rp(inv_rep, "텍스트(@)로 보호한 열"), rp(inv_rep, "· 송장번호 앞자리 0 보호(텍스트 @)")))
    check("리포트 단계 로그에 ‘송장번호 앞자리 0 보호(텍스트 @) — 6칸 · 앞자리 0 6칸’",
          any("송장번호 앞자리 0 보호(텍스트 @)" in str(r[1]) and "6칸" in str(r[1]) and "앞자리 0 6칸" in str(r[1]) for r in inv_rep),
          [r for r in inv_rep if len(r) > 1 and "앞자리 0" in str(r[1])])
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(260)
    inv_undo = page.evaluate("() => ({ data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), textCols: window.__docHelper.xl.textCols, steps: window.__docHelper.xl.steps.length })")
    check("실행 취소 1번 → 원본 값(‘ 00456 ’ · 01012345678) 복원 · textCols 빔", inv_undo["data"][1][0] == " 00456 " and inv_undo["data"][0][1] == "01012345678" and inv_undo["textCols"] == [] and inv_undo["steps"] == 0, inv_undo)

    # ---- 👥 customer ----
    upload_xlsx(page, CUSTOMER_ROWS, "v19_customer.xlsx", sheet="고객")
    page.click('#recipePresets [data-preset="customer"]'); page.wait_for_timeout(420)
    cu = page.evaluate("() => ({ data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), steps: window.__docHelper.xl.steps.map(s => s.label), dup: window.__docHelper.xl.dupRemoved, ec: window.__docHelper.xl.editCount })")
    check("👥 고객 명단 프리셋 — 공백 제거 → 전화번호 통일 → 날짜 통일 → 중복 제거 순서",
          cu["steps"] == ["앞뒤 공백 제거", "전화번호 통일", "날짜 통일", "중복 행 삭제"], cu["steps"])
    check("4행 → 3행(중복 1행 삭제) · 김민수(공백 제거) · 010-1234-5678 · 날짜 2026-01-05/2026-02-10/2026-03-15",
          len(cu["data"]) == 3 and cu["dup"] == 1 and cu["data"][0] == ["김민수", "010-1234-5678", "2026-01-05", "a"] and cu["data"][1][2] == "2026-02-10" and cu["data"][2][2] == "2026-03-15", cu["data"])
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(260)
    cu_undo = page.evaluate("() => ({ rows: window.__docHelper.xl.data.length, first: window.__docHelper.xl.data[0][0], steps: window.__docHelper.xl.steps.length })")
    check("실행 취소 1번 → 4행 · 원본 ‘ 김민수 ’ 복원", cu_undo["rows"] == 4 and cu_undo["first"] == " 김민수 " and cu_undo["steps"] == 0, cu_undo)

    # ---- 🧮 monthly ----
    upload_xlsx(page, MONTHLY_ROWS, "v19_monthly.xlsx", sheet="월별")
    page.click('#recipePresets [data-preset="monthly"]'); page.wait_for_timeout(450)
    mo = page.evaluate("() => ({ headers: window.__docHelper.xl.headers.slice(), data: JSON.parse(JSON.stringify(window.__docHelper.xl.data)), steps: window.__docHelper.xl.steps.map(s => s.label), ec: window.__docHelper.xl.editCount, hist: window.__docHelper.xl.history.length })")
    check("🧮 월별 표 프리셋 — ‘평균’·‘합계’ 열 자동 추가 [항목, 1월, 2월, 3월, 평균, 합계]", mo["headers"] == ["항목", "1월", "2월", "3월", "평균", "합계"], mo["headers"])
    check("가로 평균·합계 계산 — 매출 평균 200·합계 600 / 비용 60·180 / 이익 40·120",
          mo["data"][0][4:] == [200, 600] and mo["data"][1][4:] == [60, 180] and mo["data"][2][4:] == [40, 120], [r[4:] for r in mo["data"]])
    check("단계 로그 ‘가로 평균·합계 열 추가’ · 수정 칸 6 · 기록 1단계(공백·빈행은 바뀐 것 없음)",
          any("가로 평균·합계 열 추가" in s for s in mo["steps"]) and mo["ec"]["rowCalc"] == 6 and mo["hist"] == 1, (mo["steps"], mo["ec"], mo["hist"]))
    page.click("#xlUndoTopBtn"); page.wait_for_timeout(260)
    mo_undo = page.evaluate("() => ({ headers: window.__docHelper.xl.headers.slice(), rows: window.__docHelper.xl.data.length, ec: window.__docHelper.xl.editCount })")
    check("실행 취소 1번 → 원래 4열 머리글 복원 · 가로 계산 기록 0", mo_undo["headers"] == ["항목", "1월", "2월", "3월"] and mo_undo["ec"]["rowCalc"] == 0, mo_undo)


@scenario(4, "📚 다중 파일 병합(1월.xlsx·2월.xlsx·3월.csv) — 합집합 머리글 · 원본 파일 열 · 정리 후 다운로드 · 드래그&드롭", "다중 병합")
def sc04(page):
    reset_general(page)
    f_jan = write_xlsx("1월.xlsx", JAN_ROWS, sheet="1월")
    f_feb = write_xlsx("2월.xlsx", FEB_ROWS, sheet="2월")
    f_mar = write_csv("3월.csv", MAR_ROWS)
    chk = page.evaluate("() => ({ exists: !!document.getElementById('xlMergeOrigChk'), checked: document.getElementById('xlMergeOrigChk').checked, label: document.getElementById('xlMergeOrigWrap').textContent.trim(), inputMultiple: document.getElementById('xlFileInput').hasAttribute('multiple') })")
    check("다중 병합 옵션 — ‘원본 파일’ 열 추가 체크 기본 ON · file input multiple 지원", chk["exists"] and chk["checked"] and "원본 파일" in chk["label"] and chk["inputMultiple"], chk)

    page.set_input_files("#xlFileInput", [str(f_jan), str(f_feb), str(f_mar)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=10000)
    page.wait_for_timeout(220)
    m = page.evaluate("""() => ({
      toast: document.getElementById('toast').textContent.trim(),
      badge: document.getElementById('xlMergeBadge').textContent.trim(), badgeHidden: document.getElementById('xlMergeBadge').hidden,
      name: document.getElementById('xlFileName').textContent.trim(), sub: document.getElementById('xlFileSub').textContent.trim(),
      sheetHidden: document.getElementById('xlSheetWrap').hidden,
    })""")
    check("토스트 정확히 “3개 파일 병합 완료 (총 7행)”", m["toast"] == "3개 파일 병합 완료 (총 7행)", m["toast"])
    check("요약 배지 “📚 3개 파일 병합 완료 (총 7행)” 표시 · 파일명 ‘1월.xlsx 외 2개’ · ‘병합 · 7행 × 6열’",
          (not m["badgeHidden"]) and "3개 파일 병합 완료 (총 7행)" in m["badge"] and m["name"] == "1월.xlsx 외 2개" and m["sub"] == "병합 · 7행 × 6열" and m["sheetHidden"], m)
    heads = preview_headers(page)
    check("머리글 합집합 자동 정렬 — [원본 파일, 주문번호, 고객명, 금액, 비고, 배송지] (한쪽에만 있는 열도 보존)",
          heads == ["원본 파일", "주문번호", "고객명", "금액", "비고", "배송지"], heads)
    rows = preview_rows(page)
    ok_rows = len(rows) == 7 and [r[0] for r in rows] == ["1월.xlsx", "1월.xlsx", "2월.xlsx", "2월.xlsx", "2월.xlsx", "3월.csv", "3월.csv"]
    a1 = next((r for r in rows if r[1] == "A-1" and r[0] == "1월.xlsx"), None)
    a3 = next((r for r in rows if r[1] == "A-3"), None)
    a5 = next((r for r in rows if r[1] == "A-5"), None)
    check("원본 파일 열에 각 파일명 · 7행(1월 2 · 2월 3 · 3월 2) · 없는 열은 빈칸(1월 A-1 비고/배송지 빈칸 · 2월 A-3 비고 메모 · 3월 A-5 배송지 서울)",
          ok_rows and a1 and a1[2] == " 김민수 " and a1[4] == "" and a1[5] == "" and a3 and a3[4] == "메모" and a3[5] == "" and a5 and a5[4] == "" and a5[5] == "서울",
          {"rows": rows, "a1": a1, "a3": a3, "a5": a5})

    # 정리(프리셋) — ‘원본 파일’ 열은 중복 비교에서 제외되어 다른 파일의 같은 행도 중복으로 잡힘
    page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(420)
    after = page.evaluate("() => ({ rows: window.__docHelper.xl.data.length, dup: window.__docHelper.xl.dupRemoved, steps: window.__docHelper.xl.steps.map(s => s.label), badge: document.getElementById('xlMergeBadge').textContent.trim() })")
    check("병합 후 정리 — 1월 ‘ 김민수 ’ 공백 제거 · 다른 파일(2월)의 똑같은 A-1 행을 중복으로 삭제(7→6행) · 배지도 6행으로 갱신",
          after["rows"] == 6 and after["dup"] == 1 and after["steps"][0] == "앞뒤 공백 제거" and "중복 행 삭제" in after["steps"] and "총 6행" in after["badge"], after)

    dl_name, out = download(page, "#xlDlXlsxBtn", "merged")
    wb, rep = report_rows(out)
    ws0, data0 = xlsx_rows(out)
    check("다운로드 파일명 ‘1월_외 2개_정리.xlsx’ · 시트 [병합결과, 정리_리포트] · 데이터 6행 + ‘원본 파일’ 열",
          dl_name == "1월_외 2개_정리.xlsx" and wb.sheetnames == ["병합결과", REPORT_SHEET] and len(data0) == 7 and data0[0][0] == "원본 파일" and data0[1][1] == "A-1",
          (dl_name, wb.sheetnames, len(data0), data0[:2]))
    origin = str(rp(rep, "원본 파일명"))
    check("리포트 ‘원본 파일명’ — 1월.xlsx, 2월.xlsx, 3월.csv 전체 나열 + 3개 파일 병합 + ‘원본 파일’ 열 포함",
          all(x in origin for x in ["1월.xlsx", "2월.xlsx", "3월.csv"]) and "3개 파일 병합" in origin and "‘원본 파일’ 열 포함" in origin, origin)
    per = str(rp(rep, "· 원본 파일별 행 수") or "")
    check("리포트 ‘원본 파일별 행 수’ — 1월.xlsx 2행 · 2월.xlsx 3행 · 3월.csv 2행", "1월.xlsx 2행" in per and "2월.xlsx 3행" in per and "3월.csv 2행" in per, per)
    check("리포트 원본 7행 · 결과 6행 · 제거된 중복 1행 · 단계 로그에 중복 행 삭제", rp(rep, "원본 행 수") == 7 and rp(rep, "결과 행 수") == 6 and rp(rep, "제거된 중복 행 수") == 1 and any("중복 행 삭제" in str(r[1]) for r in rep), (rp(rep, "원본 행 수"), rp(rep, "결과 행 수"), rp(rep, "제거된 중복 행 수")))

    # ‘원본 파일’ 열 체크 끄고 다시 병합 → 열 없음
    reset_general(page)
    page.uncheck("#xlMergeOrigChk"); page.wait_for_timeout(80)
    page.set_input_files("#xlFileInput", [str(f_jan), str(f_feb), str(f_mar)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=10000)
    page.wait_for_timeout(200)
    heads_off = preview_headers(page)
    check("‘원본 파일’ 열 체크 끄면 — 합집합 머리글만 [주문번호, 고객명, 금액, 비고, 배송지] (5열) · 배지는 유지",
          heads_off == ["주문번호", "고객명", "금액", "비고", "배송지"] and "3개 파일 병합 완료" in page.inner_text("#xlMergeBadge"), heads_off)
    _, out_off = download(page, "#xlDlXlsxBtn", "merged_off")
    _, rep_off = report_rows(out_off)
    check("리포트에 ‘원본 파일’ 열 없음 반영 — ‘3개 파일 병합 · ‘원본 파일’ 열 없음’",
          "3개 파일 병합" in str(rp(rep_off, "원본 파일명")) and "열 없음" in str(rp(rep_off, "원본 파일명")), rp(rep_off, "원본 파일명"))

    # 드래그&드롭으로 여러 CSV 한꺼번에 (업로드 화면에서 체크 되돌리기)
    reset_general(page)
    page.check("#xlMergeOrigChk"); page.wait_for_timeout(80)
    dropped = page.evaluate("""() => {
      const dt = new DataTransfer();
      dt.items.add(new File(['주문번호,고객명\\nD-1,드롭가'], '드롭1.csv', { type: 'text/csv' }));
      dt.items.add(new File(['주문번호,고객명\\nD-2,드롭나'], '드롭2.csv', { type: 'text/csv' }));
      const ev = new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt });
      window.dispatchEvent(ev);
      return dt.files.length;
    }""")
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=10000)
    page.wait_for_timeout(220)
    drop = page.evaluate("() => ({ badge: document.getElementById('xlMergeBadge').textContent.trim(), heads: [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(t => t.textContent), rows: [...document.querySelectorAll('#xlPreviewTable tbody tr')].map(tr => [...tr.children].slice(1).map(td => td.textContent)), name: document.getElementById('xlFileName').textContent.trim() })")
    check("드래그&드롭 다중 CSV 2개 → 자동 병합(원본 파일 열 포함 · 2행)",
          dropped == 2 and "2개 파일 병합 완료 (총 2행)" in drop["badge"] and drop["heads"] == ["원본 파일", "주문번호", "고객명"] and [r[0] for r in drop["rows"]] == ["드롭1.csv", "드롭2.csv"], drop)

    # 1개 파일은 기존과 100% 동일
    reset_general(page)
    f_single = write_xlsx("single_v19.xlsx", SMALL_ROWS, sheet="Sheet1")
    page.set_input_files("#xlFileInput", str(f_single))
    wait_text_in(page, "#xlFileName", "single_v19.xlsx")
    page.wait_for_timeout(250)
    single = page.evaluate("() => ({ name: document.getElementById('xlFileName').textContent.trim(), sub: document.getElementById('xlFileSub').textContent.trim(), badgeHidden: document.getElementById('xlMergeBadge').hidden, heads: [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(t => t.textContent), toast: document.getElementById('toast').textContent.trim() })")
    check("1개 파일만 올리면 기존과 동일 — 원본 파일 열 없음 · 배지 숨김 · ‘시트 1개 · 2행 × 3열’ · 성공 토스트",
          single["badgeHidden"] and single["heads"] == ["이름", "전화번호", "금액"] and single["sub"] == "시트 1개 · 2행 × 3열" and "single_v19.xlsx’ 파일을 불러왔습니다" in single["toast"], single)


@scenario(5, "🔗 ?tab= 바로가기 — clean · seller · store · dup · text (+academy·general·잘못된 값) 즉시 진입", "?tab=5개")
def sc05(page):
    cases = [("clean", "general"), ("seller", "seller"), ("store", "store"), ("dup", "general"), ("text", "text"), ("academy", "academy"), ("general", "general")]
    for key, want in cases:
        page.goto(f"{URL}?tab={key}", wait_until="domcontentloaded")
        page.wait_for_function("window.__docHelperReady !== undefined")
        page.wait_for_timeout(180)
        got = page.evaluate("() => ({ tab: document.querySelector('.tab.active').getAttribute('data-tab'), sel: document.querySelector('.tab.active').getAttribute('aria-selected'), panel: document.querySelector('.tabpanel:not([hidden])').getAttribute('data-panel'), panels: [...document.querySelectorAll('.tabpanel:not([hidden])')].length })")
        check(f"?tab={key} → ‘{want}’ 탭·패널 즉시 열림(활성 탭 1개 · aria-selected true)",
              got["tab"] == want and got["panel"] == want and got["sel"] == "true" and got["panels"] == 1, got)
    # dup 별칭은 중복 찾기 카드로 스크롤 (파일을 불러오면 그때 카드로 이동)
    page.goto(f"{URL}?tab=dup", wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.wait_for_timeout(200)
    check("?tab=dup — 엑셀 정리 탭이 열리고(파일 불러오기 전) 업로드 화면 표시", page.is_visible("#uploadView") and not page.is_visible("#workView"), "")
    page.click("#xlSampleBtn"); page.wait_for_timeout(650)
    duppos = page.evaluate("""() => { const card = document.getElementById('dupFindBtn').closest('.card'); const r = card.getBoundingClientRect(); return { top: Math.round(r.top), scrollY: Math.round(window.scrollY), visible: r.top >= -10 && r.top < window.innerHeight }; }""")
    check("?tab=dup — 파일을 불러오면 ‘중복값 찾기 & 제거’ 카드가 화면에 보이게 스크롤", duppos["visible"] and duppos["scrollY"] > 100, duppos)
    # 잘못된 값 → 기본(엑셀 정리) + 오류 없음
    c0 = len(CONSOLE_ERRORS); p0 = len(PAGE_ERRORS)
    page.goto(f"{URL}?tab=없는탭xyz", wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.wait_for_timeout(150)
    bad = page.evaluate("() => ({ tab: document.querySelector('.tab.active').getAttribute('data-tab'), panel: document.querySelector('.tabpanel:not([hidden])').getAttribute('data-panel') })")
    check("알 수 없는 ?tab= 값 → 기본 ‘엑셀 정리’ 유지 · 오류 0", bad == {"tab": "general", "panel": "general"} and len(CONSOLE_ERRORS) - c0 == 0 and len(PAGE_ERRORS) - p0 == 0, (bad, CONSOLE_ERRORS[c0:][:2], PAGE_ERRORS[p0:][:2]))
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.wait_for_timeout(100)


@scenario(6, "📊 GA4 커스텀 이벤트 4개 — mock gtag·dataLayer 실측 · 파일명/내용 미전송 · gtag 없어도 안전", "GA4 4이벤트")
def sc06(page):
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.evaluate("localStorage.clear()")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    install_ga_mock(page)

    # 1) file_upload — single (파일명에 비밀 문자열 포함)
    reset_general(page)
    f_secret = write_xlsx("secret_customer_민수.xlsx", [["이름", "메모"], ["비밀고객", "내용"]], sheet="Sheet1")
    page.set_input_files("#xlFileInput", str(f_secret))
    wait_text_in(page, "#xlFileName", "secret_customer_민수.xlsx")
    page.wait_for_timeout(300)
    ev1 = ga_events(page)
    fu_single = [e for e in ev1 if len(e) > 1 and e[0] == "event" and e[1] == "file_upload"]
    check("file_upload(단일) — {upload_mode:'single', tab:'excel', file_count:1, row_bucket:'1-50'} (v25.7 행 수 구간·탭 이름 표준화)", len(fu_single) == 1 and fu_single[0][2] == {"upload_mode": "single", "tab": "excel", "file_count": 1, "row_bucket": "1-50"}, fu_single)

    # 2) sample_load general
    reset_general(page)
    page.evaluate("() => { window.__ga = []; }")
    page.click("#xlSampleBtn"); page.wait_for_timeout(400)
    sl = [e for e in ga_events(page) if len(e) > 1 and e[0] == "event" and e[1] == "sample_load"]
    check("sample_load — {tab:'excel'}", len(sl) == 1 and sl[0][2] == {"tab": "excel"}, sl)

    # 3) download xlsx + csv + tsv_copy (general)
    page.evaluate("() => { window.__ga = []; }")
    download_safe(page, "#xlDlXlsxBtn", "ga1")
    download_safe(page, "#xlDlCsvBtn", "ga2")
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(280)
    ev3 = [e for e in ga_events(page) if len(e) > 1 and e[0] == "event"]
    dl_x = [e for e in ev3 if e[1] == "download" and e[2].get("file_ext") == "xlsx"]
    dl_c = [e for e in ev3 if e[1] == "download" and e[2].get("file_ext") == "csv"]
    tc = [e for e in ev3 if e[1] == "tsv_copy"]
    check("download — xlsx/csv 각각 {file_ext, tab:'excel'}", len(dl_x) == 1 and dl_x[0][2] == {"file_ext": "xlsx", "tab": "excel"} and len(dl_c) == 1 and dl_c[0][2] == {"file_ext": "csv", "tab": "excel"}, ev3)
    check("tsv_copy — {tab:'excel'}", len(tc) == 1 and tc[0][2] == {"tab": "excel"}, tc)

    # 4) 다중 업로드 — multiple
    reset_general(page)
    page.evaluate("() => { window.__ga = []; }")
    fa = write_xlsx("a_비밀파일.xlsx", [["번호"], [1]])
    fb = write_xlsx("b_비밀파일.xlsx", [["번호"], [2]])
    page.set_input_files("#xlFileInput", [str(fa), str(fb)])
    page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=10000)
    page.wait_for_timeout(200)
    fu_multi = [e for e in ga_events(page) if len(e) > 1 and e[0] == "event" and e[1] == "file_upload"]
    check("file_upload(다중) — {upload_mode:'multiple', tab:'excel', file_count:2, row_bucket:'1-50'}", len(fu_multi) == 1 and fu_multi[0][2] == {"upload_mode": "multiple", "tab": "excel", "file_count": 2, "row_bucket": "1-50"}, fu_multi)

    # 5) 글 → 엑셀 탭 이벤트 — sample_load(text) · file_upload(text) · download(text) · tsv_copy(text)
    go_text_tab(page)
    page.evaluate("() => { window.__ga = []; }")
    page.click("#textSampleBtn"); page.wait_for_timeout(300)
    sl_t = [e for e in ga_events(page) if len(e) > 1 and e[0] == "event" and e[1] == "sample_load"]
    check("글→엑셀 sample_load — {tab:'text'}", len(sl_t) == 1 and sl_t[0][2] == {"tab": "text"}, sl_t)
    page.evaluate("() => { window.__ga = []; }")
    download_safe(page, "#textDlXlsx", "gatxt")
    page.click("#textCopyTsvBtn"); page.wait_for_timeout(280)
    ev_t = [e for e in ga_events(page) if len(e) > 1 and e[0] == "event"]
    check("글→엑셀 download — {file_ext:'xlsx', tab:'text'} · tsv_copy — {tab:'text'}",
          any(e[1] == "download" and e[2] == {"file_ext": "xlsx", "tab": "text"} for e in ev_t) and any(e[1] == "tsv_copy" and e[2] == {"tab": "text"} for e in ev_t), ev_t)

    # 6) 개인정보·파일명·내용 미전송 — 모든 캡처 이벤트 직렬화 검사
    everything = json.dumps(ga_events(page), ensure_ascii=False)
    bad_bits = ["secret_customer", "민수", "비밀", "a_비밀파일", "b_비밀파일", ".xlsx", ".csv", "비밀고객", "010-", "이서연"]
    check("GA4 이벤트 어떤 값에도 파일명·파일 내용·개인정보 없음", not any(b in everything for b in bad_bits), [b for b in bad_bits if b in everything])

    # 7) dataLayer (mock 없이 기본 gtag)에도 이벤트가 쌓임
    page.goto(URL, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    page.wait_for_timeout(200)
    page.evaluate("localStorage.clear()")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    go_general(page)
    page.click("#xlSampleBtn"); page.wait_for_timeout(420)
    download_safe(page, "#xlDlXlsxBtn", "ga_dl")
    dl_entries = page.evaluate("""() => (window.dataLayer || []).map(a => { try { return Array.from(a); } catch (e) { return null; } }).filter(Boolean)""")
    has_sample = any(len(e) > 1 and e[0] == "event" and e[1] == "sample_load" for e in dl_entries)
    has_dl = any(len(e) > 1 and e[0] == "event" and e[1] == "download" and e[2] and e[2].get("file_ext") == "xlsx" for e in dl_entries)
    check("기본 gtag → dataLayer에 event sample_load · download 기록(사용자 화면 GA4와 동일 경로)", has_sample and has_dl, dl_entries[-4:])

    # 8) gtag가 없거나 깨져도 앱 영향 0
    c0 = len(CONSOLE_ERRORS); p0 = len(PAGE_ERRORS)
    page.evaluate("() => { window.gtag = undefined; }")
    download_safe(page, "#xlDlCsvBtn", "ga_nogtag")
    page.click("#xlCopyTsvBtn"); page.wait_for_timeout(250)
    check("gtag가 없어도 다운로드·복사 정상 · 콘솔/pageerror 0", "복사됐어요" in toast_text(page) and len(CONSOLE_ERRORS) - c0 == 0 and len(PAGE_ERRORS) - p0 == 0, (toast_text(page), CONSOLE_ERRORS[c0:][:2], PAGE_ERRORS[p0:][:2]))
    page.evaluate("() => { window.gtag = function(){ (window.dataLayer = window.dataLayer || []).push(arguments); }; }")


SCENARIOS_EXTRA = {7: {"title": "📱 모바일 390px — 가로 스크롤 0 · 프리셋 4개 화면 안 · 탭으로 프리셋 실행 · 정리_리포트 체크 표시"}}


def run_mobile_checks(browser):
    mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
    mp = mctx.new_page()
    mp.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
    mp.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
    begin(7)
    try:
        mp.goto(URL, wait_until="domcontentloaded")
        mp.wait_for_function("window.__docHelperReady !== undefined")
        mp.wait_for_timeout(300)
        mp.click('.tab[data-tab="general"]')
        f = write_xlsx("mobile_v19.xlsx", MOBILE_ROWS, sheet="고객")
        mp.set_input_files("#xlFileInput", str(f))
        wait_text_in(mp, "#xlFileName", "mobile_v19.xlsx")
        mp.wait_for_timeout(320)
        m0 = mp.evaluate("""() => ({
          sw: [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth],
          bar: (() => { const r = document.getElementById('recipeBar').getBoundingClientRect(); return { w: Math.round(r.width), right: Math.round(r.right), visible: r.height > 0 }; })(),
          presets: [...document.querySelectorAll('#recipePresets [data-preset]')].map(b => { const r = b.getBoundingClientRect(); return { id: b.getAttribute('data-preset'), left: Math.round(r.left), right: Math.round(r.right), h: Math.round(r.height), visible: r.width > 0 && r.height > 0 }; }),
          report: (() => { const c = document.getElementById('xlReportSheetChk'); const r = document.getElementById('xlReportSheetWrap').getBoundingClientRect(); return { checked: c.checked, visible: r.width > 0 && r.height > 0, left: Math.round(r.left), right: Math.round(r.right) }; })(),
          coarse: matchMedia('(pointer: coarse)').matches,
        })""")
        check("모바일 390px 가로 스크롤 0 · 레시피 바가 화면 안 · 터치 기기(coarse)",
              m0["sw"][0] <= 390 and m0["sw"][1] <= 390 and m0["bar"]["visible"] and m0["bar"]["right"] <= 390 and m0["coarse"], m0["sw"])
        check("프리셋 4개 모두 화면 안(좌우 0~390 · 터치 높이 ≥ 40px)",
              len(m0["presets"]) == 4 and all(p["visible"] and p["left"] >= 0 and p["right"] <= 390 and p["h"] >= 40 for p in m0["presets"]), m0["presets"])
        check("‘정리_리포트 시트 포함’ 체크 — 기본 ON · 화면 안에 표시", m0["report"]["checked"] and m0["report"]["visible"] and m0["report"]["left"] >= 0 and m0["report"]["right"] <= 390, m0["report"])

        # 탭으로 프리셋 실행 (고객 명단 정리)
        mp.locator('#recipePresets [data-preset="customer"]').scroll_into_view_if_needed()
        mp.tap('#recipePresets [data-preset="customer"]')
        mp.wait_for_timeout(420)
        m1 = mp.evaluate("() => ({ rows: window.__docHelper.xl.data.length, steps: window.__docHelper.xl.steps.map(s => s.label), sw: [document.documentElement.scrollWidth, document.body.scrollWidth], toast: document.getElementById('toast').textContent.trim() })")
        check("모바일 탭으로 👥 고객 명단 프리셋 실행 — 4→3행 · 단계 기록 · 가로 스크롤 0",
              m1["rows"] == 3 and "중복 행 삭제" in m1["steps"] and "전화번호 통일" in m1["steps"] and m1["sw"][0] <= 390 and m1["sw"][1] <= 390, m1)
        mp.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); }")
        mp.evaluate("() => { document.documentElement.style.scrollBehavior='auto'; window.scrollTo(0, 0); }")
        mp.wait_for_timeout(220)
        mp.screenshot(path=str(BASE / "preview-v19-presets-mobile.png"), full_page=True)
        m2 = mp.evaluate("() => ({ sw: [document.documentElement.scrollWidth, document.body.scrollWidth] })")
        check("모바일 전체 페이지 캡처 후에도 가로 스크롤 0 · 콘솔/pageerror 0",
              m2["sw"][0] <= 390 and m2["sw"][1] <= 390 and len(CONSOLE_ERRORS) == 0 and len(PAGE_ERRORS) == 0, (m2, CONSOLE_ERRORS[:2], PAGE_ERRORS[:2]))
    except Exception as e:
        tb = traceback.format_exc().strip().splitlines()[-1]
        check("시나리오 실행 예외 없음", False, f"{type(e).__name__}: {e} | {tb}")
    finally:
        checks = CUR["checks"]
        ok = len(checks) > 0 and all(c["ok"] for c in checks)
        outcomes_out = {
            "no": 7, "trap": "모바일 390", "title": SCENARIOS_EXTRA[7]["title"], "ok": ok,
            "checks": [dict(c) for c in checks],
            "console_delta": len(CONSOLE_ERRORS) - CUR["c0"],
            "pageerror_delta": len(PAGE_ERRORS) - CUR["p0"],
            "dialog_delta": len(DIALOGS) - CUR["d0"],
        }
        print(f"--- #07: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")
        mctx.close()
    return outcomes_out


# ================================================================
# 리포트
# ================================================================
def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🧹 엑셀싹 v19 — 정리_리포트 시트 · 업종별 프리셋 4개 · 다중 파일 병합 · ?tab=·GA4 검증 결과 (QA-v19)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_v19_growth_pack.py` (Playwright + Chromium headless — 실제 클릭·탭·업로드·다운로드, openpyxl로 .xlsx 재검증)")
    L.append(f"- **결과: 시나리오 {passed}/{len(outcomes)} PASS · 세부 체크 {passed_checks}/{total_checks} · 전체 점검 {sum(1 for g in globals_ if g['ok'])}/{len(globals_)} 통과**")
    L.append("")
    L.append("## 📊 한눈에 보기")
    L.append("")
    L.append("| # | 구분 | 검증 내용 | 결과 | 체크 | 콘솔/pageerror/다이얼로그 |")
    L.append("|---|---|---|---|---|---|")
    for o in outcomes:
        ok = sum(1 for c in o["checks"] if c["ok"])
        err = f"콘솔 {o['console_delta']} · pageerror {o['pageerror_delta']} · dialog {o['dialog_delta']}"
        L.append(f"| #{o['no']:02d} | {o['trap']} | {o['title']} | {'✅ PASS' if o['ok'] else '❌ FAIL'} | {ok}/{len(o['checks'])} | {err} |")
    L.append("")
    L.append("## ❌ FAIL 상세 (숨기지 않음)")
    L.append("")
    any_fail = False
    for o in outcomes:
        bad = [c for c in o["checks"] if not c["ok"]]
        if bad:
            any_fail = True
            L.append(f"### ❌ #{o['no']:02d} {o['trap']} — {o['title']} (실패 {len(bad)}/{len(o['checks'])})")
            for c in bad:
                L.append(f"- **{c['name']}** — 실제: `{c['detail']}`")
            L.append("")
    if not any_fail:
        L.append("이번 실행에서는 모든 체크가 PASS — FAIL 0건.")
        L.append("")
    L.append("## ✅ 시나리오 상세")
    L.append("")
    for o in outcomes:
        L.append(f"### #{o['no']:02d} {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            L.append(f"- {'✅' if c['ok'] else '❌'} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
        L.append("")
    L.append("## 🔎 전체 점검")
    L.append("")
    for g in globals_:
        L.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — `{g['detail']}`" if g["detail"] else ""))
    L.append("")
    L.append("## 📸 스크린샷")
    L.append("- `work/doc-helper-web/preview-v19-merge-report.png` (데스크톱 1440px · 3개 파일 병합 배지 + ‘원본 파일’ 열 + 업종별 원클릭 레시피 + 정리_리포트 체크)")
    L.append("- `work/doc-helper-web/preview-v19-presets-mobile.png` (모바일 390px · 업종별 원클릭 레시피 4개 · 프리셋 실행 후)")
    L.append("")
    path.write_text("\n".join(L) + "\n", encoding="utf-8")


def main():
    wanted = [a for a in sys.argv[1:] if a.isdigit()]
    wanted = [int(a) for a in wanted]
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
            ctx.grant_permissions(["clipboard-read", "clipboard-write"], origin=f"http://127.0.0.1:{PORT}")
            page = ctx.new_page()
            page.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
            page.on("dialog", lambda d: (DIALOGS.append(d.message), d.dismiss()))

            page.goto(URL, wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            ready = page.evaluate("() => window.__docHelperReady")
            gcheck("SheetJS CDN 로드 성공 · 앱 초기화 완료", ready is True, ready)
            if ready is not True:
                raise RuntimeError("SheetJS 로드 실패")

            for no in nos:
                if no == 7:
                    continue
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
                    "no": no, "trap": sc["trap"], "title": sc["title"], "ok": ok,
                    "checks": [dict(c) for c in checks],
                    "console_delta": len(CONSOLE_ERRORS) - CUR["c0"],
                    "pageerror_delta": len(PAGE_ERRORS) - CUR["p0"],
                    "dialog_delta": len(DIALOGS) - CUR["d0"],
                })
                print(f"--- #{no:02d}: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")

            if run_all or 7 in wanted:
                outcomes.append(run_mobile_checks(browser))
                outcomes.sort(key=lambda o: o["no"])

            if run_all:
                # ---------------- 전체 점검 + 스크린샷 ----------------
                page.goto(URL, wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")
                page.evaluate("localStorage.clear()")
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")

                # 대표 화면 1: 3개 파일 병합 + 원본 파일 열 + 프리셋 + 정리_리포트 체크
                go_general(page)
                fj = write_xlsx("1월.xlsx", JAN_ROWS, sheet="1월")
                ff = write_xlsx("2월.xlsx", FEB_ROWS, sheet="2월")
                fm = write_csv("3월.csv", MAR_ROWS)
                page.set_input_files("#xlFileInput", [str(fj), str(ff), str(fm)])
                page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=10000)
                page.wait_for_timeout(280)
                page.click('#recipePresets [data-preset="shop"]'); page.wait_for_timeout(420)
                hide_toast(page)
                page.evaluate("() => { document.documentElement.style.scrollBehavior='auto'; window.scrollTo(0, 0); }")
                page.wait_for_timeout(220)
                page.screenshot(path=str(BASE / "preview-v19-merge-report.png"), full_page=True)

                gcheck("스크린샷 preview-v19-merge-report.png 저장", (BASE / "preview-v19-merge-report.png").stat().st_size > 10000, (BASE / "preview-v19-merge-report.png").stat().st_size)
                gcheck("스크린샷 preview-v19-presets-mobile.png 저장", (BASE / "preview-v19-presets-mobile.png").stat().st_size > 10000, (BASE / "preview-v19-presets-mobile.png").stat().st_size)

                # 문서·라이선스·워크플로
                readme = (BASE / "README.md").read_text(encoding="utf-8")
                gcheck("README: 배지(QA·QA suites·version·License·Live Demo) 갱신(v20 이후 버전 배지도 허용)",
                       all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo"])
                       and ("QA-9%20suites" in readme or "QA-11%20suites" in readme or "QA-12%20suites" in readme or "QA-13%20suites" in readme or "QA-14%20suites" in readme or "QA-15%20suites" in readme or "QA-16%20suites" in readme)
                       and any(v in readme for v in ["version-v19", "version-v20", "version-v21", "version-v22", "version-v23", "version-v24", "version-v25"]), "")
                gcheck("README v19 기능 — 정리_리포트 시트 · 업종별 원클릭 레시피 4개 · 다중 파일 병합 · ?tab= 공유 링크표",
                       all(t in readme for t in ["정리_리포트", "스마트스토어·주문 중복 정리", "송장번호 앞자리 0 복구", "고객 명단 깔끔 정리", "월별 표 가로 합계·평균", "원본 파일", "?tab=clean", "?tab=seller", "?tab=store", "?tab=dup", "?tab=text", "?tab=academy"]), "")
                gcheck("README 라이선스 섹션: All Rights Reserved · 무단 복제·재배포·상업적 이용 금지 · 향후 유료 기능 확장 권리 보호 문구",
                       "## 📄 라이선스 (License)" in readme and "All Rights Reserved" in readme and "무단 복제·재배포·상업적 이용은 금지" in readme and "향후 유료 기능 확장 시에도 권리를 보호합니다" in readme, "")
                changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8") if (BASE / "CHANGELOG.md").exists() else ""
                gcheck("CHANGELOG.md — 최신 v19 항목(정리_리포트·프리셋 4개·다중 병합·?tab=·GA4·9개 스위트) + v1~v18 이력 유지",
                       bool(changelog) and "## v19" in changelog and changelog.index("## v19") < changelog.index("## v18") and all(t in changelog for t in ["정리_리포트", "원클릭 레시피", "다중 파일 병합", "?tab=", "file_upload", "9개", "All Rights Reserved"]), len(changelog))
                lic = (BASE / "LICENSE").read_text(encoding="utf-8")
                gcheck("LICENSE 그대로 — All Rights Reserved · 무단 복제·수정·재배포·상업적 이용 금지 · MIT 문구 없음",
                       "all rights reserved" in lic.lower() and "무단 복제" in lic and "재배포" in lic and "상업적 이용" in lic and "MIT" not in lic and "Permission is hereby granted" not in lic, len(lic))

                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                suites = ["test_qa_40.py", "test_ultra_15.py", "test_text2excel_20.py", "test_text2excel_v14.py", "test_text2excel_extreme.py", "test_v16_user_bugs.py", "test_v17_4060_ux.py", "test_v18_killer_features.py", "test_v19_growth_pack.py"]
                gcheck("qa.yml — v19 스텝 포함 · v19~v20 9개 이상 테스트 스위트 모두 실행",
                       "python test_v19_growth_pack.py" in yml and all(("python " + t) in yml for t in suites) and len(suites) == 9
                       and "python test_v20_ceo_pack.py" in yml and "python test_v19_evil_10.py" in yml, "")

                html = (BASE / "index.html").read_text(encoding="utf-8")
                gcheck("정적: v19 요소 — 정리_리포트 체크(checked) · multiple · 프리셋 4개 · TAB_ALIASES · trackEvent 4이벤트 · 정리_리포트 시트",
                       all(t in html for t in ['id="xlReportSheetChk" checked', 'id="xlFileInput"', 'multiple', 'data-preset="shop"', 'data-preset="invoice"', 'data-preset="customer"', 'data-preset="monthly"', 'TAB_ALIASES', "trackEvent('file_upload'", "trackEvent('sample_load'", "trackEvent('download'", "trackEvent('tsv_copy'", "'정리_리포트'"]), "")
                gcheck("SEO/GA4 보존: G-91T2HVEFFX · canonical · robots/sitemap/구글 인증 파일 · 푸터 mydb75@gmail.com",
                       "G-91T2HVEFFX" in html and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in html
                       and "mailto:mydb75@gmail.com" in html and (BASE / "robots.txt").exists() and (BASE / "sitemap.xml").exists() and (BASE / "google8d2df456c59f2125.html").exists(), "")

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 네이티브 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])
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
    print(f"\n===== v19 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-v19-growth-pack-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "v19_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-v19-growth-pack-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
