#!/usr/bin/env python3
"""엑셀싹 v18 — 킬러 기능 4종 + 중복 안내 수정 + GitHub 상위권 패키지 검증 (test_v18_killer_features)

Playwright + Chromium headless 로 실제 화면을 조작하며 검증한다.
1) 중복 안내 1줄 통합 — #rowCalcNote 한 줄(‘빈칸은 빼고’ 1번) · #rowCalcEasyNote 제거 · 13.5px/#374151
2) .stat-sub 가독성 — 12px → 13px · 라이트/다크 대비 ≥ 7:1
3) ⭐ 내 작업 레시피 — 실제 적용 단계 기록(최대 5단계) · 이름 저장 · localStorage(이 기기 안에만)
4) 레시피 — 새로고침 후 유지 · 새 파일 원클릭 실행(5단계 연속) · 결과 일치 · 실행 취소 1번 · 삭제
5) ✏️ 인라인 수정 — 더블클릭 → Enter 저장 · blur 저장 · Esc 취소 · 노란 하이라이트(.cell-edited) · 숫자 저장 · 다운로드/TSV 반영
6) 인라인 수정 실행 취소 — Ctrl+Z · 상단 실행 취소 · 가로 계산으로 채운 칸 노란 표시 연동
7) 📋 TSV 복사 — 엑셀 정리 + 글 → 엑셀 · 헤더+데이터 탭 구분 · 수식 인젝션 방어 · 성공 토스트 정확
8) 🔍 오류·누락만 보기 필터 — 건수 배지 · 필터 표시(확인 필요 사유) · 전체 보기 복귀 · 0건 “빠진 정보 없이 깔끔해요!” · 다운로드는 전체
9) 모바일 390px — 가로 스크롤 0 · 탭 한 번으로 인라인 수정 · 필터 · .stat-sub 12px
전체 점검 — 스크린샷 2장 · 콘솔/pageerror/dialog 0 · qa.yml v18 스텝 · 데모 GIF/문서/라이선스(All Rights Reserved)/SEO 보존
결과: work/doc-helper-web/qa-v18-killer-features-report.md · 스크린샷 preview-v18-recipe-inline.png / preview-v18-missing-filter.png
실행: python3 test_v18_killer_features.py            (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_v18_killer_features.py 1 3 5      (지정 시나리오만)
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
PORT = 8805
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_v18_"))

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []

PHOTO_SHEET = [
    ["A열", "어제 입장", "오늘 입장객", "D열", "평균"],
    ["기린", 32, 50, 0, ""],
    ["가", 22, 43, 0, ""],
    ["나", 11, 32, 0, ""],
]
RECIPE_SHEET = [
    ["주문번호", "주문일", "고객명", "연락처", "주소", "수량", "금액"],
    ["A-1", "2026.12.01", " 김민수 ", "01011112222", "서울 강남구 A로 1", 2, 10000],
    ["A-2", "2026/12/02", "이서연", "01022223333", "경기 시흥시 B로 2", 1, 20000],
    ["A-2", "2026/12/02", "이서연", "01022223333", "경기 시흥시 B로 2", 1, 20000],
    ["", "", "", "", "", "", ""],
    ["A-3", "2026-12-03", "박지훈 ", "010.3333.4444", "부산 해운대구 C로 3", 3, 30000],
]
INLINE_SHEET = [
    ["이름", "전화번호", "금액"],
    ["김철수", "010-1111-1111", 30000],
    ["이영희", "010-2222-2222", 40000],
]
TSV_SHEET = [
    ["이름", "메모", "전화"],
    ["홍길동", "선물 포장", "+82 10-1234-5678"],
    ["김철수", "-3", "010-1111-2222"],
    ["이영희", "@SUM(A1)", "010-2222-3333"],
]
RECIPE_NAME = "월간 주문 정리"
COPY_TOAST = "복사됐어요! 엑셀에서 Ctrl+V를 누르세요."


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
    print(f"\n=== #{no:02d} {SCENARIOS[no]['title']} ===")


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


# ---------------- 대비 계산 (WCAG 2.x) ----------------
def _lum_rgb(c):
    v = [float(x) for x in re.findall(r"[\d.]+", c)[:3]]
    def f(x):
        x = x / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * f(v[0]) + 0.7152 * f(v[1]) + 0.0722 * f(v[2])


def contrast_ratio(a, b):
    la, lb = _lum_rgb(a), _lum_rgb(b)
    hi, lo = max(la, lb), min(la, lb)
    return round((hi + 0.05) / (lo + 0.05), 2)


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


def xlsx_rows(path):
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    return ws, [[c.value for c in r] for r in ws.iter_rows()]


def csv_rows(path):
    txt = Path(path).read_bytes().decode("utf-8-sig")
    return list(csv.reader(io.StringIO(txt)))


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
    page.wait_for_timeout(80)


def reset_general(page):
    go_general(page)
    if page.is_visible("#workView"):
        accept_reset(page)
    page.wait_for_timeout(40)


def upload_xlsx(page, rows, name):
    reset_general(page)
    f = write_xlsx(name, rows)
    page.set_input_files("#xlFileInput", str(f))
    wait_text_in(page, "#xlFileName", name)
    page.wait_for_timeout(280)
    return f


def preview_rows(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable tbody tr')].map(tr => [...tr.children].slice(1).map(td => td.textContent))"
    )


def preview_headers(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(th => th.textContent)"
    )


def stat(page, sel):
    return page.inner_text(sel).strip()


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


def go_text_tab(page):
    page.click('.tab[data-tab="text"]')
    page.wait_for_timeout(60)


def set_text(page, text, wait_ms=340):
    go_text_tab(page)
    page.evaluate("() => { const ta = document.getElementById('textInput'); ta.value = ''; ta.dispatchEvent(new Event('input', {bubbles:true})); }")
    page.wait_for_timeout(200)
    ta = page.query_selector("#textInput")
    ta.fill(text)
    ta.dispatch_event("input")
    page.wait_for_timeout(wait_ms)


def text_table_rows(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#textTable tbody tr')].map(tr => [...tr.children].map(td => td.textContent))"
    )


def text_headers(page):
    return page.evaluate("() => [...document.querySelectorAll('#textTable thead th')].map(th => th.textContent.trim())")


def clipboard(page):
    return page.evaluate("() => navigator.clipboard.readText()")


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
    page.wait_for_timeout(200)


def cell_class(page, r, c):
    return page.evaluate(
        "(rc) => { const td = document.querySelector('#xlPreviewTable td[data-r=\"' + rc[0] + '\"][data-c=\"' + rc[1] + '\"]'); return td ? td.className : ''; }",
        [r, c],
    )


# ================================================================
# v18 시나리오
# ================================================================
@scenario(1, "중복 안내 1줄 통합 — #rowCalcNote 한 줄 · ‘빈칸은 빼고’ 1번 · #rowCalcEasyNote 제거 · 13.5px/#374151", "중복 안내 1줄")
def sc01(page):
    upload_xlsx(page, PHOTO_SHEET, "v18_note.xlsx")
    info = page.evaluate("""() => {
      const sec = document.getElementById('rowCalcSection');
      const note = document.getElementById('rowCalcNote');
      const cs = getComputedStyle(note);
      const bg = getComputedStyle(note.closest('.card')).backgroundColor;
      const directPs = [...sec.querySelectorAll(':scope > p.hint')].filter(p => !p.hidden && p.getClientRects().length > 0).map(p => p.id);
      return {
        text: note.textContent.trim(), fs: parseFloat(cs.fontSize), color: cs.color, bg,
        dup: (sec.innerText.match(/빈칸은 빼고/g) || []).length,
        oldPhrase: (sec.innerText.match(/0은 숫자 0|0도 숫자로 셉니다|0도 숫자로 셉니다/g) || []).length,
        easyGone: document.getElementById('rowCalcEasyNote') === null,
        directPs, secText: sec.innerText.replace(/\\s+/g, ' ').trim()
      };
    }""")
    check("#rowCalcEasyNote 제거 · #rowCalcNote 하나만 남음", info["easyGone"] and info["directPs"] == ["rowCalcNote"], info["directPs"])
    check("‘빈칸은 빼고’ 문구가 카드 안에 딱 1번", info["dup"] == 1, info["secText"][-160:])
    check("문구가 ‘…빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.’로 끝남", info["text"].endswith("빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.") and "0은 숫자 0" not in info["text"], info["text"])
    check("계획 안내 유지(‘평균’ → 비어 있는 ‘평균’ 열(E열)에 바로 채웁니다)", "평균" in info["text"] and "E열" in info["text"] and "바로 채웁니다" in info["text"], info["text"])
    check("글씨 13.5px · 라이트 #374151 (rgb(55, 65, 81))", info["fs"] == 13.5 and info["color"] == "rgb(55, 65, 81)", (info["fs"], info["color"]))
    cr = contrast_ratio(info["color"], info["bg"])
    check("라이트 대비 ≥ 7:1", cr >= 7, cr)

    # 0 제외 옵션을 끄면 문구가 바뀌고 여전히 한 줄
    page.click("#rowCalcMore > summary")
    page.wait_for_timeout(140)
    page.uncheck("#rowCalcZeroChk")
    page.wait_for_timeout(100)
    note2 = page.inner_text("#rowCalcNote").strip()
    check("0 제외를 끄면 ‘빈칸은 빼고 계산합니다. 0은 빼고 셉니다.’로 바뀜", note2.endswith("빈칸은 빼고 계산합니다. 0은 빼고 셉니다."), note2)
    check("바뀐 뒤에도 ‘빈칸은 빼고’는 1번", page.evaluate("() => (document.getElementById('rowCalcSection').innerText.match(/빈칸은 빼고/g) || []).length") == 1, "")
    page.check("#rowCalcZeroChk")
    page.wait_for_timeout(80)
    page.click("#rowCalcMore > summary")
    page.wait_for_timeout(120)


@scenario(2, ".stat-sub 가독성 — 12px → 13px · 라이트/다크 대비 ≥ 7:1", ".stat-sub 13px")
def sc02(page):
    upload_xlsx(page, PHOTO_SHEET, "v18_statsub.xlsx")
    light = page.evaluate("""() => {
      const e = document.querySelector('.stat-sub');
      const cs = getComputedStyle(e);
      const bg = getComputedStyle(e.closest('.stat')).backgroundColor;
      return { fs: parseFloat(cs.fontSize), color: cs.color, bg, n: [...document.querySelectorAll('.stat-sub')].filter(x => parseFloat(getComputedStyle(x).fontSize) !== 13).length };
    }""")
    check("데스크톱 .stat-sub 글씨 13px (모든 타일)", light["fs"] == 13 and light["n"] == 0, light)
    cr = contrast_ratio(light["color"], light["bg"])
    check("라이트 대비 ≥ 7:1", cr >= 7, cr)

    page.click("#themeToggle")
    page.wait_for_timeout(180)
    dark = page.evaluate("""() => {
      const e = document.querySelector('.stat-sub');
      const cs = getComputedStyle(e);
      const bg = getComputedStyle(e.closest('.stat')).backgroundColor;
      return { theme: document.documentElement.getAttribute('data-theme'), fs: parseFloat(cs.fontSize), color: cs.color, bg };
    }""")
    crd = contrast_ratio(dark["color"], dark["bg"])
    check("다크 모드 .stat-sub 13px · 대비 ≥ 7:1", dark["theme"] == "dark" and dark["fs"] == 13 and crd >= 7, (dark, crd))
    page.click("#themeToggle")
    page.wait_for_timeout(100)

    # CSS 원문(정적) 확인
    html = (BASE / "index.html").read_text(encoding="utf-8")
    check("정적: .stat-sub{font-size:13px} · 모바일 12px (11px 제거)", ".stat-sub{font-size:13px;" in html and ".stat-sub{font-size:12px}" in html and ".stat-sub{font-size:11px}" not in html, "")


@scenario(3, "⭐ 내 작업 레시피 — 실제 적용 단계 기록(최대 5단계) · 이름 저장 · localStorage", "레시피 기록·저장")
def sc03(page):
    page.evaluate("() => localStorage.removeItem('doc-helper-recipes-v1')")
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    go_general(page)
    page.click("#xlSampleBtn")
    page.wait_for_timeout(420)

    bar = page.evaluate("""() => {
      const bar = document.getElementById('recipeBar');
      const r = bar.getBoundingClientRect();
      return { visible: r.width > 0 && r.height > 0, title: bar.querySelector('.recipe-title').textContent.trim(),
               privacy: document.getElementById('recipePrivacyNote').textContent.trim(),
               runDisabled: document.getElementById('recipeRunBtn').disabled, delDisabled: document.getElementById('recipeDelBtn').disabled,
               sel: document.getElementById('recipeSelect').innerText.trim(), note: document.getElementById('recipeStepsNote').textContent.trim() };
    }""")
    check("⚡ 내 작업 레시피 바 표시 · 제목·이 기기 안에만 저장 안내", bar["visible"] and "내 작업 레시피" in bar["title"] and "이 기기 안에만 저장" in bar["privacy"], bar)
    check("처음엔 저장한 레시피 없음 — 실행·삭제 비활성 · 안내 문구", bar["runDisabled"] and bar["delDisabled"] and "저장한 레시피 없음" in bar["sel"] and "아직 저장한 레시피가 없습니다" in bar["note"], bar)

    # 이름 없이 저장 시도 → 오류 토스트 + 저장 안 됨
    page.click("#recipeSaveBtn")
    page.wait_for_timeout(120)
    check("이름 없이 저장 → ‘레시피 이름을 입력해 주세요.’ 오류 · 저장 안 됨",
          "레시피 이름을 입력해 주세요" in toast_text(page) and page.evaluate("() => window.__docHelper.recipeState.list.length") == 0, toast_text(page))

    # 5단계 기록: 앞뒤 공백 제거 → 빈 행 삭제 → 중복 행 삭제 → 전화번호 통일 → 가로 평균·합계
    page.click("#xlTrimBtn")
    page.wait_for_timeout(140)
    page.click("#xlBlankRowsBtn")
    page.wait_for_timeout(140)
    page.click("#dupFindBtn")
    page.wait_for_timeout(140)
    page.click("#dupDelBtn")
    page.wait_for_timeout(140)
    page.select_option("#formatColSel", "3")
    page.click("#fmtPhoneBtn")
    page.wait_for_timeout(140)
    page.check("#rowCalcSumChk")
    page.wait_for_timeout(60)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(280)

    steps = page.evaluate("() => window.__docHelper.recipeState.current")
    types = [s["type"] for s in steps]
    check("적용한 5단계가 순서대로 기록됨(trim → blankRows → dup → phone → rowCalc)", types == ["trim", "blankRows", "dup", "phone", "rowCalc"], types)
    check("전화번호 단계는 열 이름(연락처)을 기억", steps[3].get("colHeader") == "연락처" and steps[3].get("colIndex") == 3, steps[3])
    check("가로 계산 옵션(평균·합계) 기억", steps[4].get("opts", {}).get("avg") is True and steps[4].get("opts", {}).get("sum") is True, steps[4])
    note5 = page.inner_text("#recipeStepsNote")
    check("안내줄에 ‘이번 작업에서 기억한 단계(5/5)’ 표시", "(5/5)" in note5 and "앞뒤 공백 제거" in note5 and "가로 평균·합계 열 추가" in note5, note5)

    # 6번째 단계를 해도 최대 5단계 유지(가장 오래된 단계부터 밀려남)
    page.select_option("#formatColSel", "1")
    page.click("#fmtDateBtn")
    page.wait_for_timeout(200)
    steps6 = page.evaluate("() => window.__docHelper.recipeState.current")
    types6 = [s["type"] for s in steps6]
    check("최대 5단계 유지 — 6번째(날짜 통일)를 하면 가장 오래된 단계가 빠짐", len(steps6) == 5 and types6 == ["blankRows", "dup", "phone", "rowCalc", "date"], types6)
    check("여전히 (5/5) 표시", "(5/5)" in page.inner_text("#recipeStepsNote"), page.inner_text("#recipeStepsNote")[-120:])

    # 실행 취소 → 날짜 단계와 함께 레시피 기록도 직전 5단계로 복원
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(240)
    back = [s["type"] for s in page.evaluate("() => window.__docHelper.recipeState.current")]
    check("실행 취소 → 레시피 기록도 직전 5단계(trim 포함)로 복원", back == ["trim", "blankRows", "dup", "phone", "rowCalc"], back)

    # 이름 붙여 저장
    page.fill("#recipeNameInput", RECIPE_NAME)
    page.click("#recipeSaveBtn")
    page.wait_for_timeout(220)
    saved_toast = toast_text(page)
    store = page.evaluate("() => localStorage.getItem('doc-helper-recipes-v1')")
    parsed = json.loads(store) if store else []
    check("저장 토스트 — 이름·단계 수·이 기기 안에만 저장", RECIPE_NAME in saved_toast and "5단계" in saved_toast and "이 기기 안에만 저장" in saved_toast, saved_toast)
    check("localStorage(doc-helper-recipes-v1)에 이름·5단계 저장", len(parsed) == 1 and parsed[0]["name"] == RECIPE_NAME and len(parsed[0]["steps"]) == 5, store[:220] if store else store)
    after = page.evaluate("""() => ({ run: document.getElementById('recipeRunBtn').disabled, del: document.getElementById('recipeDelBtn').disabled,
      sel: document.getElementById('recipeSelect').value, note: document.getElementById('recipeStepsNote').textContent.trim(),
      input: document.getElementById('recipeNameInput').value })""")
    check("저장 후 — 실행·삭제 활성 · 선택값 · 이름칸 비움 · 안내줄에 저장된 단계", (not after["run"]) and (not after["del"]) and after["sel"] == RECIPE_NAME and after["input"] == "" and "저장된 ‘월간 주문 정리’ (5단계)" in after["note"], after)


@scenario(4, "레시피 — 새로고침 후 유지 · 새 파일 원클릭 실행(5단계) · 실행 취소 1번 · 삭제", "레시피 원클릭 실행")
def sc04(page):
    # 새로고침 후에도 저장된 레시피가 남아 있어야 한다
    page.reload(wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined")
    lst = page.evaluate("() => window.__docHelper.recipeState.list.map(r => r.name)")
    check("새로고침 후에도 저장된 레시피 유지(localStorage)", lst == [RECIPE_NAME], lst)

    # 새 파일(샘플, 아직 정리 전) → 원클릭 실행
    go_general(page)
    page.click("#xlSampleBtn")
    page.wait_for_timeout(420)
    before = {"rows": len(preview_rows(page)), "cols": len(preview_headers(page))}
    check("새 파일은 아직 정리 전(샘플 14행 · 10열 · 빈 행 2개 포함)", before["rows"] == 14 and before["cols"] == 10, before)
    page.click("#recipeRunBtn")
    page.wait_for_timeout(800)
    run_toast = toast_text(page)
    check("▶ 한 번에 실행 토스트 — ‘레시피 5단계를 실행했습니다’ · 실행 취소 안내", "레시피 5단계를 실행했습니다" in run_toast and "실행 취소" in run_toast, run_toast)

    hdr = preview_headers(page)
    rows = preview_rows(page)
    check("결과: 8행 · 12열(평균·합계 열 추가)", len(rows) == 8 and hdr == ["주문번호", "주문일", "고객명", "연락처", "주소", "지역", "상품", "수량", "금액", "비고", "평균", "합계"], (len(rows), hdr))
    check("앞뒤 공백 제거(박지훈·무선마우스·윤서아 …)", [r[2] for r in rows] == ["김민수", "이서연", "박지훈", "최유진", "김민수", "정하윤", "강도윤", "윤서아"] and rows[0][6] == "무선마우스", ([r[2] for r in rows], rows[0][6]))
    check("빈 행 2개·중복 행 4개 삭제 → A-1001…A-1008 8행", [r[0] for r in rows] == ["A-1001", "A-1002", "A-1003", "A-1004", "A-1005", "A-1006", "A-1007", "A-1008"], [r[0] for r in rows])
    check("전화번호 전부 010-XXXX-XXXX로 통일", all(re.match(r"^0\d{2}-\d{3,4}-\d{4}$", r[3]) for r in rows) and rows[1][3] == "010-2345-6789" and rows[2][3] == "010-3456-7890" and rows[4][3] == "010-1234-5678", [r[3] for r in rows])
    check("가로 평균·합계 채움(v20 블랙리스트로 ‘수량’ 제외, ‘금액’만 계산) — 1행 38000 / 38000 · 금액 빈칸 행 빈칸", rows[0][10] == "38000" and rows[0][11] == "38000" and rows[4][10] == "" and rows[4][11] == "", (rows[0][10:], rows[4][10:]))
    ed = page.evaluate("""() => { const avg = [...document.querySelectorAll('#xlPreviewTable td.cell-edited[data-c="10"]')].length; const sum = [...document.querySelectorAll('#xlPreviewTable td.cell-edited[data-c="11"]')].length; return { avg, sum, all: document.querySelectorAll('#xlPreviewTable td.cell-edited').length, n: window.__docHelper.xl.edited.size }; }""")
    check("가로 계산으로 채운 평균·합계 12칸(금액 있는 6행×2) 모두 노란 표시 · 기록과 화면 일치", ed["avg"] == 6 and ed["sum"] == 6 and ed["all"] == ed["n"] and ed["all"] > 12, ed)

    # 실행 취소 1번으로 전체 원복
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(280)
    undo_rows = preview_rows(page)
    undo_hdr = preview_headers(page)
    undo = page.evaluate("() => ({ h: window.__docHelper.xl.history.length, e: window.__docHelper.xl.edited.size, c: window.__docHelper.recipeState.current.length, btn: document.getElementById('xlUndoTopBtn').disabled })")
    check("실행 취소 1번 → 원래 14행 · 10열 · 노란 표시 0 · 기록 0 (전체 되돌리기)", len(undo_rows) == 14 and undo_hdr == ["주문번호", "주문일", "고객명", "연락처", "주소", "지역", "상품", "수량", "금액", "비고"] and undo["e"] == 0 and undo["h"] == 0 and undo["btn"] is True, (len(undo_rows), undo_hdr, undo))
    check("실행 취소 토스트에 레시피 이름(‘레시피: 월간 주문 정리’) · 기억한 단계 초기화", "레시피: 월간 주문 정리" in toast_text(page) and undo["c"] == 0, (toast_text(page), undo["c"]))

    # 다시 실행 → 삭제
    page.click("#recipeRunBtn")
    page.wait_for_timeout(750)
    check("다시 실행도 동일하게 8행", len(preview_rows(page)) == 8, len(preview_rows(page)))
    page.click("#recipeDelBtn")
    page.wait_for_timeout(220)
    del_state = page.evaluate("""() => ({ n: window.__docHelper.recipeState.list.length, ls: localStorage.getItem('doc-helper-recipes-v1'),
      run: document.getElementById('recipeRunBtn').disabled, del: document.getElementById('recipeDelBtn').disabled,
      sel: document.getElementById('recipeSelect').innerText.trim(), note: document.getElementById('recipeStepsNote').textContent.trim() })""")
    check("삭제 → 목록 0 · localStorage [] · 실행/삭제 비활성 · ‘저장한 레시피 없음’", del_state["n"] == 0 and del_state["ls"] == "[]" and del_state["run"] and del_state["del"] and "저장한 레시피 없음" in del_state["sel"], del_state)
    check("삭제 토스트", "삭제했습니다" in toast_text(page), toast_text(page))


@scenario(5, "✏️ 인라인 수정 — 더블클릭 → Enter 저장 · blur 저장 · Esc 취소 · 노란 표시 · 다운로드/TSV 반영", "표에서 바로 고치기")
def sc05(page):
    upload_xlsx(page, INLINE_SHEET, "v18_inline.xlsx")
    hint = page.evaluate("""() => { const h = document.getElementById('xlEditHint'); const r = h.getBoundingClientRect(); return { hidden: h.hidden, shown: r.width > 0 && r.height > 0, text: h.textContent.replace(/\\s+/g, ' ').trim() }; }""")
    check("미리보기 위 편집 안내 표시(두 번 누르면 · Enter 저장 · Esc 취소 · 노란색)", hint["shown"] and "두 번 누르면" in hint["text"] and "Enter" in hint["text"] and "Esc" in hint["text"], hint["text"])
    cell = page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); return { cls: td.className, r: td.getAttribute('data-r'), c: td.getAttribute('data-c'), text: td.textContent }; }""")
    check("데이터 칸에 data-r/data-c · cell-editable · 처음엔 노란 표시 없음", cell["cls"] == "cell-editable" and cell["r"] == "0" and cell["c"] == "0" and cell["text"] == "김철수", cell)

    # 더블클릭 → 편집 상태
    td = page.locator("#xlPreviewTable td[data-r='0'][data-c='0']")
    td.dblclick()
    page.wait_for_timeout(100)
    editing = page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); return { ce: td.getAttribute('contenteditable'), cls: td.className, focused: document.activeElement === td }; }""")
    check("더블클릭 → contenteditable=true · cell-editing · 포커스", editing["ce"] == "true" and "cell-editing" in editing["cls"] and editing["focused"], editing)

    page.keyboard.type("김철수님")
    page.keyboard.press("Enter")
    page.wait_for_timeout(240)
    after = page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); const cs = getComputedStyle(td); return { v: window.__docHelper.xl.data[0][0], text: td.textContent, cls: td.className, ce: td.getAttribute('contenteditable'), bg: cs.backgroundColor, hist: window.__docHelper.xl.history.length, last: window.__docHelper.xl.history.slice(-1)[0].label, legend: document.getElementById('xlLegend').hidden, legendText: document.getElementById('xlLegend').textContent.replace(/\\s+/g, ' ').trim() }; }""")
    check("Enter → 값 저장(김철수님) · 편집 종료 · 셀 textContent 반영", after["v"] == "김철수님" and after["text"] == "김철수님" and after["ce"] is None and after["hist"] == 1 and after["last"] == "셀 직접 수정", after)
    check("고친 칸에 노란 하이라이트(.cell-edited) · 배경 #FFE99A (rgb(255, 233, 154))", "cell-edited" in after["cls"] and after["bg"] == "rgb(255, 233, 154)", (after["cls"], after["bg"]))
    check("범례 표시 · ‘진한 노란색 = 직접 고치거나 가로 계산으로 채운 칸’", after["legend"] is False and "진한 노란색" in after["legendText"], after["legendText"])
    check("수정 토스트 — 고쳤습니다 · 노란색 표시 · 실행 취소 가능", "고쳤습니다" in toast_text(page) and "실행 취소" in toast_text(page), toast_text(page))

    # blur 저장 — 다른 곳 클릭
    td2 = page.locator("#xlPreviewTable td[data-r='1'][data-c='1']")
    td2.dblclick()
    page.wait_for_timeout(90)
    page.keyboard.press("Control+a")
    page.keyboard.type("010-9999-8888")
    page.click("#xlPreviewNote")
    page.wait_for_timeout(220)
    blur_v = page.evaluate("() => window.__docHelper.xl.data[1][1]")
    check("포커스 이동(blur) → 자동 저장", blur_v == "010-9999-8888", blur_v)
    check("blur로 저장한 칸도 노란 표시", "cell-edited" in cell_class(page, 1, 1), cell_class(page, 1, 1))

    # Esc 취소
    hist_before = page.evaluate("() => window.__docHelper.xl.history.length")
    td3 = page.locator("#xlPreviewTable td[data-r='1'][data-c='0']")
    td3.dblclick()
    page.wait_for_timeout(90)
    page.keyboard.press("Control+a")
    page.keyboard.type("취소될이름")
    page.keyboard.press("Escape")
    page.wait_for_timeout(200)
    esc = page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="1"][data-c="0"]'); return { v: window.__docHelper.xl.data[1][0], text: td.textContent, hist: window.__docHelper.xl.history.length, edited: td.classList.contains('cell-edited'), ce: td.getAttribute('contenteditable') }; }""")
    check("Esc → 값 그대로(이영희) · 기록 증가 없음 · 노란 표시 없음 · 편집 종료", esc["v"] == "이영희" and esc["text"] == "이영희" and esc["hist"] == hist_before and esc["edited"] is False and esc["ce"] is None, esc)

    # 숫자로 저장(‘35000’ → 숫자 35000, 앞자리 0 문자열은 유지)
    edit_cell(page, 0, 2, "35000", "Enter")
    num = page.evaluate("() => ({ v: window.__docHelper.xl.data[0][2], t: typeof window.__docHelper.xl.data[0][2] })")
    check("숫자로 보이는 값은 숫자로 저장(35000 · number)", num["v"] == 35000 and num["t"] == "number", num)
    edit_cell(page, 1, 0, "00123", "Enter")
    lead = page.evaluate("() => ({ v: window.__docHelper.xl.data[1][0], t: typeof window.__docHelper.xl.data[1][0] })")
    check("앞자리 0이 있는 값(00123)은 문자열 그대로 보존", lead["v"] == "00123" and lead["t"] == "string", lead)

    # 다운로드(.xlsx/.csv)에 수정 값 100% 반영
    _, xp = download(page, "#xlDlXlsxBtn", "v18xlsx")
    _, xr = xlsx_rows(xp)
    check("XLSX에 수정 값 반영(김철수님 · 010-9999-8888 · 35000 · 00123)", xr[1][0] == "김철수님" and xr[2][1] == "010-9999-8888" and xr[1][2] == 35000 and str(xr[2][0]) == "00123", xr)
    _, cp = download(page, "#xlDlCsvBtn", "v18csv")
    cr = csv_rows(cp)
    check("CSV에 수정 값 반영", cr[1][0] == "김철수님" and cr[2][1] == "010-9999-8888" and cr[1][2] == "35000", cr[:3])

    # TSV 복사에도 수정 값 반영
    page.click("#xlCopyTsvBtn")
    page.wait_for_timeout(300)
    clip = clipboard(page)
    tl = clip.split("\n")
    check("TSV 복사에도 수정 값 반영(1행 김철수님·35000 / 2행 00123·010-9999-8888)", tl[1] == "김철수님\t010-1111-1111\t35000" and tl[2] == "00123\t010-9999-8888\t40000", tl[:3])


@scenario(6, "인라인 수정 실행 취소 — Ctrl+Z · 상단 실행 취소 · 가로 계산으로 채운 칸 노란 표시 연동", "인라인 Undo 연동")
def sc06(page):
    upload_xlsx(page, INLINE_SHEET, "v18_inline_undo.xlsx")
    edit_cell(page, 0, 0, "김철수님", "Enter")
    check("수정 후 — 노란 표시 1칸 · 기록 1", page.evaluate("() => ({ e: window.__docHelper.xl.edited.size, h: window.__docHelper.xl.history.length })") == {"e": 1, "h": 1}, page.evaluate("() => ({ e: window.__docHelper.xl.edited.size, h: window.__docHelper.xl.history.length })"))

    page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(240)
    after_ctrlz = page.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); return { v: window.__docHelper.xl.data[0][0], text: td.textContent, cls: td.className, e: window.__docHelper.xl.edited.size, h: window.__docHelper.xl.history.length, btn: document.getElementById('xlUndoTopBtn').disabled }; }""")
    check("Ctrl+Z → ‘김철수’로 원복 · 노란 표시 제거 · 기록 0 · 실행 취소 버튼 비활성", after_ctrlz["v"] == "김철수" and after_ctrlz["text"] == "김철수" and "cell-edited" not in after_ctrlz["cls"] and after_ctrlz["e"] == 0 and after_ctrlz["h"] == 0 and after_ctrlz["btn"] is True, after_ctrlz)

    # 다시 수정 → 상단 실행 취소 버튼으로 원복
    edit_cell(page, 1, 0, "이영희님", "Enter")
    check("두 번째 수정 저장", page.evaluate("() => window.__docHelper.xl.data[1][0]") == "이영희님", "")
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(240)
    check("상단 ↩ 실행 취소 → 원복 · 노란 표시 0", page.evaluate("() => ({ v: window.__docHelper.xl.data[1][0], e: window.__docHelper.xl.edited.size })") == {"v": "이영희", "e": 0}, page.evaluate("() => ({ v: window.__docHelper.xl.data[1][0], e: window.__docHelper.xl.edited.size })"))

    # 가로 평균 적용 → 채워진 결과 칸 노란 표시 → 실행 취소로 제거
    if page.is_checked("#rowCalcSumChk"):
        page.uncheck("#rowCalcSumChk")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(280)
    rc = page.evaluate("""() => { const cells = [...document.querySelectorAll('#xlPreviewTable td.cell-edited')].map(td => td.getAttribute('data-c')); return { cols: [...new Set(cells)], n: cells.length, hdr: window.__docHelper.xl.headers, e: window.__docHelper.xl.edited.size }; }""")
    check("가로 평균 적용 → 새 ‘평균’ 열(D열) 2칸이 노란 표시", rc["cols"] == ["3"] and rc["n"] == 2 and rc["hdr"][-1] == "평균" and rc["e"] == 2, rc)
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(240)
    check("실행 취소 → 평균 열·노란 표시 함께 제거", page.evaluate("() => ({ hdr: window.__docHelper.xl.headers.length, e: window.__docHelper.xl.edited.size, cls: document.querySelectorAll('#xlPreviewTable td.cell-edited').length })") == {"hdr": 3, "e": 0, "cls": 0}, page.evaluate("() => ({ hdr: window.__docHelper.xl.headers.length, e: window.__docHelper.xl.edited.size })"))


@scenario(7, "📋 TSV 복사 — 엑셀 정리 + 글 → 엑셀 · 탭 구분 · 수식 인젝션 방어 · 성공 토스트", "원클릭 TSV 복사")
def sc07(page):
    upload_xlsx(page, TSV_SHEET, "v18_tsv.xlsx")
    btn = page.evaluate("""() => { const b = document.getElementById('xlCopyTsvBtn'); const box = b.closest('.dl-box'); return { text: b.textContent.trim(), box: box.textContent.replace(/\\s+/g, ' ').trim() }; }""")
    check("엑셀 정리 저장 영역에 ‘📋 엑셀에 바로 붙여넣기 (복사)’ 버튼", btn["text"] == "📋 엑셀에 바로 붙여넣기 (복사)", btn)

    page.click("#xlCopyTsvBtn")
    page.wait_for_timeout(320)
    check("성공 토스트 정확히 ‘복사됐어요! 엑셀에서 Ctrl+V를 누르세요.’", toast_text(page) == COPY_TOAST, toast_text(page))
    clip = clipboard(page)
    lines = clip.split("\n")
    check("헤더+데이터 4줄 · 탭(\\t) 구분", len(lines) == 4 and lines[0] == "이름\t메모\t전화" and lines[1].count("\t") == 2, lines[:2])
    check("값 그대로 복사(홍길동 · 전화번호)", lines[1].startswith("홍길동\t"), lines[1])
    # v24 #57: 문자열이 된 순수 음수 '-3'은 아포스트로피 없이 그대로 · @SUM(A1)·+82 같은 수식성 값만 ' 접두사
    check("수식 인젝션 방어 — -3 → v24부터 그대로(-3) · @SUM(A1) → '@SUM(A1) · +82 → '+82",
          lines[2].startswith("김철수\t-3\t") and "'@SUM(A1)" in lines[3] and "'+82 10-1234-5678" in lines[1], lines)
    unit_tsv = page.evaluate("() => window.__docHelper.toTsvText([['a', 'b'], ['=1+1', '-3'], ['@x', '+82 10'], ['탭\\t줄\\n바꿈', '보통']])")
    check("toTsvText 단위 — =1+1 → '=1+1 · 탭·줄바꿈은 공백으로(셀 경계 보호) · '-3'은 v24부터 그대로",
          unit_tsv == "a\tb\n'=1+1\t-3\n'@x\t'+82 10\n탭 줄 바꿈\t보통", unit_tsv)

    # 글 → 엑셀 탭에도 같은 버튼 · 탭 구분 복사
    go_text_tab(page)
    page.click("#textSampleBtn")
    page.wait_for_timeout(260)
    tbtn = page.evaluate("() => { const b = document.getElementById('textCopyTsvBtn'); return { exists: !!b, text: b ? b.textContent.trim() : '', shown: b ? b.getClientRects().length > 0 : false }; }")
    check("글 → 엑셀 다운로드 영역에 같은 버튼 표시", tbtn["exists"] and tbtn["shown"] and tbtn["text"] == "📋 엑셀에 바로 붙여넣기 (복사)", tbtn)
    page.click("#textCopyTsvBtn")
    page.wait_for_timeout(320)
    check("글 → 엑셀 TSV 복사 토스트", toast_text(page) == COPY_TOAST, toast_text(page))
    tclip = clipboard(page)
    tl = tclip.split("\n")
    check("글 → 엑셀 TSV — 헤더 8열 + 4건 · 탭 구분 · 값 일치",
          len(tl) == 5 and tl[0] == "이름\t전화번호\t이메일\t날짜\t금액\t수량\t주소\t메모" and tl[1] == "김철수\t010-1234-5678\t\t\t30000\t\t서울 강남구\t" and tl[3].startswith("박지민\t010-5555-1234\t\t\t35000\t2\t"),
          tl[:4])

    # 글을 지우면 결과 영역이 숨겨져 복사 버튼도 사라진다(빈 내용 복사 불가)
    page.click("#textClearBtn")
    page.wait_for_timeout(220)
    cleared = page.evaluate("() => ({ hidden: document.getElementById('textResult').hidden, shown: document.getElementById('textCopyTsvBtn').getClientRects().length > 0 })")
    check("글을 지우면 결과·복사 버튼 숨김(빈 내용 복사 불가)", cleared["hidden"] and not cleared["shown"], cleared)


@scenario(8, "🔍 글 → 엑셀 오류·누락만 보기 필터 — 건수 배지 · 사유 열 · 전체 보기 · 0건 안내 · 다운로드는 전체", "오류·누락만 보기")
def sc08(page):
    go_text_tab(page)
    page.click("#textSampleBtn")
    page.wait_for_timeout(280)
    fb = page.evaluate("""() => ({ all: document.getElementById('textFilterAllBtn').textContent.trim(), issues: document.getElementById('textIssueFilterBtn').textContent.trim(),
      rows: document.querySelectorAll('#textTable tbody tr').length, note: document.getElementById('textPreviewNote').textContent.trim(), allOn: document.getElementById('textFilterAllBtn').classList.contains('is-on') })""")
    check("버튼 라벨 — 전체 보기 / 오류·누락만 보기 (1건) (샘플: 최수연 전화·금액 없음)", fb["all"] == "전체 보기" and fb["issues"] == "오류·누락만 보기 (1건)" and fb["allOn"], fb)
    check("처음엔 전체 보기 — 4행", fb["rows"] == 4 and fb["note"] == "전체 4건", (fb["rows"], fb["note"]))

    page.click("#textIssueFilterBtn")
    page.wait_for_timeout(200)
    f1 = page.evaluate("""() => ({ rows: [...document.querySelectorAll('#textTable tbody tr')].map(tr => [...tr.children].map(td => td.textContent)),
      hdr: [...document.querySelectorAll('#textTable thead th')].map(th => th.textContent.trim()),
      note: document.getElementById('textPreviewNote').textContent.trim(), more: document.getElementById('textPreviewMore').textContent.trim(),
      pressed: document.getElementById('textIssueFilterBtn').getAttribute('aria-pressed'), on: document.getElementById('textIssueFilterBtn').classList.contains('is-on') })""")
    check("오류·누락만 보기 → 1행(원래 4번째 최수연) · 확인 필요 열 추가", len(f1["rows"]) == 1 and f1["rows"][0][0] == "4" and f1["rows"][0][1] == "최수연" and f1["hdr"][-1] == "확인 필요", f1["rows"])
    check("확인 필요 사유 — ‘전화번호 없음 · 금액 없음’", "전화번호 없음" in f1["rows"][0][-1] and "금액 없음" in f1["rows"][0][-1], f1["rows"][0][-1])
    check("안내 — 확인 필요 1건 / 전체 4건 · 다운로드는 전체 4건 안내 · aria-pressed", "확인 필요 1건 / 전체 4건" in f1["note"] and "전체 4건" in f1["more"] and f1["pressed"] == "true" and f1["on"], (f1["note"], f1["more"]))

    # 필터 중에도 다운로드는 전체 4건
    _, xp = download(page, "#textDlXlsx", "v18filter")
    _, xr = xlsx_rows(xp)
    check("필터 중 .xlsx 다운로드 → 전체 4건 그대로(헤더+4행)", len(xr) == 5 and xr[4][0] == "최수연", len(xr))

    page.click("#textFilterAllBtn")
    page.wait_for_timeout(200)
    a1 = page.evaluate("() => ({ rows: document.querySelectorAll('#textTable tbody tr').length, hdr: [...document.querySelectorAll('#textTable thead th')].map(th => th.textContent.trim()), note: document.getElementById('textPreviewNote').textContent.trim() })")
    check("전체 보기로 복귀 — 4행 · 확인 필요 열 없음(8열+번호)", a1["rows"] == 4 and len(a1["hdr"]) == 9 and a1["note"] == "전체 4건", a1)

    # 0건이면 “빠진 정보 없이 깔끔해요!”
    set_text(page, "김철수 010-1111-2222 서울 강남구 10000\n이영희 010-2222-3333 경기 시흥시 20000")
    check("모두 채워진 2건 → 버튼 ‘오류·누락만 보기 (0건)’", page.inner_text("#textIssueFilterBtn").strip() == "오류·누락만 보기 (0건)", page.inner_text("#textIssueFilterBtn"))
    page.click("#textIssueFilterBtn")
    page.wait_for_timeout(200)
    z = page.evaluate("() => ({ text: document.getElementById('textTable').innerText.replace(/\\s+/g, ' ').trim(), note: document.getElementById('textPreviewNote').textContent.trim(), count: document.querySelectorAll('#textTable tbody tr').length })")
    check("0건 필터 → “빠진 정보 없이 깔끔해요!” 안내 한 줄", "빠진 정보 없이 깔끔해요!" in z["text"] and "확인 필요 0건 / 전체 2건" in z["note"], z)

    # 이름이 빠진 행도 ‘확인 필요’로 잡힌다
    set_text(page, "010-1111-2222 서울 강남구 10000")
    page.wait_for_timeout(120)
    btn_i = page.inner_text("#textIssueFilterBtn").strip()
    row = text_table_rows(page)
    check("이름 없는 행 → ‘오류·누락만 보기 (1건)’ · 사유에 ‘이름 없음’", btn_i == "오류·누락만 보기 (1건)" and any("이름 없음" in " ".join(r) for r in row), (btn_i, row[:1]))

    # textRowIssues 단위 확인 (금액 0·전화 형식)
    unit = page.evaluate("""() => window.__docHelper.textRowIssues(['홍길동', '010-1111-2222', '', '', 0, '', '서울 강남구', ''])
        .concat(['|']).concat(window.__docHelper.textRowIssues(['홍길동', '02-123-4567', '', '', 5000, '', '서울 강남구', '']))""")
    unit_s = " ".join(unit)
    check("금액 0 → ‘금액 확인’ · 지역번호 전화(02-123-4567)는 정상 형식으로 통과", "금액 확인" in unit_s and "전화번호 확인" not in unit_s, unit_s)
    page.click("#textFilterAllBtn")
    page.wait_for_timeout(120)


@scenario(9, "모바일 390px — 가로 스크롤 0 · 탭 한 번으로 인라인 수정 · 필터 · .stat-sub 12px", "모바일 390px")
def sc09(page):
    browser = page.context.browser
    mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
    mctx.grant_permissions(["clipboard-read", "clipboard-write"])
    mp = mctx.new_page()
    mp.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
    mp.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
    mp.goto(URL, wait_until="domcontentloaded")
    mp.wait_for_function("window.__docHelperReady !== undefined")
    mp.wait_for_timeout(300)
    mp.click('.tab[data-tab="general"]')
    f = write_xlsx("mobile_v18.xlsx", INLINE_SHEET)
    mp.set_input_files("#xlFileInput", str(f))
    wait_text_in(mp, "#xlFileName", "mobile_v18.xlsx")
    mp.wait_for_timeout(320)
    m0 = mp.evaluate("""() => ({ sw: [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth],
      bar: (() => { const r = document.getElementById('recipeBar').getBoundingClientRect(); return { w: Math.round(r.width), right: Math.round(r.right), visible: r.height > 0 }; })(),
      sub: parseFloat(getComputedStyle(document.querySelector('.stat-sub')).fontSize), coarse: matchMedia('(pointer: coarse)').matches })""")
    check("모바일: 가로 스크롤 0 · 레시피 바가 화면 안 · .stat-sub 12px · 터치 기기(coarse)",
          m0["sw"][0] <= 390 and m0["sw"][1] <= 390 and m0["bar"]["visible"] and m0["bar"]["right"] <= 390 and m0["sub"] == 12 and m0["coarse"], m0)

    # 탭 한 번으로 인라인 수정
    td = mp.locator("#xlPreviewTable td[data-r='0'][data-c='0']")
    td.scroll_into_view_if_needed()
    td.tap()
    mp.wait_for_timeout(160)
    m1 = mp.evaluate("""() => { const td = document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]'); return { ce: td.getAttribute('contenteditable'), cls: td.className, focused: document.activeElement === td }; }""")
    check("휴대폰: 칸을 한 번 탭 → 바로 편집(contenteditable · cell-editing)", m1["ce"] == "true" and "cell-editing" in m1["cls"] and m1["focused"], m1)
    mp.keyboard.press("Control+a")
    mp.keyboard.type("모바일수정")
    mp.keyboard.press("Enter")
    mp.wait_for_timeout(220)
    m2 = mp.evaluate("""() => ({ v: window.__docHelper.xl.data[0][0], cls: document.querySelector('#xlPreviewTable td[data-r="0"][data-c="0"]').className, sw: [document.documentElement.scrollWidth, document.body.scrollWidth] })""")
    check("모바일에서 수정 저장 · 노란 표시 · 가로 스크롤 0", m2["v"] == "모바일수정" and "cell-edited" in m2["cls"] and m2["sw"][0] <= 390 and m2["sw"][1] <= 390, m2)

    # 글 → 엑셀 필터 (모바일)
    mp.click('.tab[data-tab="text"]')
    mp.wait_for_timeout(100)
    mp.click("#textSampleBtn")
    mp.wait_for_timeout(320)
    mp.click("#textIssueFilterBtn")
    mp.wait_for_timeout(200)
    m3 = mp.evaluate("""() => ({ sw: [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth],
      rows: document.querySelectorAll('#textTable tbody tr').length, btn: document.getElementById('textIssueFilterBtn').textContent.trim(),
      note: document.getElementById('textPreviewNote').textContent.trim() })""")
    check("모바일 글→엑셀 필터 — 1행 · ‘오류·누락만 보기 (1건)’ · 가로 스크롤 0", m3["rows"] == 1 and "오류·누락만 보기 (1건)" in m3["btn"] and m3["sw"][0] <= 390 and m3["sw"][1] <= 390, m3)
    mp.click("#textFilterAllBtn")
    mp.wait_for_timeout(120)
    mctx.close()


# ================================================================
# 리포트
# ================================================================
def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🧹 엑셀싹 v18 — 킬러 기능 4종 + 중복 안내 수정 + GitHub 상위권 패키지 검증 결과 (QA-v18)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_v18_killer_features.py` (Playwright + Chromium headless — 실제 클릭·입력·더블클릭·탭, `.xlsx` 업로드·다운로드, 클립보드 읽기)")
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
    L.append("### 🔎 설계 메모 · 알려진 한계 (v18)")
    L.append("")
    L.append("- **중복 안내 1줄 통합**: `#rowCalcEasyNote` 삭제, `#rowCalcNote` 한 문단으로 합침(계획 안내 + ‘빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.’ / 0 제외 시 ‘0은 빼고 셉니다.’). 이에 맞춰 `test_v17_4060_ux.py` sc03·sc09와 `test_v16_user_bugs.py` sc06의 옛 문구 단정 3곳을 새 문구로 갱신했습니다.")
    L.append("- **⚡ 레시피**: 기록 대상은 앞뒤 공백 제거 · 빈 행 삭제 · 중복 제거(전체 행/선택 열/스마트 주소) · 전화번호/날짜 통일 · 가로 평균·합계 · 빈칸 채우기. 최대 5단계(넘으면 가장 오래된 단계부터 빠짐), 같은 단계가 연속이면 하나로 합침. 열은 머리글 이름으로 기억하고, 이름이 바뀌었으면 저장한 열 번호로 대체합니다. `localStorage` 키 `doc-helper-recipes-v1`, 최대 20개. 레시피 일괄 실행은 기록을 1개만 남겨 실행 취소 1번으로 전체 되돌리기.")
    L.append("- **✏️ 인라인 수정**: 미리보기(상위 50행) 데이터 칸만 편집. 더블클릭(데스크톱)·한 번 탭(`pointer: coarse`)으로 시작, `Enter`/`Tab`/포커스 이동 시 저장, `Esc` 취소. 숫자로 보이는 값(`42`)은 숫자로, 앞자리 0(`00123`)은 문자열로 저장. 고친 칸·가로 계산 칸·공백 제거·형식 통일·찾아 바꾸기·빈칸 채우기로 바뀐 칸에 `.cell-edited` 노란 표시(라이트 `#FFE99A` / 다크 `#4E4210`). 행이 삭제·정렬되면 표시도 함께 이동.")
    L.append("- **📋 TSV 복사**: `navigator.clipboard.writeText` 우선, 실패 시 `textarea + execCommand('copy')` 폴백. 셀 안의 탭·줄바꿈은 공백으로 바꾸고, CSV와 같은 수식 인젝션 방어(`= + - @`로 시작하면 앞에 `'`)를 적용합니다.")
    L.append("- **🔍 오류·누락만 보기**: 전화번호 없음/확인 · 금액 없음/확인(0 이하) · 주소 없음 · 이름 없음. 미리보기 상위 100건 제한은 필터에도 동일. 다운로드·복사는 필터와 무관하게 전체 건수.")
    L.append("- **데모 GIF**: `assets/demo-excelssak.gif` — 1000px 폭 · 6프레임 · 약 3.7초 · 0.3MB 이하(Pillow 적응형 팔레트 128색).")
    L.append("")
    L.append("## 🔎 시나리오별 세부 체크")
    for o in outcomes:
        L.append("")
        L.append(f"### #{o['no']:02d} [{o['trap']}] {o['title']} — {'✅ PASS' if o['ok'] else '❌ FAIL'}")
        for c in o["checks"]:
            mark = "✅" if c["ok"] else "❌"
            L.append(f"- {mark} {c['name']}" + (f" — `{c['detail']}`" if c["detail"] else ""))
    L.append("")
    L.append("## 🧭 전체 점검 (전체 실행 시)")
    for g in globals_:
        L.append(f"- {'✅' if g['ok'] else '❌'} {g['name']}" + (f" — `{g['detail']}`" if g["detail"] else ""))
    L.append("")
    L.append("## 📸 스크린샷")
    L.append("- `work/doc-helper-web/preview-v18-recipe-inline.png` (데스크톱 1440px · ⚡ 내 작업 레시피 저장 + ✏️ 인라인 수정 노란 표시)")
    L.append("- `work/doc-helper-web/preview-v18-missing-filter.png` (데스크톱 1440px · 📝 글 → 엑셀 ‘오류·누락만 보기 (1건)’ 필터)")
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
                    "no": no, "trap": sc["trap"], "title": sc["title"], "ok": ok,
                    "checks": [dict(c) for c in checks],
                    "console_delta": len(CONSOLE_ERRORS) - CUR["c0"],
                    "pageerror_delta": len(PAGE_ERRORS) - CUR["p0"],
                    "dialog_delta": len(DIALOGS) - CUR["d0"],
                })
                print(f"--- #{no:02d}: {'PASS' if ok else 'FAIL'} ({sum(1 for c in checks if c['ok'])}/{len(checks)}) ---")

            if run_all:
                # ---------------- 전체 점검 + 스크린샷 ----------------
                page.evaluate("localStorage.clear()")
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")

                # 대표 화면 1: ⚡ 레시피 저장 + ✏️ 인라인 수정 노란 표시 (샘플 데이터)
                go_general(page)
                page.click("#xlSampleBtn"); page.wait_for_timeout(420)
                page.click("#xlTrimBtn"); page.wait_for_timeout(120)
                page.click("#xlBlankRowsBtn"); page.wait_for_timeout(120)
                page.click("#dupFindBtn"); page.wait_for_timeout(120)
                page.click("#dupDelBtn"); page.wait_for_timeout(120)
                page.select_option("#formatColSel", "3"); page.click("#fmtPhoneBtn"); page.wait_for_timeout(120)
                page.fill("#recipeNameInput", RECIPE_NAME)
                page.click("#recipeSaveBtn"); page.wait_for_timeout(160)
                page.check("#rowCalcSumChk"); page.wait_for_timeout(60)
                page.click("#rowCalcApplyBtn"); page.wait_for_timeout(260)
                edit_cell(page, 0, 2, "김민수(수정)", "Enter")
                hide_toast(page)
                page.evaluate("() => { document.documentElement.style.scrollBehavior='auto'; window.scrollTo(0, 0); }")
                page.wait_for_timeout(220)
                page.screenshot(path=str(BASE / "preview-v18-recipe-inline.png"), full_page=True)

                # 대표 화면 2: 📝 글 → 엑셀 오류·누락만 보기 필터
                go_text_tab(page)
                page.click("#textSampleBtn"); page.wait_for_timeout(280)
                page.click("#textIssueFilterBtn"); page.wait_for_timeout(200)
                hide_toast(page)
                page.evaluate("() => { document.documentElement.style.scrollBehavior='auto'; window.scrollTo(0, 0); }")
                page.wait_for_timeout(220)
                page.screenshot(path=str(BASE / "preview-v18-missing-filter.png"), full_page=True)

                gcheck("스크린샷 preview-v18-recipe-inline.png 저장", (BASE / "preview-v18-recipe-inline.png").stat().st_size > 10000, (BASE / "preview-v18-recipe-inline.png").stat().st_size)
                gcheck("스크린샷 preview-v18-missing-filter.png 저장", (BASE / "preview-v18-missing-filter.png").stat().st_size > 10000, (BASE / "preview-v18-missing-filter.png").stat().st_size)

                # 데모 GIF
                gif = BASE / "assets" / "demo-excelssak.gif"
                gif_ok, gif_detail = False, "missing"
                if gif.exists():
                    size = gif.stat().st_size
                    try:
                        from PIL import Image
                        im = Image.open(gif)
                        n_frames = getattr(im, "n_frames", 1)
                        dur = 0
                        for i in range(n_frames):
                            im.seek(i)
                            dur += (im.info.get("duration") or 0)
                        gif_ok = (50000 <= size <= 3 * 1024 * 1024) and (900 <= im.width <= 1100) and n_frames >= 5 and 2500 <= dur <= 4500
                        gif_detail = f"{size:,}B · {im.width}x{im.height} · frames={n_frames} · {dur}ms"
                    except Exception as e:
                        # CI에 Pillow가 없어도 GIF 헤더 바이트로 확인(폭·높이·프레임 블록 수)
                        try:
                            b = gif.read_bytes()
                            gw = int.from_bytes(b[6:8], "little")
                            gh = int.from_bytes(b[8:10], "little")
                            gce = b.count(b"\x21\xf9\x04")
                            gif_ok = b.startswith(b"GIF8") and (50000 <= size <= 3 * 1024 * 1024) and (900 <= gw <= 1100) and gce >= 5
                            gif_detail = f"{size:,}B · {gw}x{gh} · GCE={gce} · byte-parse ({e})"
                        except Exception as e2:
                            gif_detail = f"error {e} / {e2}"
                gcheck("3초 데모 GIF assets/demo-excelssak.gif — 0.05~3MB · 폭 1000px 안팎 · 5프레임 이상 · 2.5~4.5초", gif_ok, gif_detail)

                # 문서·라이선스
                readme = (BASE / "README.md").read_text(encoding="utf-8")
                gcheck("README: 배지(QA·License·Live Demo·Version) + 3초 데모 GIF + 라이브 데모 버튼 + v18 킬러 기능 표",
                       all(t in readme for t in ["actions/workflows/qa.yml/badge.svg", "License-All%20Rights%20Reserved", "Live%20Demo", "assets/demo-excelssak.gif", "라이브 데모에서 바로 써보기", "내 작업 레시피", "표에서 바로 고치기", "엑셀에 바로 붙여넣기", "오류·누락만 보기"]) and ("version-v18" in readme or "version-v19" in readme or "version-v20" in readme or "version-v21" in readme or "version-v22" in readme or "version-v23" in readme or "version-v24" in readme or "version-v25" in readme), "")
                gcheck("README 라이선스 섹션: All Rights Reserved · 무단 복제·재배포·상업적 이용 금지 · 향후 유료 기능 확장 권리 보호 문구",
                       "## 📄 라이선스 (License)" in readme and "All Rights Reserved" in readme and "무단 복제·재배포·상업적 이용은 금지" in readme and "향후 유료 기능 확장 시에도 권리를 보호합니다" in readme, "")
                changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8") if (BASE / "CHANGELOG.md").exists() else ""
                gcheck("CHANGELOG.md — v1 → v18 이력 정리 · v18 킬러 기능 4종·GIF·문서·라이선스 유지", bool(changelog) and "## v18" in changelog and "## v1 " in changelog and "내 작업 레시피" in changelog and "All Rights Reserved" in changelog and "demo-excelssak.gif" in changelog, len(changelog))
                contrib = (BASE / "CONTRIBUTING.md").read_text(encoding="utf-8") if (BASE / "CONTRIBUTING.md").exists() else ""
                gcheck("CONTRIBUTING.md — 한국어 버그 제보·개선 제안 안내 · All Rights Reserved · 향후 유료 기능 확장 권리 보호",
                       bool(contrib) and "버그 제보" in contrib and "기능 개선 제안" in contrib and "All Rights Reserved" in contrib and "무단 복제·재배포·상업적 이용은 금지" in contrib and "향후 유료 기능 확장 시에도 권리를 보호합니다" in contrib, len(contrib))
                tpl_ok = all((BASE / p).exists() for p in [".github/ISSUE_TEMPLATE/bug_report.md", ".github/ISSUE_TEMPLATE/feature_request.md", ".github/PULL_REQUEST_TEMPLATE.md"])
                gcheck("GitHub 템플릿 3종 — bug_report.md · feature_request.md · PULL_REQUEST_TEMPLATE.md", tpl_ok, "")
                lic = (BASE / "LICENSE").read_text(encoding="utf-8")
                gcheck("LICENSE 그대로 — All Rights Reserved · 무단 복제·수정·재배포·상업적 이용 금지 · MIT 문구 없음",
                       "all rights reserved" in lic.lower() and "무단 복제" in lic and "재배포" in lic and "상업적 이용" in lic and "MIT" not in lic and "Permission is hereby granted" not in lic, len(lic))

                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                suites = ["test_qa_40.py", "test_ultra_15.py", "test_text2excel_20.py", "test_text2excel_v14.py", "test_text2excel_extreme.py", "test_v16_user_bugs.py", "test_v17_4060_ux.py", "test_v18_killer_features.py"]
                gcheck("qa.yml — v18 스텝 포함 · 8개 테스트 스위트 모두 실행", "python test_v18_killer_features.py" in yml and all(("python " + t) in yml for t in suites), "")

                html = (BASE / "index.html").read_text(encoding="utf-8")
                gcheck("정적: v18 요소 존재 · #rowCalcEasyNote 제거 · 레시피/인라인/TSV/필터",
                       'id="recipeBar"' in html and 'id="xlCopyTsvBtn"' in html and 'id="textCopyTsvBtn"' in html and 'id="textIssueFilterBtn"' in html
                       and 'id="xlEditHint"' in html and 'cell-edited' in html and 'doc-helper-recipes-v1' in html
                       and 'id="rowCalcEasyNote"' not in html and 'rowCalcEasyNote' in html, "")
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
    print(f"\n===== v18 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-v18-killer-features-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "v18_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-v18-killer-features-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
