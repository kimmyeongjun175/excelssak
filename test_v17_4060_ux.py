#!/usr/bin/env python3
"""엑셀싹 v17 — 40~60대 간편화 패치 6가지 검증 (test_v17_4060_ux)

Playwright + Chromium headless 로 실제 화면을 조작하며 검증한다.
1) 가로 합계·평균 카드 간편화 — 고급 옵션(소수점 자리·0 처리·결과 위치)을 ‘자세히 설정’ details로 접기(기본 닫힘)
2) 소수점 자리 드롭다운 폭 — min-width 190px · 옵션 문구 ‘자동 (정수면 정수)’ 잘림 0
3) 쉬운 안내 문구 — ‘빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.’ 13.5px · #374151(라이트)/다크 대비
4) 실수 방지 ① — 이미 채운 ‘평균’·‘합계’ 결과 열 자동 재체크 차단(수동 체크 가능 · ‘계산 결과’ 표시 · 안내)
5) 실수 방지 ② — ‘다른 파일’ 클릭 시 작업 내용 있으면 confirm(정확한 문구) · 취소/확인 분기
6) 개발자 용어 순화 — UTF-8 BOM · PNG · localStorage · GA4 · GitHub Issues → 쉬운 한글(링크 유지)
7) 푸터 쉬운 한글 + GA4·canonical·FAQ/JSON-LD 보존
8) 중복 제거 — 실행 취소 상단 1곳(xlUndoTopBtn) 통일 · #textLockBadge 제거(맨 위 배지·드롭존 안내 유지)
9) 가독성 상향 — 주요 보조 안내 13.5px 진한 회색 · 라이트/다크 대비 ≥ 7:1 · --muted 유지
10) 한 줄 분리 안내 순화(#textDetectNote) — ‘N명으로 자동 분리했습니다. 아래 표를 확인하세요.’ 13.5px #0F766E
11) 모바일 390px — 가로 스크롤 0 · 자세히 설정 펼침 · 드롭다운 폭 · 분리 안내 + preview-v17-multiline-mobile.png
12) 핵심 회귀 — 가로 평균·합계 적용 → 다운로드 → 상단 실행 취소 · Ctrl+Z + preview-v17-row-avg.png
결과: work/doc-helper-web/qa-v17-4060-ux-report.md · 스크린샷 preview-v17-row-avg.png / preview-v17-multiline-mobile.png
실행: python3 test_v17_4060_ux.py            (전체 + 전체 점검 + 리포트 + 스크린샷)
      python3 test_v17_4060_ux.py 1 3 5      (지정 시나리오만)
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
PORT = 8803
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_v17_"))

SCENARIOS = {}
CUR = {"no": None, "checks": [], "c0": 0, "p0": 0, "d0": 0}
CONSOLE_ERRORS = []
PAGE_ERRORS = []
DIALOGS = []
GLOBAL_CHECKS = []

RESET_CONFIRM_MSG = "현재 작업 중인 내용을 지우고 다른 파일을 올릴까요?"
USER_MULTILINE_TEXT = (
    "김철수 010-1234-5678 서울 강남구 30000 이영희 010-9876-5432 경기 시흥시 50000박지민 010-5555-1234 부산 해운대구 3만5천원 2개\n"
    "최수연 csy@example.com 2026-12-29 서울 마포구 홍익로 12 3층"
)
PHOTO_SHEET = [
    ["A열", "어제 입장", "오늘 입장객", "D열", "평균"],
    ["기린", 32, 50, 0, ""],
    ["가", 22, 43, 0, ""],
    ["나", 11, 32, 0, ""],
    ["다", 33, 22, 0, ""],
    ["라", 44, 32, 0, ""],
]
FILLED_AVG_SHEET = [
    ["이름", "A", "B", "평균"],
    ["r1", 10, 20, 15],
    ["r2", 30, 40, 35],
    ["r3", 50, 60, 55],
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
    # v17: 작업 내용이 있으면 ‘다른 파일’ 클릭 시 confirm이 뜬다 — 테스트에서는 확인을 자동 수락(네이티브 다이얼로그 0 유지)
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
    page.wait_for_timeout(260)
    return f


def preview_rows(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable tbody tr')].map(tr => [...tr.children].slice(1).map(td => td.textContent))"
    )


def preview_headers(page):
    return page.evaluate(
        "() => [...document.querySelectorAll('#xlPreviewTable thead th')].slice(1).map(th => th.textContent)"
    )


def rc_checked(page):
    return page.evaluate("() => [...document.querySelectorAll('#rowCalcCols input[data-rowcalc-col]')].map(i => i.checked)")


def rc_note(page):
    return page.inner_text("#rowCalcNote").strip()


def stat(page, sel):
    return page.inner_text(sel).strip()


def toast_text(page):
    return page.evaluate("() => { const t = document.getElementById('toast'); return t ? t.textContent.trim() : ''; }")


def hide_toast(page):
    page.evaluate("() => { const t = document.getElementById('toast'); if (t) t.classList.remove('toast-show'); }")


def open_rc_more(page):
    # 실제 사용자처럼 summary 클릭으로 펼친다(이미 열려 있으면 그대로)
    if not page.evaluate("() => document.getElementById('rowCalcMore').open"):
        page.click("#rowCalcMore > summary")
        page.wait_for_timeout(120)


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


def get_rows(page):
    return page.evaluate("() => window.__docHelper.textState.rows")


# ================================================================
# v17 시나리오
# ================================================================
@scenario(1, "간편화 — 가로 합계·평균 카드 고급 옵션을 ‘자세히 설정’ details로 접기(기본 닫힘)", "자세히 설정 접기")
def sc01(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_rowcalc.xlsx")
    info = page.evaluate("""() => {
      const more = document.getElementById('rowCalcMore');
      const vis = (id) => { const el = document.getElementById(id); if (!el) return false; if (el.checkVisibility) return el.checkVisibility(); const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
      return {
        tag: more ? more.tagName : '', open: more ? more.open : null,
        summary: more ? more.querySelector('summary').innerText.replace(/\\s+/g, ' ').trim() : '',
        decVis: vis('rowCalcDecSel'), zeroVis: vis('rowCalcZeroChk'), targetVis: vis('rowCalcTargetSel'),
        avgVis: vis('rowCalcAvgChk'), sumVis: vis('rowCalcSumChk'), applyVis: vis('rowCalcApplyBtn')
      };
    }""")
    check("details#rowCalcMore 존재 · 기본 닫힘(open=false)", info["tag"] == "DETAILS" and info["open"] is False, info)
    check("summary에 ‘자세히 설정’ 표시", "자세히 설정" in info["summary"], info["summary"])
    check("기본 화면: 평균·합계 체크박스와 실행 버튼만 보이고 소수점·0처리·결과 위치는 숨김",
          info["avgVis"] and info["sumVis"] and info["applyVis"] and not info["decVis"] and not info["zeroVis"] and not info["targetVis"], info)

    page.click("#rowCalcMore > summary")
    page.wait_for_timeout(160)
    opened = page.evaluate("""() => {
      const vis = (id) => { const el = document.getElementById(id); if (el.checkVisibility) return el.checkVisibility(); const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
      return { open: document.getElementById('rowCalcMore').open, decVis: vis('rowCalcDecSel'), zeroVis: vis('rowCalcZeroChk'), targetVis: vis('rowCalcTargetSel') };
    }""")
    check("summary 클릭 → 펼쳐지고 소수점 자리·0 처리·결과 위치가 보임",
          opened["open"] and opened["decVis"] and opened["zeroVis"] and opened["targetVis"], opened)

    page.click("#rowCalcMore > summary")
    page.wait_for_timeout(140)
    closed = page.evaluate("() => document.getElementById('rowCalcMore').open")
    check("다시 클릭 → 접힘(기본 닫힘 복귀)", closed is False, closed)


@scenario(2, "소수점 자리 드롭다운 폭 — min-width 190px · 옵션 ‘자동 (정수면 정수)’ 글자 잘림 0", "드롭다운 폭")
def sc02(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_dec.xlsx")
    open_rc_more(page)
    r = page.evaluate("""() => {
      const sel = document.getElementById('rowCalcDecSel');
      const cs = getComputedStyle(sel);
      const rect = sel.getBoundingClientRect();
      const cv = document.createElement('canvas').getContext('2d');
      cv.font = cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
      const opts = [...sel.options].map(o => ({ t: o.textContent, w: Math.ceil(cv.measureText(o.textContent).width), selected: o.selected }));
      const padL = parseFloat(cs.paddingLeft), padR = parseFloat(cs.paddingRight);
      const arrow = 22; // 네이티브 select 화살표 여유
      return { w: Math.round(rect.width), minW: cs.minWidth, fs: cs.fontSize, avail: Math.round(rect.width - padL - padR - arrow), opts };
    }""")
    check("min-width: 190px 적용", r["minW"] == "190px", r["minW"])
    check("드롭다운 실제 폭 ≥ 190px", r["w"] >= 190, r["w"])
    check("기본 옵션 문구 ‘자동 (정수면 정수)’", any(o["t"] == "자동 (정수면 정수)" and o["selected"] for o in r["opts"]), r["opts"])
    check("모든 옵션 문구가 잘리지 않음 (글자 폭 ≤ 드롭다운 여유 폭)",
          all(o["w"] <= r["avail"] for o in r["opts"]), {"avail": r["avail"], "opts": r["opts"]})
    check("옛 긴 문구(‘아니면 소수’) 제거", all("아니면" not in o["t"] for o in r["opts"]), r["opts"])
    # 실제로 값 선택이 동작하는지(접힌 상태·펼친 상태 모두)
    page.select_option("#rowCalcDecSel", "1")
    check("펼친 상태에서 소수점 옵션 선택 동작(1자리)", page.input_value("#rowCalcDecSel") == "1", page.input_value("#rowCalcDecSel"))
    page.select_option("#rowCalcDecSel", "auto")


@scenario(3, "쉬운 안내 문구 — ‘빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.’ 13.5px · 라이트 #374151 / 다크 대비", "안내 문구·가독성")
def sc03(page):
    # v18: #rowCalcNote 한 줄로 통합 — 같은 말을 두 번 쓰던 #rowCalcEasyNote는 제거되고 문구는 #rowCalcNote 끝에 붙는다
    upload_xlsx(page, PHOTO_SHEET, "ux_easy.xlsx")
    light = page.evaluate("""() => {
      const e = document.getElementById('rowCalcNote');
      const cs = getComputedStyle(e);
      const bg = getComputedStyle(e.closest('.card')).backgroundColor;
      const sec = document.getElementById('rowCalcSection').innerText;
      return { text: e.textContent.trim(), fs: parseFloat(cs.fontSize), color: cs.color, bg, dupCount: (sec.match(/빈칸은 빼고/g) || []).length, easyGone: !document.getElementById('rowCalcEasyNote') };
    }""")
    check("안내 문구가 ‘빈칸은 빼고 계산합니다. 0도 숫자로 셉니다.’로 끝남",
          light["text"].endswith("빈칸은 빼고 계산합니다. 0도 숫자로 셉니다."), light["text"])
    check("v18 통합: 카드 안에 ‘빈칸은 빼고’ 문구는 딱 1번 · #rowCalcEasyNote 제거", light["dupCount"] == 1 and light["easyGone"], light)
    check("글씨 13.5px", light["fs"] == 13.5, light["fs"])
    check("라이트 색 #374151 (rgb(55, 65, 81))", light["color"] == "rgb(55, 65, 81)", light["color"])
    cr = contrast_ratio(light["color"], light["bg"])
    check("라이트 대비 ≥ 7:1", cr >= 7, cr)

    # 0 제외 옵션을 끄면 안내 문구도 맞춰 바뀐다
    open_rc_more(page)
    page.uncheck("#rowCalcZeroChk")
    page.wait_for_timeout(90)
    easy2 = page.inner_text("#rowCalcNote").strip()
    check("0 제외 체크를 끄면 문구도 ‘0은 빼고 셉니다.’로 바뀜", easy2.endswith("빈칸은 빼고 계산합니다. 0은 빼고 셉니다."), easy2)
    page.check("#rowCalcZeroChk")
    page.wait_for_timeout(80)
    check("다시 켜면 원래 문구 복귀", page.inner_text("#rowCalcNote").strip().endswith("빈칸은 빼고 계산합니다. 0도 숫자로 셉니다."), page.inner_text("#rowCalcNote").strip())

    # 다크 모드
    page.click("#themeToggle")
    page.wait_for_timeout(160)
    dark = page.evaluate("""() => {
      const e = document.getElementById('rowCalcNote');
      const cs = getComputedStyle(e);
      return { theme: document.documentElement.getAttribute('data-theme'), color: cs.color, bg: getComputedStyle(e.closest('.card')).backgroundColor, fs: parseFloat(cs.fontSize) };
    }""")
    check("다크 모드: 밝은 회색 #C9D8D5 · 13.5px 유지", dark["theme"] == "dark" and dark["color"] == "rgb(201, 216, 213)" and dark["fs"] == 13.5, dark)
    crd = contrast_ratio(dark["color"], dark["bg"])
    check("다크 대비 ≥ 7:1", crd >= 7, crd)
    page.click("#themeToggle")
    page.wait_for_timeout(100)


@scenario(4, "실수 방지① — 이미 채운 ‘평균’·‘합계’ 결과 열은 자동 재체크 차단(수동 체크는 가능) + ‘계산 결과’ 표시", "결과 열 보호")
def sc04(page):
    # (a) 처음부터 값이 채워진 ‘평균’ 열
    upload_xlsx(page, FILLED_AVG_SHEET, "filled_avg.xlsx")
    chk = rc_checked(page)
    check("채워진 ‘평균’ 열은 기본 미체크(A·B만 체크)", chk == [False, True, True, False], chk)
    tags = page.evaluate("""() => [...document.querySelectorAll('#rowCalcCols label.check')].map(l => ({
        tag: (l.querySelector('.rc-result-tag') || {}).textContent || '',
        checked: l.querySelector('input').checked,
        resultAttr: l.querySelector('input').getAttribute('data-rowcalc-result') || '',
        title: l.getAttribute('title') || ''
      }))""")
    check("평균 열에 ‘계산 결과’ 태그 · data-rowcalc-result · 안내 title",
          tags[3]["tag"] == "계산 결과" and tags[3]["resultAttr"] == "1" and "자동으로 체크되지 않" in tags[3]["title"], tags[3])
    check("원본 숫자 열 A·B에는 결과 태그 없음", tags[1]["tag"] == "" and tags[2]["tag"] == "" and tags[1]["resultAttr"] == "", tags)
    hint = page.evaluate("""() => { const h = document.getElementById('rowCalcResultHint'); return { hidden: h.hidden, shown: h.getClientRects().length > 0, text: h.textContent.trim() }; }""")
    check("결과 열 안내 표시(#rowCalcResultHint) 노출 · 문구", hint["shown"] and not hint["hidden"] and "자동으로 체크하지 않습니다" in hint["text"], hint)

    # 수동 체크는 가능 → 합계에 포함되는지 실제 값으로 확인
    page.uncheck("#rowCalcAvgChk")
    page.check("#rowCalcSumChk")
    page.check('#rowCalcCols input[data-rowcalc-col="3"]')
    page.wait_for_timeout(80)
    check("직접 수동 체크 가능(평균 열 체크됨)", rc_checked(page) == [False, True, True, True], rc_checked(page))
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(240)
    rows = preview_rows(page)
    hdr = preview_headers(page)
    check("수동 체크한 평균 열이 합계 원본에 포함(10+20+15=45 · 30+40+35=105 · 50+60+55=165)",
          hdr == ["이름", "A", "B", "평균", "합계"] and [r[4] for r in rows] == ["45", "105", "165"], (hdr, rows))

    # (b) 사진 시트: 평균 적용 후 결과 열 E가 미체크 유지 → 합계 적용에 E가 끼지 않음
    upload_xlsx(page, PHOTO_SHEET, "result_guard.xlsx")
    page.check("#rowCalcAvgChk")
    page.uncheck("#rowCalcSumChk")
    page.wait_for_timeout(80)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(260)
    check("평균 적용 후 E열 결과 열은 미체크 유지 · 태그 1개 · 안내 노출",
          rc_checked(page)[4] is False and page.evaluate("() => document.querySelectorAll('#rowCalcCols .rc-result-tag').length") == 1
          and not page.evaluate("() => document.getElementById('rowCalcResultHint').hidden"), rc_checked(page))
    page.uncheck("#rowCalcAvgChk")
    page.check("#rowCalcSumChk")
    page.wait_for_timeout(80)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(260)
    rows = preview_rows(page)
    check("합계(F)는 E열(평균)을 빼고 B·C만 더함(82·65·43·55·76) — 자동 재체크 차단 확인",
          [r[5] for r in rows] == ["82", "65", "43", "55", "76"] and rc_checked(page) == [False, True, True, False, False, False],
          ([r[5] for r in rows], rc_checked(page)))
    check("결과 열 E·F 태그 2개", page.evaluate("() => document.querySelectorAll('#rowCalcCols .rc-result-tag').length") == 2,
          page.evaluate("() => [...document.querySelectorAll('#rowCalcCols .rc-result-tag')].map(e => e.textContent)"))


@scenario(5, "실수 방지② — ‘다른 파일’ 클릭 시 작업 내용 있으면 confirm · 취소하면 유지 · 확인하면 초기화", "다른 파일 확인창")
def sc05(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_reset.xlsx")
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    page.evaluate("""() => {
      window.__confirmCalls = []; window.__confirmAnswer = false;
      window.__realConfirm = window.confirm;
      window.confirm = (m) => { window.__confirmCalls.push(String(m)); return window.__confirmAnswer; };
    }""")
    page.click("#xlResetBtn")
    page.wait_for_timeout(140)
    calls = page.evaluate("() => window.__confirmCalls")
    check("confirm 1회 호출 · 문구 정확히 일치", calls == [RESET_CONFIRM_MSG], calls)
    check("취소(false) → 작업 화면·데이터 그대로 유지",
          page.is_visible("#workView") and page.inner_text("#xlFileName").strip() == "ux_reset.xlsx" and len(preview_rows(page)) == 5,
          (page.is_visible("#workView"), page.inner_text("#xlFileName").strip(), len(preview_rows(page))))

    page.evaluate("() => { window.__confirmAnswer = true; }")
    page.click("#xlResetBtn")
    page.wait_for_timeout(180)
    calls2 = page.evaluate("() => window.__confirmCalls")
    check("확인(true) → 업로드 화면으로 초기화 · workView 숨김",
          len(calls2) == 2 and page.is_hidden("#workView") and page.is_visible("#uploadView"),
          (len(calls2), page.is_visible("#workView"), page.is_visible("#uploadView")))
    page.evaluate("() => { window.confirm = window.__realConfirm; delete window.__realConfirm; }")

    # 새 파일을 막 불러온 상태(편집 기록 0)에서도 작업 중인 내용이므로 확인
    upload_xlsx(page, PHOTO_SHEET, "ux_reset2.xlsx")
    page.evaluate("""() => { window.__confirmCalls = []; window.__realConfirm = window.confirm; window.confirm = (m) => { window.__confirmCalls.push(String(m)); return false; }; }""")
    page.click("#xlResetBtn")
    page.wait_for_timeout(120)
    c3 = page.evaluate("() => window.__confirmCalls")
    check("파일을 불러온 직후에도 확인창(작업 중인 내용 보호)", len(c3) == 1 and page.is_visible("#workView"), c3)
    page.evaluate("() => { window.confirm = window.__realConfirm; delete window.__realConfirm; }")


@scenario(6, "개발자 용어 순화 — UTF-8 BOM·PNG·localStorage·GA4·GitHub Issues → 쉬운 한글(버튼 라벨 포함)", "용어 순화")
def sc06(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_terms.xlsx")
    info = page.evaluate("""() => {
      const csvBox = document.getElementById('xlDlCsvBtn').closest('.dl-box');
      const pngBox = document.getElementById('xlReportPng').closest('.dl-box');
      const btns = ['xlReportPng', 'sellerReportPng', 'acadReportPng', 'storeReportPng'].map(id => { const b = document.getElementById(id); return b ? b.textContent.trim() : ''; });
      const bodyText = document.body.innerText;
      return {
        csvText: csvBox ? csvBox.textContent.replace(/\\s+/g, ' ').trim() : '',
        pngText: pngBox ? pngBox.textContent.replace(/\\s+/g, ' ').trim() : '',
        btns, bodyText
      };
    }""")
    check(".csv 저장 설명: ‘엑셀에서 한글이 안 깨지게 저장합니다.’ · UTF-8 BOM 없음",
          "엑셀에서 한글이 안 깨지게 저장합니다." in info["csvText"] and "UTF-8 BOM" not in info["csvText"], info["csvText"])
    check("리포트 카드 설명: ‘보고용 그림 파일로 저장합니다.’ · PNG·테마 문구 없음",
          "보고용 그림 파일로 저장합니다." in info["pngText"] and "PNG" not in info["pngText"] and "테마" not in info["pngText"], info["pngText"])
    check("4개 탭 리포트 버튼 라벨 모두 ‘🖼️ 보고용 그림 파일 저장’ (리포트 카드 저장 없음)",
          info["btns"] == ["🖼️ 보고용 그림 파일 저장"] * 4, info["btns"])
    body = info["bodyText"]
    check("화면 본문에 개발자 용어 UTF-8 BOM·localStorage·GA4·GitHub Issues 없음",
          all(t not in body for t in ["UTF-8 BOM", "localStorage", "GA4", "GitHub Issues"]),
          [t for t in ["UTF-8 BOM", "localStorage", "GA4", "GitHub Issues"] if t in body])
    check("화면 본문에 PNG 노출 없음", "PNG" not in body, "PNG" in body)


@scenario(7, "푸터 쉬운 한글 — 방문자 수만 익명으로 셉니다 · 이 기기 안에만 저장 · ‘오류 신고’ 링크 유지 + SEO 보존", "푸터·SEO")
def sc07(page):
    info = page.evaluate("""() => {
      const ft = document.querySelector('footer.site-footer');
      const links = [...ft.querySelectorAll('a')].map(a => ({ text: a.textContent.trim(), href: a.getAttribute('href'), target: a.getAttribute('target') || '', rel: a.getAttribute('rel') || '' }));
      const ps = [...ft.querySelectorAll('p')].map(p => { const cs = getComputedStyle(p); return { text: p.textContent.replace(/\\s+/g, ' ').trim(), fs: parseFloat(cs.fontSize), color: cs.color }; });
      const html = document.documentElement.innerHTML;
      const faqItems = [...document.querySelectorAll('#faq details.faq-item')];
      const faq3 = faqItems.length >= 3 ? faqItems[2].querySelector('p').textContent.trim() : '';
      const ld = [...document.querySelectorAll('script[type="application/ld+json"]')].map(s => { try { return JSON.parse(s.textContent); } catch (e) { return null; } }).filter(Boolean);
      const faqLd = ld.find(x => x['@type'] === 'FAQPage');
      const ldTexts = faqLd ? faqLd.mainEntity.map(q => q.acceptedAnswer && q.acceptedAnswer.text) : [];
      return {
        text: ft.innerText.replace(/\\s+/g, ' ').trim(), links, ps,
        ga4: (html.match(/G-91T2HVEFFX/g) || []).length,
        canonical: (document.querySelector('link[rel=canonical]') || {}).href || '',
        kw: (document.querySelector('meta[name=keywords]') || {}).content || '',
        faq3, ldTexts,
        ldTypes: ld.map(x => x['@type'])
      };
    }""")
    check("푸터에 ‘(방문자 수·화면 클릭 동선만 익명으로 셉니다 — 파일 내용·입력값은 마스킹되어 수집되지 않음)’", "(방문자 수·화면 클릭 동선만 익명으로 셉니다 — 파일 내용·입력값은 마스킹되어 수집되지 않음)" in info["text"], info["text"])
    check("푸터에 ‘설정은 이 기기 안에만 저장됩니다’ · localStorage 없음",
          "설정은 이 기기 안에만 저장됩니다" in info["text"] and "localStorage" not in info["text"], info["text"])
    check("푸터에 GA4·GitHub Issues 없음", "GA4" not in info["text"] and "GitHub Issues" not in info["text"], info["text"])
    mail = [l for l in info["links"] if l["href"] == "mailto:mydb75@gmail.com"]
    gh = [l for l in info["links"] if l["href"] == "https://github.com/kimmyeongjun175/excelssak/issues"]
    check("mydb75@gmail.com mailto 링크 유지", bool(mail) and mail[0]["text"] == "mydb75@gmail.com", info["links"])
    check("‘오류 신고’ 링크(라벨만 순화 · 같은 issues URL · 새 창 · noopener)",
          bool(gh) and gh[0]["text"] == "오류 신고" and gh[0]["target"] == "_blank" and "noopener" in gh[0]["rel"], info["links"])
    check("푸터 문의 문구 ‘문의: mydb75@gmail.com · 오류 신고’", "문의: mydb75@gmail.com · 오류 신고" in info["text"], info["text"])
    check("푸터 글씨 13px·색 #374151 · 보조 줄 12.5px",
          info["ps"][0]["fs"] == 13 and info["ps"][0]["color"] == "rgb(55, 65, 81)" and info["ps"][1]["fs"] == 12.5, info["ps"])
    check("GA4 스니펫 G-91T2HVEFFX 보존(3곳)", info["ga4"] >= 3, info["ga4"])
    check("canonical 보존", info["canonical"] == "https://kimmyeongjun175.github.io/excelssak/", info["canonical"])
    check("메타 keywords 보존(검색용 문구 미변경)", "엑셀 정리" in info["kw"] and "스마트스토어 마진 계산" in info["kw"], info["kw"][:80])
    check("JSON-LD WebApplication·FAQPage 보존 · FAQ 3번 화면·구조화 동일",
          info["ldTypes"] == ["WebApplication", "FAQPage"] and len(info["ldTexts"]) == 3 and info["ldTexts"][2] == info["faq3"]
          and "카톡·메모 글 엑셀 변환(.txt 포함)" in info["faq3"], (info["ldTypes"], info["faq3"]))


@scenario(8, "중복 제거 — 실행 취소는 상단 1곳(#xlUndoTopBtn) 통일 · #textLockBadge 카드 배지 제거(안심 문구는 유지)", "중복 제거")
def sc08(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_dup.xlsx")
    info = page.evaluate("""() => ({
      undoEls: [...document.querySelectorAll('.js-undo')].map(b => b.id),
      hasLow: !!document.getElementById('xlUndoBtn'),
      topDisabled: document.getElementById('xlUndoTopBtn').disabled
    })""")
    check("실행 취소 버튼은 상단 #xlUndoTopBtn 1곳뿐(#xlUndoBtn 없음 · 초기 비활성)",
          info["undoEls"] == ["xlUndoTopBtn"] and not info["hasLow"] and info["topDisabled"] is True, info)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    check("작업 후 상단 실행 취소 버튼 활성화 · 하단 버튼 없음",
          not page.is_disabled("#xlUndoTopBtn") and page.query_selector("#xlUndoBtn") is None,
          (page.is_disabled("#xlUndoTopBtn"), page.query_selector("#xlUndoBtn") is not None))
    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(220)
    check("상단 실행 취소 → 원복 · 다시 비활성",
          all(r[4] == "" for r in preview_rows(page)) and page.is_disabled("#xlUndoTopBtn"),
          (preview_rows(page)[0], page.is_disabled("#xlUndoTopBtn")))

    go_text_tab(page)
    t = page.evaluate("""() => {
      const panel = document.querySelector('.tabpanel[data-panel="text"]');
      const locks = panel ? panel.querySelectorAll('.lock-badge').length : -1;
      const top = document.querySelector('.trust-badge');
      const dz = document.querySelector('#textDropzone .dz-note');
      const ta = document.getElementById('textInput');
      const desc = panel.querySelector('.card-desc');
      const label = ta.closest('label');
      const prev = label ? label.previousElementSibling : null;
      const head = panel.querySelector('.app-head');
      return {
        badgeExists: !!document.getElementById('textLockBadge'), locks,
        topShown: top.getClientRects().length > 0 && top.textContent.includes('전송되지 않고'),
        dzText: dz ? dz.textContent : '',
        prevIsHead: prev === head,
        prevClass: prev ? String(prev.className || prev.tagName) : '',
        taGap: Math.round(ta.getBoundingClientRect().top - desc.getBoundingClientRect().bottom)
      };
    }""")
    check("#textLockBadge 제거 · 글 탭 카드 안 자물쇠 배지 0개", (not t["badgeExists"]) and t["locks"] == 0, t)
    check("맨 위 초록 안심 배지 · 드롭존 ‘외부로 전송되지 않습니다’ 문구 유지",
          t["topShown"] and "외부로 전송되지 않습니다" in t["dzText"], t)
    check("입력칸 라벨 바로 앞이 .app-head(배지 블록 없음) · 간격이 비정상적으로 크지 않음(≤ 120px)",
          t["prevIsHead"] and t["taGap"] <= 120, {"prevIsHead": t["prevIsHead"], "prevClass": t["prevClass"], "taGap": t["taGap"]})


@scenario(9, "가독성 상향 — 주요 보조 안내 13.5px 진한 회색(라이트 #374151 / 다크 대비 ≥ 7:1) · --muted 유지", "가독성")
def sc09(page):
    upload_xlsx(page, PHOTO_SHEET, "ux_read.xlsx")
    set_text(page, USER_MULTILINE_TEXT)
    go_general(page)
    page.wait_for_timeout(120)

    pick_js = "() => { const lum = (rgb) => { const v = (rgb.match(/[\\d.]+/g) || []).map(Number); const f = (c) => { c /= 255; return c <= 0.03928 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4); }; return 0.2126*f(v[0]) + 0.7152*f(v[1]) + 0.0722*f(v[2]); }; const cr = (a, b) => { const l1 = Math.max(a, b), l2 = Math.min(a, b); return (l1 + 0.05) / (l2 + 0.05); }; const bgOf = (el) => { let n = el; while (n && n !== document.documentElement) { const c = getComputedStyle(n).backgroundColor; const m = (c.match(/[\\d.]+/g) || []).map(Number); if (m.length >= 3 && c !== 'rgba(0, 0, 0, 0)' && c !== 'transparent') return c; n = n.parentElement; } return getComputedStyle(document.body).backgroundColor; }; const pick = (sel) => { const el = document.querySelector(sel); if (!el) return null; const cs = getComputedStyle(el); const fg = cs.color, bg = bgOf(el); return { sel, fs: parseFloat(cs.fontSize), fg, bg, cr: Math.round(cr(lum(fg), lum(bg)) * 100) / 100 }; }; const sels = [['#rowCalcSection .hint', 7], ['#rowCalcNote', 7], ['#rowCalcResultHint', 7], ['#xlUndoNote', 7], ['#textInputNote', 7], ['#textHonestNote', 7], ['.tabpanel[data-panel=\\\"general\\\"] .card-desc', 7], ['#rowCalcSection .field > span', 7], ['.site-footer p', 7], ['.stat-label', 7], ['.stat-sub', 7]]; return { theme: document.documentElement.getAttribute('data-theme'), muted: getComputedStyle(document.documentElement).getPropertyValue('--muted').trim(), items: sels.map(([s, min]) => { const r = pick(s); return r ? Object.assign(r, { min }) : { sel: s, missing: true, min }; }) }; }"

    light = page.evaluate(pick_js)
    check("라이트 --muted #4B5A5F 유지", light["muted"].lower() == "#4b5a5f", light["muted"])
    missing = [i["sel"] for i in light["items"] if i.get("missing")]
    check("검사 대상 안내 요소 모두 존재", not missing, missing)
    low_fs = [(i["sel"], i["fs"]) for i in light["items"] if not i.get("missing") and i["fs"] < 12.0]
    check("보조 안내 최소 12px 이상(주요 hint는 13.5px)", not low_fs, low_fs)
    check("주요 hint 글씨 13.5px", all(abs(i["fs"] - 13.5) < 0.01 for i in light["items"] if i["sel"] in ("#rowCalcSection .hint", "#rowCalcNote", "#rowCalcResultHint", "#xlUndoNote", "#textInputNote", "#textHonestNote")), [(i["sel"], i["fs"]) for i in light["items"]])
    check("라이트 안내 색 #374151 (rgb(55, 65, 81))", all(i["fg"] == "rgb(55, 65, 81)" for i in light["items"] if not i.get("missing")), [(i["sel"], i["fg"]) for i in light["items"]])
    bad_cr = [(i["sel"], i["cr"]) for i in light["items"] if not i.get("missing") and i["cr"] < i["min"]]
    check("라이트 대비 전부 ≥ 7:1", not bad_cr, bad_cr)

    page.click("#themeToggle")
    page.wait_for_timeout(180)
    dark = page.evaluate(pick_js)
    check("다크 --muted #8FA5A1 유지", dark["muted"].lower() == "#8fa5a1", dark["muted"])
    dlow = [(i["sel"], i["fs"]) for i in dark["items"] if not i.get("missing") and i["fs"] < 12.0]
    check("다크 모드 보조 안내 글씨 크기 유지", not dlow, dlow)
    bad_d = [(i["sel"], i["cr"]) for i in dark["items"] if not i.get("missing") and i["cr"] < i["min"]]
    check("다크 대비 전부 ≥ 7:1", not bad_d, bad_d)
    page.click("#themeToggle")
    page.wait_for_timeout(100)


@scenario(10, "한 줄 분리 안내 순화(#textDetectNote) — ‘N명으로 자동 분리했습니다. 아래 표를 확인하세요.’ 13.5px #0F766E", "분리 안내")
def sc10(page):
    set_text(page, USER_MULTILINE_TEXT)
    note = page.inner_text("#textDetectNote").strip()
    check("문구: ‘한 줄에 붙은 명단을 3명으로 자동 분리했습니다. 아래 표를 확인하세요.’",
          "한 줄에 붙은 명단을 3명으로 자동 분리했습니다. 아래 표를 확인하세요." in note, note)
    check("옛 문구(‘나눴어요’·‘3건으로’) 없음", "나눴어요" not in note and "3건으로" not in note, note)
    st = page.evaluate("""() => { const el = document.getElementById('textDetectNote'); const cs = getComputedStyle(el); return { fs: parseFloat(cs.fontSize), color: cs.color, bg: getComputedStyle(el.closest('.card')).backgroundColor, fw: cs.fontWeight }; }""")
    check("13.5px · 라이트 청록 #0F766E (rgb(15, 118, 110))", st["fs"] == 13.5 and st["color"] == "rgb(15, 118, 110)", st)
    check("라이트 대비 ≥ 4.5:1", contrast_ratio(st["color"], st["bg"]) >= 4.5, contrast_ratio(st["color"], st["bg"]))

    set_text(page, "김철수 010-1111-1111 서울 강남구 10000 이영희 010-2222-2222 경기 시흥시 20000 박지민 010-3333-3333 부산 해운대구 30000 최수연 010-4444-4444 대구 수성구 40000")
    note4 = page.inner_text("#textDetectNote").strip()
    check("4명 한 줄 → ‘4명으로 자동 분리했습니다’", "한 줄에 붙은 명단을 4명으로 자동 분리했습니다. 아래 표를 확인하세요." in note4, note4)

    page.click("#themeToggle")
    page.wait_for_timeout(160)
    dk = page.evaluate("() => { const el = document.getElementById('textDetectNote'); return { theme: document.documentElement.getAttribute('data-theme'), color: getComputedStyle(el).color, bg: getComputedStyle(el.closest('.card')).backgroundColor }; }")
    check("다크 모드 고대비 색 #5EEAD4 (rgb(94, 234, 212))", dk["theme"] == "dark" and dk["color"] == "rgb(94, 234, 212)", dk)
    check("다크 대비 ≥ 7:1", contrast_ratio(dk["color"], dk["bg"]) >= 7, contrast_ratio(dk["color"], dk["bg"]))
    page.click("#themeToggle")
    page.wait_for_timeout(100)


@scenario(11, "모바일 390px — 가로 스크롤 0 · 자세히 설정 펼침 · 드롭다운 잘림 0 · 분리 안내 + 스크린샷", "모바일")
def sc11(page):
    browser = page.context.browser
    mctx = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", device_scale_factor=2, is_mobile=True, has_touch=True)
    mp = mctx.new_page()
    mp.on("console", lambda m: CONSOLE_ERRORS.append(m.text) if m.type == "error" else None)
    mp.on("pageerror", lambda e: PAGE_ERRORS.append(str(e)))
    mp.goto(URL, wait_until="domcontentloaded")
    mp.wait_for_function("window.__docHelperReady !== undefined")
    mp.wait_for_timeout(300)

    mp.click('.tab[data-tab="general"]')
    f = write_xlsx("mobile_ux.xlsx", PHOTO_SHEET)
    mp.set_input_files("#xlFileInput", str(f))
    wait_text_in(mp, "#xlFileName", "mobile_ux.xlsx")
    mp.wait_for_timeout(300)
    sw0 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("모바일 업로드 직후 가로 스크롤 0", sw0[0] <= 390 and sw0[1] <= 390, sw0)
    m = mp.evaluate("() => ({ open: document.getElementById('rowCalcMore').open, taTop: null })")
    check("모바일에서도 자세히 설정 기본 닫힘", m["open"] is False, m)

    mp.click("#rowCalcMore > summary")
    mp.wait_for_timeout(180)
    sel = mp.evaluate("""() => {
      const s = document.getElementById('rowCalcDecSel');
      const r = s.getBoundingClientRect(), cs = getComputedStyle(s);
      const cv = document.createElement('canvas').getContext('2d');
      cv.font = cs.fontWeight + ' ' + cs.fontSize + ' ' + cs.fontFamily;
      const w = Math.max(...[...s.options].map(o => cv.measureText(o.textContent).width));
      return { w: Math.round(r.width), right: Math.round(r.right), iw: innerWidth, textW: Math.ceil(w), avail: Math.round(r.width - parseFloat(cs.paddingLeft) - parseFloat(cs.paddingRight) - 22), open: document.getElementById('rowCalcMore').open };
    }""")
    check("모바일 펼침 · 소수점 드롭다운 폭 ≥ 190px · 화면 안 · 글자 잘림 0",
          sel["open"] and sel["w"] >= 190 and sel["right"] <= 390 and sel["textW"] <= sel["avail"], sel)
    sw1 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("자세히 설정 펼친 뒤에도 가로 스크롤 0", sw1[0] <= 390 and sw1[1] <= 390, sw1)

    mp.click("#rowCalcMore > summary")
    mp.wait_for_timeout(120)
    mp.click("#rowCalcApplyBtn")
    mp.wait_for_timeout(300)
    row0 = mp.evaluate("() => [...document.querySelectorAll('#xlPreviewTable tbody tr')][0].children[5].textContent")
    check("모바일에서 가로 평균 적용 → 41 표시", row0 == "41", row0)
    sw2 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("가로 평균 적용 후 가로 스크롤 0", sw2[0] <= 390 and sw2[1] <= 390, sw2)

    mp.click('.tab[data-tab="text"]')
    mp.fill("#textInput", USER_MULTILINE_TEXT)
    mp.query_selector("#textInput").dispatch_event("input")
    mp.wait_for_timeout(420)
    mrows = mp.evaluate("() => window.__docHelper.textState.rows")
    mnote = mp.inner_text("#textDetectNote").strip()
    check("모바일 글→엑셀: 4건 분리 · 새 안내 문구 표시",
          len(mrows) == 4 and "한 줄에 붙은 명단을 3명으로 자동 분리했습니다. 아래 표를 확인하세요." in mnote, (len(mrows), mnote[:90]))
    sw3 = mp.evaluate("() => [document.documentElement.scrollWidth, document.body.scrollWidth, innerWidth]")
    check("모바일 글→엑셀 결과에서도 가로 스크롤 0", sw3[0] <= 390 and sw3[1] <= 390, sw3)

    mp.evaluate("() => window.scrollTo(0, 0)")
    mp.wait_for_timeout(150)
    hide_toast(mp)
    mp.wait_for_timeout(100)
    mp.screenshot(path=str(BASE / "preview-v17-multiline-mobile.png"), full_page=True)
    mctx.close()


@scenario(12, "핵심 회귀 — 가로 평균·합계 적용 → .xlsx 다운로드 → 상단 실행 취소 · Ctrl+Z + 데스크톱 캡처", "핵심 회귀")
def sc12(page):
    upload_xlsx(page, PHOTO_SHEET, "v17_photo.xlsx")
    page.check("#rowCalcAvgChk")
    page.check("#rowCalcSumChk")
    page.wait_for_timeout(80)
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(300)
    hdr = preview_headers(page)
    rows = preview_rows(page)
    check("헤더 6열: 빈 ‘평균’(E) 채움 + 새 ‘합계’(F)", hdr == PHOTO_SHEET[0] + ["합계"], hdr)
    check("평균 41·32.5·21.5·27.5·38 · 합계 82·65·43·55·76",
          [r[4] for r in rows] == ["41", "32.5", "21.5", "27.5", "38"] and [r[5] for r in rows] == ["82", "65", "43", "55", "76"], rows)
    check("적용 후 결과 열 E·F 모두 미체크 · ‘계산 결과’ 태그 2개",
          rc_checked(page) == [False, True, True, False, False, False] and page.evaluate("() => document.querySelectorAll('#rowCalcCols .rc-result-tag').length") == 2,
          rc_checked(page))
    _, xp = download(page, "#xlDlXlsxBtn", "v17xlsx")
    _, xr = xlsx_rows(xp)
    _wb_v = openpyxl.load_workbook(xp, data_only=True)  # v22: 가로 계산이 진짜 수식 → 캐시 값으로 검증
    _xv = [[c.value for c in r] for r in _wb_v[_wb_v.sheetnames[0]].iter_rows()]
    check("XLSX 헤더 6열 · E열 41 · F열 82 반영 (v22: 진짜 수식 =AVERAGE(B2,C2)·=SUM(B2,C2) + 캐시 값 41·82)",
          xr[0] == PHOTO_SHEET[0] + ["합계"] and xr[1][4] == "=AVERAGE(B2,C2)" and xr[1][5] == "=SUM(B2,C2)"
          and _xv[1][4] == 41 and _xv[1][5] == 82,
          {"f": xr[1], "v": _xv[1]})
    _, cp = download(page, "#xlDlCsvBtn", "v17csv")
    cr = csv_rows(cp)
    check("CSV E열 41 · F열 82 반영", cr[1][4] == "41" and cr[1][5] == "82", cr[:2])

    page.click("#xlUndoTopBtn")
    page.wait_for_timeout(220)
    check("상단 실행 취소 → 5열 · 평균 빈칸 원복",
          preview_headers(page) == PHOTO_SHEET[0] and all(r[4] == "" for r in preview_rows(page)), preview_headers(page))
    page.click("#rowCalcApplyBtn")
    page.wait_for_timeout(220)
    page.evaluate("() => { if (document.activeElement && document.activeElement.blur) document.activeElement.blur(); }")
    page.keyboard.press("Control+z")
    page.wait_for_timeout(220)
    check("Ctrl+Z → 원복", all(r[4] == "" for r in preview_rows(page)), preview_rows(page)[0])


def write_report(path, outcomes, globals_, meta):
    passed = sum(1 for o in outcomes if o["ok"])
    total_checks = sum(len(o["checks"]) for o in outcomes)
    passed_checks = sum(sum(1 for c in o["checks"] if c["ok"]) for o in outcomes)
    L = []
    L.append("# 🧹 엑셀싹 v17 — 40~60대 간편화 패치 6가지 검증 결과 (QA-v17)")
    L.append("")
    L.append(f"- 실행 시각: {meta['at']} (KST)")
    L.append(f"- 대상: `work/doc-helper-web/index.html` ({meta['bytes']:,} bytes)")
    L.append("- 실행 방법: `python3 test_v17_4060_ux.py` (Playwright + Chromium headless, 실제 탭 클릭·입력·.xlsx 업로드·다운로드 파일 재검증)")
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
    L.append("### 🔎 설계 메모 · 알려진 한계 (v17)")
    L.append("")
    L.append("- **자세히 설정 접기**: `#rowCalcMore` details(기본 닫힘). 소수점 자리·0 처리·결과 위치는 그 안에 있고, 기본 화면은 ‘평균/합계 체크 + 실행 버튼’만 보입니다. 소수점 자리 select는 `min-width:190px` + 옵션 문구 `자동 (정수면 정수)`.")
    L.append("- **실수 방지 ① 결과 열**: 헤더가 평균/합계류(`rowCalcHeaderKind`)이고 값이 채워진 열은 `data-rowcalc-result`·‘계산 결과’ 태그·안내(#rowCalcResultHint)를 붙이고 자동 체크하지 않습니다. 직접 수동 체크한 경우에만 계산 원본에 포함됩니다.")
    L.append("- **실수 방지 ② 다른 파일**: `resetToUpload()`가 `xl.headers.length > 0 && (data.length > 0 || history.length > 0)`일 때 `window.confirm('현재 작업 중인 내용을 지우고 다른 파일을 올릴까요?')`. 취소하면 아무것도 지우지 않습니다.")
    L.append("- **용어 순화**: `.csv` 설명 ‘엑셀에서 한글이 안 깨지게 저장합니다.’ · 리포트 설명 ‘보고용 그림 파일로 저장합니다.’ · 버튼 ‘🖼️ 보고용 그림 파일 저장’ · 푸터 ‘(방문자 수만 익명으로 셉니다)’‘설정은 이 기기 안에만 저장됩니다’‘문의: mydb75@gmail.com · 오류 신고(같은 issues 링크 유지)’. JSON-LD·메타 keywords·FAQ 문구는 그대로.")
    L.append("- **중복 제거**: 실행 취소 버튼은 상단 `#xlUndoTopBtn` 1곳(하단 `xlUndoBtn` 삭제, Ctrl+Z 유지). 글→엑셀 카드 안 `#textLockBadge` 삭제 — 맨 위 `.trust-badge`와 드롭존 문구는 유지.")
    L.append("- **가독성**: `--hint-text` 신설(라이트 `#374151` / 다크 `#C9D8D5`), `.hint` 13.5px, `.card-desc`·`.field`·`.stat-label`·푸터·`.dz-note` 등 보조 텍스트 상향. 테스트가 기존 `--muted`(#4B5A5F/#8FA5A1) 유지도 확인합니다. 다크 모드는 ‘한 줄 분리 안내’ `#textDetectNote`를 `#5EEAD4`로 지정.")
    L.append("- **토스트 위치**: 제미나이 오인(중앙 표시) 지적은 반영하지 않음 — `.toast`는 원래 하단 고정(`bottom:26px`) 그대로.")
    L.append("- **한계**: 결과 열 판별은 헤더 이름(평균·평균값·행평균·가로평균·평균(원)·합계·총합·총계·합·합계액·행합계·가로합계·합계(원)) 기준이며, 사용자가 헤더 이름을 바꾼 결과 열은 일반 숫자 열로 취급됩니다.")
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
    L.append("- `work/doc-helper-web/preview-v17-row-avg.png` (데스크톱 1440px · v17 간편화된 가로 평균·합계 카드 + 적용 결과)")
    L.append("- `work/doc-helper-web/preview-v17-multiline-mobile.png` (모바일 390px · 글 → 엑셀 새 안내 문구)")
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
                page.reload(wait_until="domcontentloaded")
                page.wait_for_function("window.__docHelperReady !== undefined")

                # v17 대표 화면: 간편화된 가로 평균·합계 카드(자세히 설정 닫힘) + 적용 결과
                upload_xlsx(page, PHOTO_SHEET, "shot_v17_photo.xlsx")
                page.check("#rowCalcAvgChk")
                page.check("#rowCalcSumChk")
                page.click("#rowCalcApplyBtn")
                page.wait_for_timeout(320)
                hide_toast(page)
                page.evaluate("() => window.scrollTo(0, 0)")
                page.wait_for_timeout(220)
                page.screenshot(path=str(BASE / "preview-v17-row-avg.png"), full_page=True)

                gcheck("스크린샷 preview-v17-row-avg.png 저장", (BASE / "preview-v17-row-avg.png").stat().st_size > 10000, (BASE / "preview-v17-row-avg.png").stat().st_size)
                gcheck("스크린샷 preview-v17-multiline-mobile.png 저장", (BASE / "preview-v17-multiline-mobile.png").stat().st_size > 10000, (BASE / "preview-v17-multiline-mobile.png").stat().st_size)

                gcheck("전체 콘솔 오류 0건", len(CONSOLE_ERRORS) == 0, CONSOLE_ERRORS[:3])
                gcheck("전체 pageerror 0건", len(PAGE_ERRORS) == 0, PAGE_ERRORS[:3])
                gcheck("alert/confirm 네이티브 다이얼로그 0건", len(DIALOGS) == 0, DIALOGS[:3])

                yml = (BASE / ".github" / "workflows" / "qa.yml").read_text(encoding="utf-8")
                gcheck("qa.yml 에 test_v17_4060_ux.py 실행 스텝 포함", "python test_v17_4060_ux.py" in yml, "")
                html = (BASE / "index.html").read_text(encoding="utf-8")
                gcheck("정적: 하단 중복 xlUndoBtn · textLockBadge · UTF-8 BOM · 익명 GA4만 사용 · GitHub Issues 제거",
                       all(t not in html for t in ['id="xlUndoBtn"', 'id="textLockBadge"', "UTF-8 BOM", "익명 GA4만 사용", "GitHub Issues"]),
                       [t for t in ['id="xlUndoBtn"', 'id="textLockBadge"', "UTF-8 BOM", "익명 GA4만 사용", "GitHub Issues"] if t in html])
                gcheck("정적: --hint-text #374151 · 다크 #C9D8D5 · #textDetectNote #0F766E/#5EEAD4",
                       "--hint-text:#374151" in html and "--hint-text:#C9D8D5" in html and "#textDetectNote{font-size:13.5px;color:#0F766E" in html and 'html[data-theme="dark"] #textDetectNote{color:#5EEAD4}' in html, "")
                gcheck("SEO/GA4 보존: G-91T2HVEFFX · canonical · robots/sitemap/구글 인증 파일 존재",
                       "G-91T2HVEFFX" in html and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in html
                       and (BASE / "robots.txt").exists() and (BASE / "sitemap.xml").exists() and (BASE / "google8d2df456c59f2125.html").exists(), "")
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
    print(f"\n===== v17 시나리오: {passed} PASS / {len(outcomes) - passed} FAIL =====")
    for o in outcomes:
        if not o["ok"]:
            print(f"FAIL #{o['no']:02d} {o['trap']}: " + "; ".join(c["name"] for c in o["checks"] if not c["ok"]))
    if run_all:
        meta = {"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "bytes": (BASE / "index.html").stat().st_size}
        write_report(BASE / "qa-v17-4060-ux-report.md", outcomes, GLOBAL_CHECKS, meta)
        (TMP / "v17_results.json").write_text(json.dumps({"scenarios": outcomes, "global": GLOBAL_CHECKS}, ensure_ascii=False, indent=1), encoding="utf-8")
        print("리포트 작성: work/doc-helper-web/qa-v17-4060-ux-report.md")
    print("임시 폴더:", TMP)
    return 0 if passed == len(outcomes) and all(g["ok"] for g in GLOBAL_CHECKS) else 1


if __name__ == "__main__":
    sys.exit(main())
