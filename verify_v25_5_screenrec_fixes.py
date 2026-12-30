#!/usr/bin/env python3
"""엑셀싹 v25.5 — 화면 녹화 분석(제미나이 Plus) 🔴치명 3 · 🟠불편 4 · 🟡개선 반영 검증 (독립 스크립트 · qa.yml 16 suites 무변경)

 1) 정적: 식별자 차단(parseIntLike 0시작 8자리+ · rowCalcIsIdentifierCol · rc-id-tag · safeSrc)
          · 저장 전 확인창 단일 소스(xl.history 라벨) + 새 열 최소·최대 + 이상치 경고
          · 열 계산기 단가 없으면 기본 비움(entriesWithEmpty · '— 열을 선택하세요 —')
          · [🔍 표에서 보기 ↑] · 토스트 상단(top:76px / 모바일 58px) · 2초 자동 닫힘 · 탭 즉시 닫힘(dismissToast)
          · xlChanged 중복 재계산(xlBuildDupGroups) · LIGHT_LOADING_RE(1,000행 이하 빈행/중복) + 버튼 스피너 CSS
          · 모바일 편집 안내 분기 · 레시피 0개 접힘 바(#recipeToggleBtn · recipe-collapsed) · 원본 파일 merge-single
          · # 열 구분선·그림자 · 모달 딤 .80 · 닫기 44px · 모바일 탭 padding-right
          · 보호 요소(Clarity/GA4/canonical/JSON-LD/LICENSE/qa.yml 16 suites) · README·CHANGELOG v25.5
 2) PC 1440: 전화번호(01012345678) 수동 체크해도 가로 평균 3억~5억대 차단 · 식별자 배지 · 차단 토스트
 3) PC: 중복 찾기 → 내림차순 정렬 후 노란색 중복 표시 유지 · 저장 전 확인창 '적용한 정리'에 내림차순 정렬 포함 · 새 열 최소·최대 · 이상치 경고
 4) PC: 단가 없는 표 → 열 계산기 A·B 기본 비움 · 실행 시 오류 안내 / 단가 있는 표 → 자동 매칭
 5) PC: 중복 찾기 [표에서 보기 ↑] 클릭 → 첫 중복 행이 화면 안으로 스크롤
 6) PC: 토스트 상단(헤더 아래) · 2초 자동 닫힘 · 탭 즉시 닫힘 · pointer-events:none 유지
 7) PC: 빈 행 삭제(≤1,000행) 인라인 스피너(전체 오버레이 안 뜸) / 정렬은 기존 전체 오버레이 유지
 8) 모바일 390×844: 편집 안내 터치용 짧은 문구 · 레시피 접힘 바 → 펼치기 → 자동 펼침 · 토스트 top 58 · 원본 파일 merge-single(1개) / 병합 후 해제 · 닫기 44×44 · 배경 딤
"""
import os
import re
import socket
import subprocess
import sys
import time
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8861
URL = f"http://127.0.0.1:{PORT}/index.html"
results = []


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 420:
        d = d[:420] + "…"
    results.append((name, bool(ok), d))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + d) if d else ""))


def write_xlsx(name, rows, sheet="Sheet1"):
    p = Path("/tmp") / f"v255_{int(time.time() * 1000)}_{name}"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    wb.save(str(p))
    return p


def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")

    check("정적 ① 🔴식별자 차단 — parseIntLike `^0\\d{7,}$` 예외 · ROWCALC_ID_HEADER_RE · rowCalcIsIdentifierCol · rc-id-tag/badge · safeSrc 계산",
          "if (/^0\\d{7,}$/.test(s)) return null;" in src
          and "const ROWCALC_ID_HEADER_RE =" in src and "function rowCalcIsIdentifierCol(i)" in src
          and "rc-id-tag" in src and "⚠ 식별자 제외" in src
          and "const safeSrc = plan.src.filter((c) => !rowCalcIsIdentifierCol(c));" in src
          and "cols: safeSrc.slice()" in src, "")
    check("정적 ② 🔴확인창 — '적용한 정리'가 xl.history 라벨 단일 소스 · 새 열 '최소 ~ 최대' · '⚠️ 이상치 의심' 경고 · xlColumnNumericInfo max",
          "const historySteps = (xl.history || []).map((h) => h.label).filter(Boolean);" in src
          and "details.push('적용한 정리: ' + stepLabels.join(' → '));" in src
          and "새 열 ‘" in src and "최소 ' + fmtNum(min) + ' ~ 최대 '" in src
          and "⚠️ 이상치 의심" in src and "max: maxAbs" in src, "")
    check("정적 ③ 🔴열 계산기 — 단가 없으면 기본 비움(entriesWithEmpty · '— 열을 선택하세요 —') · 안내 1줄 · 빈 선택 가드",
          "const unitPriceCol = colCalcPickByRegex(/단가/, -1);" in src
          and "const entriesWithEmpty = [['', '— 열을 선택하세요 —']].concat(entries);" in src
          and "헤더에 ‘단가’가 없어 자동으로 고르지 않았어요." in src
          and "if (colA === '' || colA == null || colB === '' || colB == null)" in src, "")
    check("정적 ④ 🟠중복 [표에서 보기] — #dupJumpBtn 버튼 + tr.dup-row scrollIntoView",
          "id=\"dupJumpBtn\"" in src and "🔍 표에서 보기 ↑" in src
          and "document.querySelector('#xlPreviewTable tr.dup-row')" in src, "")
    check("정적 ⑤ 🟠토스트 — 상단(top:76px·모바일 58px·bottom:auto) · 2000ms 자동 닫힘(오류 3500) · dismissToast + pointerdown 탭 닫힘 · pointer-events:none 유지",
          ".toast{position:fixed;left:50%;top:76px;bottom:auto;" in src
          and "@media (max-width: 640px){.toast{top:58px;" in src
          and "type === 'error' ? 3500 : 2000" in src
          and "function dismissToast()" in src
          and "document.addEventListener('pointerdown', dismissToast, { passive: true });" in src
          and "pointer-events:none;transition:opacity .18s" in src, "")
    check("정적 ⑥ 🟠중복 재계산 — xlChanged가 dupFound일 때 computeDuplicates 재계산(xlBuildDupGroups) · dupFound 아니면 resetDup",
          "function xlBuildDupGroups(mode, col, groups)" in src
          and "if (xl.dupFound) {" in src and "xl.dupGroups = xlBuildDupGroups(dm, dc, dres.dupGroups);" in src, "")
    check("정적 ⑦ 🟠가벼운 로딩 — LIGHT_LOADING_RE(빈 행 삭제·중복 찾기·중복 삭제) · useLight ≤1000행 · 버튼 스피너 CSS(aria-busy::after busySpin)",
          "const LIGHT_LOADING_RE = /(빈 행 삭제|중복 찾기|중복 삭제)/;" in src
          and "const useLight = !!(xl && xl.data && xl.data.length <= 1000 && LIGHT_LOADING_RE.test(String(msg || '')));" in src
          and "button[aria-busy=\"true\"]::after" in src and "animation:busySpin .7s linear infinite" in src, "")
    check("정적 ⑧ 🟡모바일 편집 안내 분기 — innerWidth <= 640에서 '한 번 탭' 짧은 문구 · PC 문구(두 번 누르면·Enter·Esc) 유지",
          "window.innerWidth <= 640" in src and "칸을 <b>한 번 탭</b>해 바로 고치세요" in src
          and "표의 칸을 <b>두 번 누르면</b>(휴대폰은 한 번 탭) 그 자리에서 바로 고칠 수 있어요. <b>Enter</b> 저장 · <b>Esc</b> 취소" in src, "")
    check("정적 ⑨ 🟡레시피 0개 접힘 바 — #recipeToggleBtn · recipe-collapsed CSS · renderRecipeBar isEmpty 분기 · 사용자 펼침 유지",
          "id=\"recipeToggleBtn\"" in src and "#recipeBar.recipe-collapsed .recipe-select" in src
          and "const isEmpty = !list.length && !recipeState.current.length;" in src
          and "bar.dataset.userExpanded !== '1'" in src, "")
    check("정적 ⑩ 🟡원본 파일 체크박스 merge-single(1개일 때 작게, 2개+ 크게) · # 열 구분선/그림자/left 여백 · 모달 딤 .80 · #xlDiffClose 44px · 모바일 탭 padding-right:30px",
          ".merge-single{font-size:11px;opacity:.55" in src
          and "mw.classList.toggle('merge-single', !(xl.srcFiles && xl.srcFiles.length > 1));" in src
          and "border-right:1px solid var(--border-strong);box-shadow:2px 0 6px rgba(0,0,0,.06)" in src
          and ".data-table td:not(.row-num),.data-table th:not(.row-num){padding-left:14px}" in src
          and "background:rgba(8,20,18,.80);" in src
          and "#xlDiffClose{min-width:44px;min-height:44px;" in src
          and "mask-image:linear-gradient(to right,#000 93%,transparent 100%);padding-right:30px}" in src, "")
    check("정적 유지 — Clarity 1011bhy1skk · GA4 G-91T2HVEFFX · canonical · FAQ/WebApplication JSON-LD · LICENSE All Rights Reserved · qa.yml 16 suites",
          '"1011bhy1skk"' in src and src.count("G-91T2HVEFFX") >= 3
          and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in src
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src
          and "all rights reserved" in lic.lower() and "MIT" not in lic.replace("LIMITED", "")
          and len(re.findall(r"run:\s*python\s+test_\w+\.py", yml)) == 16, "")
    check("문서 — README v25.5 반영(version-v25.5 또는 이후 version-v25.6 · verify_v25_5_screenrec_fixes.py · v25-5-after) · CHANGELOG '## v25.5' + v25.4 이력 유지",
          "v25.5" in readme and ("version-v25.5" in readme or "version-v25.6" in readme or "version-v25.7" in readme) and "verify_v25_5_screenrec_fixes.py" in readme
          and "v25-5-after" in readme
          and "## v25.5" in changelog and "## v25.4" in changelog
          and changelog.index("## v25.5") < changelog.index("## v25.4") < changelog.index("## v25.3"), "")


DIFF_LIST_JS = "() => document.getElementById('xlDiffList').innerText"


def browser_checks():
    server = subprocess.Popen([sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"], cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    t0 = time.time()
    while time.time() - t0 < 10:
        try:
            s = socket.create_connection(("127.0.0.1", PORT), 0.4); s.close(); break
        except OSError:
            time.sleep(0.15)
    try:
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = b.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
            pg = ctx.new_page()
            errs, perrs = [], []
            pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
            pg.on("pageerror", lambda e: perrs.append(str(e)))
            pg.on("dialog", lambda d: d.accept())
            pg.goto(URL, wait_until="load")
            pg.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            pg.wait_for_timeout(300)

            # ---------- 🔴1 식별자(전화번호) 가로 평균 차단 ----------
            rows = [["주문번호", "고객명", "연락처", "주소", "상품", "수량", "금액"]]
            phones = ["01012345678", "010-2345-6789", "01034567890", "010-4567-8901", "01056789012", "010-6789-0123", "01078901234", "010-8901-2345"]
            amounts = [38000, 24000, 15000, 52000, 31000, 47000, 26000, 19000]
            names = ["김민수", "이서연", "박지훈", "최유진", "김민수", "정하윤", "강도윤", "윤서아"]
            for i in range(8):
                rows.append([f"A-{1001+i}", names[i], phones[i], f"경기 시흥시 테스트로 {i+1}", "키보드", 1 + (i % 2), amounts[i]])
            # 완전 같은 행 하나 추가(중복 재계산 확인용)
            rows.append(list(rows[1]))
            f1 = write_xlsx("v255_identifier.xlsx", rows)
            pg.set_input_files("#xlFileInput", str(f1))
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            pg.wait_for_timeout(450)

            ids = pg.evaluate("""() => [...document.querySelectorAll('#rowCalcCols label.check')].map(l => {
              const i = l.querySelector('input');
              return { c: Number(i.getAttribute('data-rowcalc-col')), id: i.getAttribute('data-rowcalc-id') || '', checked: i.checked, text: l.textContent.replace(/\\s+/g,' ').trim() };
            })""")
            phone_col = next(x for x in ids if x["c"] == 2)
            check("🔴1 PC — 연락처(D열)에 data-rowcalc-id · '⚠ 식별자 제외' 배지 · 기본 미체크",
                  phone_col["id"] == "1" and "식별자 제외" in phone_col["text"] and phone_col["checked"] is False, phone_col)
            check("🔴1 PC — 단가·수량 없는 표에서 금액(G열) 기본 체크 · 수량(F열)은 기본 미체크(기존 v20 블랙리스트 유지)",
                  next(x for x in ids if x["c"] == 6)["checked"] is True and next(x for x in ids if x["c"] == 5)["checked"] is False, ids[:7])

            # 연락처를 수동 체크해도 계산에서 빠져야 함 (금액만 체크된 상태 + 연락처 체크)
            pg.check('#rowCalcCols input[data-rowcalc-col="2"]')
            pg.wait_for_timeout(120)
            note = pg.inner_text("#rowCalcNote")
            check("🔴1 PC — 연락처를 수동 체크하면 안내줄에 '전화번호·식별자 열 의심 1개는 체크해도 계산에서 빠집니다' 경고",
                  "전화번호·식별자 열 의심 1개" in note and "빠집니다" in note, note[-160:])
            pg.click("#rowCalcApplyBtn")
            pg.wait_for_timeout(350)
            st = pg.evaluate("""() => ({ h: window.__docHelper.xl.headers, d: window.__docHelper.xl.data.map(r => r.slice()), toast: document.getElementById('toast').textContent })""")
            avg_col = st["h"].index("평균")
            avgs = [r[avg_col] for r in st["d"]]
            nums = [v for v in avgs if isinstance(v, (int, float))]
            check("🔴1 PC — 수동 체크한 연락처(01012345678)가 평균에 섞이지 않음 — 8행 평균이 모두 금액과 같고 100만 미만(3억~5억대 0)",
                  st["h"][-1] == "평균" and len(nums) >= 8 and max(nums) < 1000000 and nums[:8] == amounts, {"avg_col": avg_col, "avgs": avgs[:9]})
            check("🔴1 PC — 완료 토스트에 '전화번호·식별자 열 1개는 계산에서 뺐어요' 안내",
                  "전화번호·식별자 열 1개는 계산에서 뺐어요" in st["toast"], st["toast"][:150])

            # 식별자 열만 체크 → 차단
            pg.click("#xlResetBtn"); pg.wait_for_timeout(150)
            pg.set_input_files("#xlFileInput", str(f1))
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            pg.wait_for_timeout(400)
            for c in (0, 1, 3, 4, 5, 6):
                cb = pg.locator(f'#rowCalcCols input[data-rowcalc-col="{c}"]')
                if cb.is_checked(): cb.uncheck()
            pg.check('#rowCalcCols input[data-rowcalc-col="2"]')
            pg.wait_for_timeout(100)
            pg.click("#rowCalcApplyBtn"); pg.wait_for_timeout(250)
            blocked = pg.evaluate("() => ({ h: window.__docHelper.xl.headers, toast: document.getElementById('toast').textContent, hlen: window.__docHelper.xl.history.length })")
            check("🔴1 PC — 전화번호·식별자 열만 체크하고 실행하면 계산을 멈추고 오류 토스트(새 열 0)",
                  "전화번호·식별자 열만 선택되어 계산을 멈췄어요" in blocked["toast"] and "평균" not in blocked["h"] and blocked["hlen"] == 0, blocked)

            # ---------- 🟠6 중복 표시 재계산 + 🔴2 확인창(정렬 로그·새 열 최소/최대·이상치) ----------
            # 같은 데이터에서 평균 1열 추가 후: 중복 찾기 → 내림차순 정렬 → 노란색 유지 + 확인창에 정렬 포함
            pg.check('#rowCalcCols input[data-rowcalc-col="6"]'); pg.wait_for_timeout(80)
            pg.click("#rowCalcApplyBtn"); pg.wait_for_timeout(350)
            pg.click("#dupFindBtn"); pg.wait_for_timeout(250)
            dup_before = pg.evaluate("() => ({ rows: document.querySelectorAll('#xlPreviewTable tr.dup-row').length, count: window.__docHelper.xl.dupCount, jump: !!document.getElementById('dupJumpBtn') })")
            check("🟠4 PC — 중복 찾기 결과에 [🔍 표에서 보기 ↑] 버튼 표시 · 노란색 중복 행 2개",
                  dup_before["jump"] and dup_before["rows"] == 2 and dup_before["count"] == 1, dup_before)
            # 표에서 보기 → 미리보기 표로 스크롤
            pg.evaluate("() => window.scrollTo(0, document.body.scrollHeight)")
            pg.wait_for_timeout(150)
            pg.click("#dupJumpBtn")
            pg.wait_for_timeout(900)
            jump_state = pg.evaluate("""() => { const tr = document.querySelector('#xlPreviewTable tr.dup-row'); if (!tr) return null; const r = tr.getBoundingClientRect(); return { top: Math.round(r.top), inView: r.top >= 0 && r.top < window.innerHeight, scrollY: Math.round(window.scrollY) }; }""")
            check("🟠4 PC — [표에서 보기 ↑] 클릭 → 첫 중복 행이 화면 안(중앙 부근)으로 자동 스크롤",
                  jump_state and jump_state["inView"] and jump_state["scrollY"] > 100, jump_state)

            # 내림차순 정렬(기본 정렬 열 = 첫 열? 금액 열 선택)
            sort_keys = pg.evaluate("() => [...document.querySelectorAll('#sortColSel option')].map(o => ({v:o.value,t:o.textContent}))")
            amt_idx = pg.evaluate("() => window.__docHelper.xl.headers.indexOf('금액')")
            pg.select_option("#sortColSel", str(amt_idx))
            pg.wait_for_timeout(100)
            pg.click("#sortDescBtn"); pg.wait_for_timeout(500)
            pg.click(".tab[data-tab='general']") if False else None
            after_sort = pg.evaluate("""() => ({ rows: document.querySelectorAll('#xlPreviewTable tr.dup-row').length, dupRows: window.__docHelper.xl.dupRows.size, dupFound: window.__docHelper.xl.dupFound,
              hist: window.__docHelper.xl.history.map(h => h.label), summary: document.getElementById('dupResult').innerText.split('\\n')[0] })""")
            check("🟠6 PC — 내림차순 정렬 후에도 노란색 중복 표시 2행 유지(자동 재계산) · 결과 박스 '노란색 2행 표시'",
                  after_sort["rows"] == 2 and after_sort["dupRows"] == 2 and "노란색 2행" in after_sort["summary"], after_sort)

            # 빈 행 삭제 후에도 중복 표시 유지 확인용 빈 행 추가는 생략 — 빈 행 삭제는 🟠7에서 샘플로 검증
            # 저장 전 확인창 영수증(모달)
            pg.click("#xlDiffPreviewBtn"); pg.wait_for_timeout(300)
            modal = pg.is_visible("#xlDiffModal")
            body = pg.inner_text("#xlDiffModalBody")
            check("🔴2 PC — 저장 전 확인창 '적용한 정리:'에 내림차순 정렬이 누락 없이 포함(실행 스택 단일 소스)",
                  modal and "적용한 정리:" in body and "내림차순 정렬" in body and "가로 평균·합계 열 추가" in body, body[-400:])
            check("🔴2 PC — 새로 생긴 '평균' 열의 최소·최대가 확인창에 표시",
                  "새 열 ‘평균’" in body and "최소 " in body and "~ 최대 " in body, body[-400:])
            # 닫기 버튼 44x44 · 배경 딤
            close_box = pg.evaluate("""() => { const b = document.getElementById('xlDiffClose').getBoundingClientRect(); const cs = getComputedStyle(document.getElementById('xlDiffModal')); return { w: Math.round(b.width), h: Math.round(b.height), bg: cs.backgroundColor }; }""")
            check("🟡11 PC — 확인창 닫기 버튼 터치 영역 44×44px 이상 · 배경 딤 rgba(8,20,18,.80)",
                  close_box["w"] >= 44 and close_box["h"] >= 44 and "0.8" in close_box["bg"], close_box)
            pg.click("#xlDiffClose"); pg.wait_for_timeout(150)

            # 이상치 경고: 금액(최대 100) 대비 새 열 값이 100배 이상인 표
            rows2 = [["상품", "금액", "건수"], ["사과", 100, 500000], ["배", 90, 600000], ["감", 80, 700000]]
            f2 = write_xlsx("v255_outlier.xlsx", rows2)
            pg.click("#xlResetBtn"); pg.wait_for_timeout(150)
            pg.set_input_files("#xlFileInput", str(f2))
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            pg.wait_for_timeout(400)
            # 금액만 빼고 건수만 체크해서 평균 생성
            pg.locator('#rowCalcCols input[data-rowcalc-col="1"]').uncheck()
            pg.check('#rowCalcCols input[data-rowcalc-col="2"]'); pg.wait_for_timeout(100)
            pg.click("#rowCalcApplyBtn"); pg.wait_for_timeout(350)
            dl2 = pg.inner_text("#xlDiffList") if pg.locator("#xlDiffList").count() else ""
            check("🔴2 PC — 새 열 최댓값이 원래 금액 최댓값의 100배 이상이면 '⚠️ 이상치 의심' 경고 표시",
                  "⚠️ 이상치 의심" in dl2 and "새 열 ‘평균’" in dl2 and "700,000" in dl2, dl2[-300:])

            # ---------- 🔴3 열 계산기 기본 비움 ----------
            pg.click("#xlResetBtn"); pg.wait_for_timeout(150)
            rows3 = [["상품", "금액", "수량"], ["사과", 3000, 5], ["배", 4000, 3], ["포도", 5000, 2]]
            f3 = write_xlsx("v255_nounit.xlsx", rows3)
            pg.set_input_files("#xlFileInput", str(f3))
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            pg.wait_for_timeout(400)
            cc = pg.evaluate("""() => ({ a: document.getElementById('colCalcASel').value, b: document.getElementById('colCalcBSel').value,
              note: document.getElementById('colCalcNote').textContent, opts: [...document.querySelectorAll('#colCalcASel option')].map(o => o.textContent) })""")
            check("🔴3 PC — 헤더에 '단가'가 없으면 A·B 열을 자동 매칭하지 않고 비워 둠('— 열을 선택하세요 —') · 안내 1줄",
                  cc["a"] == "" and cc["b"] == "" and "— 열을 선택하세요 —" in cc["opts"] and "단가" in cc["note"] and "직접 골라" in cc["note"], cc)
            before_hist = pg.evaluate("() => window.__docHelper.xl.history.length")
            pg.click("#colCalcApplyBtn"); pg.wait_for_timeout(250)
            cc_run = pg.evaluate("() => ({ toast: document.getElementById('toast').textContent, h: window.__docHelper.xl.headers, hist: window.__docHelper.xl.history.length })")
            check("🔴3 PC — 빈 선택 그대로 [열 계산 실행] → '계산할 두 열을 골라 주세요' 오류 · 새 열/기록 0(금액×수량 과대계산 차단)",
                  "계산할 두 열을 골라 주세요" in cc_run["toast"] and cc_run["h"] == ["상품", "금액", "수량"] and cc_run["hist"] == before_hist, cc_run)
            # 단가가 있는 표 → 자동 매칭 유지
            pg.click("#xlResetBtn"); pg.wait_for_timeout(150)
            rows4 = [["상품", "단가", "수량"], ["사과", 1000, 5], ["배", 2000, 3]]
            f4 = write_xlsx("v255_unitprice.xlsx", rows4)
            pg.set_input_files("#xlFileInput", str(f4))
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            pg.wait_for_timeout(400)
            cc2 = pg.evaluate("() => ({ a: document.getElementById('colCalcASel').value, b: document.getElementById('colCalcBSel').value, note: document.getElementById('colCalcNote').textContent })")
            check("🔴3 PC — '단가' 헤더가 있으면 기존처럼 단가(A=1)·수량(B=2) 자동 선택 + '단가×수량' 안내",
                  cc2["a"] == "1" and cc2["b"] == "2" and "단가×수량" in cc2["note"], cc2)

            # ---------- 🟠5 토스트 상단·2초·탭 닫힘 ----------
            pg.click("#xlTrimBtn"); pg.wait_for_timeout(80)
            t1 = pg.evaluate("""() => { const t = document.getElementById('toast'); const cs = getComputedStyle(t); const r = t.getBoundingClientRect();
              return { cls: t.className, top: Math.round(r.top), bottom: Math.round(r.bottom), cssTop: cs.top, cssBottom: cs.bottom, pe: cs.pointerEvents, vh: window.innerHeight, shown: t.classList.contains('toast-show') }; }""")
            check("🟠5 PC — 토스트가 화면 위쪽(헤더 아래, top ≈ 76px · 화면 아래 절반에 없음)에 표시 · pointer-events:none 유지",
                  t1["shown"] and t1["cssTop"] == "76px" and 60 <= t1["top"] <= 110 and t1["bottom"] < t1["vh"] / 2 and t1["pe"] == "none", t1)
            pg.wait_for_timeout(2600)
            t2 = pg.evaluate("() => document.getElementById('toast').classList.contains('toast-show')")
            check("🟠5 PC — 2초 뒤 자동 닫힘(toast-show 제거)", t2 is False, t2)
            pg.click("#xlTrimBtn"); pg.wait_for_timeout(80)
            pg.evaluate("() => document.body.dispatchEvent(new PointerEvent('pointerdown', { bubbles: true }))")
            pg.wait_for_timeout(60)
            t3 = pg.evaluate("() => document.getElementById('toast').classList.contains('toast-show')")
            check("🟠5 PC — 토스트가 뜬 상태에서 탭(pointerdown) 하면 즉시 닫힘", t3 is False, t3)

            # ---------- 🟠7 가벼운 로딩 (샘플 14행) ----------
            pg.click("#xlResetBtn") if False else None
            pg.evaluate("() => { const b = document.getElementById('xlResetBtn'); if (b) b.click(); }")
            pg.wait_for_timeout(250)
            pg.evaluate("() => { window.__confirm = () => true; }")
            pg.click("#xlSampleBtn"); pg.wait_for_timeout(500)
            pg.evaluate("() => { window.__sawOverlay = false; }")
            pg.click("#xlBlankRowsBtn"); pg.wait_for_timeout(30)
            light = pg.evaluate("""() => ({ overlayHidden: document.getElementById('xlBusyOverlay').hidden, busy: document.getElementById('xlBlankRowsBtn').getAttribute('aria-busy'), rows: window.__docHelper.xl.data.length, toast: document.getElementById('toast').textContent })""")
            check("🟠7 PC — 샘플 14행 [빈 행 삭제]는 전체 차단 모달 없이 버튼 스피너(aria-busy)만 · 즉시 처리(14→12행)",
                  light["overlayHidden"] is True and light["busy"] == "true" and light["rows"] == 12 and "빈 행 2개" in light["toast"], light)
            pg.wait_for_timeout(320)
            busy_after = pg.evaluate("() => document.getElementById('xlBlankRowsBtn').getAttribute('aria-busy')")
            check("🟠7 PC — 버튼 스피너(aria-busy)는 잠시 뒤 원복", busy_after is None, busy_after)
            # 정렬은 기존 전체 오버레이 유지 (v25.2 검증과 충돌 없음)
            pg.select_option("#sortColSel", "4") if False else None
            pg.click("#sortDescBtn"); pg.wait_for_timeout(20)
            full_ov = pg.evaluate("() => document.getElementById('xlBusyOverlay').hidden")
            pg.wait_for_timeout(400)
            check("🟠7 PC — 정렬(기존 검증 대상)은 지금처럼 전체 로딩 오버레이 유지", full_ov is False, full_ov)

            # ---------- 🟡9 원본 파일 체크박스 merge-single (PC, 1개 파일) ----------
            pg.click("#xlResetBtn") if False else None
            pg.evaluate("() => { window.confirm = () => true; document.getElementById('xlResetBtn').click(); }")
            pg.wait_for_timeout(250)
            pg.set_input_files("#xlFileInput", str(f4)); pg.wait_for_timeout(400)
            ms1 = pg.evaluate("() => ({ cls: document.getElementById('xlMergeOrigWrap').className, fs: getComputedStyle(document.getElementById('xlMergeOrigWrap')).fontSize })")
            check("🟡10 PC — 파일 1개일 때 '원본 파일' 체크박스는 merge-single(작게) · 존재·checked 유지",
                  "merge-single" in ms1["cls"] and ms1["fs"] == "11px", ms1)
            f4b = write_xlsx("v255_unitprice_b.xlsx", [["상품", "단가", "수량"], ["포도", 3000, 2]])
            pg.set_input_files("#xlFileInput", [str(f4), str(f4b)])
            pg.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=15000)
            pg.wait_for_timeout(350)
            ms2 = pg.evaluate("() => ({ cls: document.getElementById('xlMergeOrigWrap').className, fs: getComputedStyle(document.getElementById('xlMergeOrigWrap')).fontSize, chk: document.getElementById('xlMergeOrigChk').checked })")
            check("🟡10 PC — 파일 2개를 합치면 merge-single 해제(크게) · 체크 상태 유지",
                  "merge-single" not in ms2["cls"] and ms2["fs"] == "12.5px" and ms2["chk"] is True, ms2)

            check("PC — 콘솔 오류 0 · pageerror 0", len([e for e in errs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(perrs) == 0, (errs[:2], perrs[:2]))
            ctx.close()

            # ---------- 모바일 390×844 ----------
            ctx2 = b.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", is_mobile=True, has_touch=True, device_scale_factor=2)
            mp = ctx2.new_page()
            merrs, mperrs = [], []
            mp.on("console", lambda m: merrs.append(m.text) if m.type == "error" else None)
            mp.on("pageerror", lambda e: mperrs.append(str(e)))
            mp.goto(URL, wait_until="load")
            mp.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            mp.wait_for_timeout(300)
            mp.click("#xlSampleBtn")
            mp.wait_for_function("() => !document.getElementById('workView').hidden", timeout=10000)
            mp.wait_for_timeout(450)

            hint = mp.evaluate("() => document.getElementById('xlEditHint').textContent")
            check("🟡8 모바일 — 편집 안내가 '한 번 탭' 짧은 문구 · Esc·두 번 누르면 없음",
                  "한 번 탭" in hint and "Esc" not in hint and "두 번" not in hint, hint)

            rc = mp.evaluate("""() => { const bar = document.getElementById('recipeBar'); const r = bar.getBoundingClientRect(); const t = document.getElementById('recipeToggleBtn');
              const tr = t.getBoundingClientRect(); return { collapsed: bar.classList.contains('recipe-collapsed'), h: Math.round(r.height), toggleShown: tr.width > 0 && tr.height > 0, toggleText: t.textContent,
                runVis: document.getElementById('recipeRunBtn').getBoundingClientRect().height, noteVis: document.getElementById('recipeStepsNote').getBoundingClientRect().height }; }""")
            check("🟡9 모바일 — 레시피 0개일 때 접힘 바(recipe-collapsed) · [저장한 레시피 없음 · 펼치기] 버튼 표시 · 비활성 버튼·안내는 접힘",
                  rc["collapsed"] and rc["toggleShown"] and "저장한 레시피 없음 · 펼치기" in rc["toggleText"] and rc["runVis"] < 5 and rc["noteVis"] < 5 and rc["h"] < 280, rc)
            mp.click("#recipeToggleBtn"); mp.wait_for_timeout(200)
            rc2 = mp.evaluate("() => ({ collapsed: document.getElementById('recipeBar').classList.contains('recipe-collapsed'), runH: Math.round(document.getElementById('recipeRunBtn').getBoundingClientRect().height), toggle: document.getElementById('recipeToggleBtn').textContent })")
            check("🟡9 모바일 — [펼치기] 탭 → 접힘 해제 · 비활성 버튼 다시 보임 · 토글 '접기'",
                  rc2["collapsed"] is False and rc2["runH"] >= 30 and rc2["toggle"] == "접기", rc2)
            mp.click("#recipeToggleBtn"); mp.wait_for_timeout(200)
            mp.click("#xlTrimBtn"); mp.wait_for_timeout(400)
            rc3 = mp.evaluate("() => ({ collapsed: document.getElementById('recipeBar').classList.contains('recipe-collapsed'), cur: window.__docHelper.recipeState.current.length })")
            check("🟡9 모바일 — 정리 작업을 1개라도 하면 기록된 단계가 보이도록 자동 펼침",
                  rc3["collapsed"] is False and rc3["cur"] >= 1, rc3)

            # 모바일 토스트 top 58
            mp.click("#xlTrimBtn"); mp.wait_for_timeout(80)
            mt = mp.evaluate("""() => { const t = document.getElementById('toast'); const r = t.getBoundingClientRect(); return { top: Math.round(r.top), bottom: Math.round(r.bottom), shown: t.classList.contains('toast-show'), vh: window.innerHeight }; }""")
            check("🟠5 모바일 — 토스트가 상단(헤더 아래 top ≈ 58px · 화면 아래 절반 아님)에 표시",
                  mt["shown"] and 45 <= mt["top"] <= 85 and mt["bottom"] < mt["vh"] / 2, mt)

            # 모바일 원본 파일 merge-single (샘플=1파일)
            ms3 = mp.evaluate("() => ({ cls: document.getElementById('xlMergeOrigWrap').className, op: getComputedStyle(document.getElementById('xlMergeOrigWrap')).opacity })")
            check("🟡10 모바일 — 파일 1개(샘플)일 때 '원본 파일' 체크박스는 merge-single로 작게(투명도 .55) · 가로 스크롤 0",
                  "merge-single" in ms3["cls"] and ms3["op"] == "0.55" and mp.evaluate("() => document.documentElement.scrollWidth - document.documentElement.clientWidth") == 0, ms3)

            # 모바일 모달 닫기 44px + 딤
            mp.evaluate("() => window.__docHelper.xlOpenDiffModal('xlsx')")
            mp.wait_for_timeout(200)
            mm = mp.evaluate("""() => { const b = document.getElementById('xlDiffClose').getBoundingClientRect(); const cs = getComputedStyle(document.getElementById('xlDiffModal')); return { w: Math.round(b.width), h: Math.round(b.height), bg: cs.backgroundColor, vis: !document.getElementById('xlDiffModal').hidden }; }""")
            check("🟡11 모바일 — 확인창 닫기 버튼 44×44px 이상 · 배경 딤 .80",
                  mm["vis"] and mm["w"] >= 44 and mm["h"] >= 44 and "0.8" in mm["bg"], mm)
            mp.click("#xlDiffClose"); mp.wait_for_timeout(150)

            # 모바일 탭 › 겹침 완화: 탭바 오른쪽 padding 30px 확보
            tb = mp.evaluate("() => { const t = document.querySelector('.tabbar'); const cs = getComputedStyle(t); const more = document.getElementById('xlTabMore').getBoundingClientRect(); const tbr = t.getBoundingClientRect(); return { pr: cs.paddingRight, moreL: Math.round(more.left), moreR: Math.round(more.right), tbR: Math.round(tbr.right), overflow: document.documentElement.scrollWidth - document.documentElement.clientWidth }; }")
            check("🟡11 모바일 — 탭바 오른쪽 padding 30px로 › 힌트가 글자 위를 덮지 않게 확보 · overflow 0",
                  tb["pr"] == "30px" and tb["moreR"] <= tb["tbR"] + 1 and tb["overflow"] == 0, tb)

            check("모바일 — 콘솔 오류 0 · pageerror 0", len([e for e in merrs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(mperrs) == 0, (merrs[:2], mperrs[:2]))
            ctx2.close()
            b.close()
    finally:
        server.terminate()


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== v25.5 화면녹화 분석 수정 검증: {passed}/{len(results)} PASS =====")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
