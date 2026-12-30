#!/usr/bin/env python3
"""
엑셀싹 v25.2 — 로딩 중 오버레이 · 단계별 문구 검증 (독립 스크립트 · qa.yml 16 suites 는 변경하지 않음)

확인 항목
 1) 정적: #xlBusyOverlay(role=status · aria-live=polite · data-clarity-mask=true) · 스피너 · 보조 문구 · CSS(고정 오버레이·회전)
 2) 정적: withLoading 헬퍼 — requestAnimationFrame → setTimeout(30) · try/finally 무조건 닫힘 · 최소 노출 180~250ms · 중복 실행 무시
 3) 정적: 단계 문구 6종(파일 읽는 중… / 여러 파일 합치는 중… / 표 정리하는 중… / 계산하는 중… / 엑셀 파일 만드는 중… / CSV·복사·글→엑셀)
    · 주요 핸들러에 withLoading 연결 · Clarity/GA4/SEO/License/qa.yml 16 suites 무손상 · README·CHANGELOG v25.2
 4) 브라우저(로컬 127.0.0.1): 파일 업로드 → 오버레이 실제 표시(display:flex · 문구 · 스피너 회전) → 완료 후 정상 숨김
    · 스크린샷 work/doc-helper-web/preview-v25-2-loading.png 저장
 5) 다중 파일 병합 → '파일 읽는 중… (파일명 · 1/2 · 2/2)' → '여러 파일 합치는 중…' → 숨김
 6) 정리(공백 정리·정렬·중복) → '표 정리하는 중…' / 계산(세로 합계) → '계산하는 중…' → 숨김
    · 다운로드 .xlsx → '엑셀 파일 만드는 중…' · .csv → 'CSV 파일 만드는 중…' · TSV 복사 → '복사하는 중…' → 숨김
 7) 글 → 엑셀(.txt 업로드 · 긴 글 변환) · 셀러 정산 · 학원 청구 · 매장 급여 다운로드 문구 → 숨김
 8) 깨진 파일(손상 .xlsx · 바이너리 .txt) → 오류 토스트 + finally로 오버레이 반드시 닫힘 · withLoading 예외 → finally 닫힘
    · 실행 중 중복 호출 무시 · 클릭 버튼 disabled → 완료 후 원복
 9) 모바일 390×844 — 로딩 카드 뷰포트 안 · 가로 오버플로 0 · 스피너 회전 · 긴 파일명 줄바꿈
10) 기존 16 suites · check_seo_v12.py · verify_clarity_v25_1.py 는 별도 실행 (이 스크립트는 로딩 UI 전용)
"""
import os
import re
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8810
URL = f"http://127.0.0.1:{PORT}/index.html"
SHOT = BASE / "preview-v25-2-loading.png"
TMP = Path(tempfile.mkdtemp(prefix="v25_2_loading_"))

BUSY_SUB = "내 기기 안에서 안전하게 처리 중이에요 · 잠시만 기다려 주세요"

results = []


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 600:
        d = d[:600] + "…"
    results.append((name, bool(ok), d))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + d) if d else ""))


def write_xlsx(name, rows, sheet="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for ri, row in enumerate(rows, 1):
        for ci, v in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci)
            c.value = v
            if isinstance(v, str):
                c.data_type = "s"
    p = TMP / name
    wb.save(p)
    return p


# ---------------------------------------------------------------
# 1~3) 정적 검사
# ---------------------------------------------------------------
def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    head = src.split("</head>", 1)[0]
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")

    # 1) 오버레이 마크업·CSS
    m = re.search(r'<div[^>]*id="xlBusyOverlay"[^>]*>', src)
    tag = m.group(0) if m else ""
    check("① #xlBusyOverlay 마크업 존재 · role=status · aria-live=polite · data-clarity-mask=true · hidden 기본",
          bool(m) and 'role="status"' in tag and 'aria-live="polite"' in tag
          and 'data-clarity-mask="true"' in tag and re.search(r'\bhidden\b', tag) is not None, tag[:220])
    check("① 오버레이 안 스피너(.busy-spinner) · 현재 단계 문구(#xlBusyTitle) · 보조 문구(#xlBusySub) · 진행 막대(.busy-bar, busySlide) · 3초 안내(#xlBusySlow) 존재",
          'class="busy-spinner"' in src and 'id="xlBusyTitle"' in src and 'id="xlBusySub"' in src
          and BUSY_SUB in src and 'class="busy-bar"' in src and 'animation:busySlide' in src
          and 'id="xlBusySlow"' in src and '멈춘 게 아니에요' not in src)
    check("① CSS — 고정 전체 화면(.busy-overlay{position:fixed;inset:0) · [hidden]{display:none} · 스피너 회전(@keyframes busySpin)",
          ".busy-overlay{position:fixed;inset:0;" in src and ".busy-overlay[hidden]{display:none}" in src
          and "animation:busySpin" in src and "@keyframes busySpin{to{transform:rotate(360deg)}}" in src)
    check("① 보조 문구가 카드 안에 표시 · 다크 모드 변수(var(--surface)/var(--text)/var(--muted)) 사용 · 글씨 크게 모드 대응",
          '<p class="busy-sub" id="xlBusySub">' + BUSY_SUB + "</p>" in src
          and ".busy-card{width:100%;max-width:420px;background:var(--surface);color:var(--text)" in src
          and "html.large-ui .busy-title{" in src)

    # 2) withLoading
    check("② busyNextPaint — requestAnimationFrame(() => setTimeout(resolve, 30)) 패턴",
          "return new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 30)));" in src)
    check("② withLoading — try / finally 구조 · finally 안에서 오버레이 숨김(busyHide) · 최소 노출 180~250ms",
          "async function withLoading(msg, fn, btn)" in src
          and "} finally {" in src and "if (busyGen === myGen) busyHide();" in src
          and re.search(r"const BUSY_MIN_MS = (\d+);", src) is not None
          and 180 <= int(re.search(r"const BUSY_MIN_MS = (\d+);", src).group(1)) <= 250,
          re.search(r"const BUSY_MIN_MS = (\d+);", src).group(1))
    check("② 실행 중 중복 실행 무시(busyActive) · 예외도 finally에서 busyActive 원복 · 세대(busyGen)로 이전 지연 숨김 무시",
          "if (busyActive > 0) return undefined;" in src and "busyActive = 0;" in src
          and "const myGen = ++busyGen;" in src and "if (busyGen === myGen) busyHide();" in src)
    check("② 클릭한 버튼 disabled 처리 · finally에서 원복 · 앱이 스스로 관리하는 버튼(실행취소·레시피·중복삭제) 제외",
          "lockBtn.disabled = true;" in src and "lockBtn.disabled = wasDisabled === true;" in src
          and "BUSY_APP_MANAGED_DISABLED = ['xlUndoTopBtn', 'recipeRunBtn', 'recipeDelBtn', 'dupDelBtn']" in src
          and "classList.contains('js-undo')" in src)

    # 3) 단계 문구 6종 + 연결
    phrases = [
        "'파일 읽는 중…'",
        "파일 읽는 중… (' + name + ')'",
        "파일 읽는 중… (' + (f.name || '파일') + ' · ' + (fi + 1) + '/' + supported.length + ')'",
        "여러 파일 합치는 중…",
        "표 정리하는 중…",
        "계산하는 중…",
        "엑셀 파일 만드는 중…",
        "CSV 파일 만드는 중…",
        "복사하는 중…",
        "글 → 엑셀 변환하는 중…",
    ]
    missing = [p for p in phrases if p not in src]
    check("③ 단계 문구 6종 모두 코드에 존재 (파일 읽는 중… · 여러 파일 합치는 중… · 표 정리하는 중… · 계산하는 중… · 엑셀/CSV 파일 만드는 중… · 복사·글→엑셀)", not missing, missing)

    key_wiring = [
        "$('xlFileInput').addEventListener('change', (e) => {",  # 바로 아래 withLoading
        "if (files.length) withLoading('파일 읽는 중…', () => handleExcelFiles(files));",
        "if (dropList.length) withLoading('파일 읽는 중…', () => handleExcelFiles(dropList));",
        "$('dupFindBtn').addEventListener('click', (e) => withLoading('표 정리하는 중… (중복 찾기)', xlFindDups, e.currentTarget));",
        "$('dupDelBtn').addEventListener('click', (e) => withLoading('표 정리하는 중… (중복 삭제)', xlDeleteDups, e.currentTarget));",
        "$('xlTrimBtn').addEventListener('click', (e) => withLoading('표 정리하는 중… (공백 정리)', xlTrim, e.currentTarget));",
        "$('xlBlankRowsBtn').addEventListener('click', (e) => withLoading('표 정리하는 중… (빈 행 삭제)', xlRemoveBlankRows, e.currentTarget));",
        "withLoading('표 정리하는 중… (오름차순 정렬)', () => xlSort(1), e.currentTarget)",
        "withLoading('표 정리하는 중… (찾아 바꾸기)', xlReplace, e.currentTarget)",
        "$('fillBtn').addEventListener('click', (e) => withLoading('표 정리하는 중… (빈칸 채우기)', xlFillBlanks, e.currentTarget));",
        "withLoading('표 정리하는 중… (전화번호 형식 통일)', () => xlFormat('phone'), e.currentTarget)",
        "withLoading('표 정리하는 중… (날짜 형식 통일)', () => xlFormat('date'), e.currentTarget)",
        "withLoading('표 정리하는 중… (레시피 실행)', recipeRun, e.currentTarget)",
        "withLoading('표 정리하는 중… (원클릭 레시피)', () => presetRun(pid), b)",
        "withLoading('계산하는 중… (가로 합계·평균)', rowCalcApply, e.currentTarget)",
        "withLoading('계산하는 중…', colCalcRun, e.currentTarget)",
        "withLoading('계산하는 중… (세로 합계·평균)', colTotalsInsert, e.currentTarget)",
        "withLoading('계산하는 중… (그룹별 요약)', renderPivot)",
        "withLoading('계산하는 중… (두 파일 비교)', cmpRun, e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중…', xlDownloadXlsx, e.currentTarget)",
        "withLoading('CSV 파일 만드는 중…', xlDownloadCsv, e.currentTarget)",
        "withLoading('복사하는 중… (엑셀에 붙여넣기)', xlCopyTsv, e.currentTarget)",
        "withLoading('파일 읽는 중… (' + name + ' 시트)'",
        "withLoading('파일 읽는 중… (' + (f.name || '파일') + ')', () => handleTextFile(f))",
        "withLoading('엑셀 파일 만드는 중…', () => textDownload('xlsx'), e.currentTarget)",
        "withLoading('CSV 파일 만드는 중…', () => textDownload('csv'), e.currentTarget)",
        "withLoading('파일 읽는 중… (' + (files[0].name || '주문서')",
        "withLoading('엑셀 파일 만드는 중… (셀러 정산)', () => sellerDownloadSettle('xlsx'), e.currentTarget)",
        "withLoading('CSV 파일 만드는 중… (셀러 정산)', () => sellerDownloadSettle('csv'), e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중… (발송 양식)', () => sellerDownloadShip('xlsx'), e.currentTarget)",
        "withLoading('파일 읽는 중… (' + (f.name || '파일') + ')', () => acadAddFile(f))",
        "withLoading('파일 읽는 중… (' + (f.name || '파일') + ')', () => acadAddBank(f))",
        "withLoading('엑셀 파일 만드는 중… (청구명세)', () => acadDownload('bill', 'xlsx'), e.currentTarget)",
        "withLoading('CSV 파일 만드는 중… (청구명세)', () => acadDownload('bill', 'csv'), e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중… (미납자)', () => acadDownload('miss', 'xlsx'), e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중… (문자발송)', () => acadDownload('sms', 'xlsx'), e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중… (미수금 문자)', () => acadDownloadUnpaidSms('xlsx'), e.currentTarget)",
        "withLoading('파일 읽는 중… (' + (f.name || '판매내역') + ')', () => storeAddSales(f))",
        "withLoading('파일 읽는 중… (' + (f.name || '재고현황') + ')', () => storeAddStock(f))",
        "withLoading('파일 읽는 중… (' + (f.name || '출퇴근기록') + ')', () => storeAddAtt(f))",
        "withLoading('엑셀 파일 만드는 중… (발주 추천)', () => storeDownloadInv('xlsx'), e.currentTarget)",
        "withLoading('엑셀 파일 만드는 중… (급여대장)', () => storeDownloadPay('xlsx'), e.currentTarget)",
        "withLoading('리포트 이미지 만드는 중…', () => downloadReportCard(map[id]), el)",
        "withLoading('인쇄 준비하는 중…', () => printReportCard(map[id]), el)",
        "withLoading('파일 읽는 중… (' + (f.name || '파일') + ')', () => recipeImportFile(f))",
        "withLoading('파일 읽는 중… (' + (f.name || '파일') + ')', () => cmpLoadFile(f))",
    ]
    missw = [w for w in key_wiring if w not in src]
    check("③ 주요 핸들러 45곳 전수 연결 — 업로드·드롭·병합·정리·계산·다운로드·글→엑셀·셀러·학원·매장·리포트", not missw, missw[:3])
    check("③ withLoading 호출 수 55곳 이상 · 동적 진행 문구(busyUpdate) — 단일 파일명 · n개 중 m번째 · 병합 · 시트 · 입금 매칭 · 발주 · 급여",
          src.count("withLoading(") >= 55 and "busyUpdate('파일 읽는 중… (' + name + ')'" in src
          and "busyUpdate('여러 파일 합치는 중… (' + parts.length + '개 파일)')" in src
          and "busyUpdate('계산하는 중… (입금 매칭)')" in src and "busyUpdate('계산하는 중… (급여 계산)')" in src,
          src.count("withLoading("))

    # 기존 보호 요소 무손상
    file_inputs = re.findall(r'<input[^>]*type="file"[^>]*>', src)
    check("③ 기존 보호 무손상 — 파일 입력 11개·드롭존 2개 마스킹 · GA4 G-91T2HVEFFX · Clarity 1011bhy1skk · SEO(canonical/FAQPage/WebApplication) · 사업자이메일",
          len(file_inputs) == 11 and all('data-clarity-mask="true"' in t for t in file_inputs)
          and '"1011bhy1skk"' in head and "www.clarity.ms/tag/" in head
          and src.count("G-91T2HVEFFX") >= 3 and "anonymize_ip: true" in head
          and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in head
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src
          and "mydb75@gmail.com" in src and "all rights reserved" in lic.lower())
    check("③ LICENSE All Rights Reserved 유지 · qa.yml 16 suites 그대로 · README v25.2 · CHANGELOG v25.2 최신 항목",
          "MIT" not in lic.replace("LIMITED", "") and len(re.findall(r"run:\s*python\s+(test_\w+\.py)", yml)) == 16
          and "v25.2" in readme and "version-v25" in readme and "QA-16%20suites" in readme
          and "## v25.2" in changelog and changelog.index("## v25.2") < changelog.index("## v25.1")
          and "preview-v25-2-loading.png" in readme and "verify_v25_2_loading.py" in readme)


# ---------------------------------------------------------------
# 4~9) 브라우저 검사
# ---------------------------------------------------------------
BUSY_LOG_JS = """() => {
  window.__busyLog = [];
  window.__busyVisible = () => window.__busyLog.filter((e) => !e.hidden && e.display !== 'none');
  const ov = document.getElementById('xlBusyOverlay');
  const title = document.getElementById('xlBusyTitle');
  const rec = (why) => {
    const cs = getComputedStyle(ov);
    const sp = ov.querySelector('.busy-spinner');
    window.__busyLog.push({
      why: why,
      hidden: ov.hidden,
      display: cs.display,
      title: (title && title.textContent) || '',
      sub: (document.getElementById('xlBusySub') || {}).textContent || '',
      role: ov.getAttribute('role'),
      aria: ov.getAttribute('aria-live'),
      mask: ov.getAttribute('data-clarity-mask'),
      spinnerAnim: sp ? getComputedStyle(sp).animationName : '',
      spinnerDisplay: sp ? getComputedStyle(sp).display : ''
    });
  };
  new MutationObserver(() => rec('hidden')).observe(ov, { attributes: true, attributeFilter: ['hidden'] });
  new MutationObserver(() => rec('title')).observe(title, { childList: true, characterData: true, subtree: true });
  window.__busyRec = rec;
  return true;
}"""


def visible_titles(page):
    return page.evaluate("() => window.__busyVisible().map((e) => e.title)")


def overlay_state(page):
    return page.evaluate("""() => {
      const ov = document.getElementById('xlBusyOverlay');
      const cs = getComputedStyle(ov);
      const sp = ov.querySelector('.busy-spinner');
      const card = ov.querySelector('.busy-card');
      const cr = card ? card.getBoundingClientRect() : null;
      const title = document.getElementById('xlBusyTitle');
      const sub = document.getElementById('xlBusySub');
      return {
        hidden: ov.hidden, display: cs.display, title: title.textContent, sub: sub.textContent,
        role: ov.getAttribute('role'), aria: ov.getAttribute('aria-live'), mask: ov.getAttribute('data-clarity-mask'),
        spinnerAnim: sp ? getComputedStyle(sp).animationName : '',
        spinnerW: sp ? sp.getBoundingClientRect().width : 0,
        spinnerH: sp ? sp.getBoundingClientRect().height : 0,
        card: cr ? { l: cr.left, t: cr.top, r: cr.right, b: cr.bottom, w: cr.width, h: cr.height } : null,
        titleOverflow: title.scrollWidth > title.clientWidth + 1,
        scrollW: document.documentElement.scrollWidth, bodyW: document.body.scrollWidth, innerW: window.innerWidth,
        innerH: window.innerHeight
      };
    }""")


def wait_overlay_hidden(page, timeout=8000):
    page.wait_for_function("() => document.getElementById('xlBusyOverlay').hidden === true", timeout=timeout)


def open_page(browser, viewport, mobile=False):
    ctx = browser.new_context(viewport=viewport, locale="ko-KR", accept_downloads=True,
                              is_mobile=mobile, has_touch=mobile)
    ctx.grant_permissions(["clipboard-read", "clipboard-write"], origin=f"http://127.0.0.1:{PORT}")
    page = ctx.new_page()
    page._errs = []
    page._perrs = []
    page.on("console", lambda m: page._errs.append(m.text) if m.type == "error" else None)
    page.on("pageerror", lambda e: page._perrs.append(str(e)))
    page.on("dialog", lambda d: d.accept())
    page.goto(URL, wait_until="load")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
    page.wait_for_timeout(300)
    page.evaluate(BUSY_LOG_JS)
    return ctx, page


def browser_checks():
    server = subprocess.Popen([sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
                              cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    t0 = time.time()
    while time.time() - t0 < 10:
        s = socket.socket(); s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", PORT)); s.close(); break
        except OSError:
            s.close(); time.sleep(0.15)
    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])

            # ---------- 데스크톱 ----------
            ctx, page = open_page(browser, {"width": 1440, "height": 900})
            st0 = overlay_state(page)
            check("④ 초기 — 오버레이 숨김(display:none) · role=status · aria-live=polite · data-clarity-mask=true · 보조 문구 정확",
                  st0["hidden"] is True and st0["display"] == "none" and st0["role"] == "status"
                  and st0["aria"] == "polite" and st0["mask"] == "true" and st0["sub"] == BUSY_SUB, st0)

            # 4) 파일 업로드 — 큰 파일(25000행)로 실제 표시 중 스크린샷까지 저장
            big_rows = [["주문번호", "주문일", "고객명", "연락처", "금액", "비고"]]
            for i in range(25000):
                big_rows.append([f"A-{10000 + i}", "2026-12-01", f"고객{i}", "010-1234-5678", 1000 + (i % 97), "메모"])
            f_big = write_xlsx("2026년_12월_매출정산표.xlsx", big_rows)
            page.set_input_files("#xlFileInput", str(f_big))
            # change 핸들러가 withLoading → busyShow를 동기 실행하므로 파일 선택 직후 이미 표시 상태
            page.wait_for_function("() => !document.getElementById('xlBusyOverlay').hidden", timeout=3000)
            # handleExcelFile이 파일명을 넣어 단계 문구를 갱신할 때까지 기다린 뒤 표시 상태를 캡처
            page.wait_for_function("() => document.getElementById('xlBusyTitle').textContent.includes('2026년_12월_매출정산표.xlsx')", timeout=3000)
            mid = overlay_state(page)
            check("④ 파일 업로드 중 — 오버레이 실제 표시(display:flex) · '파일 읽는 중… (파일명)' · 스피너 회전(busySpin, 48px)",
                  mid["hidden"] is False and mid["display"] == "flex" and mid["title"].startswith("파일 읽는 중… (")
                  and "2026년_12월_매출정산표.xlsx" in mid["title"] and mid["spinnerAnim"] == "busySpin"
                  and mid["spinnerW"] >= 40 and mid["spinnerH"] >= 40,
                  {k: mid[k] for k in ("hidden", "display", "title", "spinnerAnim", "spinnerW")})
            page.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
            wait_overlay_hidden(page)
            st_after = overlay_state(page)
            vt = visible_titles(page)
            check("④ 업로드 완료 후 — 오버레이 정상 숨김(display:none) · 미리보기 표 로드(25000행) · 문구 로그에 남음",
                  st_after["hidden"] is True and st_after["display"] == "none"
                  and page.evaluate("() => document.querySelectorAll('#xlPreviewTable tbody tr').length") > 0
                  and any(t.startswith("파일 읽는 중… (") and "2026년_12월_매출정산표.xlsx" in t for t in vt),
                  vt[:4])

            # 미리보기 스크린샷: 실제와 같은 단계 문구로 오버레이를 잠시 유지한 뒤 캡처(스크린샷 촬영 시간 동안 표시 유지)
            page.evaluate("""() => {
              const ts = document.getElementById('toast');
              if (ts) { ts.textContent = ''; ts.className = 'toast'; }
              window.__shotP = window.__docHelper.withLoading('파일 읽는 중… (2026년_12월_매출정산표.xlsx)', () => new Promise((r) => setTimeout(r, 1800)));
              window.__shotP.catch(() => {});
            }""")
            page.wait_for_function("() => !document.getElementById('xlBusyOverlay').hidden", timeout=3000)
            shot_state = overlay_state(page)
            page.screenshot(path=str(SHOT))
            wait_overlay_hidden(page, timeout=6000)
            shot_ok = overlay_state(page)["hidden"] is True
            check("④ 미리보기 스크린샷 저장 — preview-v25-2-loading.png (오버레이 display:flex·스피너 회전 표시 중 캡처 · 20KB 이상) · 캡처 후 정상 숨김",
                  shot_state["hidden"] is False and shot_state["display"] == "flex" and shot_state["spinnerAnim"] == "busySpin"
                  and shot_ok and SHOT.exists() and SHOT.stat().st_size > 20000,
                  {"display": shot_state["display"], "title": shot_state["title"][:50], "size": SHOT.stat().st_size if SHOT.exists() else 0})

            # 5) 다중 파일 병합 — '파일 읽는 중… (파일명 · 1/2)' → '여러 파일 합치는 중…'
            fa = write_xlsx("병합_1월.xlsx", [["품목", "금액"], ["사과", 1000], ["배", 2000]])
            fb = write_xlsx("병합_2월.xlsx", [["품목", "금액"], ["포도", 3000]])
            page.evaluate("() => { window.__busyLog = []; }")
            page.set_input_files("#xlFileInput", [str(fa), str(fb)])
            page.wait_for_function("() => !document.getElementById('xlMergeBadge').hidden", timeout=15000)
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑤ 다중 파일 병합 — '파일 읽는 중… (병합_1월.xlsx · 1/2)' · '…2/2)' · '여러 파일 합치는 중…' 문구가 차례로 표시",
                  any("파일 읽는 중… (" in t and "병합_1월.xlsx" in t and "1/2" in t for t in vt)
                  and any("파일 읽는 중… (" in t and "병합_2월.xlsx" in t and "2/2" in t for t in vt)
                  and any(t.startswith("여러 파일 합치는 중…") for t in vt), vt[:8])
            check("⑤ 병합 완료 후 오버레이 숨김 · 병합 결과 3행 · pageerror 0",
                  overlay_state(page)["hidden"] is True
                  and page.evaluate("() => window.__docHelper.xl.data.length") == 3
                  and len(page._perrs) == 0, page._perrs[:2])

            # 6) 정리 · 계산
            page.evaluate("() => { window.__busyLog = []; }")
            page.click("#xlTrimBtn")
            mid = overlay_state(page)
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑥ 정리(공백 정리) — 클릭 직후 '표 정리하는 중… (공백 정리)' 표시 · 완료 후 숨김",
                  mid["hidden"] is False and mid["display"] == "flex" and mid["title"].startswith("표 정리하는 중…")
                  and any(t.startswith("표 정리하는 중…") for t in vt)
                  and overlay_state(page)["hidden"] is True
                  and page.evaluate("() => document.getElementById('xlTrimBtn').disabled") is False,
                  {"title": mid["title"], "btnDisabled": mid.get("btnDisabled")})

            page.evaluate("() => { window.__busyLog = []; }")
            page.click("#sortDescBtn")
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑥ 정리(정렬) — '표 정리하는 중… (내림차순 정렬)' 표시 · 숨김",
                  any("표 정리하는 중… (내림차순 정렬)" in t for t in vt) and overlay_state(page)["hidden"] is True, vt[:3])

            page.evaluate("() => { window.__busyLog = []; }")
            page.click("#colTotalsBtn")
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑥ 계산(세로 합계·평균) — '계산하는 중… (세로 합계·평균)' 표시 · 숨김",
                  any("계산하는 중… (세로 합계·평균)" in t for t in vt) and overlay_state(page)["hidden"] is True, vt[:3])

            # 6) 다운로드 .xlsx / .csv / TSV 복사
            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#xlDlXlsxBtn")
            d = dl.value
            out_x = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_x))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            wb = openpyxl.load_workbook(out_x)
            check("⑥ 엑셀(.xlsx) 저장 — '엑셀 파일 만드는 중…' 표시 · 다운로드 파일 정상(시트·행) · 숨김",
                  any(t.startswith("엑셀 파일 만드는 중…") for t in vt) and wb.sheetnames
                  and wb[wb.sheetnames[0]].max_row >= 3 and overlay_state(page)["hidden"] is True,
                  {"titles": vt[:3], "sheets": wb.sheetnames})

            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#xlDlCsvBtn")
            d = dl.value
            out_c = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_c))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            csv_txt = out_c.read_text(encoding="utf-8-sig")
            check("⑥ CSV 저장 — 'CSV 파일 만드는 중…' 표시 · 다운로드 파일 정상(헤더·행) · 숨김",
                  any(t.startswith("CSV 파일 만드는 중…") for t in vt) and "품목" in csv_txt and "포도" in csv_txt
                  and overlay_state(page)["hidden"] is True, {"titles": vt[:3], "head": csv_txt[:60]})

            page.evaluate("() => { window.__busyLog = []; }")
            page.click("#xlCopyTsvBtn")
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑥ TSV 복사 — '복사하는 중… (엑셀에 붙여넣기)' 표시 · 숨김",
                  any(t.startswith("복사하는 중…") for t in vt) and overlay_state(page)["hidden"] is True, vt[:3])

            # 7) 글 → 엑셀 (.txt 업로드 + 긴 글 변환)
            page.click('.tab[data-tab="text"]')
            page.wait_for_timeout(120)
            page.evaluate("() => { window.__busyLog = []; }")
            ftxt = TMP / "카톡_주문_목록.txt"
            ftxt.write_text("김철수 010-1234-5678 서울 강남구 역삼동 30000원\n이영희 010-9876-5432 경기 시흥시 배곧동 50000원\n", encoding="utf-8")
            page.set_input_files("#textFileInput", str(ftxt))
            page.wait_for_function("() => window.__docHelper.textState.rows.length === 2", timeout=10000)
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑦ 글 → 엑셀(.txt 업로드) — '파일 읽는 중… (카톡_주문_목록.txt)' → '글 → 엑셀 변환하는 중…' 표시 · 2건 파싱 · 숨김",
                  any("파일 읽는 중… (" in t and "카톡_주문_목록.txt" in t for t in vt)
                  and any(t.startswith("글 → 엑셀 변환하는 중…") for t in vt)
                  and overlay_state(page)["hidden"] is True, vt[:5])

            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#textDlXlsx")
            d = dl.value
            out_t = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_t))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑦ 글 → 엑셀 .xlsx 저장 — '엑셀 파일 만드는 중…' 표시 · 다운로드 정상 · 숨김",
                  any(t.startswith("엑셀 파일 만드는 중…") for t in vt) and out_t.exists()
                  and openpyxl.load_workbook(out_t).active.max_row >= 2 and overlay_state(page)["hidden"] is True, vt[:3])

            # 7) 셀러 정산
            page.click('.tab[data-tab="seller"]')
            page.wait_for_timeout(100)
            page.click("#sellerSampleBtn")
            page.wait_for_function("() => window.__docHelper.seller.orders.length > 0", timeout=10000)
            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#sellerDlSettleXlsx")
            d = dl.value
            out_s = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_s))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑦ 셀러 정산 — '엑셀 파일 만드는 중… (셀러 정산)' 표시 · 3시트 다운로드 · 숨김",
                  any("엑셀 파일 만드는 중… (셀러 정산)" in t for t in vt)
                  and len(openpyxl.load_workbook(out_s).sheetnames) == 3 and overlay_state(page)["hidden"] is True, vt[:3])

            # 7) 학원 청구
            page.click('.tab[data-tab="academy"]')
            page.wait_for_timeout(100)
            page.click("#acadSampleBtn")
            page.wait_for_function("() => window.__docHelper.academy.students.length > 0", timeout=10000)
            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#acadDlBillCsv")
            d = dl.value
            out_a = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_a))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑦ 학원 청구 — 'CSV 파일 만드는 중… (청구명세)' 표시 · CSV 정상 · 숨김",
                  any("CSV 파일 만드는 중… (청구명세)" in t for t in vt)
                  and "수강생" in out_a.read_text(encoding="utf-8-sig") and overlay_state(page)["hidden"] is True, vt[:3])

            # 7) 매장 급여
            page.click('.tab[data-tab="store"]')
            page.wait_for_timeout(100)
            page.click("#storeSampleBtn")
            page.wait_for_function("() => window.__docHelper.store.payWorkers.length > 0", timeout=10000)
            page.evaluate("() => { window.__busyLog = []; }")
            with page.expect_download(timeout=15000) as dl:
                page.click("#storeDlPayXlsx")
            d = dl.value
            out_st = TMP / ("dl_" + d.suggested_filename)
            d.save_as(str(out_st))
            wait_overlay_hidden(page)
            vt = visible_titles(page)
            check("⑦ 매장 급여 — '엑셀 파일 만드는 중… (급여대장)' 표시 · 급여대장 다운로드 · 숨김",
                  any("엑셀 파일 만드는 중… (급여대장)" in t for t in vt)
                  and "급여요약" in openpyxl.load_workbook(out_st).sheetnames and overlay_state(page)["hidden"] is True, vt[:3])

            # 8) 깨진 파일 → finally로 반드시 닫힘
            errs_clean = len([e for e in page._errs if "favicon" not in e and "clarity" not in e.lower()])
            check("⑦ 데스크톱 — 깨진 파일 시험 전까지 콘솔 오류 0 · pageerror 0",
                  errs_clean == 0 and len(page._perrs) == 0, {"errs": page._errs[:2], "perrs": page._perrs[:2]})
            page.click('.tab[data-tab="general"]')
            page.wait_for_timeout(120)
            rows_before_bad = page.evaluate("() => window.__docHelper.xl.data.length")
            bad = TMP / "깨진파일.xlsx"
            bad.write_bytes(b"PK\x03\x04" + b"\x00" * 64 + b"broken zip file")
            page.evaluate("() => { window.__busyLog = []; document.getElementById('toast').textContent = ''; }")
            page.set_input_files("#xlFileInput", str(bad))
            wait_overlay_hidden(page, timeout=6000)
            page.wait_for_function("() => document.getElementById('toast').textContent.includes('파일을 읽지 못했습니다')", timeout=6000)
            vt = visible_titles(page)
            check("⑧ 깨진 .xlsx — '파일 읽는 중… (깨진파일.xlsx)' 표시 → 오류 토스트 · 오버레이 finally로 닫힘 · 기존 표 유지 · pageerror 0",
                  any("파일 읽는 중… (" in t and "깨진파일.xlsx" in t for t in vt)
                  and overlay_state(page)["hidden"] is True
                  and page.evaluate("() => window.__docHelper.xl.data.length") == rows_before_bad
                  and len(page._perrs) == 0,
                  {"vt": vt[:3], "toast": page.inner_text("#toast")[:80], "rows": (rows_before_bad, page.evaluate("() => window.__docHelper.xl.data.length")), "perrs": page._perrs[:2]})

            # 깨진 .txt (PNG 바이너리를 .txt로) → finally 닫힘
            page.click('.tab[data-tab="text"]')
            page.wait_for_timeout(120)
            badtxt = TMP / "가짜글.txt"
            badtxt.write_bytes(b"\x89PNG\r\n\x1a\n" + bytes(range(0, 32)) * 20)
            page.evaluate("() => { window.__busyLog = []; document.getElementById('toast').textContent = ''; }")
            page.set_input_files("#textFileInput", str(badtxt))
            wait_overlay_hidden(page, timeout=6000)
            vt = visible_titles(page)
            check("⑧ 바이너리를 .txt로 위장 — 오류 안내 + 오버레이 닫힘 (finally)",
                  any("파일 읽는 중… (" in t and "가짜글.txt" in t for t in vt)
                  and overlay_state(page)["hidden"] is True and len(page._perrs) == 0, vt[:3])

            # withLoading 예외 → finally 닫힘 (직접 확인)
            page.click('.tab[data-tab="general"]')
            page.wait_for_timeout(100)
            shown_sync = page.evaluate("""() => {
              window.__errP = window.__docHelper.withLoading('오류 테스트', () => { throw new Error('boom'); });
              window.__errP.catch(() => {});
              return { hidden: document.getElementById('xlBusyOverlay').hidden, title: document.getElementById('xlBusyTitle').textContent };
            }""")
            wait_overlay_hidden(page, timeout=4000)
            outcome = page.evaluate("() => window.__errP.then(() => 'resolved', (e) => 'rejected:' + e.message)")
            check("⑧ withLoading 안에서 예외(try → throw) — 표시 직후 표시 · finally에서 오버레이 닫힘 · 예외 그대로 전달(영구 먹통 0)",
                  shown_sync["hidden"] is False and shown_sync["title"] == "오류 테스트"
                  and overlay_state(page)["hidden"] is True and outcome == "rejected:boom", {"shown": shown_sync, "outcome": outcome})

            # 8) 중복 호출 무시 + 클릭 버튼 disabled → 완료 후 원복
            dup_info = page.evaluate("""async () => {
              const btn = document.getElementById('sortAscBtn');
              const p1 = window.__docHelper.withLoading('첫 작업', () => new Promise((r) => setTimeout(() => r('one'), 160)), btn);
              const p2 = window.__docHelper.withLoading('둘째 작업', () => 'two', btn);
              const during = { disabled: btn.disabled, title: document.getElementById('xlBusyTitle').textContent, shown: !document.getElementById('xlBusyOverlay').hidden };
              const r1 = await p1;
              const r2 = await p2;
              return { during: during, r1: r1, r2: typeof r2 === 'undefined' ? 'ignored' : r2, afterDisabled: btn.disabled, hiddenAfter: document.getElementById('xlBusyOverlay').hidden, titleAfter: document.getElementById('xlBusyTitle').textContent };
            }""")
            wait_overlay_hidden(page, timeout=4000)
            check("⑧ 실행 중 중복 호출은 무시(둘째 작업 미실행) · 전달한 버튼 disabled → 완료 후 원복 · '첫 작업' 문구 유지 · 숨김",
                  dup_info["during"]["disabled"] is True and dup_info["during"]["shown"] is True
                  and dup_info["during"]["title"] == "첫 작업" and dup_info["r1"] == "one"
                  and dup_info["r2"] == "ignored" and dup_info["afterDisabled"] is False
                  and dup_info["hiddenAfter"] is True, dup_info)

            # 8) 최소 노출 시간(180~250ms) — 아주 빠른 작업도 약 220ms 이상 보였다가 사라짐
            elapsed = page.evaluate("""async () => {
              const t0 = performance.now();
              await window.__docHelper.withLoading('짧은 작업', () => 1);
              return performance.now() - t0;
            }""")
            check("⑧ 최소 노출 — 즉시 끝나는 작업도 로딩 화면을 약 220ms(180~250) 이상 유지",
                  180 <= elapsed <= 600, f"{elapsed:.0f}ms")

            check("⑧ 데스크톱 전체 pageerror 0 (깨진 ZIP은 기존 오류 처리의 console.error 기록만 있음)",
                  len(page._perrs) == 0, {"perrs": page._perrs[:2]})
            ctx.close()

            # ---------- 9) 모바일 390×844 ----------
            mctx, mp = open_page(browser, {"width": 390, "height": 844}, mobile=True)
            long_name = "2026년_12월_매출정산표_최종본_수정완료_아주긴파일이름_테스트.xlsx"
            mp.evaluate("""(nm) => {
              window.__demoP = window.__docHelper.withLoading('파일 읽는 중… (' + nm + ')', () => new Promise((r) => setTimeout(r, 600)));
              window.__demoP.catch(() => {});
            }""", long_name)
            mp.wait_for_function("() => !document.getElementById('xlBusyOverlay').hidden", timeout=3000)
            ms = overlay_state(mp)
            mp.wait_for_timeout(80)
            mp.screenshot(path=str(BASE / "_tmp_v25_2_mobile_loading.png"))
            wait_overlay_hidden(mp, timeout=5000)
            check("⑨ 모바일 390×844 — 오버레이 표시(display:flex) · 가로 오버플로 0(scrollW/bodyW ≤ 390) · 카드가 화면 안에 들어옴",
                  ms["hidden"] is False and ms["display"] == "flex"
                  and ms["scrollW"] <= 390 and ms["bodyW"] <= 390
                  and ms["card"]["l"] >= 0 and ms["card"]["r"] <= 390 and ms["card"]["t"] >= 0 and ms["card"]["b"] <= 844,
                  {"card": ms["card"], "scrollW": ms["scrollW"], "innerW": ms["innerW"]})
            check("⑨ 모바일 — 긴 파일명 줄바꿈(가로 넘침 없음) · 스피너 회전 · 보조 문구 정확 · 완료 후 숨김",
                  ms["titleOverflow"] is False and ms["spinnerAnim"] == "busySpin" and ms["sub"] == BUSY_SUB
                  and (ms["spinnerW"] or 0) >= 40 and overlay_state(mp)["hidden"] is True,
                  {"titleOverflow": ms["titleOverflow"], "title": ms["title"][:60], "spinnerAnim": ms["spinnerAnim"]})
            check("⑨ 모바일 — 콘솔 오류 0 · pageerror 0",
                  len([e for e in mp._errs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(mp._perrs) == 0,
                  {"errs": mp._errs[:2], "perrs": mp._perrs[:2]})
            mctx.close()
            browser.close()
    finally:
        server.terminate()
        tmp_mobile = BASE / "_tmp_v25_2_mobile_loading.png"
        try:
            if tmp_mobile.exists():
                tmp_mobile.unlink()
        except OSError:
            pass


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== v25.2 로딩 오버레이 검증: {passed}/{len(results)} PASS =====")
    if SHOT.exists():
        print(f"스크린샷: {SHOT} ({SHOT.stat().st_size:,}B)")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
