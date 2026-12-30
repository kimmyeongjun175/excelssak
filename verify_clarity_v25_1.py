#!/usr/bin/env python3
"""
v25.1 — Microsoft Clarity 연동 검증 (독립 스크립트 · qa.yml 16 suites 는 변경하지 않음)

확인 항목
 1) 정적: <head> 안 공식 비동기 스니펫 · 프로젝트 ID 1011bhy1skk · 운영 호스트 가드 · GA4/SEO/License 무손상
 2) 정적: data-clarity-mask="true" 가 파일 입력 11개 · 드롭존 2개 · textarea 2개 · 미리보기 표 9개(+동적 2) · 결과 영역 10개에 붙어 있음
 3) 정적: 푸터·FAQ(화면+JSON-LD) 문구에 '방문자 수·화면 클릭 동선만 익명 / 파일 내용·입력값 마스킹' 반영
 4) 로컬(127.0.0.1): 운영 호스트 가드 때문에 clarity.ms 요청 0건 · window.clarity 없음 · 앱 정상 · 콘솔/pageerror 0
 5) 운영 호스트 재현(https://kimmyeongjun175.github.io/excelssak/ → 로컬 index.html 라우팅, clarity.ms 허용):
      clarity.ms/tag/1011bhy1skk 요청 발생 · window.clarity 함수 정의 · pageerror 0
 6) 운영 호스트 재현 + clarity.ms 차단(abort): clarity.ms 실패해도 앱(샘플 불러오기·미리보기 표) 정상 동작
"""
import re
import os
import socket
import subprocess
import sys
import time
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8809
URL = f"http://127.0.0.1:{PORT}/index.html"
PROD = "https://kimmyeongjun175.github.io/excelssak/"

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + (f" — {detail}" if detail else ""))


def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    head = src.split("</head>", 1)[0]
    check("① <head> 안에 Microsoft Clarity 공식 스니펫(비동기) 존재",
          "www.clarity.ms/tag/" in head and '"1011bhy1skk"' in head and "t.async=1" in head
          and "c[a]=c[a]||function()" in head and "1011bhy1skk" in head)
    check("① 운영 호스트에서만 로드하는 가드(location.hostname === kimmyeongjun175.github.io)",
          'location.hostname === "kimmyeongjun175.github.io"' in head)
    check("① GA4 G-91T2HVEFFX·gtag·anonymize_ip·SEO(canonical/og/JSON-LD)·LICENSE 문구 무손상",
          src.count("G-91T2HVEFFX") >= 3 and "googletagmanager.com/gtag/js?id=G-91T2HVEFFX" in head
          and "anonymize_ip: true" in head and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in head
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src
          and "all rights reserved" in (BASE / "LICENSE").read_text(encoding="utf-8").lower())

    file_inputs = re.findall(r'<input[^>]*type="file"[^>]*>', src)
    masked_inputs = [t for t in file_inputs if 'data-clarity-mask="true"' in t]
    check('② 파일 입력 <input type="file"> 11개 모두 data-clarity-mask="true"',
          len(file_inputs) == 11 and len(masked_inputs) == 11, f"{len(masked_inputs)}/{len(file_inputs)}")
    dzs = re.findall(r'<div class="dropzone[^>]*>', src)
    check('② 업로드 드롭존 2개 모두 data-clarity-mask="true"',
          len(dzs) == 2 and all('data-clarity-mask="true"' in t for t in dzs), str(len(dzs)))
    tas = re.findall(r"<textarea[^>]*>", src)
    check('② textarea 2개(#textInput·#acadTpl) 모두 data-clarity-mask="true"',
          len(tas) == 2 and all('data-clarity-mask="true"' in t for t in tas), str(len(tas)))
    tables = re.findall(r'<table[^>]*id="[A-Za-z]+Table"[^>]*>', src)
    check('② 미리보기·결과 표 9개 모두 data-clarity-mask="true"',
          len(tables) == 9 and all('data-clarity-mask="true"' in t for t in tables), f"{sum('data-clarity-mask' in t for t in tables)}/{len(tables)}")
    check('② 동적 피벗·비교 표(JS 문자열) 2곳에도 data-clarity-mask="true"',
          'data-table compact" data-clarity-mask="true"><thead><tr><th>그룹</th>' in src
          and 'data-table compact" data-clarity-mask="true"><thead><tr><th>구분</th>' in src)
    cont = ['id="xlPreviewWrap"', 'id="dupResult"', 'id="pivotResult"', 'id="cmpResult"', 'id="xlResultShareBox"',
            'id="sellerResult"', 'id="acadResult"', 'id="storeInvResult"', 'id="storePayResult"', 'id="textResult"']
    missing = []
    for c in cont:
        m = re.search(r"<div[^>]*" + re.escape(c) + r"[^>]*>", src)
        if not m or 'data-clarity-mask="true"' not in m.group(0):
            missing.append(c)
    check("② 결과 영역 10곳(xlPreviewWrap·dupResult·pivotResult·cmpResult·xlResultShareBox·sellerResult·acadResult·storeInvResult·storePayResult·textResult) 마스킹", not missing, str(missing))
    check("② 찾기·바꾸기·원가 입력칸 등 텍스트 입력 7개 + 동적 원가 칸 마스킹",
          src.count('data-clarity-mask="true"') >= 44)
    check("③ 푸터 문구 — '방문자 수·화면 클릭 동선만 익명으로 셉니다 — 파일 내용·입력값은 마스킹되어 수집되지 않음' · 옛 '방문자 수만' 없음",
          "방문자 수·화면 클릭 동선만 익명으로 셉니다 — 파일 내용·입력값은 마스킹되어 수집되지 않음" in src
          and "방문자 수만 익명으로 셉니다" not in src)
    check("③ FAQ(화면)와 JSON-LD FAQPage 답변이 같은 마스킹 안내 문장 포함",
          src.count("방문자 수와 화면 클릭 동선만 익명으로 집계하며, 파일 내용·입력값은 마스킹되어 수집되지 않습니다.") == 2)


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

            # 4) 로컬(127.0.0.1) — 호스트 가드로 clarity.ms 요청 0
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
            page = ctx.new_page()
            reqs, errs, perrs = [], [], []
            page.on("request", lambda r: reqs.append(r.url))
            page.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: perrs.append(str(e)))
            page.goto(URL, wait_until="load")
            page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            page.wait_for_timeout(800)
            clar_reqs = [u for u in reqs if "clarity" in u]
            has_clarity = page.evaluate("() => typeof window.clarity")
            check("④ 로컬(127.0.0.1)에서는 clarity.ms 요청 0건 · window.clarity 미정의(운영 호스트 가드)",
                  len(clar_reqs) == 0 and has_clarity == "undefined", f"requests={clar_reqs[:3]} typeof={has_clarity}")
            page.click("#xlSampleBtn")
            page.wait_for_timeout(400)
            rows = page.evaluate("() => document.querySelectorAll('#xlPreviewTable tbody tr').length")
            check("④ 로컬 앱 정상(샘플 → 미리보기 행 표시) · 콘솔 오류 0 · pageerror 0",
                  rows > 0 and len(errs) == 0 and len(perrs) == 0, f"rows={rows} errs={errs[:2]} perrs={perrs[:2]}")
            ctx.close()

            # 5) 운영 호스트 재현 — 로컬 index.html 을 https://kimmyeongjun175.github.io/excelssak/ 로 라우팅
            def make_prod_ctx(block_clarity):
                c = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
                html = (BASE / "index.html").read_bytes()
                state = {"clar": [], "reqs": [], "errs": [], "perrs": []}

                def handler(route):
                    url = route.request.url
                    if url.startswith(PROD):
                        route.fulfill(status=200, content_type="text/html; charset=utf-8", body=html)
                    elif block_clarity and "clarity.ms" in url:
                        route.abort()
                    else:
                        route.continue_()

                c.route("**/*", handler)
                pg = c.new_page()
                pg.on("request", lambda r: (state["reqs"].append(r.url), state["clar"].append(r.url) if "clarity.ms" in r.url else None))
                pg.on("console", lambda m: state["errs"].append(m.text) if m.type == "error" else None)
                pg.on("pageerror", lambda e: state["perrs"].append(str(e)))
                return c, pg, state

            # 5) clarity.ms 허용
            c1, pg1, st1 = make_prod_ctx(block_clarity=False)
            pg1.goto(PROD, wait_until="domcontentloaded")
            pg1.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            pg1.wait_for_timeout(4000)
            tag_hit = [u for u in st1["clar"] if "/tag/1011bhy1skk" in u]
            ctype = pg1.evaluate("() => typeof window.clarity")
            masked_dom = pg1.evaluate("""() => ({
                file: document.getElementById('xlFileInput').getAttribute('data-clarity-mask'),
                table: document.getElementById('xlPreviewTable').getAttribute('data-clarity-mask'),
                text: document.getElementById('textInput').getAttribute('data-clarity-mask'),
                drop: document.getElementById('xlDropzone').getAttribute('data-clarity-mask')
            })""")
            check("⑤ 운영 호스트에서 clarity.ms/tag/1011bhy1skk 요청 발생 · window.clarity 정의",
                  any("/tag/1011bhy1skk" in u for u in st1["clar"]) and ctype == "function",
                  f"clar_reqs={st1['clar'][:4]} typeof={ctype}")
            check("⑤ DOM에서 data-clarity-mask 확인(파일칸·미리보기표·textarea·드롭존) · pageerror 0",
                  all(v == "true" for v in masked_dom.values()) and len(st1["perrs"]) == 0,
                  f"{masked_dom} perrs={st1['perrs'][:2]}")
            c1.close()

            # 6) clarity.ms 차단 — 앱 무영향
            c2, pg2, st2 = make_prod_ctx(block_clarity=True)
            pg2.goto(PROD, wait_until="domcontentloaded")
            pg2.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            pg2.click("#xlSampleBtn")
            pg2.wait_for_timeout(500)
            rows2 = pg2.evaluate("() => document.querySelectorAll('#xlPreviewTable tbody tr').length")
            check("⑥ clarity.ms 차단(abort) 상태에서도 앱 정상(샘플 → 미리보기 행) · pageerror 0",
                  rows2 > 0 and len(st2["perrs"]) == 0, f"rows={rows2} perrs={st2['perrs'][:2]}")
            c2.close()
            browser.close()
    finally:
        server.terminate()


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== Clarity 연동 검증: {passed}/{len(results)} PASS =====")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
