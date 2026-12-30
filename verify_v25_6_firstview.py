#!/usr/bin/env python3
"""엑셀싹 v25.6 — 첫 화면 개편(기능 범위 제목 · 고객 문제 3개 입구 · 전/후 비교 이미지) 검증
   (독립 스크립트 · qa.yml 16 suites 무변경)

 1) 정적: 새 제목 '카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리' · 새 부제 · 좁은 옛 제목 제거
          · 고객 문제 3개 입구(#xlEntryText/#xlEntryDup/#xlEntryBiz, data-entry=text|dup|biz) · 문구
          · 첫 화면 순서(문제 3개 → 업로드 카드 → 전/후 이미지 → 자주 쓰는 정리 → 지원 기능 접기)
          · 전/후 이미지 <img> width/height · loading=lazy · alt(예시·전/후) · '예시' 표기
          · 이미지 파일 존재 · PNG/WebP · 200KB 이하 · 1000×498 픽셀
          · 보호 요소(Clarity 1011bhy1skk · Strict 마스킹 44곳 이상 · GA4 · canonical/JSON-LD · LICENSE · qa.yml 16 suites)
          · 후기·만든 사람·개인정보·〈창귀〉·후쿠오카 문구 0건 · README·CHANGELOG v25.6
 2) PC 1440×900: 제목·부제 한 줄 · 문제 3개 입구 한 줄(높이 ≥44) · 업로드 카드 y<260 · [파일 선택]·[샘플 체험] 900px 안
          · 전/후 이미지 로드(naturalWidth 1000) · '예시' 표시 · 접기 기본 닫힘 · 보안 배지 유지
          · 입구 ① 카톡 주문→엑셀(글→엑셀 탭 + 입력칸 포커스) · 입구 ② 중복 주소·전화 삭제(샘플 14행 → 중복 4건 찾기 + 중복 칸 이동)
          · 입구 ③ 셀러·학원·매장 계산(셀러 탭) · 콘솔 오류 0
 3) 모바일 390×844: 제목 두 줄 · 문제 3개 입구 한 줄(가로 넘침 0) · 업로드 카드 y<300
          · [📂 파일 선택]·[✨ 샘플 체험] 모두 844px 안(스크롤 없이) · 문서 높이 ≤ 1950(회귀 방지)
          · 이미지 화면 안 너비 · 입구 ① 탭 터치 → 글→엑셀 탭 · 입구 ② 터치 → 샘플+중복 4건 · 콘솔 오류 0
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

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8866
URL = f"http://127.0.0.1:{PORT}/index.html"
IMG_REL = "v25-6-before-after.png"
HEADLINE = "카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리"
SUBTITLE = "엑셀·CSV 정리·합계, 셀러 마진·학원 청구·매장 발주·급여까지"
results = []


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 460:
        d = d[:460] + "…"
    results.append((name, bool(ok), d))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + d) if d else ""))


def image_dims(path):
    """PNG 헤더에서 (width, height) 읽기 — 외부 라이브러리 없이."""
    data = Path(path).read_bytes()[:32]
    if data[:8] == b"\x89PNG\r\n\x1a\n" and data[12:16] == b"IHDR":
        w = int.from_bytes(data[16:20], "big")
        h = int.from_bytes(data[20:24], "big")
        return (w, h)
    return None


def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")

    ui = src.index('id="xlProblemEntries"')
    i_card = src.index('<div class="card upload-card">')
    i_ba = src.index('id="xlBeforeAfter"')
    i_quick = src.index('id="xlQuickActions"')
    i_feat = src.index('id="xlFeatureFold"')
    i_upload_end = src.index("</section>", i_card)
    view = src[i_card:i_upload_end]
    head = src[i_card:src.index('</div>\n      <div class="dropzone"', i_card)]

    check("정적 ① 새 제목 — '카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리'(기능 범위 노출) · 좁은 옛 제목 '엑셀 중복 지우고, 여러 파일 하나로' 제거",
          "카톡 주문·중복 주소·셀러 정산," in head and "엑셀 한 번에 정리" in head
          and "엑셀 중복 지우고, 여러 파일 하나로" not in src, "")
    check("정적 ② 새 부제 — '엑셀·CSV 정리·합계, 셀러 마진·학원 청구·매장 발주·급여까지' · 옛 부제 제거 · 모바일 줄바꿈 .head-break",
          "엑셀·CSV 정리·합계," in head and "셀러 마진·학원 청구·매장 발주·급여까지" in head
          and "합계·평균까지 자동으로. 설치·가입 없이" not in src
          and ".head-break{display:inline}" in src and "@media (max-width:640px){.head-break{display:block}}" in src, "")
    check("정적 ③ 고객 문제 3개 입구 — #xlProblemEntries role=group · 3버튼(data-entry text|dup|biz · id · 문구)",
          'id="xlProblemEntries"' in src and 'role="group"' in src
          and 'id="xlEntryText" type="button" data-entry="text"' in src and "카톡 주문→엑셀" in src
          and 'id="xlEntryDup" type="button" data-entry="dup"' in src and "중복 주소·전화 삭제" in src
          and 'id="xlEntryBiz" type="button" data-entry="biz"' in src and "셀러·학원·매장 계산" in src
          and src.count('class="problem-btn"') == 3, "")
    check("정적 ④ 첫 화면 순서 — 문제 3개 입구 → 업로드 카드 → 전/후 이미지 → 자주 쓰는 정리 → 지원 기능 접기(같은 uploadView 안)",
          ui < i_card < i_ba < i_quick < i_feat < i_upload_end, (ui, i_card, i_ba, i_quick, i_feat, i_upload_end))
    m = re.search(r'<img[^>]*id="xlBeforeAfterImg"[^>]*>', src)
    tag = m.group(0) if m else ""
    check("정적 ⑤ 전/후 이미지 <img> — src v25-6-before-after.png · width=1000 · height=498 · loading=lazy · decoding=async · alt에 '예시'·'전/후'",
          bool(tag) and f'src="{IMG_REL}"' in tag and 'width="1000"' in tag and 'height="498"' in tag
          and 'loading="lazy"' in tag and 'decoding="async"' in tag
          and 'alt="' in tag and "예시" in tag.split('alt="')[1] and "전/후" in tag.split('alt="')[1], tag[:200])
    check("정적 ⑥ 전/후 카드 — 제목 '이렇게 바뀝니다' · '예시' 표기(#xlBeforeAfterExample) · 결과 설명 '빈 행 2개·중복 4건' → '14행에서 8행'",
          "이렇게 바뀝니다" in src and 'id="xlBeforeAfterExample">예시<' in src
          and "빈 행 2개·중복 4건 지우고 공백 정리 → 14행에서 8행" in src, "")
    img_path = BASE / IMG_REL
    dims = image_dims(img_path) if img_path.exists() else None
    size = img_path.stat().st_size if img_path.exists() else -1
    check("정적 ⑦ 이미지 파일 — v25-6-before-after.png 존재 · PNG · 1000×498 · 200KB 이하",
          img_path.exists() and dims == (1000, 498) and 0 < size <= 200 * 1024, (dims, size))

    # 보호 요소
    mask_count = src.count('data-clarity-mask="true"')
    check("정적 ⑧ 보호 요소 — Clarity 1011bhy1skk(Strict) · data-clarity-mask 44곳 이상 · GA4 G-91T2HVEFFX ≥3 · canonical/FAQ/WebApplication JSON-LD",
          '"1011bhy1skk"' in src and "Strict" in src and mask_count >= 44
          and src.count("G-91T2HVEFFX") >= 3
          and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in src
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src, f"mask={mask_count}")
    check("정적 ⑨ LICENSE All Rights Reserved 유지 · qa.yml 기존 16 suites 무변경",
          "all rights reserved" in lic.lower() and "MIT" not in lic.replace("LIMITED", "")
          and len(re.findall(r"run:\s*python\s+test_\w+\.py", yml)) == 16, "")
    # 후기·개인정보·금지 주제 0건 (첫 화면 범위 + 문서)
    upload_view = src[ui:i_upload_end] + src[i_ba:src.index("</section>", i_ba)]
    banned = ["후기", "리뷰", "만든 사람", "제작자", "창귀", "후쿠오카"]
    found = [w for w in banned if w in upload_view]
    check("정적 ⑩ 후기·만든 사람·개인정보·〈창귀〉·후쿠오카 문구 0건 (첫 화면)", not found, found)
    check("정적 ⑪ 보안 배지 유지 — '🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음' + '서버로 전송되지 않고 내 기기에서만 처리됩니다'",
          "<strong>🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음</strong>" in src
          and "<span>서버로 전송되지 않고 내 기기에서만 처리됩니다</span>" in src, "")
    check("정적 ⑫ 입구 JS — xlEntryAction(탭 전환·샘플 체험 연결) · 3버튼 클릭 리스너 · GA4 entry_click",
          "function xlEntryAction(ev)" in src and "['xlEntryText', 'xlEntryDup', 'xlEntryBiz']" in src
          and "trackEvent('entry_click', { entry: kind })" in src
          and "pendingQuickSection = 'dup';" in src and "switchTab('text');" in src and "switchTab('seller');" in src, "")
    check("문서 — README v25.6(version-v25.6 · verify_v25_6_firstview.py · v25-6-after · v25-6-before-after.png) · CHANGELOG '## v25.6'가 v25.5보다 최신",
          "v25.6" in readme and ("version-v25.6" in readme or "version-v25.7" in readme) and "verify_v25_6_firstview.py" in readme
          and "v25-6-after" in readme and "v25-6-before-after.png" in readme and "QA-16%20suites" in readme
          and "## v25.6" in changelog and "## v25.5" in changelog
          and changelog.index("## v25.6") < changelog.index("## v25.5") < changelog.index("## v25.4"), "")


MEASURE_JS = r"""() => {
  const vh = window.innerHeight, vw = window.innerWidth;
  const box = (sel) => { const e = document.querySelector(sel); if (!e) return null; const b = e.getBoundingClientRect(); const cs = getComputedStyle(e);
    return { y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY), h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right),
      vis: cs.display !== 'none' && b.width > 0 && b.height > 0 && cs.visibility !== 'hidden', fontPx: parseFloat(cs.fontSize) }; };
  const r = (el) => { const b = el.getBoundingClientRect(); return { y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY), h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right) }; };
  const d = document.documentElement;
  const img = document.getElementById('xlBeforeAfterImg');
  const lines = (el) => { const rg = document.createRange(); rg.selectNodeContents(el); return rg.getClientRects().length; };
  const title = document.getElementById('uploadTitle'); const sub = document.querySelector('.upload-head p');
  return {
    vh, vw, docH: d.scrollHeight, overflow: d.scrollWidth - d.clientWidth,
    titleText: title.textContent.replace(/\s+/g, ' ').trim(), subText: sub.textContent.replace(/\s+/g, ' ').trim(),
    title: box('#uploadTitle'), sub: box('.upload-head p'),
    titleLines: (() => { const b = title.getBoundingClientRect(); return Math.round(b.height / parseFloat(getComputedStyle(title).lineHeight)); })(),
    card: box('.upload-card'), fileBtn: box('#xlFileBtn'), sampleBtn: box('#xlSampleBtn'),
    entries: box('#xlProblemEntries'),
    entryBtns: [...document.querySelectorAll('.problem-btn')].map(e => { const b = e.getBoundingClientRect(); const cs = getComputedStyle(e);
      return { id: e.id, entry: e.getAttribute('data-entry'), text: e.innerText.replace(/\s+/g, ' ').trim(), y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY),
               h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right), fontPx: parseFloat(cs.fontSize), vis: b.width > 0 && b.height > 0 }; }),
    baCard: box('#xlBeforeAfter'), baHead: box('#xlBeforeAfter .ba-head'), example: box('#xlBeforeAfterExample'),
    exampleText: document.getElementById('xlBeforeAfterExample') ? document.getElementById('xlBeforeAfterExample').textContent.trim() : '',
    img: img ? { src: img.getAttribute('src'), alt: img.getAttribute('alt') || '', loading: img.getAttribute('loading') || '', widthAttr: img.getAttribute('width'), heightAttr: img.getAttribute('height'),
                 naturalWidth: img.naturalWidth, naturalHeight: img.naturalHeight, complete: img.complete,
                 box: (() => { const b = img.getBoundingClientRect(); return { y: Math.round(b.top + scrollY), h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right) }; })() } : null,
    quick: box('#xlQuickActions'), feature: box('#xlFeatureFold'), featureOpen: document.getElementById('xlFeatureFold').open,
    chipsVisible: (() => { const li = document.querySelector('#xlFeatureFold .feature-chips li'); return li ? li.checkVisibility() : false; })(),
    trustText: document.querySelector('.trust-badge').textContent.replace(/\s+/g, ' ').trim(),
    tabs: [...document.querySelectorAll('.tabbar .tab')].map(e => e.textContent.trim()),
    stepsVis: (() => { const s = document.getElementById('xlSteps'); return !!s && s.getBoundingClientRect().height > 0; })(),
    uploadHidden: document.getElementById('uploadView').hidden, workHidden: document.getElementById('workView').hidden,
    activeTab: document.querySelector('.tab.active') ? document.querySelector('.tab.active').getAttribute('data-tab') : '',
    textPanelHidden: document.querySelector('.tabpanel[data-panel="text"]').hidden,
    sellerPanelHidden: document.querySelector('.tabpanel[data-panel="seller"]').hidden,
    activeId: document.activeElement ? document.activeElement.id : ''
  };
}"""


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

            # ================= PC 1440×900 =================
            ctx = b.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
            pg = ctx.new_page()
            errs, perrs = [], []
            pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
            pg.on("pageerror", lambda e: perrs.append(str(e)))
            pg.goto(URL, wait_until="load")
            pg.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            pg.wait_for_timeout(450)
            pc = pg.evaluate(MEASURE_JS)

            check("PC 1440×900 — 제목·부제 정확 · 제목 한 줄(≤36px) · 업로드 카드 y<260 · [📂 파일 선택]·[✨ 샘플 체험] 모두 900px 안",
                  pc["titleText"] == HEADLINE and pc["subText"] == SUBTITLE and pc["title"]["h"] <= 36
                  and pc["card"]["y"] < 260 and pc["fileBtn"]["vis"] and pc["fileBtn"]["bottom"] <= 900
                  and pc["sampleBtn"]["vis"] and pc["sampleBtn"]["bottom"] <= 900,
                  (pc["titleText"], pc["subText"], pc["title"]["h"], pc["card"]["y"], pc["fileBtn"]["bottom"], pc["sampleBtn"]["bottom"]))

            eb = pc["entryBtns"]
            same_row = len(eb) == 3 and max(x["y"] for x in eb) - min(x["y"] for x in eb) <= 2
            check("PC — 고객 문제 3개 입구 한 줄(같은 높이) · 높이 ≥44 · 가로 화면 안 · 문구 3개 · 업로드 카드 위",
                  len(eb) == 3 and same_row and all(x["h"] >= 44 and x["vis"] and x["left"] >= 0 and x["right"] <= 1440 for x in eb)
                  and any("카톡 주문→엑셀" in x["text"] for x in eb) and any("중복 주소·전화 삭제" in x["text"] for x in eb)
                  and any("셀러·학원·매장 계산" in x["text"] for x in eb)
                  and eb[0]["bottom"] <= pc["card"]["y"],
                  [(x["text"], x["y"], x["h"], x["w"]) for x in eb])

            # lazy 이미지를 화면으로 불러온 뒤 로드 확인
            pg.locator("#xlBeforeAfterImg").scroll_into_view_if_needed()
            pg.wait_for_function("() => { const i = document.getElementById('xlBeforeAfterImg'); return i && i.complete && i.naturalWidth > 0; }", timeout=8000)
            pg.wait_for_timeout(150)
            pc2 = pg.evaluate(MEASURE_JS)
            im = pc2["img"]
            check("PC — 전/후 이미지 로드(natural 1000×498) · width/height 속성 · loading=lazy · alt에 '예시'·'전/후' · 카드 '예시' 표시",
                  bool(im) and im["complete"] and im["naturalWidth"] == 1000 and im["naturalHeight"] == 498
                  and im["widthAttr"] == "1000" and im["heightAttr"] == "498" and im["loading"] == "lazy"
                  and "예시" in im["alt"] and "전/후" in im["alt"] and pc2["exampleText"] == "예시"
                  and im["box"]["w"] <= 1000 and im["box"]["left"] >= 0 and im["box"]["right"] <= 1440,
                  (im["naturalWidth"], im["naturalHeight"], im["loading"], im["box"]["w"], pc2["exampleText"]))
            check("PC — 순서: 문제 입구 → 업로드 카드 → 전/후 이미지 카드 → 자주 쓰는 정리 → 지원 기능 접기 · 접기 기본 닫힘(칩 12개 숨김)",
                  pc2["entries"]["bottom"] <= pc2["card"]["y"] and pc2["baCard"]["y"] >= pc2["card"]["bottom"]
                  and pc2["quick"]["y"] >= pc2["baCard"]["bottom"] and pc2["feature"]["y"] >= pc2["quick"]["bottom"]
                  and pc2["featureOpen"] is False and pc2["chipsVisible"] is False and not pc2["stepsVis"],
                  (pc2["card"]["bottom"], pc2["baCard"]["y"], pc2["quick"]["y"], pc2["feature"]["y"]))
            check("PC — overflow 0 · 탭 5개 유지 · 보안 배지 문구 유지 · 콘솔 오류 0 · pageerror 0",
                  pc2["overflow"] == 0 and len(pc2["tabs"]) == 5
                  and "내 파일은 밖으로 나가지 않아요" in pc2["trustText"] and "무료" in pc2["trustText"]
                  and len([e for e in errs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(perrs) == 0,
                  (pc2["overflow"], pc2["tabs"], errs[:2], perrs[:2]))

            # 입구 ① 카톡 주문→엑셀
            pg.evaluate("window.scrollTo(0, 0)")
            pg.click("#xlEntryText"); pg.wait_for_timeout(300)
            e1 = pg.evaluate(MEASURE_JS)
            check("PC 입구① '카톡 주문→엑셀' 클릭 — 글 → 엑셀 탭 전환 · 입력칸(#textInput) 포커스 · 안내 토스트",
                  e1["activeTab"] == "text" and not e1["textPanelHidden"] and e1["activeId"] == "textInput"
                  and "글 → 엑셀" in pg.inner_text("#toast"), (e1["activeTab"], e1["activeId"], pg.inner_text("#toast")[:60]))

            # 입구 ② 중복 주소·전화 삭제 (새로 열기)
            pg.goto(URL, wait_until="load")
            pg.wait_for_function("window.__docHelperReady !== undefined", timeout=20000); pg.wait_for_timeout(400)
            pg.click("#xlEntryDup"); pg.wait_for_timeout(600)
            d2 = pg.evaluate("""() => { const dc = document.getElementById('xlDupCard').getBoundingClientRect();
              return { workHidden: document.getElementById('workView').hidden, uploadHidden: document.getElementById('uploadView').hidden,
                rows: document.querySelectorAll('#xlPreviewTable tbody tr').length, dupRows: document.querySelectorAll('#xlPreviewTable tr.dup-row').length,
                dupResult: document.getElementById('dupResult').innerText.replace(/\\s+/g, ' ').trim().slice(0, 90),
                dupTop: Math.round(dc.top), dupBottom: Math.round(dc.bottom), vh: innerHeight,
                flash: document.getElementById('xlDupCard').classList.contains('flash-section'),
                activeTab: document.querySelector('.tab.active').getAttribute('data-tab') } }""")
            check("PC 입구② '중복 주소·전화 삭제' 클릭 — 샘플 체험(14행) 불러와 중복 찾기까지 실행(중복 4건 · 노란색 7행) · 중복 찾기 칸으로 이동 · 일반 탭",
                  (not d2["workHidden"]) and d2["uploadHidden"] and d2["rows"] == 14 and d2["dupRows"] == 7
                  and "중복 4건" in d2["dupResult"] and d2["activeTab"] == "general"
                  and d2["dupTop"] < d2["vh"] and d2["dupBottom"] > 0, d2)

            # 입구 ③ 셀러·학원·매장 계산
            pg.goto(URL, wait_until="load")
            pg.wait_for_function("window.__docHelperReady !== undefined", timeout=20000); pg.wait_for_timeout(400)
            pg.click("#xlEntryBiz"); pg.wait_for_timeout(300)
            e3 = pg.evaluate(MEASURE_JS)
            check("PC 입구③ '셀러·학원·매장 계산' 클릭 — 📦 셀러 주문통합·마진 탭 전환 · 학원·매장은 위 탭 안내 토스트",
                  e3["activeTab"] == "seller" and not e3["sellerPanelHidden"]
                  and "학원·매장은 위 탭" in pg.inner_text("#toast"), (e3["activeTab"], pg.inner_text("#toast")[:70]))
            check("PC — 입구 3개 동작 중 콘솔 오류 0 · pageerror 0",
                  len([e for e in errs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(perrs) == 0, (errs[:2], perrs[:2]))
            ctx.close()

            # ================= 모바일 390×844 =================
            ctx2 = b.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", is_mobile=True, has_touch=True, device_scale_factor=2)
            mp = ctx2.new_page()
            merrs, mperrs = [], []
            mp.on("console", lambda m: merrs.append(m.text) if m.type == "error" else None)
            mp.on("pageerror", lambda e: mperrs.append(str(e)))
            mp.goto(URL, wait_until="load")
            mp.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            mp.wait_for_timeout(450)
            mob = mp.evaluate(MEASURE_JS)

            check("모바일 390×844 — 제목 두 줄(≤60px · 가로 넘침 0) · 부제 정확 · 업로드 카드 y<300",
                  mob["titleText"] == HEADLINE and mob["subText"] == SUBTITLE
                  and mob["title"]["h"] <= 60 and mob["title"]["right"] <= 390 and mob["titleLines"] == 2
                  and mob["card"]["y"] < 300, (mob["titleText"], mob["title"], mob["titleLines"], mob["card"]["y"]))
            check("모바일 — 첫 화면(844px) 안에 [📂 파일 선택]·[✨ 파일 없이 샘플로 10초 체험] 모두 들어옴(스크롤 없이) · 가로 화면 안",
                  mob["fileBtn"]["vis"] and mob["fileBtn"]["bottom"] <= 844 and mob["fileBtn"]["left"] >= -1 and mob["fileBtn"]["right"] <= 391
                  and mob["sampleBtn"]["vis"] and mob["sampleBtn"]["bottom"] <= 844
                  and mob["sampleBtn"]["left"] >= -1 and mob["sampleBtn"]["right"] <= 391,
                  (mob["card"]["y"], mob["fileBtn"], mob["sampleBtn"]))
            meb = mob["entryBtns"]
            m_same_row = len(meb) == 3 and max(x["y"] for x in meb) - min(x["y"] for x in meb) <= 2
            check("모바일 — 고객 문제 3개 입구 한 줄(3칸) · 높이 ≥48 · 화면 안 · 가로 넘침 0 · 카드 위",
                  len(meb) == 3 and m_same_row and all(x["h"] >= 48 and x["left"] >= -1 and x["right"] <= 391 for x in meb)
                  and mob["overflow"] == 0 and meb[0]["bottom"] <= mob["card"]["y"],
                  [(x["text"], x["y"], x["h"], x["w"]) for x in meb])
            check("모바일 — 문서 높이 회귀 방지(≤1950px · 전/후 이미지 카드 포함) · overflow 0",
                  844 < mob["docH"] <= 1950 and mob["overflow"] == 0, (mob["docH"], mob["overflow"]))

            # 이미지 (lazy) — 스크롤 후 로드 확인
            mp.locator("#xlBeforeAfterImg").scroll_into_view_if_needed()
            mp.wait_for_function("() => { const i = document.getElementById('xlBeforeAfterImg'); return i && i.complete && i.naturalWidth > 0; }", timeout=8000)
            mp.wait_for_timeout(120)
            mim = mp.evaluate(MEASURE_JS)["img"]
            check("모바일 — 전/후 이미지 로드(natural 1000×498) · 표시 너비가 화면 안(≤362) · alt에 '예시' · '예시' 표시",
                  mim["complete"] and mim["naturalWidth"] == 1000 and mim["heightAttr"] == "498"
                  and mim["box"]["w"] <= 362 and mim["box"]["left"] >= -1 and mim["box"]["right"] <= 391
                  and "예시" in mim["alt"], (mim["naturalWidth"], mim["box"]))

            # 모바일 입구 ① 탭
            mp.evaluate("window.scrollTo(0, 0)"); mp.wait_for_timeout(100)
            mp.tap("#xlEntryText"); mp.wait_for_timeout(350)
            m1 = mp.evaluate(MEASURE_JS)
            check("모바일 입구① 탭 — 글 → 엑셀 탭 전환 · 입력칸 포커스",
                  m1["activeTab"] == "text" and not m1["textPanelHidden"] and m1["activeId"] == "textInput",
                  (m1["activeTab"], m1["activeId"]))

            # 모바일 입구 ② 탭
            mp.goto(URL, wait_until="load")
            mp.wait_for_function("window.__docHelperReady !== undefined", timeout=20000); mp.wait_for_timeout(400)
            mp.tap("#xlEntryDup"); mp.wait_for_timeout(650)
            md = mp.evaluate("""() => ({ workHidden: document.getElementById('workView').hidden,
              rows: document.querySelectorAll('#xlPreviewTable tbody tr').length, dupRows: document.querySelectorAll('#xlPreviewTable tr.dup-row').length,
              dupResult: document.getElementById('dupResult').innerText.replace(/\\s+/g, ' ').trim().slice(0, 60),
              overflow: document.documentElement.scrollWidth - document.documentElement.clientWidth })""")
            check("모바일 입구② 탭 — 샘플 14행 불러와 중복 4건 찾기 실행(노란색 7행) · 가로 스크롤 0",
                  (not md["workHidden"]) and md["rows"] == 14 and md["dupRows"] == 7 and "중복 4건" in md["dupResult"] and md["overflow"] == 0, md)
            check("모바일 — 콘솔 오류 0 · pageerror 0",
                  len([e for e in merrs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(mperrs) == 0, (merrs[:2], mperrs[:2]))
            ctx2.close()
            b.close()
    finally:
        server.terminate()


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== v25.6 첫 화면 개편 검증: {passed}/{len(results)} PASS =====")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
