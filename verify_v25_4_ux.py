#!/usr/bin/env python3
"""엑셀싹 v25.4 — 클로드 v25.3 초보자 UX 지적 반영 검증 (독립 스크립트 · qa.yml 16 suites 무변경)

 1) 정적: 이득형 제목 '엑셀 중복 지우고, 여러 파일 하나로' · 부제 · [✨ 파일 없이 샘플로 10초 체험]
          · 안심 배지 '🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음' + '서버로 전송되지 않고' · keep-all
          · 모바일 .dz-or 숨김 · 샘플 버튼 같은 너비(max 280px)·뚜렷한 테두리 · 탭 › 힌트(.tabbar-wrap/.tab-more/initTabMoreHint)
          · 자주 쓰는 정리 제목·안내 문구 통일('버튼 하나로 시작' 제거) · 로딩 막대 8px/진한 트랙 · 보조 문구 15px+keep-all
          · 원본 파일 체크박스 #xlMergeOrigChk 유지 · Clarity/GA4/SEO/License/qa.yml 16 suites 무손상 · README·CHANGELOG v25.4
 2) PC 1440×900: 제목·부제·배지 한 줄 · 샘플 버튼 뚜렷 · 빠른 정리 3버튼 유지 · overflow 0 · 탭 › 숨김
 3) 모바일 390×844: 제목 한 줄 · '끌어다 놓기' 문구 숨김 · 샘플 버튼이 파일 버튼과 같은 너비·바로 아래 · 배지 단어 단위 줄바꿈(keep-all)
          · 탭 › 표시 → 끝까지 스크롤하면 사라짐 · overflow 0
 4) 샘플 체험 → 작업 화면 · 단계 바 표시 · 콘솔 오류 0
    스크린샷: v25-4-after-firstview-pc.png · v25-4-after-firstview-mobile.png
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
PORT = 8856
URL = f"http://127.0.0.1:{PORT}/index.html"
results = []


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 500:
        d = d[:500] + "…"
    results.append((name, bool(ok), d))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + d) if d else ""))


def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")
    changelog = (BASE / "CHANGELOG.md").read_text(encoding="utf-8")
    yml = (BASE / ".github/workflows/qa.yml").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")

    i_card = src.index('<div class="card upload-card">')
    i_upload_end = src.index("</section>", i_card)
    view = src[i_card:i_upload_end]

    # v25.6: 첫 화면 제목·부제가 기능 범위를 보이게 교체됨(제목·부제 문구 검사만 v25.6으로 갱신 · 나머지 검사 그대로)
    check("정적 ① — 기능 범위 제목 '카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리' · 부제 '엑셀·CSV 정리·합계, 셀러 마진·학원 청구·매장 발주·급여까지' (구 제목 '엑셀 · CSV 파일 올리기'·좁은 제목 '엑셀 중복 지우고…' 제거)",
          '<h2 id="uploadTitle">카톡 주문·중복 주소·셀러 정산, <span class="head-break">엑셀 한 번에 정리</span></h2>' in view
          and '<p>엑셀·CSV 정리·합계, <span class="head-break">셀러 마진·학원 청구·매장 발주·급여까지</span></p>' in view
          and "엑셀 · CSV 파일 올리기" not in src and "엑셀 중복 지우고, 여러 파일 하나로" not in src, "")
    check("정적 ② — [📂 파일 선택] 바로 아래 [✨ 파일 없이 샘플로 10초 체험] · 모바일 같은 너비(280px)·뚜렷한 테두리 버튼 · '또는 파일을 여기로 끌어다 놓으세요' 모바일 숨김",
          '>📂 파일 선택</button>' in view and '>✨ 파일 없이 샘플로 10초 체험</button>' in view
          and view.index('id="xlFileBtn"') < view.index('id="xlSampleBtn"')
          and "#xlSampleBtn{border:1.5px solid var(--primary);background:var(--surface);color:var(--primary-strong)}" in src
          and "#xlSampleBtn{width:100%;max-width:280px;min-height:50px;font-size:14.5px;font-weight:800" in src
          and ".dz-or{display:none}" in src, "")
    check("정적 ③ — 안심 배지 '🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음' + '서버로 전송되지 않고 내 기기에서만 처리됩니다' · keep-all 적용",
          "<strong>🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음</strong>" in src
          and "<span>서버로 전송되지 않고 내 기기에서만 처리됩니다</span>" in src
          and ".upload-head h2,.upload-head p,.trust-badge,.trust-text strong,.trust-text span,.quick-head,.quick-note{word-break:keep-all" in src, "")
    check("정적 ④ — 자주 쓰는 3버튼 제목·안내 문구 통일: '먼저 파일 올리고, 아래 버튼으로 바로 정리' + 이동 안내 1종 (충돌 문구 '버튼 하나로 시작' 제거)",
          '<p class="quick-head">먼저 파일 올리고, 아래 버튼으로 바로 정리</p>' in src
          and "‘중복 지우기’는 중복 찾기 칸으로, ‘합계·평균 내기’는 계산 칸으로 바로 이동해요." in src
          and "버튼 하나로 시작" not in src and "파일을 올린 다음 버튼 하나로" not in src, "")
    check("정적 ⑤ — 모바일 탭 오른쪽 끝 스크롤 힌트 › : .tabbar-wrap + #xlTabMore(›) + .tab-more CSS + initTabMoreHint(끝까지 밀면 tab-end) · 탭 라벨 5개 유지",
          '<div class="tabbar-wrap" id="xlTabWrap">' in src and 'id="xlTabMore" aria-hidden="true">›</span>' in src
          and ".tab-more{display:flex;align-items:center;justify-content:flex-end;position:absolute" in src
          and "function initTabMoreHint()" in src and "wrap.classList.toggle('tab-end', atEnd || noScroll)" in src
          and all(t in src for t in ['data-tab="general">🧹 엑셀 정리', 'data-tab="seller">📦 셀러 주문통합·마진', 'data-tab="academy">🏫 학원·PT 청구·미납', 'data-tab="store">🏪 매장 재고·발주·급여', 'data-tab="text">📝 글 → 엑셀']), "")
    check("정적 ⑥ — 로딩 보강: .busy-bar 높이 8px·진한 트랙(border-strong) · .busy-sub 15px·keep-all · .busy-slow 13px",
          ".busy-bar{height:8px;background:var(--border-strong)}" in src
          and ".busy-sub{font-size:15px;color:var(--hint-text);word-break:keep-all}" in src
          and ".busy-slow{font-size:13px;word-break:keep-all}" in src, "")
    check("정적 ⑦ — '원본 파일' 체크박스 #xlMergeOrigChk 유지(접기 밖) · 안내 접기 요약 '한글 파일'→'한글 글자 깨질 때' · 기능 칩 12개 유지",
          view.index('id="xlMergeOrigChk"') < view.index('id="xlGuideFold"')
          and "파일 올리기 안내 보기 (여러 파일 합치기 · 한글 글자 깨질 때)" in view
          and len(re.findall(r"<li>", view[view.index('id="xlFeatureFold"'):])) == 12, "")
    check("정적 유지 — Clarity 1011bhy1skk · GA4 G-91T2HVEFFX · canonical · JSON-LD · LICENSE All Rights Reserved · qa.yml 16 suites",
          '"1011bhy1skk"' in src and src.count("G-91T2HVEFFX") >= 3
          and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in src
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src
          and "all rights reserved" in lic.lower() and len(re.findall(r"run:\s*python\s+test_\w+\.py", yml)) == 16, "")
    check("문서 — README v25.4 이력·현재 배지(version-v25.4·v25.5·v25.6 중 하나 · QA-16%20suites) · CHANGELOG '## v25.4'가 v25.3보다 최신",
          "v25.4" in readme and any(v in readme for v in ("version-v25.4", "version-v25.5", "version-v25.6", "version-v25.7")) and "QA-16%20suites" in readme
          and "verify_v25_4_ux.py" in readme and "v25-4-after-firstview-pc.png" in readme
          and "## v25.4" in changelog and changelog.index("## v25.4") < changelog.index("## v25.3"), "")


MEASURE_JS = r"""() => {
  const vh = window.innerHeight, vw = window.innerWidth;
  const box = (sel) => { const e = document.querySelector(sel); if (!e) return null; const b = e.getBoundingClientRect(); const cs = getComputedStyle(e);
    return { y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY), h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right),
      vis: cs.display !== 'none' && b.width > 0 && b.height > 0 && cs.visibility !== 'hidden', display: cs.display, opacity: cs.opacity, fontPx: parseFloat(cs.fontSize), fw: cs.fontWeight, border: cs.borderTopColor }; };
  const d = document.documentElement;
  const tb = document.querySelector('.tabbar'); const wrap = document.getElementById('xlTabWrap');
  const strong = document.querySelector('.trust-text strong'); const span = document.querySelector('.trust-text span');
  const strongR = strong.getBoundingClientRect(), spanR = span.getBoundingClientRect();
  const lines = (el) => { const r = document.createRange(); r.selectNodeContents(el); return r.getClientRects().length; };
  return {
    vh: vh, vw: vw, overflow: d.scrollWidth - d.clientWidth,
    steps: box('#xlSteps'), card: box('.upload-card'), drop: box('#xlDropzone'), fileBtn: box('#xlFileBtn'), sampleBtn: box('#xlSampleBtn'),
    dzOr: box('.dz-or'), badge: box('.trust-badge'), title: box('#uploadTitle'), sub: box('.upload-head p'),
    quick: box('#xlQuickActions'), quickNote: box('#xlQuickNote'),
    titleText: document.getElementById('uploadTitle').textContent.trim(),
    subText: document.querySelector('.upload-head p').textContent.trim(),
    fileBtnText: document.getElementById('xlFileBtn').textContent.trim(),
    sampleBtnText: document.getElementById('xlSampleBtn').textContent.trim(),
    quickHeadText: document.querySelector('.quick-head').textContent.trim(),
    quickNoteText: document.getElementById('xlQuickNote').textContent.trim(),
    badgeText: document.querySelector('.trust-badge').textContent.replace(/\s+/g, ' ').trim(),
    badgeStrong: strong.textContent.trim(), badgeSpan: span.textContent.trim(),
    badgeStrongLines: lines(strong), badgeSpanLines: lines(span),
    badgeBreak: getComputedStyle(strong).wordBreak, badgeSpanBreak: getComputedStyle(span).wordBreak,
    badgeSameRow: Math.abs(strongR.top - spanR.top) < 6 && spanR.left > strongR.right - 2,
    badgeFits: strongR.right <= document.querySelector('.trust-badge').getBoundingClientRect().right + 1 && strongR.left >= document.querySelector('.trust-badge').getBoundingClientRect().left - 1,
    tabMore: box('#xlTabMore'), tabMoreText: document.getElementById('xlTabMore').textContent,
    tabWrapClass: wrap.className, tabScroll: { sw: tb.scrollWidth, cw: tb.clientWidth, left: tb.scrollLeft },
    tabMask: getComputedStyle(tb).maskImage || getComputedStyle(tb).webkitMaskImage || '',
    quickBtns: [...document.querySelectorAll('#xlQuickActions .quick-btn')].map(e => { const b = e.getBoundingClientRect(); const s = e.querySelector('strong');
      return { h: Math.round(b.height), w: Math.round(b.width), strongPx: parseFloat(getComputedStyle(s).fontSize), left: Math.round(b.left), right: Math.round(b.right), y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY) }; }),
    inline2025: (document.body.innerText.match(/엑셀표/g) || []).length,
    workHidden: document.getElementById('workView').hidden, uploadHidden: document.getElementById('uploadView').hidden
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

            # ---- PC 1440×900 ----
            ctx = b.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
            pg = ctx.new_page()
            errs, perrs = [], []
            pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
            pg.on("pageerror", lambda e: perrs.append(str(e)))
            pg.goto(URL, wait_until="load")
            pg.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            pg.wait_for_timeout(450)
            pc = pg.evaluate(MEASURE_JS)
            pg.screenshot(path=str(BASE / "v25-4-after-firstview-pc.png"))
            check("PC 1440×900 — 이득형 제목·부제 정확 · 업로드 카드 y<260 · [📂 파일 선택]·[✨ 파일 없이 샘플로 10초 체험] 모두 첫 화면 안",
                  pc["titleText"] == "카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리" and pc["subText"] == "엑셀·CSV 정리·합계, 셀러 마진·학원 청구·매장 발주·급여까지"
                  and pc["card"]["y"] < 260 and pc["fileBtn"]["bottom"] <= 900 and pc["sampleBtn"]["vis"] and pc["sampleBtn"]["bottom"] <= 900,
                  (pc["titleText"], pc["card"]["y"], pc["sampleBtn"]))
            check("PC — 안심 배지: '🔒 내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음' + '서버로 전송되지 않고…' 한 줄 · keep-all · 배지 안에 들어옴",
                  "내 파일은 밖으로 나가지 않아요 · 무료 · 가입 없음" in pc["badgeText"] and "서버로 전송되지 않고" in pc["badgeText"]
                  and pc["badgeStrongLines"] == 1 and pc["badgeSpanLines"] == 1 and pc["badgeSameRow"]
                  and pc["badgeBreak"] == "keep-all" and pc["badgeSpanBreak"] == "keep-all" and pc["badgeFits"],
                  (pc["badgeStrongLines"], pc["badgeSpanLines"], pc["badgeSameRow"], pc["badgeBreak"], pc["badgeFits"]))
            check("PC — 샘플 버튼 뚜렷한 보조 버튼(테두리 primary·굵은 글씨) · 자주 쓰는 정리 제목·안내 문구 통일 · 버튼 3개 유지 · overflow 0",
                  pc["sampleBtn"]["fw"] in ("800", "700") and pc["quickHeadText"] == "먼저 파일 올리고, 아래 버튼으로 바로 정리"
                  and "이동해요" in pc["quickNoteText"] and "버튼 하나로" not in pc["quickNoteText"]
                  and len(pc["quickBtns"]) == 3 and all(x["h"] >= 60 and x["strongPx"] >= 17 for x in pc["quickBtns"])
                  and pc["overflow"] == 0 and pc["inline2025"] == 0, (pc["sampleBtn"]["fw"], pc["quickHeadText"], pc["overflow"]))
            check("PC — 탭 › 힌트 숨김(display:none) · 단계 바 숨김 · '원본 파일' 체크박스 보임",
                  pc["tabMore"]["display"] == "none" and (not pc["steps"]["vis"]) and pg.locator("#xlMergeOrigChk").is_visible(), (pc["tabMore"]["display"],))
            pg.click("#xlSampleBtn")
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=10000)
            pg.wait_for_timeout(350)
            after = pg.evaluate("() => ({ stepsVisible: document.getElementById('xlSteps').getBoundingClientRect().height > 0, rows: document.querySelectorAll('#xlPreviewTable tbody tr').length })")
            check("PC — 샘플 체험 후 작업 화면 · 단계 바 표시 · 미리보기 표 로드", after["stepsVisible"] and after["rows"] > 0, after)
            check("PC — 콘솔 오류 0 · pageerror 0", len([e for e in errs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(perrs) == 0, (errs[:2], perrs[:2]))
            ctx.close()

            # ---- 모바일 390×844 ----
            ctx2 = b.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", is_mobile=True, has_touch=True, device_scale_factor=2)
            mp = ctx2.new_page()
            merrs, mperrs = [], []
            mp.on("console", lambda m: merrs.append(m.text) if m.type == "error" else None)
            mp.on("pageerror", lambda e: mperrs.append(str(e)))
            mp.goto(URL, wait_until="load")
            mp.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
            mp.wait_for_timeout(450)
            mob = mp.evaluate(MEASURE_JS)
            mp.screenshot(path=str(BASE / "v25-4-after-firstview-mobile.png"))
            check("모바일 390×844 — 제목 두 줄(keep-all, v25.6 기능 범위 제목) · 업로드 카드 y<300 · 파일 버튼·샘플 버튼 모두 844px 안",
                  mob["titleText"] == "카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리" and mob["title"]["h"] <= 60 and mob["title"]["right"] <= 390
                  and mob["card"]["y"] < 300 and mob["fileBtn"]["bottom"] <= 844 and mob["sampleBtn"]["bottom"] <= 844,
                  (mob["title"], mob["sub"], mob["card"]["y"], mob["sampleBtn"]))
            check("모바일 — '또는 파일을 여기로 끌어다 놓으세요' 숨김 · 샘플 버튼이 파일 버튼과 같은 너비(±2px)·바로 아래(간격 ≤14px)·높이 ≥48",
                  mob["dzOr"]["display"] == "none" and abs(mob["sampleBtn"]["w"] - mob["fileBtn"]["w"]) <= 2
                  and 0 <= mob["sampleBtn"]["y"] - mob["drop"]["bottom"] <= 14 and mob["sampleBtn"]["h"] >= 48
                  and mob["sampleBtn"]["left"] >= -1 and mob["sampleBtn"]["right"] <= 391,
                  (mob["dzOr"]["display"], mob["sampleBtn"], mob["fileBtn"], mob["drop"]["bottom"]))
            check("모바일 — 안심 배지 keep-all 단어 단위 줄바꿈(잘림 0) · '밖으로 나가지 않아요'·'전송되지 않고' 모두 표시 · 배지 안에 들어옴",
                  mob["badgeBreak"] == "keep-all" and mob["badgeSpanBreak"] == "keep-all" and "밖으로 나가지 않아요" in mob["badgeText"]
                  and "전송되지 않고" in mob["badgeText"] and mob["badgeFits"] and mob["badgeStrongLines"] <= 2 and mob["badgeSpanLines"] <= 2,
                  (mob["badgeStrongLines"], mob["badgeSpanLines"], mob["badgeFits"], mob["badge"]))
            check("모바일 — 탭 오른쪽 끝 › 힌트 표시(화면 안·opacity 1) · 탭 가로 스크롤 가능 · 마스크 유지 · overflow 0",
                  mob["tabMore"]["vis"] and mob["tabMore"]["opacity"] == "1" and mob["tabMoreText"] == "›"
                  and mob["tabMore"]["right"] <= 391 and mob["tabMore"]["left"] >= 300
                  and mob["tabScroll"]["sw"] > mob["tabScroll"]["cw"] and "linear-gradient" in mob["tabMask"]
                  and "tab-end" not in mob["tabWrapClass"] and mob["overflow"] == 0,
                  (mob["tabMore"], mob["tabScroll"], mob["tabWrapClass"], mob["overflow"]))
            # 탭 끝까지 스크롤 → › 사라짐
            mp.evaluate("() => { const tb = document.querySelector('.tabbar'); tb.scrollLeft = tb.scrollWidth; tb.dispatchEvent(new Event('scroll')); }")
            mp.wait_for_timeout(260)
            end_state = mp.evaluate("() => ({ cls: document.getElementById('xlTabWrap').className, op: getComputedStyle(document.getElementById('xlTabMore')).opacity })")
            check("모바일 — 탭을 끝까지 밀면 tab-end 클래스 · › 힌트 사라짐(opacity 0) · 다시 맨 앞으로", 
                  "tab-end" in end_state["cls"] and end_state["op"] == "0", end_state)
            mp.evaluate("() => { const tb = document.querySelector('.tabbar'); tb.scrollLeft = 0; tb.dispatchEvent(new Event('scroll')); }")
            mp.wait_for_timeout(200)
            back = mp.evaluate("() => ({ cls: document.getElementById('xlTabWrap').className, op: getComputedStyle(document.getElementById('xlTabMore')).opacity })")
            check("모바일 — 탭을 맨 앞으로 되돌리면 › 다시 표시", "tab-end" not in back["cls"] and back["op"] == "1", back)
            check("모바일 — 자주 쓰는 정리 3버튼 세로 1열 · 높이 ≥60 · 제목 ≥17px · 화면 안",
                  len(mob["quickBtns"]) == 3 and all(x["h"] >= 60 and x["strongPx"] >= 17 and x["left"] >= -1 and x["right"] <= 391 for x in mob["quickBtns"])
                  and mob["quickBtns"][1]["y"] >= mob["quickBtns"][0]["bottom"] and mob["quickBtns"][2]["y"] >= mob["quickBtns"][1]["bottom"],
                  mob["quickBtns"])
            mp.click("#xlSampleBtn")
            mp.wait_for_function("() => !document.getElementById('workView').hidden", timeout=10000)
            mp.wait_for_timeout(350)
            m_after = mp.evaluate("() => ({ stepsVisible: document.getElementById('xlSteps').getBoundingClientRect().height > 0, overflow: document.documentElement.scrollWidth - document.documentElement.clientWidth })")
            check("모바일 — 샘플 체험 후 단계 바 표시 · 가로 스크롤 0", m_after["stepsVisible"] and m_after["overflow"] == 0, m_after)
            # 로딩 오버레이 보조 문구 15px·keep-all (실제 표시 상태 확인)
            ov = mp.evaluate("""async () => {
              const p = window.__docHelper.withLoading('파일 읽는 중… (샘플.xlsx)', () => new Promise((r) => setTimeout(r, 500)));
              await new Promise((r) => setTimeout(r, 120));
              const sub = document.getElementById('xlBusySub'); const bar = document.querySelector('.busy-bar');
              const cs = getComputedStyle(sub); const cb = getComputedStyle(bar);
              const out = { subPx: parseFloat(cs.fontSize), subBreak: cs.wordBreak, barH: Math.round(bar.getBoundingClientRect().height), barBg: cb.backgroundColor, shown: !document.getElementById('xlBusyOverlay').hidden };
              await p; return out;
            }""")
            mp.wait_for_timeout(100)
            check("모바일 — 로딩 오버레이 보조 문구 15px·keep-all · 진행 막대 높이 8px(진한 회색 트랙) 표시", 
                  ov["shown"] and ov["subPx"] >= 15 and ov["subBreak"] == "keep-all" and ov["barH"] == 8, ov)
            check("모바일 — 콘솔 오류 0 · pageerror 0", len([e for e in merrs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(mperrs) == 0, (merrs[:2], mperrs[:2]))
            ctx2.close()
            b.close()
    finally:
        server.terminate()


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== v25.4 초보자 UX 지적 반영 검증: {passed}/{len(results)} PASS =====")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
