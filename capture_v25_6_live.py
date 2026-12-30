#!/usr/bin/env python3
"""엑셀싹 v25.6 라이브 첫 화면 캡처 + 첫 화면 실제 DOM 요소 추출 (PC 1440×900 · 모바일 390×844)

- https://kimmyeongjun175.github.io/excelssak/ 에 접속해 첫 화면(뷰포트) 스크린샷을 저장
  · work/doc-helper-web/v25-6-after-pc.png
  · work/doc-helper-web/v25-6-after-mobile.png
- 첫 화면(뷰포트 안)에 실제로 보이는 요소의 위치(y)·문구를 DOM에서 그대로 뽑아 JSON으로 저장
  · work/doc-helper-web/v25-6-live-firstview-dom.json
"""
import json
import os
import sys
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
URL = sys.argv[1] if len(sys.argv) > 1 else "https://kimmyeongjun175.github.io/excelssak/"

EXTRACT_JS = r"""() => {
  const vw = window.innerWidth, vh = window.innerHeight;
  const visible = (el) => {
    const cs = getComputedStyle(el);
    if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) === 0) return false;
    const r = el.getBoundingClientRect();
    return r.width > 1 && r.height > 1;
  };
  const desc = (el) => {
    const r = el.getBoundingClientRect();
    const cs = getComputedStyle(el);
    return {
      tag: el.tagName.toLowerCase(),
      id: el.id || '',
      cls: (typeof el.className === 'string' ? el.className : '').slice(0, 80),
      text: (el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 220),
      y: Math.round(r.top + window.scrollY),
      x: Math.round(r.left),
      w: Math.round(r.width),
      h: Math.round(r.height),
      inViewport: r.bottom > 0 && r.top < vh,
      fontSize: cs.fontSize,
      fontWeight: cs.fontWeight
    };
  };
  const out = {};
  out.title = document.title;
  out.viewport = { w: vw, h: vh };
  out.docHeight = document.documentElement.scrollHeight;
  out.docWidth = document.documentElement.scrollWidth;
  out.horizontalOverflow = document.documentElement.scrollWidth - document.documentElement.clientWidth;
  out.visibleSections = [...document.querySelectorAll('header.site-header, .trust-badge, nav.tabbar, ol#xlSteps, #xlQuickActions, #xlQuickNote, .upload-card, .feature-chips, #faq, section, .faq-section, footer')]
    .filter(visible).map(desc);
  out.tabs = [...document.querySelectorAll('nav.tabbar .tab')].map(desc);
  out.quickButtons = [...document.querySelectorAll('#xlQuickActions .quick-btn')].map(desc);
  out.steps = [...document.querySelectorAll('#xlSteps li')].map(desc);
  out.h1 = desc(document.querySelector('h1'));
  out.tagline = desc(document.querySelector('.tagline'));
  out.trust = desc(document.querySelector('.trust-badge'));
  out.uploadCard = desc(document.querySelector('.upload-card'));
  out.uploadTitle = desc(document.querySelector('#uploadTitle'));
  out.dropzone = desc(document.querySelector('#xlDropzone'));
  out.fileBtn = desc(document.querySelector('#xlFileBtn'));
  out.sampleBtn = desc(document.querySelector('#xlSampleBtn'));
  out.quickNote = desc(document.querySelector('#xlQuickNote'));
  out.problemEntries = [...document.querySelectorAll('#xlProblemEntries .problem-btn')].map(desc);
  out.beforeAfter = desc(document.querySelector('#xlBeforeAfter'));
  out.beforeAfterImg = (() => { const i = document.getElementById('xlBeforeAfterImg'); if (!i) return null; const d = desc(i); d.naturalWidth = i.naturalWidth; d.naturalHeight = i.naturalHeight; d.loading = i.getAttribute('loading'); return d; })();
  out.chips = [...document.querySelectorAll('.feature-chips li')].map(desc);
  out.headerActions = [...document.querySelectorAll('.header-actions button')].map(desc);
  // 뷰포트 안에 실제로 보이는 버튼/링크/입력 전체
  out.interactiveInViewport = [...document.querySelectorAll('button, a, input, select, [role="button"], [role="tab"]')]
    .filter(visible).map(el => { const d = desc(el); d.inViewport = (el.getBoundingClientRect().top < vh && el.getBoundingClientRect().bottom > 0); return d; })
    .filter(d => d.inViewport);
  // 뷰포트 안에 보이는 모든 텍스트 노드를 가진 블록 (중복 제거: 가장 안쪽 요소만)
  const blocks = [...document.querySelectorAll('h1,h2,h3,p,strong,span,li,button,label,code,b')]
    .filter(el => visible(el) && el.getBoundingClientRect().top < vh && el.getBoundingClientRect().bottom > 0)
    .filter(el => ![...el.children].some(c => visible(c) && (c.innerText || '').trim().length > 0))
    .map(desc).filter(d => d.text.length > 0);
  out.textBlocksInViewport = blocks;
  out.h2s = [...document.querySelectorAll('h2')].filter(visible).map(desc);
  out.fontSizes = {
    body: getComputedStyle(document.body).fontSize,
    h1: getComputedStyle(document.querySelector('h1')).fontSize,
    tab: getComputedStyle(document.querySelector('nav.tabbar .tab')).fontSize,
    quickStrong: getComputedStyle(document.querySelector('.quick-text strong')).fontSize,
    dropTitle: getComputedStyle(document.querySelector('.dz-title')).fontSize,
    btn: getComputedStyle(document.querySelector('#xlFileBtn')).fontSize
  };
  out.loading = {
    overlayExists: !!document.getElementById('xlBusyOverlay'),
    overlayHidden: document.getElementById('xlBusyOverlay') ? document.getElementById('xlBusyOverlay').hidden : null,
    busyTitleId: !!document.getElementById('xlBusyTitle'),
    busySub: (document.getElementById('xlBusySub') || {}).textContent || '',
    version: (document.body.innerHTML.match(/v25\.\d+/g) || []).slice(0, 5)
  };
  return out;
}"""


def run():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
        result = {}

        # PC
        ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR")
        pg = ctx.new_page()
        pg.goto(URL, wait_until="load")
        pg.wait_for_function("window.__docHelperReady !== undefined", timeout=25000)
        pg.wait_for_timeout(600)
        pg.locator("#xlBeforeAfterImg").scroll_into_view_if_needed()
        pg.wait_for_function("() => { const i = document.getElementById('xlBeforeAfterImg'); return i && i.complete && i.naturalWidth > 0; }", timeout=10000)
        pg.evaluate("window.scrollTo(0, 0)"); pg.wait_for_timeout(300)
        pc_shot = BASE / "v25-6-after-pc.png"
        pg.screenshot(path=str(pc_shot), full_page=False)
        pc = pg.evaluate(EXTRACT_JS)
        result["pc"] = pc
        print("PC", pc_shot.stat().st_size, "B · docHeight", pc["docHeight"], "· overflow", pc["horizontalOverflow"],
              "· uploadCard y", pc["uploadCard"]["y"], "· dropzone y", pc["dropzone"]["y"])
        ctx.close()

        # Mobile
        ctx2 = browser.new_context(viewport={"width": 390, "height": 844}, locale="ko-KR", is_mobile=True, has_touch=True, device_scale_factor=2)
        mp = ctx2.new_page()
        mp.goto(URL, wait_until="load")
        mp.wait_for_function("window.__docHelperReady !== undefined", timeout=25000)
        mp.wait_for_timeout(600)
        mp.locator("#xlBeforeAfterImg").scroll_into_view_if_needed()
        mp.wait_for_function("() => { const i = document.getElementById('xlBeforeAfterImg'); return i && i.complete && i.naturalWidth > 0; }", timeout=10000)
        mp.evaluate("window.scrollTo(0, 0)"); mp.wait_for_timeout(300)
        m_shot = BASE / "v25-6-after-mobile.png"
        mp.screenshot(path=str(m_shot), full_page=False)
        mob = mp.evaluate(EXTRACT_JS)
        result["mobile"] = mob
        print("MOBILE", m_shot.stat().st_size, "B · docHeight", mob["docHeight"], "· overflow", mob["horizontalOverflow"],
              "· uploadCard y", mob["uploadCard"]["y"], "· dropzone y", mob["dropzone"]["y"])
        ctx2.close()
        browser.close()

    def _clean(o):
        if isinstance(o, str):
            return o.encode("utf-16", "surrogatepass").decode("utf-16", "ignore")
        if isinstance(o, list):
            return [_clean(v) for v in o]
        if isinstance(o, dict):
            return {_clean(k): _clean(v) for k, v in o.items()}
        return o
    result = _clean(result)
    out_json = BASE / "v25-6-live-firstview-dom.json"
    out_json.write_text(json.dumps(result, ensure_ascii=False, indent=1), encoding="utf-8")
    print("saved", out_json.name, out_json.stat().st_size, "B")


if __name__ == "__main__":
    run()
