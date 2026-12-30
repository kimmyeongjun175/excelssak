#!/usr/bin/env python3
"""엑셀싹 v25.3 — 제미나이 초보자 UX 심사 반영(첫 화면 다이어트) 검증

 1) 정적: 첫 화면 순서(업로드 카드 → 자주 쓰는 정리 → 지원 기능 접기) · 단계 바 초기 숨김 · 자물쇠 배지 삭제
          · "엑셀표" 제거(일반 첫 화면) · 로딩 부정문 제거 · 진행 막대(.busy-bar/busySlide) · 3초 안내(#xlBusySlow)
          · README·CHANGELOG v25.3 · qa.yml 16 suites 무변경 · LICENSE All Rights Reserved
 2) PC 1440×900: 첫 화면 안에 [파일 선택]·[샘플로 10초 체험] · 업로드 카드 y<260 · 접기 기본 닫힘 · overflow 0
 3) 모바일 390×844: 첫 화면 안에 [파일 선택]·[샘플] · 업로드 카드 y<300 · 큰 버튼 3개 세로 1열(높이≥60·17px)
 4) 파일 업로드 후: 단계 바 표시 · 작업 화면 정상 · 첫 화면 스크린샷 저장
    (v25-3-after-firstview-pc.png · v25-3-after-firstview-mobile.png)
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
PORT = 8855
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
    i_quick = src.index('id="xlQuickActions"')
    i_feat = src.index('id="xlFeatureFold"')
    i_upload_end = src.index("</section>", i_card)
    check("정적: 첫 화면 순서 — 업로드 카드 → 자주 쓰는 정리(#xlQuickActions) → 지원 기능 접기(#xlFeatureFold)",
          i_card < i_quick and i_quick < i_feat, (i_card, i_quick, i_feat))
    view = src[i_card:i_upload_end]
    check("정적: 일반 첫 화면에 '엑셀표' 없음 · 'CSV' 사용 · 자물쇠 배지 #xlLockBadge 삭제",
          "엑셀표" not in view and "CSV" in view and "xlLockBadge" not in src, "")
    # v25.6: 첫 화면 제목·부제가 기능 범위를 보이게 교체됨(제목 검사만 v25.6 문구로 갱신 · 버튼 검사는 그대로)
    check("정적: 첫 화면 제목 '카톡 주문·중복 주소·셀러 정산, 엑셀 한 번에 정리'(v25.6) · 부제 '엑셀·CSV 정리·합계, 셀러 마진·학원 청구·매장 발주·급여까지' · 큰 [📂 파일 선택] · [✨ 파일 없이 샘플로 10초 체험]",
          "카톡 주문·중복 주소·셀러 정산," in view and "엑셀 한 번에 정리" in view
          and "엑셀·CSV 정리·합계," in view and "셀러 마진·학원 청구·매장 발주·급여까지" in view
          and '>📂 파일 선택</button>' in view and "✨ 파일 없이 샘플로 10초 체험" in view, "")
    check("정적: 단계 바 #xlSteps 초기 hidden · showUploadView에서 숨김 · showWorkView에서 표시",
          re.search(r'<ol class="steps" id="xlSteps"[^>]*hidden>', src) is not None
          and "const st = $('xlSteps'); if (st) st.hidden = true;" in src
          and "const st = $('xlSteps'); if (st) st.hidden = false;" in src, "")
    check("정적: 드롭존 안내는 접기(#xlGuideFold details.mini-fold, 기본 닫힘) · 기능 칩 12개는 접기(#xlFeatureFold details.mini-fold, 기본 닫힘)",
          '<details class="mini-fold" id="xlGuideFold">' in src and '<details class="mini-fold" id="xlFeatureFold">' in src
          and " open" not in src[src.index('id="xlGuideFold"'):src.index('id="xlGuideFold"') + 80]
          and " open" not in src[src.index('id="xlFeatureFold"'):src.index('id="xlFeatureFold"') + 80], "")
    check("정적: 기능 칩 12개 유지 · '원본 파일' 체크박스 #xlMergeOrigChk 첫 화면에 보임(접기 밖)",
          len(re.findall(r"<li>", view[view.index('id="xlFeatureFold"'):])) == 12
          and view.index('id="xlMergeOrigChk"') < view.index('id="xlGuideFold"'), "")
    check("정적: 로딩 보조 문구 — 부정문 '멈춘 게 아니에요' 제거 · '내 기기 안에서 안전하게 처리 중이에요 · 잠시만 기다려 주세요' · 진행 막대 .busy-bar · 3초 안내 #xlBusySlow",
          "멈춘 게 아니에요" not in src and "내 기기 안에서 안전하게 처리 중이에요 · 잠시만 기다려 주세요" in src
          and 'class="busy-bar"' in src and "animation:busySlide" in src and 'id="xlBusySlow"' in src, "")
    check("정적 유지 — Clarity 1011bhy1skk · GA4 G-91T2HVEFFX · canonical · JSON-LD · LICENSE All Rights Reserved · qa.yml 16 suites",
          '"1011bhy1skk"' in src and src.count("G-91T2HVEFFX") >= 3 and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in src
          and '"@type": "FAQPage"' in src and '"@type": "WebApplication"' in src
          and "all rights reserved" in lic.lower() and len(re.findall(r"run:\s*python\s+test_\w+\.py", yml)) == 16, "")
    check("문서 — README v25.4 이력·현재 배지(version-v25.4·v25.5·v25.6 중 하나) · CHANGELOG '## v25.4'가 v25.3보다 최신",
          "v25.4" in readme and any(v in readme for v in ("version-v25.4", "version-v25.5", "version-v25.6", "version-v25.7")) and "QA-16%20suites" in readme
          and "## v25.4" in changelog and changelog.index("## v25.4") < changelog.index("## v25.3"), "")


MEASURE_JS = r"""() => {
  const vh = window.innerHeight, vw = window.innerWidth;
  const box = (sel) => { const e = document.querySelector(sel); if (!e) return null; const b = e.getBoundingClientRect(); const cs = getComputedStyle(e);
    return { y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY), h: Math.round(b.height), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right), vis: cs.display !== 'none' && b.width > 0 && b.height > 0, inVp: b.top < vh && b.bottom > 0 }; };
  const d = document.documentElement;
  return {
    vh: vh, vw: vw, overflow: d.scrollWidth - d.clientWidth,
    steps: box('#xlSteps'), card: box('.upload-card'), drop: box('#xlDropzone'), fileBtn: box('#xlFileBtn'), sampleBtn: box('#xlSampleBtn'),
    guide: box('#xlGuideFold'), feature: box('#xlFeatureFold'), quick: box('#xlQuickActions'), quickNote: box('#xlQuickNote'),
    guideOpen: document.getElementById('xlGuideFold').open, featureOpen: document.getElementById('xlFeatureFold').open,
    chipsVisible: (() => { const li = document.querySelector('#xlFeatureFold .feature-chips li'); return li ? li.checkVisibility() : false; })(),
    lockBadge: !!document.getElementById('xlLockBadge'),
    quickBtns: [...document.querySelectorAll('#xlQuickActions .quick-btn')].map(e => { const b = e.getBoundingClientRect(); const s = e.querySelector('strong'); const sp = e.querySelector('.quick-text span');
      return { y: Math.round(b.top + scrollY), bottom: Math.round(b.bottom + scrollY), h: Math.round(b.height), strongPx: parseFloat(getComputedStyle(s).fontSize), subPx: parseFloat(getComputedStyle(sp).fontSize), w: Math.round(b.width), left: Math.round(b.left), right: Math.round(b.right) }; }),
    headerBtnH: [...document.querySelectorAll('.header-actions .theme-toggle')].map(b => Math.round(b.getBoundingClientRect().height)),
    tabMask: getComputedStyle(document.querySelector('.tabbar')).maskImage || '',
    fileBtnText: document.getElementById('xlFileBtn').textContent.trim(),
    sampleBtnText: document.getElementById('xlSampleBtn').textContent.trim(),
    title: document.getElementById('uploadTitle').textContent.trim(),
    subTitle: document.querySelector('.upload-head p').textContent.trim(),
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
            pg.screenshot(path=str(BASE / "v25-3-after-firstview-pc.png"))
            check("PC 1440×900 — 첫 화면: 업로드 카드 y<260 · [📂 파일 선택]·[✨ 파일 없이 샘플로 10초 체험] 모두 900px 안",
                  pc["card"]["y"] < 260 and pc["fileBtn"]["vis"] and pc["fileBtn"]["bottom"] <= 900
                  and pc["sampleBtn"]["vis"] and pc["sampleBtn"]["bottom"] <= 900, (pc["card"]["y"], pc["fileBtn"], pc["sampleBtn"]))
            check("PC — 단계 바 숨김 · 자물쇠 배지 없음 · 안내/기능 접기 기본 닫힘(칩 숨김) · 자주 쓰는 정리는 업로드 카드 아래",
                  (not pc["steps"]["vis"]) and not pc["lockBadge"] and pc["guideOpen"] is False and pc["featureOpen"] is False
                  and pc["chipsVisible"] is False and pc["quick"]["y"] > pc["card"]["bottom"], (pc["steps"], pc["quick"]["y"], pc["card"]["bottom"]))
            check("PC — 큰 버튼 3개 유지(높이 ≥60 · 제목 ≥17px · 보조 ≥13px) · overflow 0 · '엑셀표' 0회",
                  len(pc["quickBtns"]) == 3 and all(x["h"] >= 60 and x["strongPx"] >= 17 and x["subPx"] >= 13 for x in pc["quickBtns"])
                  and pc["overflow"] == 0 and pc["inline2025"] == 0, (pc["quickBtns"], pc["overflow"], pc["inline2025"]))
            # 접기 열고 닫기
            pg.click("#xlGuideFold > summary"); pg.wait_for_timeout(120)
            g_open = pg.evaluate("() => ({ open: document.getElementById('xlGuideFold').open, h: Math.round(document.getElementById('xlGuideFold').querySelector('.mini-fold-body').getBoundingClientRect().height) })")
            pg.click("#xlFeatureFold > summary"); pg.wait_for_timeout(120)
            f_open = pg.evaluate("() => ({ open: document.getElementById('xlFeatureFold').open, chips: document.querySelectorAll('#xlFeatureFold .feature-chips li').length })")
            check("PC — '파일 올리기 안내 보기' 펼침 · '지원 기능 12가지 보기' 펼침(칩 12개)",
                  g_open["open"] and g_open["h"] > 20 and f_open["open"] and f_open["chips"] == 12, (g_open, f_open))
            # 샘플 체험 → 작업 화면 + 단계 바 표시
            pg.click("#xlSampleBtn")
            pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=10000)
            pg.wait_for_timeout(350)
            after = pg.evaluate("() => ({ stepsVisible: document.getElementById('xlSteps').getBoundingClientRect().height > 0, rows: document.querySelectorAll('#xlPreviewTable tbody tr').length })")
            check("PC — 샘플 체험 후 작업 화면 · 단계 바(#xlSteps) 표시 · 미리보기 표 로드",
                  after["stepsVisible"] and after["rows"] > 0, after)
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
            mp.screenshot(path=str(BASE / "v25-3-after-firstview-mobile.png"))
            check("모바일 390×844 — 첫 화면(844px) 안에 업로드 카드(y<300)·[📂 파일 선택]·[✨ 파일 없이 샘플로 10초 체험] 모두 들어옴",
                  mob["card"]["y"] < 300 and mob["fileBtn"]["bottom"] <= 844 and mob["sampleBtn"]["bottom"] <= 844
                  and mob["fileBtn"]["left"] >= -1 and mob["fileBtn"]["right"] <= 391, (mob["card"]["y"], mob["fileBtn"], mob["sampleBtn"]))
            check("모바일 — 단계 바 숨김 · overflow 0 · 탭 페이드 마스크 · 헤더 버튼 터치 높이 ≥44px · 자물쇠 배지 없음",
                  (not mob["steps"]["vis"]) and mob["overflow"] == 0 and "linear-gradient" in mob["tabMask"]
                  and len(mob["headerBtnH"]) >= 2 and all(h >= 44 for h in mob["headerBtnH"]) and not mob["lockBadge"],
                  (mob["overflow"], mob["headerBtnH"], bool(mob["tabMask"])))
            check("모바일 — 큰 버튼 3개 세로 1열 스택 · 높이 ≥60 · 제목 ≥17px · 화면 안(가로)",
                  len(mob["quickBtns"]) == 3 and all(x["h"] >= 60 and x["strongPx"] >= 17 and x["left"] >= -1 and x["right"] <= 391 for x in mob["quickBtns"])
                  and mob["quickBtns"][1]["y"] >= mob["quickBtns"][0]["bottom"] and mob["quickBtns"][2]["y"] >= mob["quickBtns"][1]["bottom"],
                  mob["quickBtns"])
            mp.click("#xlSampleBtn")
            mp.wait_for_function("() => !document.getElementById('workView').hidden", timeout=10000)
            mp.wait_for_timeout(350)
            m_after = mp.evaluate("() => ({ stepsVisible: document.getElementById('xlSteps').getBoundingClientRect().height > 0, overflow: document.documentElement.scrollWidth - document.documentElement.clientWidth })")
            check("모바일 — 샘플 체험 후 단계 바 표시 · 가로 스크롤 0", m_after["stepsVisible"] and m_after["overflow"] == 0, m_after)
            check("모바일 — 콘솔 오류 0 · pageerror 0", len([e for e in merrs if "favicon" not in e and "clarity" not in e.lower()]) == 0 and len(mperrs) == 0, (merrs[:2], mperrs[:2]))
            ctx2.close()
            b.close()
    finally:
        server.terminate()


def main():
    static_checks()
    browser_checks()
    passed = sum(1 for _, ok, _ in results if ok)
    print(f"\n===== v25.3 첫 화면 다이어트 검증: {passed}/{len(results)} PASS =====")
    sys.exit(0 if passed == len(results) else 1)


if __name__ == "__main__":
    main()
