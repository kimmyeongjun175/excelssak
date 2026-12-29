#!/usr/bin/env python3
"""엑셀싹 v9 검증 (Playwright + Chromium headless)

v9 = 제미나이 v8 재채점(review-gemini-v8.md) 82/100 — 실물 버그·보안·성능 패치 8개 반영:
1) [버그] 중복 id="sellerSaveNote" → 두 번째 p는 id="sellerSimilarSaveNote"로 분리 · sellerRenderResults가 그 요소만 갱신
2) [성능] sellerRebuild() 추가 합배송 후보: phoneLast4 버킷팅 + 비교 상한(같은 뒷4자리 폭주 시 브라우저 프리징 방지)
3) [보안] applySettingsObject()/importSettingsJson(): UNSAFE_KEYS 차단 · 1MB 상한 · costMap 2,000키 상한 · 숫자 타입·범위 정제 후 저장
4) [정확도] extractUnitNums()/unitNumsConflict(): 동·호수 불일치(101동 201호 vs 202호 · 한쪽에만 호 · 동 다름) 오탐 차단
5) [성능] 셀러 마진 입력 120ms 디바운스(키 입력마다 표 전체 innerHTML 재렌더 방지 · 저장은 즉시)
6) [성능] acadMatchPayments() nameSimplify 사전 캐싱 + 1차 정확 일치 Map 인덱싱 (1,000명×1,000건 빠른 매칭)
7) [정확도] weekKey 월요일 계산을 달력 날짜(new Date(y, m, d - wd))로 — DST 시간대(Africa/Cairo 2026-04)에서도 한 주로 합산
8) [UX] storeAddSales() 날짜 열 없는 파일 → 이전 기준 일수가 남는다는 안내 토스트
+ `이은` / `이은미` 2차 패스 부분 일치 오탐은 자동 완납되지 않고 '확인 대기'로 격리 유지 확인
- 콘솔 오류 0 / pageerror 0 / 서버 종료 확인
"""
import csv
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8771
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="v9test_"))

results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + str(detail)) if detail != "" else ""))


def wait_port(port, want_open=True, timeout=10):
    t0 = time.time()
    while time.time() - t0 < timeout:
        s = socket.socket()
        s.settimeout(0.4)
        try:
            s.connect(("127.0.0.1", port))
            s.close()
            if want_open:
                return True
        except OSError:
            s.close()
            if not want_open:
                return True
        time.sleep(0.15)
    return False


def write_csv(path, rows):
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(r)
    return path


def write_json(path, obj):
    path.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    return path


def fill(page, sel, val):
    el = page.query_selector(sel)
    el.fill(str(val))
    el.dispatch_event("input")


def reset_seller(page):
    page.click('.tab[data-tab="seller"]')
    if page.is_visible("#sellerResetBtn"):
        page.click("#sellerResetBtn")
    page.click("#sellerSettingsReset")
    page.wait_for_timeout(120)


def reset_academy(page):
    page.click('.tab[data-tab="academy"]')
    if page.is_visible("#acadResetBtn"):
        page.click("#acadResetBtn")
    page.click("#acadSettingsReset")
    page.wait_for_timeout(120)


def reset_store(page):
    page.click('.tab[data-tab="store"]')
    if page.is_visible("#storeResetBtn"):
        page.click("#storeResetBtn")
    page.click("#storeSettingsReset")
    page.wait_for_timeout(120)


def wait_text(page, sel, substr, timeout=8000):
    page.wait_for_function(
        "([sel, s]) => { const el = document.querySelector(sel); return !!el && el.textContent.includes(s); }",
        arg=[sel, substr], timeout=timeout,
    )


def seller_rows(page):
    return page.evaluate("""() => Array.from(document.querySelectorAll('#sellerOrderTable tbody tr')).map(tr => {
      const c = Array.from(tr.children).map(td => td.textContent.trim().replace(/\\s+/g, ' '));
      const b = tr.querySelector('.badge');
      return { name: c[3] || '', addr: c[5] || '', status: b ? b.textContent.trim() : '' };
    })""")


def acad_row(page, student):
    return page.evaluate("""(name) => {
      const tr = Array.from(document.querySelectorAll('#acadTable tbody tr'))
        .find((tr) => tr.children[1] && tr.children[1].textContent.trim().startsWith(name));
      if (!tr) return null;
      return {
        cells: Array.from(tr.children).map((td) => td.innerText.trim().replace(/\\s+/g, ' ')),
        badges: Array.from(tr.querySelectorAll('.badge')).map((b) => ({ text: b.textContent.trim(), cls: b.className, title: b.title }))
      };
    }""", student)


def main():
    index_html = (BASE / "index.html").read_text(encoding="utf-8")
    readme = (BASE / "README.md").read_text(encoding="utf-8")

    # ---------- 정적 검사 ----------
    check("index.html: id=\"sellerSaveNote\" 1개 · id=\"sellerSimilarSaveNote\" 1개 (중복 id 제거)",
          index_html.count('id="sellerSaveNote"') == 1 and index_html.count('id="sellerSimilarSaveNote"') == 1,
          (index_html.count('id="sellerSaveNote"'), index_html.count('id="sellerSimilarSaveNote"')))
    check("index.html: sellerRenderResults가 sellerSimilarSaveNote를 갱신 (sellerSaveNote 덮어쓰기 제거)",
          "$('sellerSimilarSaveNote').textContent" in index_html and "$('sellerSaveNote').textContent" not in index_html)
    check("index.html: phoneLast4 버킷팅·비교 상한 상수(SIM_MAX_BUCKET_PAIRS · SIM_MAX_TOTAL_PAIRS · simBuckets)",
          "SIM_MAX_BUCKET_PAIRS" in index_html and "SIM_MAX_TOTAL_PAIRS" in index_html and "simBuckets" in index_html)
    check("index.html: 설정 정제 상수(UNSAFE_SETTING_KEYS · MAX_COSTMAP_KEYS = 2000 · 1MB 상한)",
          "UNSAFE_SETTING_KEYS" in index_html and "MAX_COSTMAP_KEYS = 2000" in index_html
          and "1024 * 1024" in index_html and "settingValueAllowed" in index_html
          and "localStorage.setItem(SETTINGS_KEY, JSON.stringify(obj))" not in index_html)
    check("index.html: extractUnitNums/unitNumsConflict + 비교 전 차단",
          "function extractUnitNums(" in index_html and "function unitNumsConflict(" in index_html
          and "if (unitNumsConflict(oi.addr, oj.addr)) continue;" in index_html)
    check("index.html: sellerScheduleRender 120ms 디바운스",
          "function sellerScheduleRender()" in index_html and "sellerScheduleRender();" in index_html
          and "}, 120);" in index_html)
    check("index.html: acadMatchPayments nameSimplify 사전 캐싱(sNorm·pNorm) + exactIdx Map",
          "const sNorm = students.map" in index_html and "const pNorm = academy.payments.map" in index_html
          and "const exactIdx = new Map();" in index_html and "hits = exactIdx.get(pn) || [];" in index_html)
    check("index.html: weekKey 월요일 달력 계산 new Date(d.getFullYear(), d.getMonth(), d.getDate() - wd)",
          "const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - wd);" in index_html
          and "new Date(d.getTime() - wd * 86400000)" not in index_html)
    check("index.html: 날짜 없는 판매 파일 안내 문구('날짜 열이 없어 현재 기준 일수')",
          "날짜 열이 없어 현재 기준 일수(" in index_html and "기준 일수를 확인해 주세요." in index_html)
    check("README: v9 변경점 섹션 + 핵심 키워드(중복 id·버킷팅·프로토타입·동·호수·디바운스·Map 인덱싱·DST·기준 일수)",
          "v9 변경점" in readme and "sellerSimilarSaveNote" in readme and "phoneLast4" in readme
          and "프로토타입" in readme and "동·호수" in readme and "120ms" in readme
          and "exactIdx" in readme and "DST" in readme and "기준 일수" in readme
          and "test_v9.py" in readme)

    # ---------- 테스트 입력 파일 ----------
    seller_sim = write_csv(TMP / "v9_seller_sim.csv", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["S-1", "김민수", "010-1234-5678", "경기도 시흥시 배곧동 123-4 101호", "무선마우스", 1, 38000],
        ["S-2", "김민수(가족)", "010-9876-5678", "경기도 시흥시 배곧동 123-4 101호", "USB허브", 1, 21000],
    ])
    seller_unit = write_csv(TMP / "v9_seller_unit.csv", [
        ["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"],
        ["U-1", "김민수", "010-1111-5678", "경기도 시흥시 배곧동 123-4 101동 201호", "상품A", 1, 30000],
        ["U-2", "이민수", "010-9999-5678", "경기도 시흥시 배곧동 123-4 101동 202호", "상품B", 1, 20000],
        ["U-3", "박민수", "010-2222-5678", "경기도 시흥시 배곧동 123-4 101동 201호", "상품C", 1, 15000],
        ["U-4", "최민수", "010-3333-5678", "경기도 시흥시 배곧동 123-4 102동 201호", "상품D", 1, 10000],
        ["U-5", "정민수", "010-4444-5678", "경기도 시흥시 배곧동 123-4 101동", "상품E", 1, 9000],
    ])
    stress_rows = [["주문번호", "수취인명", "연락처", "주소", "상품명", "수량", "결제금액"]]
    for i in range(5000):
        stress_rows.append([
            f"ST-{i}", f"수취인{i:04d}", f"010-{1000 + (i % 8000):04d}-0000",
            f"서울특별시 강남구 테스트로 {100 + i}번길 {i % 997} {i % 50}층", "상품Z", 1, 10000,
        ])
    seller_stress = write_csv(TMP / "v9_seller_stress.csv", stress_rows)

    malicious = {
        "__proto__": {"polluted": True},
        "seller": {
            "feeRate": "9999", "vatRate": "-10", "shipCost": "Infinity", "unitCost": "NaN",
            "vatMode": "hacked", "carrier": "evil",
            "costMap": {"__proto__": 999, "constructor": 888, "prototype": 777, "무선마우스": 5000, "음수상품": -5, "무한상품": "Infinity"},
        },
        "academy": {"amountTol": "-50000", "discount": "999", "sessions": "1e9", "name": "테스트학원", "absentMode": "deduct"},
        "store": {"wage": "abc", "insRate": "9999", "days": "99999999", "payType": "99", "storeSize": "9plus", "night": "yes"},
    }
    mal_path = write_json(TMP / "v9_malicious_settings.json", malicious)

    cap_map = {"무선마우스": 5000}
    for i in range(2499):
        cap_map[f"상품{i:04d}"] = 1000 + i
    cap_path = write_json(TMP / "v9_costmap_cap.json", {"seller": {"costMap": cap_map}})

    big_path = TMP / "v9_oversize_settings.json"
    big_path.write_text(json.dumps({"seller": {"feeRate": "7.5"}}) + (" " * (1100 * 1024)), encoding="utf-8")

    valid_path = write_json(TMP / "v9_valid_settings.json", {
        "seller": {"feeRate": "7.5", "vatRate": "12", "vatMode": "excluded", "shipCost": "3000", "unitCost": "13000", "carrier": "logen",
                   "costMap": {"무선마우스 | 블랙": 4000}},
        "academy": {"name": "합격학원", "sessions": "10", "absentMode": "deduct", "discount": "15", "amountTol": "750", "typo2": True, "smsFormat": "ppurio"},
        "store": {"days": "14", "wage": "11000", "lead": "12", "safety": "5", "payType": "33", "insRate": "8.8",
                  "night": False, "holiday": False, "storeSize": "under5", "rateYear": "2027"},
    })

    acad_lIm = write_csv(TMP / "v9_acad_ieun_students.csv", [
        ["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"],
        ["김영수", "이은", "010-1111-2222", "300000", "0"],
    ])
    acad_lIm_bank = write_csv(TMP / "v9_acad_ieun_bank.csv", [
        ["입금일시", "입금자명", "입금액", "적요"],
        ["2027-01-03 09:00", "이은미 12월", "300000", "수강료"],
    ])
    acad_big_students_rows = [["수강생", "보호자", "연락처", "월 수강료", "결석 횟수"]]
    acad_big_bank_rows = [["입금일시", "입금자명", "입금액", "적요"]]
    for i in range(1, 1001):
        acad_big_students_rows.append([f"학생{i:04d}", f"보호자{i:04d}", f"010-2000-{i:04d}", "300000", "0"])
        if i <= 500:
            acad_big_bank_rows.append(["2027-01-03 09:00", f"보호자{i:04d}", "300000", "수강료"])
        else:
            acad_big_bank_rows.append(["2027-01-03 09:10", f"입금자X{i:04d}", "300000", "수강료"])
    acad_big_students = write_csv(TMP / "v9_acad_big_students.csv", acad_big_students_rows)
    acad_big_bank = write_csv(TMP / "v9_acad_big_bank.csv", acad_big_bank_rows)

    dst_att = write_csv(TMP / "v9_dst_att.csv", [
        ["이름", "날짜", "출근", "퇴근", "휴게(분)"],
        ["박경계", "2026-04-20", "09:00", "12:00", 0],
        ["박경계", "2026-04-21", "09:00", "12:00", 0],
        ["박경계", "2026-04-22", "09:00", "12:00", 0],
        ["박경계", "2026-04-23", "09:00", "12:00", 0],
        ["박경계", "2026-04-24", "09:00", "12:00", 0],
        ["박경계", "2026-04-25", "09:00", "12:00", 0],
        ["박경계", "2026-04-26", "09:00", "12:00", 0],
    ])

    sales_dated_rows = [["상품명", "판매일", "판매수량"]]
    for d in range(1, 11):
        sales_dated_rows.append(["무선마우스", f"2026-12-{d:02d}", 1])
    sales_dated = write_csv(TMP / "v9_sales_dated.csv", sales_dated_rows)
    sales_nodate = write_csv(TMP / "v9_sales_nodate.csv", [
        ["상품명", "판매수량"],
        ["무선마우스", 30],
    ])

    server = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"],
        cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    ok_up = wait_port(PORT, True)
    check("테스트 HTTP 서버 기동(127.0.0.1:%d)" % PORT, ok_up)
    if not ok_up:
        server.terminate()
        return 1

    console_errors = []
    page_errors = []

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            page = ctx.new_page()
            page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
            page.on("pageerror", lambda e: page_errors.append(str(e)))

            page.goto(URL, wait_until="domcontentloaded")
            page.evaluate("localStorage.clear()")
            page.reload(wait_until="domcontentloaded")
            page.wait_for_function("window.__docHelperReady !== undefined")
            page.wait_for_timeout(250)
            check("SheetJS CDN 로드 성공", page.evaluate("() => window.__docHelperReady") is True)

            # =========================================================
            # 1) 중복 id 수정 — 저장 바 span 과 추가 합배송 안내 p 분리
            # =========================================================
            page.click('.tab[data-tab="seller"]')
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(250)
            dup_ids = page.evaluate("""() => {
              const all = Array.from(document.querySelectorAll('[id]')).map((e) => e.id);
              const seen = {}, dup = [];
              all.forEach((x) => { if (seen[x]) { if (dup.indexOf(x) === -1) dup.push(x); } seen[x] = 1; });
              return dup;
            }""")
            check("DOM 전체 중복 id 0개 (seller 결과 렌더 후)", len(dup_ids) == 0, dup_ids)
            check("저장 바(#sellerSaveNote)와 추가 합배송 안내(#sellerSimilarSaveNote) 각각 1개",
                  page.evaluate("document.querySelectorAll('#sellerSaveNote').length") == 1
                  and page.evaluate("document.querySelectorAll('#sellerSimilarSaveNote').length") == 1)

            reset_seller(page)
            page.set_input_files("#sellerFileInput", str(seller_sim))
            wait_text(page, "#sellerFileNote", "2건")
            page.wait_for_timeout(250)
            save_note = page.inner_text("#sellerSaveNote")
            sim_note = page.inner_text("#sellerSimilarSaveNote")
            check("추가 합배송 후보 문구는 #sellerSimilarSaveNote에 표시(1묶음·2건·최대 2,500원)",
                  "추가 합배송 후보 1묶음(2건) 확정 시 최대 2,500원 더 절약" in sim_note, sim_note)
            check("저장 바 #sellerSaveNote는 '💾 설정 자동 저장됨' 유지 · 합배송 문구로 덮어쓰이지 않음",
                  "설정 자동 저장됨" in save_note and "추가 합배송" not in save_note, save_note)
            # 설정 저장(paintSaveNotes) → 2초 뒤 원복 → 합배송 문구가 지워지지 않는지
            fill(page, "#sellerFeeRate", "6")
            page.wait_for_timeout(300)
            mid_save = page.inner_text("#sellerSaveNote")
            page.wait_for_timeout(2100)
            after_save = page.inner_text("#sellerSaveNote")
            after_sim = page.inner_text("#sellerSimilarSaveNote")
            check("saveSettings 후 저장 바 '방금 저장' → 2초 뒤 '설정 자동 저장됨' 원복 · 합배송 문구 유지(서로 덮어쓰기 0)",
                  "방금 저장" in mid_save and after_save.strip() == "💾 설정 자동 저장됨"
                  and "추가 합배송 후보 1묶음(2건)" in after_sim, (mid_save, after_save, after_sim))

            # =========================================================
            # 4) 동·호수 불일치 오탐 차단 (같은 전화 뒷4자리 5678)
            # =========================================================
            reset_seller(page)
            page.set_input_files("#sellerFileInput", str(seller_unit))
            wait_text(page, "#sellerFileNote", "5건")
            page.wait_for_timeout(250)
            sim_lis = page.eval_on_selector_all("#sellerSimilarGroups li", "els => els.map(e => e.textContent.replace(/\\s+/g, ' ').trim())")
            rows_v9 = seller_rows(page)
            badges = [r["status"] for r in rows_v9]
            check("101동 201호 vs 101동 202호(같은 뒷4자리) → 추가 합배송 후보 차단",
                  len(sim_lis) == 1 and all("202호" not in s for s in sim_lis)
                  and badges[1] == "—" and badges[3] == "—", (sim_lis, badges))
            check("한쪽에만 호수(101동 vs 101동 201호) → 차단 · 다른 동(102동 201호) → 차단",
                  badges[4] == "—" and badges[3] == "—", badges)
            check("같은 101동 201호 2건(김민수·박민수)은 추가 합배송 후보 1묶음 · 2건 45,000원 · 주소 유사 100%",
                  len(sim_lis) == 1 and "김민수 · 박민수" in sim_lis[0] and "주소 유사 100%" in sim_lis[0] and "2건 · 45,000원" in sim_lis[0],
                  sim_lis)
            check("상태 배지: 추가 합배송 후보 2건(U-1·U-3) · 나머지 3건 —",
                  badges == ["추가 합배송 후보", "—", "추가 합배송 후보", "—", "—"], badges)

            # =========================================================
            # 2) 5,000건 같은 전화 뒷4자리(0000) 폭주 — 프리징 방지
            # =========================================================
            reset_seller(page)
            t0 = time.time()
            page.set_input_files("#sellerFileInput", str(seller_stress))
            page.wait_for_function("document.getElementById('sellerFileNote').textContent.includes('5000건')", timeout=15000)
            elapsed = time.time() - t0
            page.wait_for_timeout(150)
            check("5,000건 전원 같은 전화 뒷4자리(0000) 통합 완료 — %.2f초 (3초 이내)" % elapsed, elapsed < 3.0, round(elapsed, 3))
            check("통합 주문 5,000건 · 비교 상한(simCapped) 작동 · 상한 안내 문구 표시",
                  page.inner_text("#sellerStatOrders").strip() == "5,000"
                  and page.evaluate("window.__docHelper.seller.simCapped") is True
                  and "비교를 일부만 했습니다" in page.inner_text("#sellerSimilarSaveNote"),
                  (page.inner_text("#sellerStatOrders"), page.evaluate("window.__docHelper.seller.simCapped"), page.inner_text("#sellerSimilarSaveNote")))

            # =========================================================
            # 5) 셀러 마진 입력 120ms 디바운스
            # =========================================================
            reset_seller(page)
            page.click("#sellerSampleBtn")
            page.wait_for_selector("#sellerResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(250)
            deb = page.evaluate("""() => new Promise((resolve) => {
              const table = document.getElementById('sellerOrderTable');
              let calls = 0;
              const mo = new MutationObserver(() => { calls++; });
              mo.observe(table, { childList: true, subtree: true });
              const inp = document.getElementById('sellerUnitCost');
              const costBefore = document.getElementById('sellerCalcCost').textContent;
              ['13000', '14000', '15000', '16000', '17000'].forEach((v) => {
                inp.value = v;
                inp.dispatchEvent(new Event('input', { bubbles: true }));
              });
              let saved = '';
              try { saved = JSON.parse(localStorage.getItem('doc-helper-settings-v1')).seller.unitCost; } catch (e) {}
              const costAt0 = document.getElementById('sellerCalcCost').textContent;
              setTimeout(() => {
                const costAt60 = document.getElementById('sellerCalcCost').textContent;
                setTimeout(() => {
                  mo.disconnect();
                  resolve({ calls, saved, costBefore, costAt0, costAt60, costAfter: document.getElementById('sellerCalcCost').textContent });
                }, 220);
              }, 60);
            })""")
            check("연속 5회 입력 직후(60ms)에는 표 재렌더 없음(즉시 반영 0)",
                  deb["costAt60"] == deb["costBefore"] and deb["costAt0"] == deb["costBefore"], deb)
            check("120ms 디바운스 후 1회만 재렌더(calls=1) · 원가 재계산 반영", deb["calls"] == 1 and deb["costAfter"] != deb["costBefore"], deb)
            check("입력 즉시 설정은 저장(localStorage unitCost=17000) — 저장은 디바운스하지 않음", deb["saved"] == "17000", deb["saved"])

            # =========================================================
            # 3) 설정 JSON 정제 — 프로토타입 오염 · 범위 · 1MB · 2,000키
            # =========================================================
            page.set_input_files("#settingsImportInput", str(mal_path))
            page.wait_for_function("document.getElementById('toast').textContent.includes('복원했습니다')", timeout=5000)
            page.wait_for_timeout(200)
            sec = page.evaluate("""() => {
              const s = window.__docHelper.settings;
              const cm = s.seller.costMap;
              return {
                feeRate: s.seller.feeRate, vatRate: s.seller.vatRate, shipCost: s.seller.shipCost, unitCost: s.seller.unitCost,
                vatMode: s.seller.vatMode, carrier: s.seller.carrier,
                cmKeys: Object.keys(cm), cmMouse: cm['무선마우스'],
                cmHasProto: Object.prototype.hasOwnProperty.call(cm, '__proto__'),
                cmHasCtor: Object.prototype.hasOwnProperty.call(cm, 'constructor'),
                cmHasPrototype: Object.prototype.hasOwnProperty.call(cm, 'prototype'),
                polluted: ({}).polluted === undefined ? 'none' : String(({}).polluted),
                academyName: s.academy.name, amountTol: s.academy.amountTol, discount: s.academy.discount, sessions: s.academy.sessions,
                absentMode: s.academy.absentMode,
                wage: s.store.wage, insRate: s.store.insRate, days: s.store.days, payType: s.store.payType,
                storeSize: s.store.storeSize, night: s.store.night,
                stored: localStorage.getItem('doc-helper-settings-v1') || ''
              };
            }""")
            check("프로토타입 오염 차단: __proto__/constructor/prototype 키 무시 · Object.prototype 오염 0",
                  sec["cmHasProto"] is False and sec["cmHasCtor"] is False and sec["cmHasPrototype"] is False
                  and sec["polluted"] == "none" and sec["cmMouse"] == 5000 and len(sec["cmKeys"]) == 1,
                  (sec["cmKeys"], sec["cmMouse"], sec["polluted"]))
            check("비정상 숫자·범위·열거값 정제: feeRate '9999'·vatRate '-10'·shipCost 'Infinity'·unitCost 'NaN' → 기본값 유지",
                  sec["feeRate"] == "5" and sec["vatRate"] == "10" and sec["shipCost"] == "2500" and sec["unitCost"] == "12000"
                  and sec["vatMode"] == "included" and sec["carrier"] == "cj", sec)
            check("음수/무한 원가·잘못된 학원/매장 값 정제: amountTol '-50000'·discount '999'·sessions '1e9'·wage 'abc'·insRate '9999'·days '99999999'·payType '99'·storeSize '9plus'·night 'yes' → 기본값",
                  sec["amountTol"] == "1000" and sec["discount"] == "10" and sec["sessions"] == "8"
                  and sec["wage"] == "10700" and sec["insRate"] == "9.99" and sec["days"] == "30"
                  and sec["payType"] == "4ins" and sec["storeSize"] == "5plus" and sec["night"] is True,
                  {k: sec[k] for k in ["amountTol", "discount", "sessions", "wage", "insRate", "days", "payType", "storeSize", "night"]})
            check("정상 값은 반영: academy.name '테스트학원' · absentMode 'deduct'",
                  sec["academyName"] == "테스트학원" and sec["absentMode"] == "deduct", (sec["academyName"], sec["absentMode"]))
            check("localStorage에는 정제된 settings만 저장 — 원본 악성 문자열(9999/__proto__/polluted) 잔존 0",
                  '"9999"' not in sec["stored"] and "__proto__" not in sec["stored"] and "polluted" not in sec["stored"]
                  and '"feeRate":"5"' in sec["stored"], sec["stored"][:160])

            # costMap 2,000키 상한
            page.set_input_files("#settingsImportInput", str(cap_path))
            page.wait_for_function("Object.keys(window.__docHelper.settings.seller.costMap).length === 2000", timeout=5000)
            cap = page.evaluate("""() => {
              const cm = window.__docHelper.settings.seller.costMap;
              return { n: Object.keys(cm).length, mouse: cm['무선마우스'], last: cm['상품2498'], stored: (localStorage.getItem('doc-helper-settings-v1') || '').length };
            }""")
            check("costMap 2,500키 JSON → 앞 2,000키만 반영(상한 2,000) · 무선마우스 5,000 유지",
                  cap["n"] == 2000 and cap["mouse"] == 5000 and cap["last"] is None, cap)

            # 1MB 상한
            before = page.evaluate("() => JSON.stringify(window.__docHelper.settings.seller.costMap).length")
            page.set_input_files("#settingsImportInput", str(big_path))
            page.wait_for_function("document.getElementById('toast').textContent.includes('1MB')", timeout=5000)
            toast_big = page.inner_text("#toast")
            after = page.evaluate("() => JSON.stringify(window.__docHelper.settings.seller.costMap).length")
            check("1MB 초과 설정 파일 거부 — 오류 토스트 + 설정 변경 0", "1MB 이하" in toast_big and before == after, (toast_big, before, after))

            # 정상 설정 JSON은 그대로 복원 (과도한 검증 아님)
            page.set_input_files("#settingsImportInput", str(valid_path))
            page.wait_for_function("window.__docHelper.settings.seller.feeRate === '7.5'", timeout=5000)
            page.wait_for_timeout(200)
            v = page.evaluate("""() => ({
              fee: document.getElementById('sellerFeeRate').value, carrier: document.getElementById('sellerCarrierSel').value,
              vatMode: document.getElementById('sellerVatMode').value, unitCost: document.getElementById('sellerUnitCost').value,
              cmBlack: window.__docHelper.settings.seller.costMap['무선마우스 | 블랙'],
              acadName: document.getElementById('acadName').value, tol: document.getElementById('acadAmountTol').value,
              typo2: document.getElementById('acadTypo2Chk').checked, sms: document.getElementById('acadSmsFormatSel').value,
              storeWage: document.getElementById('storeWage').value, storeSize: document.getElementById('storeSizeSel').value,
              payType: document.getElementById('storePayType').value, pay33WarnVisible: !document.getElementById('storePay33Warn').hidden
            })""")
            check("정상 설정 JSON 복원: 7.5/12%/excluded/3000/13000/logen · 원가표 4000 · 학원 750/typo2/ppurio · 매장 11000/under5/33",
                  v["fee"] == "7.5" and v["carrier"] == "logen" and v["vatMode"] == "excluded" and v["unitCost"] == "13000"
                  and v["cmBlack"] == 4000 and v["acadName"] == "합격학원" and v["tol"] == "750" and v["typo2"] is True
                  and v["sms"] == "ppurio" and v["storeWage"] == "11000" and v["storeSize"] == "under5" and v["payType"] == "33",
                  v)

            # =========================================================
            # 6) acadMatchPayments — 이은/이은미 확인 대기 + 1,000×1,000 성능
            # =========================================================
            reset_academy(page)
            page.set_input_files("#acadFileInput", str(acad_lIm))
            page.wait_for_selector("#acadResult:not([hidden])", timeout=6000)
            page.wait_for_timeout(150)
            page.set_input_files("#acadBankInput", str(acad_lIm_bank))
            wait_text(page, "#acadMatchSummary", "입금 1건")
            page.wait_for_timeout(200)
            r = acad_row(page, "김영수")
            summary = page.inner_text("#acadMatchSummary")
            pending_list = page.inner_text("#acadPendingList")
            r_badges = [b["text"] for b in r["badges"]] if r else []
            check("이은 ↔ 이은미 12월 부분 일치(2차 패스): 자동 완납 아님 — '확인 대기' · 입금 0 · 승인 버튼",
                  r is not None and "확인 대기" in r_badges and "완납" not in r_badges
                  and not any(t.startswith("부분납") for t in r_badges)
                  and r["cells"][9] == "0" and "승인→완납" in r["cells"][10] and "이름 부분 일치" in r["cells"][10],
                  (r["cells"][9:11] if r else None, r_badges))
            check("요약 '확인 대기 1건' · 입금 확인 0원 · 대기 목록에 이은미 · 종전처럼 격리 유지",
                  page.inner_text("#acadStatPaid") == "0" and "확인 대기 1건" in summary and "이은미" in pending_list,
                  (page.inner_text("#acadStatPaid"), summary[:120]))

            reset_academy(page)
            page.set_input_files("#acadFileInput", str(acad_big_students))
            page.wait_for_selector("#acadResult:not([hidden])", timeout=10000)
            page.wait_for_timeout(200)
            t1 = time.time()
            page.set_input_files("#acadBankInput", str(acad_big_bank))
            page.wait_for_function("document.getElementById('acadMatchSummary').textContent.includes('입금 1000건')", timeout=20000)
            acad_elapsed = time.time() - t1
            page.wait_for_timeout(200)
            big_sum = page.inner_text("#acadMatchSummary")
            check("수강생 1,000명 × 입금 1,000건 매칭 완료 — %.2f초 (4초 이내)" % acad_elapsed, acad_elapsed < 4.0, round(acad_elapsed, 3))
            check("정확 일치 500건만 자동 완납 · 나머지 500건 미매칭 (Map 인덱싱 정확성)",
                  page.inner_text("#acadStatPaid") == "150,000,000" and "500건 매칭" in big_sum and "매칭 안 된 입금 500건" in big_sum,
                  (page.inner_text("#acadStatPaid"), big_sum[:200]))

            # =========================================================
            # 8) storeAddSales — 날짜 열 없는 파일 → 이전 기준 일수 안내
            # =========================================================
            reset_store(page)
            page.set_input_files("#storeSalesInput", str(sales_dated))
            wait_text(page, "#storeFileNote", "판매:")
            page.wait_for_timeout(200)
            check("날짜 있는 10일치 판매 파일 → 기준 일수 10일 자동 설정", page.input_value("#storeDays") == "10", page.input_value("#storeDays"))
            page.set_input_files("#storeSalesInput", str(sales_nodate))
            page.wait_for_function("document.getElementById('toast').textContent.includes('날짜 열이 없어')", timeout=6000)
            page.wait_for_timeout(150)
            toast_txt = page.inner_text("#toast")
            check("날짜 열 없는 파일: '날짜 열이 없어 현재 기준 일수(10일)로 계산합니다 — 기준 일수를 확인해 주세요' 토스트",
                  "날짜 열이 없어 현재 기준 일수(10일)로 계산합니다" in toast_txt and "기준 일수를 확인해 주세요" in toast_txt, toast_txt)
            check("이전 기준 일수(10일) 유지 · 일평균 표에도 10일 기준 반영(무선마우스 30개÷10일=3.00)",
                  page.input_value("#storeDays") == "10" and "최근 10일 판매 기준" in page.inner_text("#storeInvNote")
                  and "3.00" in page.inner_text("#storeInvTable"), page.inner_text("#storeInvNote"))

            # =========================================================
            # 7) weekKey DST 안전 — Africa/Cairo 2026-04 (04-24 DST 전환 주)
            # =========================================================
            dctx = browser.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", timezone_id="Africa/Cairo")
            dpage = dctx.new_page()
            derrs = []
            dpage.on("pageerror", lambda e: derrs.append(str(e)))
            dpage.goto(URL, wait_until="domcontentloaded")
            dpage.evaluate("localStorage.clear()")
            dpage.reload(wait_until="domcontentloaded")
            dpage.wait_for_function("window.__docHelperReady !== undefined")
            dpage.wait_for_timeout(200)
            tz_name = dpage.evaluate("Intl.DateTimeFormat().resolvedOptions().timeZone")
            dpage.click('.tab[data-tab="store"]')
            dpage.set_input_files("#storeAttInput", str(dst_att))
            dpage.wait_for_selector("#storePayResult:not([hidden])", timeout=6000)
            dpage.wait_for_timeout(250)
            pay_row = dpage.evaluate("() => Array.from(document.querySelectorAll('#storePayTable tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent.trim()))")
            check("DST 시간대(Africa/Cairo · %s) 7일(월~일)×3h=21h → 주휴수당 한 주로 합산 44,940원" % tz_name,
                  tz_name == "Africa/Cairo" and len(pay_row) == 1 and pay_row[0][0] == "박경계"
                  and pay_row[0][2:] == ["21.0", "224,700", "44,940", "0", "269,640", "26,937", "242,703"],
                  pay_row[0] if pay_row else pay_row)
            check("DST 컨텍스트 pageerror 0건", len(derrs) == 0, derrs[:2])
            dctx.close()

            check("콘솔 오류 0건", len(console_errors) == 0, console_errors[:3])
            check("pageerror 0건", len(page_errors) == 0, page_errors[:3])
            ctx.close()
            browser.close()
    finally:
        server.terminate()
        try:
            server.wait(timeout=5)
        except subprocess.TimeoutExpired:
            server.kill()
            server.wait(timeout=5)
        time.sleep(0.2)
        closed = wait_port(PORT, False, timeout=5)

    check("테스트 서버 종료 · 포트 %d 닫힘" % PORT, closed)

    passed = sum(1 for _, ok, _ in results if ok)
    failed = [(n, d) for n, ok, d in results if not ok]
    print(f"\n결과: {passed}/{len(results)} 통과")
    if failed:
        print("실패 항목:")
        for n, d in failed:
            print(" -", n, "|", d)
    (TMP / "results.json").write_text(json.dumps(results, ensure_ascii=False, indent=1), encoding="utf-8")
    print("임시 다운로드 폴더:", TMP)
    return 0 if not failed else 1


if __name__ == "__main__":
    sys.exit(main())
