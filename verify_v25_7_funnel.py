#!/usr/bin/env python3
"""엑셀싹 v25.7 — 개인정보 0% 이탈 지점·다운로드 완료 추적 검증 (독립 스크립트 · qa.yml 16 suites 무변경)

Playwright로 gtag 호출을 가로채(Mock) 실제 화면을 조작하며 검증한다.
 1) 정적: GA4 G-91T2HVEFFX · Clarity 1011bhy1skk(Strict) · data-clarity-mask 44곳 이상 · LICENSE All Rights Reserved 유지
          · v25.7 추적 요소(tab_switch · row_bucket · action_apply · diff_confirm_cancel · download_click · download_complete
            · error_shown · exit_stage(beacon) · Clarity 커스텀 태그 · 화이트리스트 sanitize) 존재
 2) 탭 이동: 5개 탭 클릭 → tab_switch {tab: seller/academy/store/text/excel} · 같은 탭 재클릭은 미발생
 3) 샘플 로드 → sample_load · Clarity 태그(last_stage/did_upload/did_download) · .xlsx/.csv 다운로드 완료
    → download_click(source=sample) → download_complete(row_bucket) + 기존 download 이벤트 유지 · 복사(copy) 경로
 4) 실제 파일 업로드(파일명·셀에 개인정보 심음) → file_upload {row_bucket} · 정리(trim)/중복 찾기 → action_apply
    → 저장 전 확인창 열기(diff_confirm_open) → 취소(diff_confirm_cancel) → 다시 열고 저장(download_complete real)
 5) 글 → 엑셀: 붙여넣기 변환 → action_apply{tab:text, action_type:text_to_rows} → 다운로드 완료(text)
 6) 오류 토스트 → error_shown {stage, error_code} (문구 원문·사용자 데이터 없음)
 7) pagehide → exit_stage {last_stage, max_stage, did_upload, did_download, last_tab, transport_type:'beacon'} 1회
    · pagehide/visibilitychange 연속 발사에도 중복 폭주 0(가드)
 8) 개인정보 0%: 모든 이벤트 파라미터를 화이트리스트로 전수 검사 — 파일명·셀 값·전화번호·금액·오류 문구·입력 텍스트 0건
결과: work/doc-helper-web/qa-v25-7-funnel-report.md
실행: python3 verify_v25_7_funnel.py
"""
import json
import os
import socket
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

_LIBDIR = "/workspace/.cache/chromium-libs/usr/lib/x86_64-linux-gnu"
if os.path.isdir(_LIBDIR):
    os.environ["LD_LIBRARY_PATH"] = _LIBDIR + ((":" + os.environ["LD_LIBRARY_PATH"]) if os.environ.get("LD_LIBRARY_PATH") else "")

import openpyxl
from playwright.sync_api import sync_playwright

BASE = Path(__file__).resolve().parent
PORT = 8877
URL = f"http://127.0.0.1:{PORT}/index.html"
TMP = Path(tempfile.mkdtemp(prefix="qa_v25_7_"))
results = []
ALL_EVENTS = []  # (flow, event list)

# ---------- 화이트리스트(허용 스키마) — 앱의 GA_EVENT_FIELDS와 동일 ----------
ALLOWED_TABS = {"excel", "seller", "academy", "store", "text"}
STAGES = ["land", "tab_switch", "quick_action", "data_loaded", "action_apply", "diff_confirm_open", "download_click", "download_complete"]
ALLOWED_EVENT_FIELDS = {
    "tab_switch": {"tab"},
    "quick_action": {"action"},
    "entry_click": {"entry"},
    "sample_load": {"tab"},
    "file_upload": {"upload_mode", "tab", "file_count", "row_bucket"},
    "action_apply": {"tab", "action_type"},
    "diff_confirm_open": {"kind"},
    "diff_confirm_cancel": {"kind"},
    "download": {"file_ext", "tab"},
    "download_click": {"tab", "format", "source"},
    "download_complete": {"tab", "format", "source", "row_bucket"},
    "tsv_copy": {"tab"},
    "result_share_copy": {"tab"},
    "recipe_export": {"count"},
    "recipe_import": {"count"},
    "error_shown": {"stage", "error_code"},
    "exit_stage": {"last_stage", "max_stage", "did_upload", "did_download", "last_tab", "transport_type"},
}
NUMERIC_FIELDS = {"file_count", "count"}
ALLOWED_VALUES = {
    "format": {"xlsx", "csv", "copy", "png"},
    "file_ext": {"xlsx", "csv"},
    "kind": {"xlsx", "csv"},
    "upload_mode": {"single", "multiple"},
    "source": {"real", "sample"},
    "row_bucket": {"0", "1-50", "51-500", "501-5000", "5000+"},
    "action": {"merge", "dup", "sum"},
    "entry": {"text", "dup", "biz"},
    "did_upload": {"yes", "no"},
    "did_download": {"yes", "no"},
    "transport_type": {"beacon"},
}


def check(name, ok, detail=""):
    d = "" if detail is None else str(detail)
    if len(d) > 420:
        d = d[:420] + "…"
    results.append((name, bool(ok), d))
    print(("PASS " if ok else "FAIL ") + name + ((" — " + d) if d else ""))


def write_xlsx(name, rows, sheet="Sheet1"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for r in rows:
        ws.append(r)
    out = TMP / name
    wb.save(out)
    return out


def install_mock(page):
    page.evaluate("""() => {
      window.__ga = [];
      window.gtag = function(){ window.__ga.push(Array.prototype.slice.call(arguments)); };
      window.__clarity = [];
      window.clarity = function(){ window.__clarity.push(Array.prototype.slice.call(arguments)); };
    }""")


def events(page):
    return page.evaluate("() => window.__ga || []")


def only_events(all_ev):
    return [e for e in all_ev if isinstance(e, list) and len(e) > 1 and e[0] == "event"]


def named(all_ev, name):
    return [e for e in only_events(all_ev) if e[1] == name]


def clear_ev(page):
    ALL_EVENTS.append(("step", events(page)))  # 지우기 전에 전수 검사용으로 보관
    page.evaluate("() => { window.__ga = []; window.__clarity = []; }")


def save_download(page, sel):
    with page.expect_download(timeout=15000) as dl:
        page.click(sel)
    d = dl.value
    return d.suggested_filename


def load(page, url=URL):
    page.goto(url, wait_until="domcontentloaded")
    page.wait_for_function("window.__docHelperReady !== undefined", timeout=20000)
    page.wait_for_function("typeof XLSX !== 'undefined'", timeout=30000)
    page.wait_for_timeout(180)


# ============================================================
# 1) 정적 검사
# ============================================================
def static_checks():
    src = (BASE / "index.html").read_text(encoding="utf-8")
    lic = (BASE / "LICENSE").read_text(encoding="utf-8")
    mask_count = src.count('data-clarity-mask="true"')
    check("정적 ① 보호 요소 — GA4 G-91T2HVEFFX ≥3 · Clarity 1011bhy1skk(Strict) · data-clarity-mask 44곳 이상 · canonical 유지",
          src.count("G-91T2HVEFFX") >= 3 and '"1011bhy1skk"' in src and "Strict" in src and mask_count >= 44
          and 'rel="canonical" href="https://kimmyeongjun175.github.io/excelssak/"' in src,
          f"mask={mask_count}")
    check("정적 ② LICENSE All Rights Reserved 유지(오픈소스 전환 없음)",
          "all rights reserved" in lic.lower() and "MIT" not in lic.replace("LIMITED", ""), "")
    need = [
        "trackEvent('tab_switch'", "trackEvent('action_apply'", "trackEvent('diff_confirm_cancel'",
        "trackDownloadClick(", "trackDownloadComplete(", "trackEvent('error_shown'", "sendExitStage",
        "transport_type: 'beacon'", "clarityTag('last_stage'", "clarityTag('did_upload'", "clarityTag('did_download'",
        "GA_EVENT_FIELDS", "gaSanitize", "function rowBucket", "'1-50'", "'51-500'", "'501-5000'", "'5000+'",
        "addEventListener('pagehide', sendExitStage)", "visibilitychange", "window.clarity('set'",
        "trackEvent('download', { file_ext: 'xlsx'", "trackEvent('download', { file_ext: 'csv'", "trackEvent('diff_confirm_open'",
        "trackEvent('quick_action'", "trackEvent('sample_load'", "trackEvent('result_share_copy'"
    ]
    missing = [t for t in need if t not in src]
    check("정적 ③ v25.7 추적 요소 전부 존재 — tab_switch·row_bucket·action_apply·diff_confirm_cancel·download_click·download_complete·error_shown·exit_stage(beacon)·Clarity 태그·화이트리스트",
          not missing, missing)
    # 화이트리스트 밖 값은 버려지는 구조: 파일명·메시지를 넘길 곳 자체가 없음(이벤트별 허용 키만 통과)
    i_tr = src.index("function trackEvent(name, params)")
    body = src[i_tr:i_tr + 900]
    check("정적 ④ trackEvent가 gaSanitize(화이트리스트)를 거쳐서만 전송 · 정의되지 않은 이벤트는 미전송",
          "gaSanitize(name, p)" in body and "if (!clean) return;" in body and "window.gtag('event', name, clean)" in body, "")
    # 파일 업로드 5개 탭 + 다운로드 경로가 모두 추적 헬퍼를 사용
    check("정적 ⑤ 업로드 경로 — 일반·텍스트·셀러·학원·매장 모두 trackFileUpload(row_bucket 포함)",
          src.count("trackFileUpload(") >= 10, src.count("trackFileUpload("))
    check("정적 ⑥ 다운로드 경로 — xlDownloadXlsx/Csv + downloadAoaXlsx/Csv + TSV·요약·학원 복사 + 리포트 PNG 모두 click→complete 추적",
          src.count("trackDownloadClick(") >= 8 and src.count("trackDownloadComplete(") >= 10,
          (src.count("trackDownloadClick("), src.count("trackDownloadComplete(")))


# ============================================================
# 2) 브라우저: 탭 이동
# ============================================================
def flow_tabs(pg):
    load(pg)
    install_mock(pg)
    for t in ["seller", "academy", "store", "text", "general"]:
        pg.click(f'.tab[data-tab="{t}"]')
        pg.wait_for_timeout(120)
    got = named(events(pg), "tab_switch")
    tabs = [e[2].get("tab") for e in got]
    check("탭 이동 — 5개 탭 클릭 → tab_switch 5건(순서 seller·academy·store·text·excel) · 파라미터는 {tab} 만",
          tabs == ["seller", "academy", "store", "text", "excel"] and all(set(e[2].keys()) == {"tab"} for e in got), got)
    # 같은 탭 재클릭 → 미발생
    pg.click('.tab[data-tab="general"]')
    pg.wait_for_timeout(120)
    got2 = named(events(pg), "tab_switch")
    check("탭 이동 — 이미 열린 탭을 다시 눌러도 tab_switch 중복 미발생", len(got2) == 5, len(got2))
    # Clarity 태그도 함께 갱신
    cl = pg.evaluate("() => window.__clarity || []")
    has_last = any(len(c) >= 3 and c[0] == "set" and c[1] == "last_stage" and c[2] == "tab_switch" for c in cl)
    check("Clarity 커스텀 태그 — clarity('set','last_stage','tab_switch') 호출", has_last, cl[-3:])
    ALL_EVENTS.append(("tabs", events(pg)))


# ============================================================
# 3) 브라우저: 샘플 로드 → 다운로드/복사
# ============================================================
def flow_sample_download(pg):
    load(pg)
    install_mock(pg)
    pg.click("#xlSampleBtn")
    pg.wait_for_timeout(450)
    sl = named(events(pg), "sample_load")
    check("샘플 로드 — sample_load {tab:'excel'} 유지", len(sl) == 1 and sl[0][2] == {"tab": "excel"}, sl)
    cl = pg.evaluate("() => window.__clarity || []")
    tags = {(c[1], c[2]) for c in cl if len(c) >= 3 and c[0] == "set"}
    check("Clarity 태그 — last_stage=data_loaded · did_upload=no · did_download=no",
          ("last_stage", "data_loaded") in tags and ("did_upload", "no") in tags and ("did_download", "no") in tags, sorted(tags))

    clear_ev(pg)
    fn_x = save_download(pg, "#xlDlXlsxBtn")
    pg.wait_for_timeout(250)
    ev = events(pg)
    dx_c = named(ev, "download_click")
    dx_d = named(ev, "download_complete")
    dx_old = named(ev, "download")
    check("샘플 .xlsx 다운로드 — download_click {tab:'excel', format:'xlsx', source:'sample'} → download_complete {row_bucket:'1-50'} · 기존 download {file_ext:'xlsx', tab:'excel'} 유지",
          fn_x.endswith(".xlsx")
          and dx_c == [["event", "download_click", {"tab": "excel", "format": "xlsx", "source": "sample"}]]
          and dx_d == [["event", "download_complete", {"tab": "excel", "format": "xlsx", "source": "sample", "row_bucket": "1-50"}]]
          and dx_old == [["event", "download", {"file_ext": "xlsx", "tab": "excel"}]],
          {"click": dx_c, "complete": dx_d, "old": dx_old})
    order = [e[1] for e in only_events(ev)]
    check("이벤트 순서 — download_click → download → download_complete",
          order.index("download_click") < order.index("download") < order.index("download_complete"), order)

    clear_ev(pg)
    fn_c = save_download(pg, "#xlDlCsvBtn")
    pg.wait_for_timeout(250)
    ev = events(pg)
    check("샘플 .csv 다운로드 — download_click{format:'csv'} → download_complete{format:'csv', source:'sample'} · 기존 download{file_ext:'csv'}",
          fn_c.endswith(".csv")
          and named(ev, "download_click")[0][2] == {"tab": "excel", "format": "csv", "source": "sample"}
          and named(ev, "download_complete")[0][2] == {"tab": "excel", "format": "csv", "source": "sample", "row_bucket": "1-50"}
          and named(ev, "download")[0][2] == {"file_ext": "csv", "tab": "excel"}, ev)

    clear_ev(pg)
    pg.click("#xlCopyTsvBtn")
    pg.wait_for_timeout(450)
    ev = events(pg)
    check("TSV 복사(copy) — download_click{format:'copy'} → tsv_copy·download_complete{format:'copy', source:'sample'}",
          named(ev, "download_click") and named(ev, "download_click")[0][2] == {"tab": "excel", "format": "copy", "source": "sample"}
          and named(ev, "tsv_copy") and named(ev, "tsv_copy")[0][2] == {"tab": "excel"}
          and named(ev, "download_complete") and named(ev, "download_complete")[0][2] == {"tab": "excel", "format": "copy", "source": "sample", "row_bucket": "1-50"},
          ev)
    cl = pg.evaluate("() => window.__clarity || []")
    tags = {(c[1], c[2]) for c in cl if len(c) >= 3 and c[0] == "set"}
    check("Clarity 태그 — 다운로드 후 last_stage=download_complete · did_download=yes", ("last_stage", "download_complete") in tags and ("did_download", "yes") in tags, sorted(tags))
    ALL_EVENTS.append(("sample", events(pg)))


# ============================================================
# 4) 브라우저: 실제 업로드 → 작업 → 확인창 취소/저장 → 글→엑셀 → 오류 → exit_stage
# ============================================================
SECRET_FILE = "고객명단_비밀_010-9999-8888.xlsx"
SECRET_ROWS = [
    ["이름", "전화번호", "메모"],
    [" 김비밀 ", "010-1234-5678", "  "],
    ["홍길동", "010-9876-5432", "VIP 고객"],
    ["", "", ""],
    ["박비밀", "010-5555-6666", "금액 3,000원"],
]


def flow_real_upload(pg):
    load(pg)
    install_mock(pg)
    f = write_xlsx(SECRET_FILE, SECRET_ROWS, sheet="고객비밀시트")
    pg.set_input_files("#xlFileInput", str(f))
    pg.wait_for_function("() => !document.getElementById('workView').hidden", timeout=15000)
    pg.wait_for_timeout(450)
    ev = events(pg)
    fu = named(ev, "file_upload")
    ok_keys = fu and set(fu[0][2].keys()) == {"upload_mode", "tab", "file_count", "row_bucket"}
    check("실제 업로드 — file_upload {upload_mode:'single', tab:'excel', file_count:1, row_bucket:'1-50'} (행 수 구간만)",
          len(fu) == 1 and fu[0][2].get("upload_mode") == "single" and fu[0][2].get("tab") == "excel"
          and fu[0][2].get("file_count") == 1 and fu[0][2].get("row_bucket") == "1-50" and ok_keys, fu)
    check("업로드 직후 — download_click·download_complete 미발생(아직 안 받음) · did_upload=yes Clarity 태그",
          not named(ev, "download_click") and not named(ev, "download_complete")
          and any(len(c) >= 3 and c[0] == "set" and c[1] == "did_upload" and c[2] == "yes" for c in pg.evaluate("() => window.__clarity || []")), "")

    # 정리(공백) → action_apply
    clear_ev(pg)
    pg.click("#xlTrimBtn")
    pg.wait_for_timeout(500)
    aa = named(events(pg), "action_apply")
    check("정리 실행 — action_apply {tab:'excel', action_type:'trim'}",
          len(aa) == 1 and aa[0][2] == {"tab": "excel", "action_type": "trim"}, aa)

    # 중복 찾기 → action_apply dup_find
    clear_ev(pg)
    pg.click("#dupFindBtn")
    pg.wait_for_timeout(500)
    aa = named(events(pg), "action_apply")
    check("중복 찾기 실행 — action_apply {tab:'excel', action_type:'dup_find'}",
          len(aa) == 1 and aa[0][2] == {"tab": "excel", "action_type": "dup_find"}, aa)

    # 저장 전 확인창 켜기 → 다운로드 클릭 → 확인창 열림 → 취소
    clear_ev(pg)
    pg.check("#xlDiffConfirmChk")
    pg.wait_for_timeout(120)
    pg.click("#xlDlXlsxBtn")
    pg.wait_for_timeout(650)
    ev = events(pg)
    op = named(ev, "diff_confirm_open")
    dc = named(ev, "download_click")
    check("확인창 켬 + 다운로드 클릭 — download_click(source:'real') → diff_confirm_open {kind:'xlsx'} · 아직 download_complete 없음",
          len(op) == 1 and op[0][2] == {"kind": "xlsx"} and len(dc) == 1 and dc[0][2] == {"tab": "excel", "format": "xlsx", "source": "real"}
          and not named(ev, "download_complete"), ev)

    clear_ev(pg)
    pg.click("#xlDiffCancel")
    pg.wait_for_timeout(300)
    ev = events(pg)
    cc = named(ev, "diff_confirm_cancel")
    check("확인창 취소 — diff_confirm_cancel {kind:'xlsx'} 1건 · download_complete 없음 · 토스트 오류 없음",
          len(cc) == 1 and cc[0][2] == {"kind": "xlsx"} and not named(ev, "download_complete") and not named(ev, "error_shown"), ev)

    # 다시 클릭 → 확인창 → 바로 저장 → 완료
    clear_ev(pg)
    pg.click("#xlDlXlsxBtn")
    pg.wait_for_timeout(650)
    check("다시 클릭 — diff_confirm_open 재발생 · download_click 1건(저장 버튼 클릭은 click로 중복 집계 안 함)",
          len(named(events(pg), "diff_confirm_open")) == 1 and len(named(events(pg), "download_click")) == 1, events(pg))
    fn = save_download(pg, "#xlDiffSaveXlsx")
    pg.wait_for_timeout(300)
    ev = events(pg)
    dn = named(ev, "download_complete")
    check("확인창 ‘바로 저장’ — download_complete {tab:'excel', format:'xlsx', source:'real', row_bucket:'1-50'} · 기존 download 유지 · download_click 추가 0(이번 클릭 1건뿐)",
          fn.endswith(".xlsx") and len(dn) == 1 and dn[0][2] == {"tab": "excel", "format": "xlsx", "source": "real", "row_bucket": "1-50"}
          and named(ev, "download") and len(named(ev, "download_click")) == 1 and not named(ev, "diff_confirm_cancel"), ev)

    # 글 → 엑셀: 붙여넣기 → 변환 → 다운로드
    pg.click('.tab[data-tab="text"]')
    pg.wait_for_timeout(200)
    clear_ev(pg)
    pg.fill("#textInput", "주문자 홍길동 010-1234-5678 30,000원\n김비밀 010-2222-3333 50,000원")
    pg.wait_for_timeout(800)
    aa = named(events(pg), "action_apply")
    check("글 → 엑셀 변환 — action_apply {tab:'text', action_type:'text_to_rows'} 1건(타이핑마다 아님)",
          len(aa) == 1 and aa[0][2] == {"tab": "text", "action_type": "text_to_rows"}, aa)
    clear_ev(pg)
    fn_t = save_download(pg, "#textDlXlsx")
    pg.wait_for_timeout(300)
    ev = events(pg)
    check("글 → 엑셀 다운로드 — download_click{tab:'text', format:'xlsx', source:'real'} → download_complete{tab:'text'} · 기존 download{file_ext:'xlsx', tab:'text'}",
          fn_t.endswith(".xlsx")
          and named(ev, "download_click")[0][2] == {"tab": "text", "format": "xlsx", "source": "real"}
          and named(ev, "download_complete")[0][2] == {"tab": "text", "format": "xlsx", "source": "real", "row_bucket": "1-50"}
          and named(ev, "download")[0][2] == {"file_ext": "xlsx", "tab": "text"}, ev)

    # 오류 토스트 → error_shown (찾을 내용을 비운 채 찾아 바꾸기 실행)
    pg.click('.tab[data-tab="general"]')
    pg.wait_for_timeout(200)
    clear_ev(pg)
    pg.fill("#xlFindInput", "")
    pg.click("#xlReplaceBtn")
    pg.wait_for_timeout(600)
    ev = events(pg)
    er = named(ev, "error_shown")
    check("오류 토스트 — error_shown {stage:단계 이름, error_code:'missing_input'} · 문구 원문 없는 1건 · download 이벤트 없음",
          len(er) == 1 and er[0][2].get("error_code") == "missing_input" and er[0][2].get("stage") in STAGES
          and not named(ev, "download_click") and not named(ev, "download_complete") and not named(ev, "action_apply"), er)

    # pagehide → exit_stage 1회
    clear_ev(pg)
    pg.evaluate("() => window.dispatchEvent(new Event('pagehide'))")
    pg.wait_for_timeout(200)
    ex = named(events(pg), "exit_stage")
    p = ex[0][2] if ex else {}
    check("pagehide → exit_stage 1건 — {last_stage, max_stage:'download_complete', did_upload:'yes', did_download:'yes', last_tab:'excel', transport_type:'beacon'}",
          len(ex) == 1 and set(p.keys()) == {"last_stage", "max_stage", "did_upload", "did_download", "last_tab", "transport_type"}
          and p.get("max_stage") == "download_complete" and p.get("last_stage") in STAGES
          and p.get("did_upload") == "yes" and p.get("did_download") == "yes" and p.get("last_tab") == "excel"
          and p.get("transport_type") == "beacon", ex)

    # 중복 폭주 가드: pagehide 반복 + visibilitychange(hidden) 연속
    for _ in range(4):
        pg.evaluate("() => window.dispatchEvent(new Event('pagehide'))")
    pg.evaluate("""() => {
      try { Object.defineProperty(document, 'visibilityState', { configurable: true, get: () => 'hidden' }); } catch (e) {}
      document.dispatchEvent(new Event('visibilitychange'));
      document.dispatchEvent(new Event('visibilitychange'));
    }""")
    pg.wait_for_timeout(200)
    ex2 = named(events(pg), "exit_stage")
    check("중복 폭주 가드 — 같은 상태로 pagehide 4회 + visibilitychange(hidden) 2회 더 보내도 exit_stage 총 1건 그대로",
          len(ex2) == 1, len(ex2))

    ALL_EVENTS.append(("real", events(pg)))


# ============================================================
# 5) 개인정보 0% — 모든 이벤트 전수 검사
# ============================================================
def privacy_checks():
    all_ev = []
    for _, ev in ALL_EVENTS:
        all_ev.extend(only_events(ev))
    raw = json.dumps(all_ev, ensure_ascii=False)
    forbidden = ["고객명단", "비밀", "김비밀", "박비밀", "홍길동", "010-", "0109999", "1234-5678", "9876", "3,000", "30,000", "50,000",
                 "VIP", ".xlsx", ".csv", "샘플_주문내역", "고객비밀시트", "먼저 글을", "내려받을", "오류", "파일"]
    hits = [w for w in forbidden if w in raw]
    check("개인정보 0% — 모든 이벤트 직렬화에 파일명·셀 값·전화번호·금액·시트명·오류 문구·'.xlsx' 확장자 0건",
          not hits, hits)
    bad_schema, bad_values = [], []
    for e in all_ev:
        nm = e[1]
        params = e[2] if len(e) > 2 and isinstance(e[2], dict) else {}
        if nm not in ALLOWED_EVENT_FIELDS:
            bad_schema.append((nm, params))
            continue
        extra = set(params.keys()) - ALLOWED_EVENT_FIELDS[nm]
        if extra:
            bad_schema.append((nm, sorted(extra)))
        for k, v in params.items():
            if k in NUMERIC_FIELDS:
                if not isinstance(v, int) or v < 0:
                    bad_values.append((nm, k, v))
                continue
            if k in ("tab", "last_tab"):
                if v not in ALLOWED_TABS:
                    bad_values.append((nm, k, v))
                continue
            if k in ("action_type", "stage", "last_stage", "max_stage", "error_code"):
                if not isinstance(v, str) or not v or len(v) > 24 or any(ch in v for ch in " 0123456789"):
                    bad_values.append((nm, k, v))
                continue
            if k in ALLOWED_VALUES and v not in ALLOWED_VALUES[k]:
                bad_values.append((nm, k, v))
    check("전수 스키마 검사 — 이벤트 이름·파라미터 키가 허용 목록 안에만 있고 값은 정해진 코드/숫자뿐",
          not bad_schema and not bad_values, {"schema": bad_schema[:5], "values": bad_values[:5]})
    names = sorted({e[1] for e in all_ev})
    need = {"tab_switch", "sample_load", "file_upload", "action_apply", "diff_confirm_open", "diff_confirm_cancel",
            "download_click", "download_complete", "download", "tsv_copy", "error_shown", "exit_stage"}
    check("이벤트 커버리지 — 이번 검증에서 확인된 이벤트 이름",
          need.issubset(set(names)), names)
    tab_vals = sorted({e[2].get("tab") for e in all_ev if isinstance(e[2], dict) and e[2].get("tab")})
    check("탭 이름 표준화 — 모든 이벤트의 tab 값이 excel/seller/academy/store/text 중 하나('general' 없음)",
          "general" not in tab_vals and set(tab_vals).issubset(ALLOWED_TABS), tab_vals)


def browser_checks():
    server = subprocess.Popen([sys.executable, "-m", "http.server", str(PORT), "--bind", "127.0.0.1"], cwd=str(BASE), stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    t0 = time.time()
    while time.time() - t0 < 10:
        try:
            s = socket.create_connection(("127.0.0.1", PORT), 0.4)
            s.close()
            break
        except OSError:
            time.sleep(0.15)
    try:
        with sync_playwright() as p:
            b = p.chromium.launch(headless=True, args=["--no-sandbox"])
            ctx = b.new_context(viewport={"width": 1440, "height": 900}, locale="ko-KR", accept_downloads=True)
            pg = ctx.new_page()
            errs, perrs = [], []
            pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
            pg.on("pageerror", lambda e: perrs.append(str(e)))
            flow_tabs(pg)
            flow_sample_download(pg)
            flow_real_upload(pg)
            check("전체 여정 — 콘솔 오류 0 · pageerror 0", len(errs) == 0 and len(perrs) == 0, (errs[:3], perrs[:3]))
            b.close()
    finally:
        server.terminate()
    privacy_checks()


def write_report():
    passed = sum(1 for _, ok, _ in results if ok)
    lines = ["# 엑셀싹 v25.7 — 이탈 지점·다운로드 완료 추적 검증 리포트", "",
             f"- 실행 시각: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
             f"- 결과: **{passed}/{len(results)} PASS**", ""]
    for name, ok, detail in results:
        lines.append(f"- {'✅ PASS' if ok else '❌ FAIL'} — {name}" + (f"  \n  `{detail}`" if detail else ""))
    (BASE / "qa-v25-7-funnel-report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")
    return passed, len(results)


def main():
    static_checks()
    browser_checks()
    passed, total = write_report()
    print(f"\n===== v25.7 퍼널 추적 검증: {passed}/{total} PASS =====")
    sys.exit(0 if passed == total else 1)


if __name__ == "__main__":
    main()
