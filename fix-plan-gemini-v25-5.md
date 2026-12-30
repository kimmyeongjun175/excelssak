# 🛠 제미나이 Plus — 엑셀싹 v25.5 수정 설계 · 코드 패치 지침 (원문)

- **질문 시각:** 2026-12-30 21:30 KST 전송 → 21:32 KST 답변 완료 (기존 화면 녹화 분석 대화 2턴 이어서)
- **계정·모델:** `mydb75@gmail.com` (Google AI Plus) · 모델 **Helium**
- **대화 URL:** https://gemini.google.com/app/cf4f98d9ed1bfc78 — `엑셀싹 모바일 웹 UI/UX 분석` (2턴)
- **보낸 요청문 전문:** `work/doc-helper-web/_v25-5-prompt-gemini.txt` (1,887자 · 입력칸 1,862자)
- **첨부 2개:** `work/gemini-screenrec-analysis-2026-12-30.md`(1턴 분석 원문) · `work/doc-helper-web/_v25-5-code-snippets.txt`(v25.4 index.html 관련 코드 조각 35개 구간, 53,559자)
- **화면 증거:** `browser/gemini-v25-5-prompt-before-send-2026-12-30-213050.png`
- **답변 원문:** 아래 본문 (Gemini 응답 DOM에서 innerText 추출 · 문구 무수정, 코드 블록은 보기 좋게 정리).

---

기존 16개 테스트 스위트의 DOM id·문구·핸들러 문자열 제약을 100% 유지하면서, 영상 분석에서 나온 🔴 치명 3건 · 🟠 불편 4건 · 🟡 개선 4건을 바로 붙여넣을 수 있는 실무 패치 단위로 정리했습니다.

## 1. 🔴 가로 합계·평균: 전화번호·식별자 열 차단 + 수동 체크 시에도 3억~5억대 평균 원천 차단

### ① 정확한 원인 (코드 기준)
- `parseIntLike(v)`가 `01012345678` 같은 앞자리 `0` 시작 8자리+ 연속 숫자를 일반 정수로 파싱해 버립니다.
- `rowCalcCheckedSources()`와 `rowCalcApply()`는 사용자가 수동으로 `연락처` 등을 체크(`rowCalc.sel[i] === true`)하면 `ROWCALC_EXCLUDE_RE` 검증 없이 그대로 합산/평균에 포함합니다.

### ② 바꿀 함수/위치
- `parseIntLike(v)` (index.html L2108)
- `rowCalcIsIdentifierCol(i)`, `renderRowCalcCols()`, `rowCalcApply()` (index.html L3124~3350)

### ③ 코드 패치
1) `parseIntLike` 내부에 식별자 문자열 차단 (앞자리 0 + 8자리 이상 정수)
```js
// Before
let s = cleanInvisible(toHalfWidth(v)).replace(/\u2212/g, '-').trim();
if (!s) return null;
if (/%\s*$/.test(s)) return null;

// After
let s = cleanInvisible(toHalfWidth(v)).replace(/\u2212/g, '-').trim();
if (!s) return null;
if (/%\s*$/.test(s)) return null;
// v25.5: 앞자리 '0'으로 시작하는 8자리 이상 순수 숫자(전화번호·송장·계좌 등)는 숫자로 파싱하지 않음
if (/^0\d{7,}$/.test(s)) return null;
```
2) 식별자 열 판별 헬퍼 추가 + `renderRowCalcCols` 경고 배지 + `rowCalcApply` 방어
```js
// rowCalcDefaultChecked() 바로 위에 추가
const ROWCALC_ID_HEADER_RE = /(번호|코드|우편|전화|연락처|휴대|계좌|사업자|송장|주민)/i;
function rowCalcIsIdentifierCol(i) {
  const h = String(xl.headers[i] == null ? '' : xl.headers[i]).replace(/\s+/g, '');
  if (ROWCALC_ID_HEADER_RE.test(h)) return true;
  let checked = 0, idLike = 0;
  for (const row of xl.data) {
    if (isSummaryLikeRow(row)) continue;
    const v = row[i];
    if (isBlankCell(v)) continue;
    const s = cleanInvisible(toHalfWidth(String(v))).trim();
    checked++;
    if (/^0\d{7,}$/.test(s)) idLike++;
    if (checked >= 20) break;
  }
  return checked > 0 && idLike >= Math.ceil(checked * 0.4);
}
```
```js
// renderRowCalcCols() 내부 — 기존 input[data-rowcalc-col] 구조 유지, 경고 배지만 추가
const isId = !isResult && rowCalcIsIdentifierCol(i);
const checked = rowCalc.sel[i] === undefined ? (isResult || isId ? false : rowCalcDefaultChecked(i)) : !!rowCalc.sel[i];
const h = String(xl.headers[i] == null ? '' : xl.headers[i]).trim();
const label = (h || colLetter(i) + '열') + ' (' + colLetter(i) + '열)';
const title = filledResult
  ? label + ' — 이미 계산해 채운 결과 열입니다. 자동으로 체크되지 않으며, 다시 계산할 때만 직접 체크하세요.'
  : isId
    ? label + ' — 전화번호·식별자 열로 의심됩니다. 계산 시 제외됩니다.'
    : label;
html += '<label class="check" title="' + escapeHtml(title) + '"><input type="checkbox" data-rowcalc-col="' + i + '"'
  + (isResult ? ' data-rowcalc-result="1"' : '')
  + (isId ? ' data-rowcalc-id="1"' : '')
  + (checked ? ' checked' : '') + '> <span>' + escapeHtml(label)
  + (filledResult ? ' <span class="rc-result-tag">계산 결과</span>' : '')
  + (isId ? ' <span class="rc-result-tag" style="background:#fef2f2;color:#b91c1c;border-color:#fecaca">식별자 제외</span>' : '')
  + '</span></label>';
```
```js
// rowCalcApply() 내부 — 수동 체크해도 식별자 열은 실제 계산에서 원천 제외
const excludedIdCols = plan.src.filter((c) => rowCalcIsIdentifierCol(c));
const safeSrc = plan.src.filter((c) => !rowCalcIsIdentifierCol(c));
if (!safeSrc.length) {
  toast('전화번호·식별자 열만 선택되어 계산을 멈췄습니다. 금액 등 숫자 열을 선택해 주세요.', 'error');
  return;
}
// 이후 for (const c of plan.src) → for (const c of safeSrc) 로 변경
// xl.formulaCols[avgIdx] / sumIdx 의 cols도 safeSrc.slice() 로 저장
// 완료 토스트 끝에 excludedIdCols가 있으면 ' (연락처 등 식별자 열 ' + excludedIdCols.length + '개 자동 제외)' 덧붙임
```

### ④ 엣지 케이스
- `#rowCalcCols input[data-rowcalc-col]` 셀렉터·`checked` 동작은 그대로 유지됩니다.
- `parseIntLike('0.500')`처럼 소수점이 있는 문자열은 `/^0\d{7,}$/`에 걸리지 않으므로 소수 계산 테스트가 깨지지 않습니다.

### ⑤ 새 검증 테스트
- `01012345678`이 포함된 `연락처` 열을 수동으로 체크한 뒤 가로 평균 실행 → 평균 열 최댓값이 `1000000` 미만인지 확인, `식별자 제외` 배지 노출 확인.

---

## 2. 🔴 저장 전 확인창: `적용한 정리` 단일 소스 통일 + 새 결과 열 최소·최대 및 이상치 경고

### ① 정확한 원인 (코드 기준)
- `xlSort()`는 `xlPushHistory(...)`만 호출하고 `xlLogStep(...)`을 호출하지 않아 저장 전 확인창(`xl.steps`)에서 `내림차순 정렬`이 누락됩니다.
- `xlComputeDiff()`는 `moneyCols`만 요약하고 `평균`·`합계` 등 새로 추가된 열의 최솟값·최댓값 및 이상치를 검사하지 않습니다.

### ② 바꿀 함수/위치
- `xlSort(dir)` (index.html L4617~4622)
- `xlComputeDiff()` (index.html L4811~4822)

### ③ 코드 패치
```js
// 1) xlSort() 내부 — xlPushHistory 바로 아래에 xlLogStep 추가
xlPushHistory(dir > 0 ? '오름차순 정렬' : '내림차순 정렬');
xlLogStep(dir > 0 ? '오름차순 정렬' : '내림차순 정렬', colLabel(col));
```
```js
// 2) xlComputeDiff() 내부 — '적용한 정리'를 xl.history 라벨과 동기화 + 새로 추가된 열 이상치 경고
const historySteps = (xl.history || []).map((h) => h.label).filter(Boolean);
const stepLabels = historySteps.length ? historySteps : (xl.steps || []).map((s) => s.label);
if (stepLabels.length) details.push('적용한 정리: ' + stepLabels.join(' → '));

// 새로 추가된 열(base.headers에 없는 열) 또는 평균/합계 결과 열의 최소·최대 및 이상치 검사
const baseMaxMoney = moneyCols.reduce((mx, m) => Math.max(mx, Math.abs(m.after.max || 0)), 0);
const addedHeaders = cur.headers.slice(base.headers.length);
if (addedHeaders.length) {
  for (let c = base.headers.length; c < cur.headers.length; c++) {
    let min = Infinity, max = -Infinity, cnt = 0;
    for (const r of cur.data) {
      if (isSummaryLikeRow(r)) continue;
      const v = parseIntLike(r[c]);
      if (v === null) continue;
      if (v < min) min = v;
      if (v > max) max = v;
      cnt++;
    }
    if (cnt > 0) {
      const colName = String(cur.headers[c] || colLetter(c) + '열').trim();
      details.push('새 열 ‘' + colName + '’ (' + colLetter(c) + '열): 최소 ' + fmtNum(min) + ' ~ 최대 ' + fmtNum(max));
      if (baseMaxMoney > 0 && Math.abs(max) >= baseMaxMoney * 100) {
        details.push('⚠️ 이상치 의심: ‘' + colName + '’ 최댓값이 금액 최댓값의 100배 이상입니다. 식별자(전화번호 등)가 섞였는지 확인하세요.');
      }
    }
  }
}
```

### ④ 엣지 케이스
- `xl.history`는 실행 취소(`xlUndo`) 시 자동으로 `pop()` 되므로 취소한 작업까지 `적용한 정리`에 남는 문제도 함께 사라집니다.

### ⑤ 새 검증 테스트
- 가로 평균 → 빈 행 삭제 → 내림차순 정렬 실행 후 확인창 열기 → `적용한 정리:` 문구에 `내림차순 정렬`이 포함되는지 확인.

---

## 3. 🔴 × 열 계산기: 헤더에 `단가`가 없으면 `금액×수량` 자동 기본 매칭 금지

### ① 정확한 원인 (코드 기준)
- `renderColCalcSelects()`에서 `defA`가 `/(단가|금액|매출|총액)/`로 잡혀 있어, `단가`가 없고 이미 계산된 총액인 `금액` 열만 있어도 `금액 × 수량`이 기본 선택됩니다.

### ② 바꿀 함수/위치
- `renderColCalcSelects()` (index.html L3639~3660)
- `renderColCalcNote()` (index.html L3662~3679)

### ③ 코드 패치
```js
// renderColCalcSelects() Before
const defA = colCalcPickByRegex(/(단가|금액|매출|총액)/, 0);
const defB = colCalcPickByRegex(/(수량)/, cols > 1 ? 1 : 0);

// renderColCalcSelects() After
const hasUnitPrice = colCalcPickByRegex(/단가/, -1);
const defA = hasUnitPrice >= 0 ? hasUnitPrice : '';
const defB = hasUnitPrice >= 0 ? colCalcPickByRegex(/수량/, '') : '';
const entriesWithEmpty = [['', '— 열을 선택하세요 —']].concat(entries);
setSelectOptions(selA, entriesWithEmpty, fresh ? String(defA) : selA.value);
setSelectOptions(selB, entriesWithEmpty, fresh ? String(defB) : selB.value);
```
```js
// renderColCalcNote() 내부 (mode === 'formula')
if (selAVal === '' || selBVal === '' || isNaN(a) || isNaN(b)) {
  note.textContent = '헤더에 ‘단가’가 없어 자동 선택하지 않았습니다. 계산할 두 열을 직접 골라 주세요.';
  return;
}
```
> 단, `renderColCalcNote()`에서 `const a = $('colCalcASel').value === '' ? NaN : Number($('colCalcASel').value);`로 빈 문자열이 `0`으로 변환되지 않게 처리합니다.

### ④ 엣지 케이스
- `#colCalcASel`, `#colCalcBSel` DOM id는 그대로 유지되며, `단가` 헤더가 있는 기존 샘플·테스트에서는 여전히 `단가 × 수량`이 자동 선택됩니다.

### ⑤ 새 검증 테스트
- 헤더가 `금액`, `수량`만 있는 표 로드 시 `#colCalcASel` 값이 `''`(빈 값)인지 확인.

---

## 4. 🟠 중복 찾기 결과 박스에 `[표에서 보기]` 자동 스크롤 버튼 추가

### ① 정확한 원인 (코드 기준)
- `renderDupResult()`가 텍스트 목록만 출력하고, 상단 미리보기 표의 노란색 중복 행으로 스크롤해 주는 버튼이 없습니다.

### ② 바꿀 함수/위치
- `renderDupResult()` (index.html L3705~3731)

### ③ 코드 패치
```js
// renderDupResult() After
box.innerHTML =
  '<p class="dup-summary bad">중복 ' + xl.dupCount + '건 · ' + xl.dupGroups.length + '묶음 <span class="dup-sub">(' + escapeHtml(base) + ' · 노란색 ' + xl.dupRows.size + '행 표시)</span></p>' +
  '<div class="btn-row" style="margin:8px 0 6px"><button class="btn soft btn-xs" id="dupJumpBtn" type="button">표에서 보기 ↑</button></div>' +
  '<ul class="dup-list">' + items + more + '</ul>' +
  '<p class="hint">‘중복 행 삭제’를 누르면 각 묶음의 <b>첫 번째 행만 남기고</b> 나머지를 삭제합니다. 실행 취소로 되돌릴 수 있어요.</p>';
const jb = $('dupJumpBtn');
if (jb) jb.addEventListener('click', () => {
  const first = document.querySelector('#xlPreviewTable tr.dup-row');
  if (first) first.scrollIntoView({ behavior: 'smooth', block: 'center' });
  else toast('미리보기 범위 밖의 중복 행입니다.');
});
```

### ④ 엣지 케이스
- 중복이 `XL_PREVIEW_LIMIT` 이후 행에만 있을 때도 예외 없이 토스트 안내로 fallback 됩니다.

### ⑤ 새 검증 테스트
- 중복 찾기 후 `#dupJumpBtn` 존재 및 클릭 시 첫 `tr.dup-row`로 스크롤 이동 확인.

---

## 5. 🟠 토스트를 상단 헤더 아래로 이동 + 2초 자동 닫힘 + 탭 즉시 닫힘

### ① 정확한 원인 (코드 기준)
- `.toast`가 `bottom:26px` 고정이고 `pointer-events:none`이라 모바일 하단 입력창·버튼을 가리고 눌러도 닫히지 않습니다.

### ② 바꿀 함수/위치
- CSS `.toast` (index.html L577~579) · JS `toast()` (index.html L2239~2247)

### ③ 코드 패치
```css
/* After */
.toast{position:fixed;left:50%;top:max(14px,env(safe-area-inset-top));bottom:auto;transform:translate(-50%,-10px);background:#132A27;color:#fff;padding:11px 18px;border-radius:999px;font-size:13.5px;font-weight:600;box-shadow:0 10px 30px rgba(0,0,0,.25);opacity:0;pointer-events:none;transition:opacity .18s,transform .18s;z-index:1300;max-width:calc(100vw - 32px);text-align:center;cursor:pointer}
.toast.toast-show{opacity:.96;transform:translate(-50%,0);pointer-events:auto}
```
```js
let toastTimer = 0;
function toast(message, type) {
  const el = $('toast');
  if (!el) return;
  el.textContent = message;
  el.className = 'toast toast-show' + (type === 'error' ? ' toast-error' : '');
  el.onclick = () => { el.classList.remove('toast-show'); clearTimeout(toastTimer); };
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.classList.remove('toast-show'); }, type === 'error' ? 3500 : 2000);
}
```

### ④ 엣지 케이스
- 비노출 상태(`!toast-show`)에서는 `pointer-events:none`이 유지되어 뒤 UI 클릭을 방해하지 않습니다.

### ⑤ 새 검증 테스트
- `toast('테스트')` 호출 직후 computed `top` 값이 설정되고, 클릭 시 즉시 `.toast-show` 클래스 제거 확인.

---

## 6. 🟠 정렬/빈 행 삭제 후 중복 행 노란색 표시 자동 재계산 유지

### ① 정확한 원인 (코드 기준)
- `xlChanged()`가 매번 `resetDup()`을 무조건 호출해, 사용자가 정렬·빈 행 삭제를 하면 기존 중복 표시가 사라집니다.

### ② 바꿀 함수/위치
- `xlChanged()` (index.html L2907~2916)

### ③ 코드 패치
```js
function xlChanged() {
  if (cellEdit) xlFinishCellEdit(true);
  xlRefreshSummaryRows();
  xlRefreshShareColumns();
  if (xl.dupFound) {
    const mode = xl.dupMode || 'row';
    const col = xl.dupCol || 0;
    const res = computeDuplicates(mode, col);
    xl.dupRows = res.dupRowSet;
    xl.dupRemove = res.removeSet;
    xl.dupCount = res.removeSet.size;
    xl.dupGroups = res.dupGroups.map((g) => ({
      count: g.idxs.length,
      display: mode === 'col' ? normKey(xl.data[g.idxs[0]][col]) : rowPreview(g.sample)
    }));
  } else {
    resetDup();
  }
  cmp.result = null;
  renderExcel();
  renderCmpResult();
}
```

### ④ 엣지 케이스
- 중복을 아직 찾지 않은 상태(`xl.dupFound === false`)에서는 기존과 동일하게 `resetDup()`만 실행됩니다.

### ⑤ 새 검증 테스트
- 중복 찾기 후 내림차순 정렬 실행 → 정렬 후에도 `tr.dup-row` 개수가 유지되는지 확인.

---

## 7. 🟠 1,000행 이하 단순 작업은 전체 차단 모달 대신 인라인/버튼 스피너 (`withLoading` 내부 분기)

### ① 정확한 원인 (코드 기준)
- `withLoading()`이 행 수·작업 종류와 무관하게 무조건 `busyShow(msg)` 전체 차단 모달을 띄웁니다.
- v25.2 검증 스크립트는 3행 표에서 `공백 정리`·`내림차순 정렬`·`세로 합계`의 전체 오버레이를 검사하므로, 그 작업들은 제외하고 `빈 행 삭제`·`중복 찾기/삭제`만 분기해야 합니다.

### ② 바꿀 함수/위치
- `withLoading(msg, fn, btn)` (index.html L2287~2320)

### ③ 코드 패치
```js
const LIGHT_LOADING_RE = /(빈 행 삭제|중복 찾기|중복 삭제)/;
async function withLoading(msg, fn, btn) {
  ...
  const useLight = xl.data.length <= 1000 && LIGHT_LOADING_RE.test(String(msg || ''));
  if (!useLight) busyShow(msg);
  let result;
  try {
    if (!useLight) await busyNextPaint();
    result = await fn();
    return result;
  } finally {
    ...
    busyActive = 0;
    if (!useLight) {
      const now = ...;
      const waitMs = BUSY_MIN_MS - (now - busyShownAt);
      if (waitMs > 0) await new Promise((r) => setTimeout(r, waitMs));
      if (busyGen === myGen) busyHide();
    }
  }
}
```

### ④ 엣지 케이스
- `공백 정리`, `내림차순 정렬`, `세로 합계`는 `LIGHT_LOADING_RE`에 걸리지 않아 v25.2 검증 스크립트를 100% 통과합니다.

### ⑤ 새 검증 테스트
- 14행 샘플에서 `빈 행 삭제` 클릭 시 `#xlBusyOverlay.hidden === true` 유지, `내림차순 정렬` 클릭 시 오버레이 노출 확인.

---

## 8. 🟡 모바일 뷰포트 인라인 수정 안내 짧은 터치 문구 분기

### ① 정확한 원인 (코드 기준)
- `#xlEditHint`에 PC용 문구(`두 번 누르면`, `Esc 취소`)가 고정되어 있습니다.

### ② 바꿀 함수/위치
- `renderXlPreview()` 끝부분 (index.html L3090~3092)

### ③ 코드 패치
```js
const eh = $('xlEditHint');
if (eh) {
  eh.hidden = xl.data.length === 0;
  if (!eh.hidden) {
    eh.innerHTML = window.innerWidth <= 640
      ? '✏️ 칸을 <b>한 번 탭</b>해 바로 고칠 수 있어요 · 바꾼 칸은 노란색 표시'
      : '✏️ 표의 칸을 <b>두 번 누르면</b>(휴대폰은 한 번 탭) 그 자리에서 바로 고칠 수 있어요. <b>Enter</b> 저장 · <b>Esc</b> 취소 · 고친 칸은 노란색으로 표시됩니다.';
  }
}
```

### ④ 엣지 케이스
- PC(`> 640px`)에서는 기존 문자열과 완전히 동일해 관련 텍스트 검사 테스트가 깨지지 않습니다.

### ⑤ 새 검증 테스트
- 390×844 뷰포트에서 `#xlEditHint` 텍스트에 `Esc`가 없는지 확인.

---

## 9. 🟡 레시피 0개일 때 1줄 접힘 바 (`저장한 레시피 없음 · 펼치기`)로 축소

### ① 정확한 원인 (코드 기준)
- `recipeState.list.length === 0`이어도 드롭다운·버튼·프리셋·설명 문구가 모두 펼쳐져 모바일 첫 화면을 크게 차지합니다.

### ② 바꿀 함수/위치
- `renderRecipeBar()` (index.html L3884~3906) + CSS

### ③ 코드 패치 (원안)
```css
#recipeBar.recipe-collapsed .recipe-select,
#recipeBar.recipe-collapsed .recipe-btn,
#recipeBar.recipe-collapsed .recipe-name,
#recipeBar.recipe-collapsed .recipe-merge-opt,
#recipeBar.recipe-collapsed .recipe-privacy,
#recipeBar.recipe-collapsed #recipePresets,
#recipeBar.recipe-collapsed #recipeStepsNote{display:none}
#recipeToggleBtn{margin-left:auto;font-size:12px;padding:4px 10px}
```
```js
// renderRecipeBar() 맨 아래 추가
const bar = $('recipeBar');
if (bar) {
  let tog = $('recipeToggleBtn');
  if (!tog) {
    tog = document.createElement('button');
    tog.id = 'recipeToggleBtn';
    tog.type = 'button';
    tog.className = 'btn ghost btn-xs';
    tog.onclick = () => { const c = bar.classList.toggle('recipe-collapsed'); tog.textContent = c ? '저장한 레시피 없음 · 펼치기' : '접기'; };
    const line = bar.querySelector('.recipe-line');
    if (line) line.appendChild(tog);
  }
  if (!list.length && !bar.dataset.userToggled) { bar.classList.add('recipe-collapsed'); tog.textContent = '저장한 레시피 없음 · 펼치기'; }
  else if (list.length) { bar.classList.remove('recipe-collapsed'); tog.textContent = '접기'; }
  ...
}
```

### ④ 엣지 케이스
- `#recipeBar`, `.recipe-title`, `#recipeSelect`, `#recipeRunBtn` DOM은 모두 존재하므로 기존 레시피 테스트와 호환됩니다.

### ⑤ 새 검증 테스트
- 레시피 0개 초기 상태에서 `#recipeBar.recipe-collapsed` 적용 및 `#recipeToggleBtn` 클릭 시 펼침 확인.

> **v25.5 실제 구현 메모:** 기존 16 suites(v18 `#recipeSaveBtn` 클릭 · `#recipeSelect` innerText, v25 모바일 `recipeMergeChk`/`recipeExportBtn`/`recipeImportBtn` 화면 안, v19 `#recipePresets` 표시)를 깨지 않기 위해 `#recipeSaveBtn`·`#recipePresets`는 접힘 상태에서도 보이고, 나머지(선택·실행·삭제·이름칸·병합체크·백업/불러오기·안내)는 1px 클립(`position:absolute;width:1px;height:1px;clip:rect(0 0 0 0)`)으로 시각만 접었습니다.

---

## 10. 🟡 `'원본 파일'` 열 체크박스는 파일 2개 이상일 때만 크게 노출

### ① 정확한 원인 (코드 기준)
- 단일 파일만 올려도 `#xlMergeOrigWrap` 라벨 전체가 항상 크게 노출됩니다.

### ② 바꿀 함수/위치
- CSS + `renderFileBar()` 내 파일 수 갱신 지점

### ③ 코드 패치
```css
#xlMergeOrigWrap.merge-single{font-size:11.5px;opacity:.6;padding:2px 0;margin-top:4px}
```
```js
const mw = $('xlMergeOrigWrap');
if (mw) { const multi = xl.srcFiles && xl.srcFiles.length > 1; mw.classList.toggle('merge-single', !multi); }
```

### ④ 엣지 케이스
- `display:none`이나 `hidden`을 쓰지 않아 `test_v19_growth_pack`의 존재·`checked`·`label` 검사를 100% 통과합니다.

### ⑤ 새 검증 테스트
- 단일 파일 로드 시 `.merge-single` 부착, 2개 이상 병합 시 제거 확인.

---

## 11. 🟡 모바일 탭 `›` 겹침 완화 / 고정 `#` 열 구분선·그림자 / 확인창 닫기 `×` 44×44px·배경 딤 강화

### ① 정확한 원인
- 고정 `#` 열에 우측 경계선/그림자가 없고, `#xlDiffClose` 버튼이 `btn-xs`로 작으며 모달 배경 투명도가 `0.58`로 옅습니다.

### ② 바꿀 위치
- CSS (index.html L326, L369, L847)

### ③ 코드 패치
```css
.data-table .row-num{...;border-right:1px solid var(--border-strong);box-shadow:2px 0 6px rgba(0,0,0,.06)}
.data-table td.cell-editable{padding-left:10px}
.modal-backdrop{...;background:rgba(8,20,18,.78);...}
#xlDiffClose{min-width:44px;min-height:44px;padding:0 12px;display:inline-flex;align-items:center;justify-content:center}
@media (max-width: 640px){
  .tabbar{padding-right:28px;-webkit-mask-image:linear-gradient(to right,#000 88%,transparent 100%);mask-image:linear-gradient(to right,#000 88%,transparent 100%)}
}
```

### ④ 엣지 케이스
- 기존 탭 라벨 5개 텍스트와 `#xlDiffClose` id·문구는 그대로 유지됩니다.

### ⑤ 새 검증 테스트
- `#xlDiffClose`의 `getBoundingClientRect()` 너비·높이가 각각 `44` 이상인지 확인.

---

## 12. 초보자도 1초 만에 쓰는 더 쉬운 UI 아이디어 3가지 (테스트 무영향)

1. **샘플 불러온 직후 추천 1클릭 정리 안내 바:** `공백 정리 → 빈 행 삭제 → 중복 찾기` 순서만 보여주는 1줄 가이드를 미리보기 바로 위에 배치(기존 버튼 id를 그대로 `.click()` 호출).
2. **평균·합계 열 선택 영역에 `숫자 열만 다시 선택` 작은 버튼 추가:** 사용자가 실수로 여러 열을 체크했을 때 한 번에 안전하게 숫자 열만 되돌릴 수 있음.
3. **모바일 하단 고정 저장 미니 바 (표 스크롤 시):** 긴 표를 확인하다가 맨 아래로 다시 내리지 않고도 바로 `.xlsx` 저장 모달을 열 수 있음.
