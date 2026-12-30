# 엑셀싹 v25.7 — 이탈 지점·다운로드 완료 추적 검증 리포트

- 실행 시각: 2026-12-31 07:36:27
- 결과: **34/34 PASS**

- ✅ PASS — 정적 ① 보호 요소 — GA4 G-91T2HVEFFX ≥3 · Clarity 1011bhy1skk(Strict) · data-clarity-mask 44곳 이상 · canonical 유지  
  `mask=46`
- ✅ PASS — 정적 ② LICENSE All Rights Reserved 유지(오픈소스 전환 없음)
- ✅ PASS — 정적 ③ v25.7 추적 요소 전부 존재 — tab_switch·row_bucket·action_apply·diff_confirm_cancel·download_click·download_complete·error_shown·exit_stage(beacon)·Clarity 태그·화이트리스트  
  `[]`
- ✅ PASS — 정적 ④ trackEvent가 gaSanitize(화이트리스트)를 거쳐서만 전송 · 정의되지 않은 이벤트는 미전송
- ✅ PASS — 정적 ⑤ 업로드 경로 — 일반·텍스트·셀러·학원·매장 모두 trackFileUpload(row_bucket 포함)  
  `12`
- ✅ PASS — 정적 ⑥ 다운로드 경로 — xlDownloadXlsx/Csv + downloadAoaXlsx/Csv + TSV·요약·학원 복사 + 리포트 PNG 모두 click→complete 추적  
  `(9, 11)`
- ✅ PASS — 탭 이동 — 5개 탭 클릭 → tab_switch 5건(순서 seller·academy·store·text·excel) · 파라미터는 {tab} 만  
  `[['event', 'tab_switch', {'tab': 'seller'}], ['event', 'tab_switch', {'tab': 'academy'}], ['event', 'tab_switch', {'tab': 'store'}], ['event', 'tab_switch', {'tab': 'text'}], ['event', 'tab_switch', {'tab': 'excel'}]]`
- ✅ PASS — 탭 이동 — 이미 열린 탭을 다시 눌러도 tab_switch 중복 미발생  
  `5`
- ✅ PASS — Clarity 커스텀 태그 — clarity('set','last_stage','tab_switch') 호출  
  `[['set', 'last_stage', 'tab_switch'], ['set', 'did_upload', 'no'], ['set', 'did_download', 'no']]`
- ✅ PASS — 샘플 로드 — sample_load {tab:'excel'} 유지  
  `[['event', 'sample_load', {'tab': 'excel'}]]`
- ✅ PASS — Clarity 태그 — last_stage=data_loaded · did_upload=no · did_download=no  
  `[('did_download', 'no'), ('did_upload', 'no'), ('last_stage', 'data_loaded')]`
- ✅ PASS — 샘플 .xlsx 다운로드 — download_click {tab:'excel', format:'xlsx', source:'sample'} → download_complete {row_bucket:'1-50'} · 기존 download {file_ext:'xlsx', tab:'excel'} 유지  
  `{'click': [['event', 'download_click', {'tab': 'excel', 'format': 'xlsx', 'source': 'sample'}]], 'complete': [['event', 'download_complete', {'tab': 'excel', 'format': 'xlsx', 'source': 'sample', 'row_bucket': '1-50'}]], 'old': [['event', 'download', {'file_ext': 'xlsx', 'tab': 'excel'}]]}`
- ✅ PASS — 이벤트 순서 — download_click → download → download_complete  
  `['download_click', 'download', 'download_complete']`
- ✅ PASS — 샘플 .csv 다운로드 — download_click{format:'csv'} → download_complete{format:'csv', source:'sample'} · 기존 download{file_ext:'csv'}  
  `[['event', 'download_click', {'tab': 'excel', 'format': 'csv', 'source': 'sample'}], ['event', 'download', {'file_ext': 'csv', 'tab': 'excel'}], ['event', 'download_complete', {'tab': 'excel', 'format': 'csv', 'source': 'sample', 'row_bucket': '1-50'}]]`
- ✅ PASS — TSV 복사(copy) — download_click{format:'copy'} → tsv_copy·download_complete{format:'copy', source:'sample'}  
  `[['event', 'download_click', {'tab': 'excel', 'format': 'copy', 'source': 'sample'}], ['event', 'tsv_copy', {'tab': 'excel'}], ['event', 'download_complete', {'tab': 'excel', 'format': 'copy', 'source': 'sample', 'row_bucket': '1-50'}]]`
- ✅ PASS — Clarity 태그 — 다운로드 후 last_stage=download_complete · did_download=yes  
  `[('did_download', 'yes'), ('did_upload', 'no'), ('last_stage', 'download_complete')]`
- ✅ PASS — 실제 업로드 — file_upload {upload_mode:'single', tab:'excel', file_count:1, row_bucket:'1-50'} (행 수 구간만)  
  `[['event', 'file_upload', {'upload_mode': 'single', 'tab': 'excel', 'file_count': 1, 'row_bucket': '1-50'}]]`
- ✅ PASS — 업로드 직후 — download_click·download_complete 미발생(아직 안 받음) · did_upload=yes Clarity 태그
- ✅ PASS — 정리 실행 — action_apply {tab:'excel', action_type:'trim'}  
  `[['event', 'action_apply', {'tab': 'excel', 'action_type': 'trim'}]]`
- ✅ PASS — 중복 찾기 실행 — action_apply {tab:'excel', action_type:'dup_find'}  
  `[['event', 'action_apply', {'tab': 'excel', 'action_type': 'dup_find'}]]`
- ✅ PASS — 확인창 켬 + 다운로드 클릭 — download_click(source:'real') → diff_confirm_open {kind:'xlsx'} · 아직 download_complete 없음  
  `[['event', 'download_click', {'tab': 'excel', 'format': 'xlsx', 'source': 'real'}], ['event', 'diff_confirm_open', {'kind': 'xlsx'}]]`
- ✅ PASS — 확인창 취소 — diff_confirm_cancel {kind:'xlsx'} 1건 · download_complete 없음 · 토스트 오류 없음  
  `[['event', 'diff_confirm_cancel', {'kind': 'xlsx'}]]`
- ✅ PASS — 다시 클릭 — diff_confirm_open 재발생 · download_click 1건(저장 버튼 클릭은 click로 중복 집계 안 함)  
  `[['event', 'download_click', {'tab': 'excel', 'format': 'xlsx', 'source': 'real'}], ['event', 'diff_confirm_open', {'kind': 'xlsx'}]]`
- ✅ PASS — 확인창 ‘바로 저장’ — download_complete {tab:'excel', format:'xlsx', source:'real', row_bucket:'1-50'} · 기존 download 유지 · download_click 추가 0(이번 클릭 1건뿐)  
  `[['event', 'download_click', {'tab': 'excel', 'format': 'xlsx', 'source': 'real'}], ['event', 'diff_confirm_open', {'kind': 'xlsx'}], ['event', 'download', {'file_ext': 'xlsx', 'tab': 'excel'}], ['event', 'download_complete', {'tab': 'excel', 'format': 'xlsx', 'source': 'real', 'row_bucket': '1-50'}]]`
- ✅ PASS — 글 → 엑셀 변환 — action_apply {tab:'text', action_type:'text_to_rows'} 1건(타이핑마다 아님)  
  `[['event', 'action_apply', {'tab': 'text', 'action_type': 'text_to_rows'}]]`
- ✅ PASS — 글 → 엑셀 다운로드 — download_click{tab:'text', format:'xlsx', source:'real'} → download_complete{tab:'text'} · 기존 download{file_ext:'xlsx', tab:'text'}  
  `[['event', 'download_click', {'tab': 'text', 'format': 'xlsx', 'source': 'real'}], ['event', 'download', {'file_ext': 'xlsx', 'tab': 'text'}], ['event', 'download_complete', {'tab': 'text', 'format': 'xlsx', 'source': 'real', 'row_bucket': '1-50'}]]`
- ✅ PASS — 오류 토스트 — error_shown {stage:단계 이름, error_code:'missing_input'} · 문구 원문 없는 1건 · download 이벤트 없음  
  `[['event', 'error_shown', {'stage': 'tab_switch', 'error_code': 'missing_input'}]]`
- ✅ PASS — pagehide → exit_stage 1건 — {last_stage, max_stage:'download_complete', did_upload:'yes', did_download:'yes', last_tab:'excel', transport_type:'beacon'}  
  `[['event', 'exit_stage', {'last_stage': 'tab_switch', 'max_stage': 'download_complete', 'did_upload': 'yes', 'did_download': 'yes', 'last_tab': 'excel', 'transport_type': 'beacon'}]]`
- ✅ PASS — 중복 폭주 가드 — 같은 상태로 pagehide 4회 + visibilitychange(hidden) 2회 더 보내도 exit_stage 총 1건 그대로  
  `1`
- ✅ PASS — 전체 여정 — 콘솔 오류 0 · pageerror 0  
  `([], [])`
- ✅ PASS — 개인정보 0% — 모든 이벤트 직렬화에 파일명·셀 값·전화번호·금액·시트명·오류 문구·'.xlsx' 확장자 0건  
  `[]`
- ✅ PASS — 전수 스키마 검사 — 이벤트 이름·파라미터 키가 허용 목록 안에만 있고 값은 정해진 코드/숫자뿐  
  `{'schema': [], 'values': []}`
- ✅ PASS — 이벤트 커버리지 — 이번 검증에서 확인된 이벤트 이름  
  `['action_apply', 'diff_confirm_cancel', 'diff_confirm_open', 'download', 'download_click', 'download_complete', 'error_shown', 'exit_stage', 'file_upload', 'sample_load', 'tab_switch', 'tsv_copy']`
- ✅ PASS — 탭 이름 표준화 — 모든 이벤트의 tab 값이 excel/seller/academy/store/text 중 하나('general' 없음)  
  `['academy', 'excel', 'seller', 'store', 'text']`
