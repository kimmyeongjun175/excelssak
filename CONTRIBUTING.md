# 🤝 엑셀싹에 도움 주기 (CONTRIBUTING)

엑셀싹(🧹 엑셀싹)을 써 주셔서 고맙습니다. **버그 제보 · 개선 제안 · 사용 후기**를 환영합니다.

> ## 📄 라이선스 안내 (꼭 먼저 읽어 주세요)
> 이 저장소는 **현재 무료 공개 중이나, 무단 복제·재배포·상업적 이용은 금지됩니다 (All Rights Reserved)**.
> 코드·디자인·문서·데모 GIF·스크린샷을 포함한 모든 저작물의 권리는 엑셀싹 작성자에게 있으며, **향후 유료 기능 확장 시에도 권리를 보호합니다**. 자세한 조건은 [`LICENSE`](LICENSE)를 따릅니다. MIT 등으로 바뀌지 않습니다.

---

## 🐞 버그 제보

1. [GitHub Issues](https://github.com/kimmyeongjun175/excelssak/issues) → **새 이슈** → **🐞 버그 제보** 템플릿을 골라 주세요.
2. 또는 메일: **mydb75@gmail.com** (제목에 `[엑셀싹 버그]`를 붙여 주세요).
3. 아래를 함께 적어 주시면 빠르게 확인할 수 있습니다.
   - 쓰신 **브라우저·기기** (예: 크롬 PC, 아이폰 사파리, 안드로이드 크롬)
   - **어느 탭**에서, 어떤 버튼을 눌렀을 때인지 (예: `엑셀 정리 → 📐 가로 합계·평균 열 추가`)
   - **기대한 결과**와 **실제로 나온 결과**
   - 가능하면 **화면 캡처** 1장
   - ⚠️ **실제 개인정보(주소·전화번호·급여·주민번호)는 넣지 마세요.** `✨ 샘플 데이터로 체험`으로 같은 문제가 나오는지 먼저 확인해 주시면 좋습니다.

> 파일은 브라우저 안에서만 처리되며 서버로 전송되지 않습니다. 저희도 회원님의 파일을 볼 수 없으니, 문제가 되는 **짧은 예시 글/표**를 직접 적어 주세요.

## 💡 기능 개선 제안

- [GitHub Issues](https://github.com/kimmyeongjun175/excelssak/issues) → **✨ 기능 제안** 템플릿을 사용해 주세요.
- “어떤 상황에서 / 무엇이 불편한지 / 지금은 어떻게 하고 있는지”를 적어 주시면 큰 도움이 됩니다.
- 이 저장소의 원칙:
  - **파일은 브라우저 밖으로 나가지 않습니다** (서버 업로드·회원가입·결제창 없음)
  - **0원 · 설치 없음 · 회원가입 없음**
  - 40~60대 사장님도 한눈에 알아보는 쉬운 한글 UI
  - 이 원칙에 어긋나는 제안(서버 업로드, 로그인 필수화, 광고 팝업 등)은 받아들이기 어렵습니다.

## 🔧 코드·문서 수정 제안(PR)

- **모든 권리는 작성자에게 있습니다(All Rights Reserved).** 허락 없이 코드·문서·디자인을 복제·재배포·상업적으로 이용할 수 없습니다.
- 오탈자·문서·테스트 개선 같은 작은 PR은 환영합니다. PR을 보내면 그 내용을 **작성자가 자유롭게 사용·수정·배포**할 수 있다는 데 동의하는 것으로 봅니다.
- 큰 변경(새 기능·구조 변경)은 먼저 Issue로 의견을 나눠 주세요.
- PR 전에 아래 테스트가 모두 통과해야 합니다(GitHub Actions `QA`와 동일).

```bash
# 필요: Python 3.12+, pip install playwright openpyxl && python -m playwright install chromium
python test_qa_40.py
python test_ultra_15.py
python test_text2excel_20.py
python test_text2excel_v14.py
python test_text2excel_extreme.py
python test_v16_user_bugs.py
python test_v17_4060_ux.py
python test_v18_killer_features.py
python check_seo_v12.py
```

- 앱은 `index.html` 단일 파일입니다(HTML+CSS+JS). 외부 라이브러리·서버 추가는 받지 않습니다.
- 개인정보·비밀값·실제 고객 파일을 코드·테스트·스크린샷에 넣지 마세요.

## 📮 연락처

- 이슈: https://github.com/kimmyeongjun175/excelssak/issues
- 메일: mydb75@gmail.com
- 라이브: https://kimmyeongjun175.github.io/excelssak/
