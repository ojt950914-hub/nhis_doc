# 공공기관 공문서·보고서(HWPX) 웹 AI 공용 스킬

외부 인터넷망의 **Gemini · ChatGPT · Claude**에서 파일 업로드 없이 **GitHub URL만으로 불러와** 대한민국 공공기관 표준 서식의 한글 문서(`.hwpx`)를 작성하는 오픈 스킬 패키지입니다.

## 포함된 파일
- `SKILL_WEB.md`: 웹 AI가 한 번에 읽는 통합 지침서 (0단계 브리핑 + 8종 블루프린트 + 문체·표·도식 기준)
- `hwpx_doc_tool.py`: 외부 패키지·Windows·한컴 COM 없이 순수 Python 표준 라이브러리만으로 `.hwpx`를 생성·검증하는 CLI 도구
- `index.html`: **GitHub Pages용 브라우저 단독 `.hwpx` 변환기** (무료 웹 Gemini 등 코드 실행이 안 되는 환경에서 마크다운만 붙여넣으면 1클릭 `.hwpx` 저장 — 외부 서버 전송·설치·CDN 의존성 0건)

---

## 다른 직원에게 공유하는 사용법 (파일 업로드 불필요)

아래 프롬프트를 **Gemini · ChatGPT · Claude 채팅창에 그대로 붙여넣기**하면 됩니다.

### 1) 일반 작성 프롬프트 (0단계 브리핑부터 시작)
```text
아래 GitHub 문서의 지침을 그대로 따라 공공기관 보고서를 작성해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- HWPX 변환 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py

먼저 0단계 사전 브리핑 질문부터 해 주고, 내 답변을 받은 뒤 hwpx_doc_tool.py로 .hwpx 파일을 생성·검증해서 다운로드할 수 있게 해 줘.
```

### 2) 바로 작성 프롬프트 (주제·자료가 이미 있을 때)
```text
아래 지침과 스크립트를 불러와 [주제: ○○○ 추진계획(안)]을 2~3쪽 분량의 .hwpx 파일로 작성·검증해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py
```

### 3) 브라우저 1클릭 HWPX 변환기 (GitHub Pages)
- 무료 웹 Gemini 등 코드 실행이 꺼진 환경에서는 AI가 출력한 마크다운만 복사해 아래 페이지에 붙여넣으면 1클릭으로 `.hwpx`가 저장됩니다(100% 브라우저 로컬 처리, 서버 전송 0건):
  - `https://ojt950914-hub.github.io/nhis_doc/` *(저장소 `Settings → Pages → Branch: main` 활성화 시 바로 사용 가능)*

---

## GitHub 배포 방법 (최초 1회, 2분)
1. GitHub에서 새 **Public 저장소** 생성 (예: `gongmun-hwpx-skill`)
2. 이 폴더(`public-gongmun-skill/`) 안의 3개 파일(`SKILL_WEB.md`, `hwpx_doc_tool.py`, `README.md`)만 업로드(Push)
   - *주의: 공개 저장소에는 기관 내부 민감정보·실제 업무 데이터·내부 연락처를 절대 올리지 마세요.*
3. 위 프롬프트의 `<YOUR_ID>/<REPO>`를 본인 저장소 주소로 바꿔 동료들에게 메신저로 공유
