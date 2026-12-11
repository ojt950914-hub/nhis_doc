# 공공기관 보고서·공문서 작성 지원 스킬 (HWPX 호환)

외부 인터넷망의 **Gemini · ChatGPT · Claude**에서 파일 업로드 없이 **GitHub URL만으로 불러와**, 선임 기획 파트너와 대화하듯 보고서를 구체화하고 대한민국 공공기관 표준 한글 문서(`.hwpx`)로 완성하는 오픈 스킬 패키지입니다.

> **핵심 철학**: 형식(마크다운·HWPX 변환 규격 및 공공기관 문체·팩트 원칙)은 엄격하게 유지하되, 질문·목차·논리 보완 과정은 상황에 맞게 유연하게 상호작용하며 문서를 함께 고도화합니다.

## 포함된 파일
- `SKILL_WEB.md`: 웹 AI용 통합 지침서 (상호작용 기반 기획·검토 원칙 + 유연한 목차 가이드 + 마크다운·표·도식 규격 + `.hwpx` 생성 방법)
- `hwpx_doc_tool.py`: 외부 패키지·Windows·한컴 COM 없이 순수 Python 표준 라이브러리만으로 `.hwpx`를 생성·검증하는 CLI 도구
- `index.html`: **GitHub Pages용 브라우저 단독 `.hwpx` 변환기** (코드 실행이 제한된 웹 AI에서 마크다운만 복사해 붙여넣으면 1클릭 `.hwpx` 저장 — 외부 서버 전송·설치·CDN 의존성 0건)

---

## 사용법 (파일 업로드 불필요)

아래 프롬프트를 **Gemini · ChatGPT · Claude 채팅창에 그대로 붙여넣기**하면 됩니다.

### 1) 대화형 협업 프롬프트 (기획·검토·고도화 함께 진행)
```text
아래 GitHub 문서의 지침을 따라 나의 보고서 작성 파트너로 협업해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- HWPX 변환 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py

주제와 자료를 주면 보고받는 사람 관점에서 논리·타당성·구성을 함께 검토하고, 필요한 부분만 자연스럽게 물어보며 초안을 다듬어 줘. 코드 실행이 가능하면 hwpx_doc_tool.py로 .hwpx 파일까지 생성하고, 어려우면 HWPX 변환기에 바로 붙여넣을 수 있는 마크다운 코드 블록으로 출력해 줘.
```

### 2) 원자료·주제 바로 전달 프롬프트 (질문 없이 1차 초안부터)
```text
아래 지침을 적용해 [주제 또는 자료]를 바탕으로 공공기관 보고서 1차 초안을 바로 작성하고, 보완하면 좋을 포인트도 함께 제안해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py
```

### 3) 브라우저 1클릭 HWPX 변환기 (GitHub Pages)
- 무료 웹 Gemini 등 코드 실행이 꺼진 환경에서는 AI가 출력한 마크다운만 복사해 아래 페이지에 붙여넣으면 1클릭으로 `.hwpx`가 저장됩니다(100% 브라우저 로컬 처리, 서버 전송 0건):
  - `https://ojt950914-hub.github.io/nhis_doc/`
