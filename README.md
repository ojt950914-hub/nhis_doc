# 공공기관 보고서·공문서 작성 지원 스킬 (HWPX 호환)

외부 인터넷망의 **Gemini · ChatGPT · Claude**에서 파일 업로드 없이 **GitHub URL만으로 불러와**, 선임 기획 파트너와 대화하듯 보고서를 구체화하고 대한민국 공공기관 표준 한글 문서(`.hwpx`)로 완성하는 오픈 스킬 패키지입니다.

> **핵심 구조 (2단계 완전 분리)**:
> - **1단계 (자유 기획·집필)**: HWPX 특수 문법 없이 AI 본래의 추론·기획 능력을 100% 발휘해 자유롭게 논의하고 내용을 완성합니다.
> - **2단계 (최종 한글 조판)**: 내용이 확정되어 *"한글로 뽑아줘"*라고 할 때만 딱 한 번 HWPX 규격으로 변환해 1클릭 `.hwpx`로 저장합니다.

## 포함된 파일
- `SKILL_WEB.md`: 웹 AI용 통합 지침서 (1단계 자유 기획·집필 ↔ 2단계 최종 HWPX 조판 분리 구조)
- `GPT_GEM_INSTRUCTIONS.md`: **ChatGPT Custom GPTs · Google Gemini Gems 원클릭 등록용 시스템 지침** (한 번만 복붙해 등록하면 매번 URL 입력 불필요)
- `hwpx_doc_tool.py`: 외부 패키지·Windows·한컴 COM 없이 순수 Python 표준 라이브러리만으로 `.hwpx`를 생성·검증하는 CLI 도구 (본문 180%/표 160% · 지능형 표 열폭 · 숫자 우측정렬 · 인라인 백틱 자동제거 · 하단 `- 1 -` 쪽번호)
- `hwpx_visual_qa.py`: 한컴 보안팝업 없이 `.hwpx`를 A4 전 쪽 PNG로 자동 렌더링해 고아 쪽·쪽 경계 잘림을 검수하는 무팝업 시각 QA CLI 도구
- `index.html`: **GitHub Pages용 브라우저 단독 `.hwpx` 변환기** (마크다운 붙여넣기 1클릭 `.hwpx` 저장 + 생성 이미지 PNG 첨부 — 외부 서버 전송 0건)

---

## 사용법 (파일 업로드 불필요)

### 1) 가장 편한 방법: ChatGPT GPTs · Gemini Gems 1회 등록 (추천)
- [`GPT_GEM_INSTRUCTIONS.md`](https://github.com/ojt950914-hub/nhis_doc/blob/main/GPT_GEM_INSTRUCTIONS.md) 내용을 복사해 GPTs 또는 Gem 지침에 한 번만 저장하면 매번 URL을 붙여넣지 않아도 됩니다.

### 2) 일반 채팅창에서 바로 쓰기
```text
아래 GitHub 문서의 2단계 분리 지침을 따라 나의 공공기관 보고서 파트너로 협업해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- HWPX 변환 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py

먼저 1단계(자유 기획·집필)로 내 자료·주제를 함께 다듬고, 내가 "한글로 뽑아줘"라고 할 때만 2단계 HWPX 규격으로 변환해 줘.
```

### 3) 브라우저 1클릭 HWPX 변환기 (GitHub Pages)
- 2단계에서 받은 마크다운을 아래 페이지에 붙여넣으면 1클릭으로 `.hwpx`가 저장됩니다(100% 브라우저 로컬 처리, 서버 전송 0건):
  - `https://ojt950914-hub.github.io/nhis_doc/`
