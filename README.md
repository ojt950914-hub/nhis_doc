# 공공기관 보고서·공문서 작성 지원 스킬 (HWPX 호환)

외부 인터넷망의 **Gemini · ChatGPT · Claude**에서 파일 업로드 없이 **GitHub URL만으로 불러와**, 선임 기획 파트너와 대화하듯 보고서를 구체화하고 대한민국 공공기관 표준 한글 문서(`.hwpx`)로 완성하는 오픈 스킬 패키지입니다.

> **핵심 철학**: 형식(마크다운·HWPX 변환 규격 및 공공기관 문체·팩트 원칙)은 엄격하게 유지하되, 질문·목차·논리 보완 과정은 상황에 맞게 유연하게 상호작용하며 문서를 함께 고도화합니다.

## 포함된 파일
- `SKILL_WEB.md`: 웹 AI용 통합 지침서 (시작 시 모드 선택 + 빠른 작성 / 기획·조언 2모드 + 마크다운·표·인라인 SVG 도식 규격)
- `GPT_GEM_INSTRUCTIONS.md`: **ChatGPT Custom GPTs · Google Gemini Gems 원클릭 등록용 시스템 지침** (한 번만 복붙해 등록하면 매번 URL 입력 불필요)
- `hwpx_doc_tool.py`: 외부 패키지·Windows·한컴 COM 없이 순수 Python 표준 라이브러리만으로 `.hwpx`를 생성·검증하는 CLI 도구 (지능형 표 열폭 배분 + 하단 `- 1 -` 쪽번호)
- `index.html`: **GitHub Pages용 브라우저 단독 `.hwpx` 변환기** (마크다운 붙여넣기 1클릭 `.hwpx` 저장 + **인라인 ```` ```svg ```` 도식 자동 3배 고해상도 PNG 변환·삽입** 및 실시간 미리보기 — 외부 서버 전송 0건)

---

## 사용법 (파일 업로드 불필요)

아래 프롬프트를 **Gemini · ChatGPT · Claude 채팅창에 그대로 붙여넣기**하면 됩니다.

### 1) 🧠 기획·조언 모드 (막연한 주제·처음 맡는 업무를 함께 구체화)
```text
아래 GitHub 문서의 지침을 따라 [기획·조언 모드]로 협업해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- HWPX 변환 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py

초안부터 바로 쓰지 말고, 내가 주제를 주면 결재권자 관점에서 놓치기 쉬운 쟁점·추천 목차·확인할 질문을 먼저 조언해 줘. 방향이 정리되면 그때 표준 서식으로 문서를 뽑아줘.
```

### 2) ⚡ 빠른 작성 모드 (자료·메모를 잡설 없이 바로 보고서로)
```text
아래 GitHub 문서의 지침을 따라 [빠른 작성 모드]로 작업해 줘.
- 지침: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/SKILL_WEB.md
- HWPX 변환 스크립트: https://raw.githubusercontent.com/ojt950914-hub/nhis_doc/main/hwpx_doc_tool.py

내가 주는 자료·메모로 잡설 없이 바로 공공기관 표준 보고서 초안을 깔끔하게 작성해 줘. 코드 실행이 가능하면 .hwpx로 생성하고, 어려우면 HWPX 변환기용 마크다운 코드 블록으로 출력해 줘.
```

### 3) 브라우저 1클릭 HWPX 변환기 (GitHub Pages)
- 무료 웹 Gemini 등 코드 실행이 꺼진 환경에서는 AI가 출력한 마크다운만 복사해 아래 페이지에 붙여넣으면 1클릭으로 `.hwpx`가 저장됩니다(100% 브라우저 로컬 처리, 서버 전송 0건):
  - `https://ojt950914-hub.github.io/nhis_doc/`
