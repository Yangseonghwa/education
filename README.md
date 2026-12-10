# Education

Education 프로젝트는 **AI 기반 수업 설계**와 **학생 서술형 답안 자동 채점**에 집중합니다.

## 디렉터리 구성
- [`수업설계/`](./수업설계/): Gemini Notebook(구 NotebookLM) 기반 수업 설계 지침, 채팅 맞춤 설정 명령, 스튜디오(Slide Deck · Reports · Audio Overview · Mind Map 등) 활용 가이드 및 프롬프트 지침
  - [`00_최우선지침_수업설계_v1.2.md`](./수업설계/00_최우선지침_수업설계_v1.2.md): 노트북 소스에 넣는 산출물 규격 문서 (`/시나리오` · `/슬라이드` · `/학습지`)
  - [`Gemini_Notebook_맞춤설정_고정운영명령_v1.2.md`](./수업설계/Gemini_Notebook_맞춤설정_고정운영명령_v1.2.md): `Configure Chat → Custom` 입력란 복사용 고정 운영 명령
  - [`Gemini_Notebook_활용가이드_및_프롬프트지침.md`](./수업설계/Gemini_Notebook_활용가이드_및_프롬프트지침.md): Gemini Notebook 강점·제약 및 수업 시나리오/슬라이드/학습지·보고서 실전 활용 가이드
- [`채점/`](./채점/): Google Docs 학생 학습지 답안을 `[채점표]` 기준으로 자동 채점하는 Google Apps Script 도구 ([`채점/README.md`](./채점/README.md))

## 운영 범위

- 유지: 수업 설계 지침·프롬프트와 AI 자동 채점 도구
- 제외: 중학교 과학 인터랙티브 HTML 자료 및 시뮬레이션
