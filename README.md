# context-loader-mvp

Secure Local-First Data Pre-processor for B2B Enterprise AI.

## 주요 기능
- 로컬 전용 다중 문서 파싱 : TXT, MD, PPTX(그룹 도형·표·발표자 노트), PDF(스캔본 경고), DOCX(단락·표 원문 순서 보존), CSV, XLSX(표준 라이브러리 XML 폴백 포함)
- 민감정보 마스킹 및 감사 요약 : 이메일, 전화번호(+82·070·050X 포함), 주민·외국인등록번호(하이픈 생략·날짜 검증), 여권번호(키워드 근접), 운전면허번호, 사업자등록번호, 신용카드번호(Luhn 검증, 구분자 생략·AMEX), 통화/금액, 수동 키워드(대소문자 무시 옵션)
- 가역적 토큰화 및 로컬 복원 : `[EMAIL_1]`, `[AMOUNT_1]`, `[TERM_1]` 형태로 치환해 LLM 문맥을 유지하고, 응답을 로컬 세션 메모리에서만 원문으로 복원(LLM이 바꾼 토큰 모양도 보조 복원, 표기만 다른 같은 번호는 같은 토큰)

## 실행 및 테스트
```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
.\.venv\Scripts\streamlit.exe run main.py
```
