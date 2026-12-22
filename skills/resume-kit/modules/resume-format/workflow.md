# resume-format: 이력서 파일 만들기 (기본 양식)

이력서 내용(Markdown)을 resume-kit 기본 양식의 DOCX·PDF로 만들고, 렌더링한 쪽을 직접 보고 점검한다. 문장 첨삭은 `resume-line-review`, 공고 맞춤은 `resume-tailor`가 맡고, 다듬기가 끝난 초안을 이 모듈로 넘겨 문서로 만든다. 이 모듈은 **양식과 파일**만 다룬다.

양식 규칙과 근거: `${CLAUDE_SKILL_DIR}/modules/resume-format/references/format-guide.md`
입력 형식: `${CLAUDE_SKILL_DIR}/modules/resume-format/templates/resume.template.md`
빌더: `${CLAUDE_SKILL_DIR}/modules/resume-format/scripts/build_resume.py`

## 준비물

- Python 3.10 이상과 `python-docx`. 점검·렌더링에는 `pymupdf`. 설치는 사용자 환경 규칙을 따른다(가상환경 권장: `python -m venv .venv` 후 `pip install python-docx pymupdf`).
- 글꼴: PDF 제출 기준으로 시스템에 있는 `Pretendard → Pretendard Variable → Noto Sans KR → 맑은 고딕 → NanumGothic` 중 하나를 자동 선택한다. Windows에서 가변 글꼴로만 설치된 것(`NotoSansKR-VF.ttf`, Pretendard Variable)은 Word가 PDF 글자를 그림 조각으로 넣으므로 건너뛰고, `font:`로 직접 지정하면 쓰되 경고한다. 한글 글꼴을 찾지 못하면 맑은 고딕으로 적고 경고한다. DOCX 편집본을 외부에 전달할 때는 머리말 `font: 맑은 고딕`을 지정한다.
- PDF 변환: Windows는 Microsoft Word(자동), 그 밖에는 LibreOffice(`soffice`). 둘 다 없으면 DOCX만 만들고 그렇다고 알린다.

## 절차

1. **원문 모으기.** 사용자가 준 이력서·경력기술서·정리 문서만 쓴다. 공통 규칙 1(지어내지 않기)을 그대로 따른다. 연락처·학교·기간처럼 원문에 없는 값은 `{빈칸}`으로 두고 끝에 목록으로 알린다.
2. **입력 파일 쓰기.** `templates/resume.template.md`를 복사해 사용자 폴더에 `이력서_입력.md`로 만들고 채운다. 원문 문장은 뜻을 바꾸지 않고 옮긴다. 순서·묶음·표기 통일(날짜, 기술명)만 양식 규칙에 맞춘다.
   - 섹션 순서와 각 블록 모양은 `format-guide.md`의 '섹션 순서'와 '블록'을 따른다.
   - 회사 안의 일은 최신순. 같은 해면 지원 직무와 가까운 것을 위로. 단, `resume-tailor`에서 사용자가 고른 항목 순서가 있으면 그 순서를 그대로 두고 최신순으로 되돌리지 않는다.
   - 강조는 측정한 수치에만 `**굵게**`. 문장 전체나 기술명은 굵게 하지 않는다.
3. **빌드.** `python "${CLAUDE_SKILL_DIR}/modules/resume-format/scripts/build_resume.py" <이력서_입력.md> --render` (결과는 입력 파일과 같은 폴더, 파일명 `이름_이력서.docx/.pdf`, 렌더링은 `_render/`).
   - **덮어쓰기 확인:** 빌드는 같은 폴더의 `이름_이력서.docx/.pdf`와 `_render/page-*.png`를 새것으로 바꾼다. 2단계의 `이력서_입력.md`나 이 결과 파일이 이미 있으면, 쓰기·빌드 전에 덮어쓸지 새 폴더(예: `이력서_{오늘 날짜}/`)에 만들지 사용자에게 묻는다.
4. **눈으로 확인.** `_render/page-N.png`를 모두 열어 본다. 잘림·겹침, 쪽 끝에 제목만 남은 곳, 빈칸 위치, 굵게 한 곳이 의도대로인지 본다. 빌더의 자동 점검(머리글·본문 모든 줄의 누락, 오른쪽 여백 넘침, 섹션 읽기 순서, 남은 자리표시·템플릿 문구, 쪽수)은 바닥선일 뿐이다.
   - `주의:`로 시작하는 줄은 빠뜨리지 않고 읽는다. 머리말에서 빠진 항목·줄, 제목이나 글머리표로 읽지 못한 줄, 지운 제어 문자는 입력 파일을 고친 뒤 다시 빌드한다.
   - 종료 코드: 0 정상, 1 PDF 점검에서 문제 발견, 2 입력 오류(머리말 name·headline 누락, 사진 없음 등)나 PDF 변환 실패. 변환에 실패하면 예전 PDF는 그대로 남는다.
5. **보고.** 만든 파일, 쪽수, 빈칸 목록(사용자가 채울 것), 자동 점검 결과, 확인하지 못한 것을 적는다. 2쪽을 넘으면 '이력서 1~2쪽 + 경력기술서 별첨'으로 나눌지 묻는다(`format-guide.md` 분량 절).

## 하지 않는 것

- 2단 배치, 표로 짠 본문, 아이콘·막대 그래프·별점 숙련도.
- 사진: 기본은 빈 사진 틀이다. 사용자가 사진 파일을 주면 `photo: 파일 경로`, 블라인드 채용이거나 원하지 않으면 `photo: 없음`. 사진 파일을 임의로 찾거나 만들지 않는다.
- 원문에 없는 성과·수치·기술을 양식을 채우려고 넣는 것.
- 사용자 폴더의 원문 파일 덮어쓰기. 입력 파일과 결과물은 새로 만들고, 같은 이름이 이미 있으면 3단계의 덮어쓰기 확인을 따른다.
