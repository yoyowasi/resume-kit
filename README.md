# resume-kit

한국어 이력서·자기소개서·포트폴리오 작업용 Claude Code 스킬 하나. 공개된 이력서 스킬 여러 개에서 쓸 만한 것만 골라 한 스킬로 묶고, 공통 규칙을 맨 위에 두었다.

**핵심 규칙: 이력서 원문이나 사용자가 확인하지 않은 수치·기술·직함은 넣지 않는다.** 모르는 값은 `[확인 필요: 질문]`으로 비우고 묻는다.

## 들어 있는 것

| 모듈 | 하는 일 |
|---|---|
| `resume-line-review` | 줄 단위 첨삭. 원문/수정안/이유/근거 표, 점수 없음 |
| `resume-tailor` | 특정 채용공고에 맞춰 순서·요약·키워드 조정 |
| `hiring-prep-doc-feedback` | 이력서·자소서·포트폴리오 리서치 기반 피드백 |
| `hiring-sim-resume-review` | ATS 점수 + 리크루터 스크리닝 시뮬레이션 |
| `hiring-sim-resume-redteam` | 면접관 시점 감점 포인트, 수치·GitHub·블로그 대조 |
| `company-research` | 한 회사·직무 분석, 적합도, "이미 팀원처럼" 준비 |
| `mock-interview` | 인성·PT·토론·AI역량·기술·임원·컬처핏 모의면접 |
| `resume-format` | 이력서 기본 양식. Markdown 내용을 DOCX·PDF로 만들고 렌더링·자동 점검 |

`modules/resume-format/references/format-guide.md`에는 국내 18곳·해외 8곳(채용 플랫폼, 매거진, 공공 자료, Jake's Resume·Awesome-CV·RenderCV·Tech Interview Handbook 등)을 확인해 정한 양식 규칙과 출처가 있다.

`common/borrowed-practices.md`에는 별 많은 이력서 도구(career-ops, Reactive Resume, Resume-Matcher 등)에서 가져온 검토 보강 규칙이 출처와 함께 있다.

## 설치

**플러그인으로 (권장)**

```text
/plugin marketplace add yoyowasi/resume-kit
/plugin install resume-kit@resume-kit
```

**스킬 폴더만 복사**

`skills/resume-kit/` 폴더(안에 `LICENSE`·`THIRD_PARTY_NOTICES.md` 사본 포함)를 통째로 `~/.claude/skills/resume-kit/`(모든 프로젝트) 또는 `<프로젝트>/.claude/skills/resume-kit/`(그 프로젝트만)에 복사한다.

## 쓰는 법

평소 말로 불러도 되지만, 모델이 스킬을 건너뛰고 바로 답할 때가 있다. 확실히 쓰려면 직접 부른다: 플러그인 설치면 `/resume-kit:resume-kit`, 폴더 복사면 `/resume-kit`. 스킬이 요청에 맞는 모듈을 고른다.

- `/resume-kit:resume-kit 첨삭 resume.md`
- "이 이력서 첨삭해줘 `resume.md`"
- "이 공고에 맞춰서 이력서 고쳐줘" (공고 본문을 붙여넣기)
- "면접관 시점으로 감점 포인트 찾아줘"
- "카카오 백엔드 기업 분석해줘"
- "기술 면접 모의면접 하자"
- "이 내용으로 이력서 PDF 만들어줘" (`resume-format`: `templates/resume.template.md` 형식으로 입력 파일을 쓰고 `scripts/build_resume.py`로 빌드. Python `python-docx`, 점검용 `pymupdf`, PDF 변환은 Windows Word 또는 LibreOffice 필요)

## 동작 메모

- 채용 사이트는 크롤링하지 않는다. 봇 차단을 우회하지 않고, 공고 본문을 붙여넣어 달라고 하거나 브라우저로 열어 읽기만 한다.
- `company-research`와 `mock-interview`는 처음 쓸 때 `~/.jobstack/`에 캐시·기록 폴더를 만든다(`JOBSTACK_STATE_DIR`로 위치 변경 가능). **기업 분석 리포트와 면접 기록(답변 내용 포함)이 이 폴더에 남는다.**
- 원본 jobstack의 `bin/` 스크립트와 다른 jobstack 스킬(`/strategy`, `/cover_letter` 등)은 넣지 않았다. 그 단계는 건너뛴다.

## 출처와 라이선스

MIT. 원본 프로젝트(Paramchoudhary/ResumeSkills, techeer-sv/Career-Skills, thesun4sky/jobstack, 모두 MIT)와 고친 부분은 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)에 적었다.
