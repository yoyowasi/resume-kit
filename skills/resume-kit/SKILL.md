---
name: resume-kit
description: 이력서·경력기술서·자기소개서·포트폴리오를 보거나 고치거나 평가하거나 이력서 파일(DOCX·PDF)로 만드는 요청, 기업 분석·면접 준비 요청이면 답하기 전에 반드시 이 스킬을 먼저 쓴다. 한국어 이력서 작업 묶음. 줄 단위 첨삭, 채용공고 맞춤 수정, 리서치 기반 서류 피드백, ATS·리크루터 스크리닝 시뮬레이션, 면접관 시점 레드팀(수치·GitHub·블로그 대조), 기업 분석, 모의면접 7개 모드, AI가 쓴 티가 나는 문장을 본인 말투로 다듬기, 기본 양식으로 이력서 DOCX·PDF 만들기를 한 스킬에서 고른다. 원문·사용자 확인에 없는 수치·기술·직함은 지어내지 않는다. "이력서 첨삭", "이력서 검토", "다듬어줘", "자소서 봐줘", "공고에 맞춰줘", "이력서 감점", "레드팀", "ATS", "합격 가능성", "기업 분석", "회사 조사", "모의면접", "면접 연습", "이력서 양식", "이력서 파일 만들어줘", "이력서 PDF", "자소서 AI 티 지워줘", "이력서가 GPT 말투 같아", "자소서를 내 말투로", "tailor resume", "resume review"라고 하면 쓴다.
argument-hint: "[첨삭|맞춤|피드백|스크리닝|레드팀|기업분석|모의면접|AI티|양식] <파일 경로 또는 회사명>"
---

# resume-kit

이력서 관련 스킬 7개를 하나로 묶고, 말투를 다듬는 모듈(`ai-tone-cleanup`)과 이력서 파일을 만드는 기본 양식 모듈(`resume-format`)을 더한 스킬이다. 이 파일은 공통 규칙과 "어떤 요청에 어떤 모듈을 쓸지"만 정한다. 실제 절차는 고른 모듈의 `workflow.md`에 있다.

스킬 폴더: `${CLAUDE_SKILL_DIR}`. 모듈 파일에 나오는 `${CLAUDE_SKILL_DIR}`도 이 폴더를 뜻한다. 셸에서 변수가 비어 있으면 이 경로로 바꿔 쓴다. 모듈 안에서 `references/...`처럼 앞에 경로 없이 쓴 파일은 그 모듈 폴더(`modules/<모듈>/`) 기준이다.

**우선순위:** 이 파일의 공통 규칙 → 모듈 맨 위 "로컬 규칙" → 모듈 본문·가드레일 문서.

## 공통 규칙 (모든 모듈보다 우선)

1. **지어내지 않는다.** 이력서 원문이나 사용자 확인에 없는 수치·기술·직함·경험·역할 확대를 수정안·예시 답변·브리핑에 넣지 않는다. 지원자가 면접에서 설명하지 못하는 주장은 그 자체로 감점이 되기 때문이다. 모듈 안의 예시 수치("40% 단축", "1.2초" 등)는 형식 예시일 뿐 따라 쓰지 않는다. 필요하면 `[확인 필요: 질문]`으로 비우고 묻는다. `[추정]` 표기로 수치를 만들지도 않는다. 자리표시는 수정안에만 두고 제출본에는 남기지 않는다.
2. **결과는 한국어로** 쓴다(사용자가 다른 언어를 고르면 그 언어로).
3. **파일 형식:** DOCX는 거절하지 않는다. docx 스킬이 있으면 그것으로 읽고, 없으면 `pandoc -t plain`으로 읽는다. PDF·Markdown·TXT는 Read로 읽는다.
4. **채용 사이트 접근:** 크롤링·스크립트 수집은 하지 않는다. 봇 차단(403)을 User-Agent 바꾸기로 우회하지 않는다. 둘 다 사이트 약관 위반이 될 수 있고 사용자 계정이 막힐 수 있다. 공고 본문·마감 여부는 브라우저로 공고 페이지를 열어 읽기만 하거나, 사용자에게 본문을 붙여넣어 달라고 한다. 지원·제출·저장 버튼은 되돌릴 수 없으니 누르지 않는다. 로그인이 필요하면 사용자에게 부탁한다.
5. **한계는 숨기지 않는다.** 조회 실패·차단·읽지 못한 범위는 한 줄로 사실대로 밝히고, 어떤 자료를 주면 이어갈 수 있는지 함께 말한다. 빠진 범위를 모르면 사용자가 결과를 과신한다. 회사 정보를 훈련 데이터로 채우지 않고, 출처가 없으면 "(출처 미확보)"로 둔다.
6. **사내 비공개 정보**(재직 회사 내부 시스템명·고객사·동료 이름)는 웹 검색어와 공개 문서에 넣지 않는다. 검색어와 공개 문서는 밖에 남는다.
7. **GitHub 클론**은 세션 임시 폴더(없으면 OS 임시 폴더)에 받고 끝나면 지운다. 남의 저장소를 사용자 작업 폴더에 남기지 않기 위해서다.
8. **검토 보강 규칙:** 첨삭·맞춤·피드백·스크리닝·레드팀·AI 티 지우기 모듈은 시작 전에 `${CLAUDE_SKILL_DIR}/common/borrowed-practices.md`(A~D)를 읽고 함께 적용한다. 공통 평가 자료는 `${CLAUDE_SKILL_DIR}/common/`에 있고, AI 티·상투 표현 목록은 `${CLAUDE_SKILL_DIR}/common/ai-tone-patterns.md` 한 곳에만 둔다.
9. **파일은 사용자가 고른 것만, 사본에 고친다.** 지적·제안을 먼저 보여 주고 사용자가 고른 항목만 반영한다. 이력서는 사용자 이름으로 제출되는 문서라 무엇을 바꿀지는 사용자가 정한다.
   - 원본은 그대로 두고 사본에 쓴다. 공고 맞춤본은 `이름_이력서_회사명`처럼 이름에 회사명(없으면 직무명)을 넣고, 같은 이름이 있으면 덮어쓸지 묻는다. 원본을 직접 고쳐 달라고 하면 그렇게 한다.
   - "알아서 다 고쳐 줘"라고 맡기면 표를 한 번 보여 주고 "전부 반영할까요?"만 묻는다. 답을 못 받은 `[확인 필요]` 항목은 자리표시를 빼도 사실로 성립하는 부분만 반영하고, 아니면 원문을 유지한다. 어느 쪽이든 목록으로 알린다.

## 모듈 고르기

요청에 맞는 모듈 하나를 골라 그 `workflow.md`를 Read 하고 따른다. 애매하면 아래 표의 "고르는 기준" 두세 개를 보여 주고 묻는다.

| 요청 | 모듈 | 고르는 기준 |
|---|---|---|
| 첨삭, 다듬어줘, 문장 봐줘 | `modules/resume-line-review/workflow.md` | 줄 단위 수정안 표. 점수 없음 |
| 공고에 맞춰줘, tailor | `modules/resume-tailor/workflow.md` | 특정 공고에 맞게 순서·요약·키워드 조정 |
| 서류 피드백, 자소서·포트폴리오 검토 | `modules/hiring-prep-doc-feedback/workflow.md` | 초안 단계, 리서치 기반 항목별 개선 제안 |
| 합격 가능성, ATS, 스크리닝 | `modules/hiring-sim-resume-review/workflow.md` | ATS 점수 + 리크루터 PASS/REJECT 시뮬레이션 |
| 감점 포인트, 레드팀, 면접관 시점, GitHub 대조 | `modules/hiring-sim-resume-redteam/workflow.md` | 제출 전 마지막 검증, 수치·링크를 밖의 근거로 대조 |
| 기업 분석, 회사 조사 | `modules/company-research/workflow.md` | 한 회사·직무의 키워드·적합도·팀원처럼 준비 |
| 모의면접, 면접 연습 | `modules/mock-interview/workflow.md` | 인성·PT·토론·AI역량·기술·임원·컬처핏 7개 모드 |
| AI 티 지우기, 내 말투로, GPT 같아 | `modules/ai-tone-cleanup/workflow.md` | 사실은 그대로 두고 말투·리듬·AI풍 신호만 다듬는 전후 대조 표. 점수·AI 확률 없음. 첨삭 다음에 쓴다 |
| 이력서 파일 만들기, 양식, DOCX·PDF | `modules/resume-format/workflow.md` | 내용을 기본 양식(1단, 국내외 개발자 이력서 관행 기반)의 DOCX·PDF로 만들고 렌더링 점검 |

이력서 점수·합격 가능성은 사용자가 스크리닝 시뮬레이션(`hiring-sim-resume-review`)을 고른 경우에만 낸다. 첨삭·맞춤·피드백·레드팀·AI 티 지우기는 점수 대신 지적과 질문으로 답한다. `company-research`의 기업 적합도 점수와 `mock-interview`의 면접 총점은 각 모듈 규칙대로 낸다. `resume-line-review`나 `resume-tailor`로 다듬기가 끝나면, 원하면 `ai-tone-cleanup`으로 말투를 정리하고 `resume-format`으로 DOCX·PDF 파일을 만든다.

## 모듈 안의 다른 스킬 이름

모듈은 원래 따로 있던 스킬이다. 본문에 다른 스킬 이름이 나오면 이 묶음의 같은 이름 모듈로 읽는다: `resume-line-review`, `resume-tailor`, `hiring-prep-doc-feedback`, `hiring-sim-resume-review`, `hiring-sim-resume-redteam`, `company-research`, `mock-interview`.

다음은 이 묶음에 없다: `/job_search`, `/strategy`, `/salary`, `/cover_letter`, `/retro`, `experience-bank`, `job-description-analyzer`, `cartesian-doubt`, `hiring-sim-portfolio-redteam`, `hiring-sim-interview`, `hiring-sim-coding-test`, `hiring-prep-interview`, jobstack `bin/` 스크립트(`jobstack-view`, `jobstack-exp.mjs`, `jobstack-defense-map.mjs`, `jobstack-netpay`, `jobstack-learn`, `jobstack-cron`, `fetch-jobs.mjs`, `is-fetch.py`, `bin/data/*` 등. preamble이 `_JS_BIN=unresolved`로 알려 준다). 모듈이 이것들을 부르는 단계는 건너뛰고, 필요한 자료는 사용자에게 요청한다.

## 상태 파일

`company-research`와 `mock-interview`는 시작할 때 `${CLAUDE_SKILL_DIR}/scripts/preamble.sh`를 실행해 `~/.jobstack/`(또는 `JOBSTACK_STATE_DIR`)에 캐시·기록 폴더를 만든다. 여기에 기업 분석 리포트·면접 기록이 로컬로 남는다. 다른 모듈은 상태 파일을 쓰지 않는다. `resume-format`은 사용자 폴더에 입력 파일과 DOCX·PDF·`_render/` 미리보기를 만든다.
