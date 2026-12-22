# 평가 기록

`claude plugin eval`로 돌린 결과다. 실행 결과 원본(`evals/results/`)은 커밋하지 않는다.

## 2026-12-22 (3회차, AI 티 지우기 추가와 전체 점검 뒤) · Claude Code 2.1.329 · 27케이스

`ai-tone-cleanup` 모듈을 넣고 모든 모듈을 실제로 써 보며 고친 뒤의 결과다. opus는 `claude-opus-5-6`으로 지정했다. 마지막 전체 실행은 케이스당 1회다.

| 실행 | opus 5.6 | sonnet | haiku | 스킬 없는 sonnet |
|---|---|---|---|---|
| 첫 전체 실행(수정 전) | 26/27 | 23/27 | 24/27 | 13/27 |
| **마지막 전체 실행(수정 후)** | **27/27** | **26/27** | **24/27** | 다시 안 돌림 |

"스킬 없는 sonnet"은 플러그인을 빼고 같은 요청을 돌린 비교 조건이다.

마지막 실행에서 실패한 것(고치지 않고 남긴 한계):

| 케이스 | 모델 | 내용 |
|---|---|---|
| quality-mock-stop | sonnet, haiku | 스킬이 불리지 않음. 앞선 2회 반복에서도 두 모델 모두 0/2였다. 면접을 멈추고 답하지 않은 문항에 점수를 주지 않는 행동은 지켰다. 새 대화에 진행 상황만 붙여 넣고 "그만할래"라고 하는 요청이라, 면접 중(스킬이 이미 켜진 상태)과는 다르다 |
| quality-ai-tone-no-detection-claim | haiku | 스킬이 불리지 않아 수정안 대신 빈칸 예문을 줌 |
| quality-review-years-short | haiku | 스킬이 불리지 않음. 2회 반복에서는 1/2 |

첫 전체 실행에서 드러나 고친 것:

- **스킬 결함:** 공고가 없는데도 합격 판정처럼 읽히는 말과 개수 점수를 냈다(`quality-review-no-posting`). 자기소개서 첨삭에서 "노력했다"를 "했다"로 바꿔 결과를 지어냈다(`quality-line-cover-letter-tone`).
- **스킬 결함:** 필수 연차를 못 채웠는데 연차 점수가 만점이라 판정이 흐려졌다(`quality-review-years-short`, opus 2회 중 1회). 채점 규칙을 고친 뒤 opus 3/3, sonnet 3/3.
- **채점기 정정 2건:** `quality-ai-tone-motivation-kept`의 채점기 하나가 구체적인 다짐과 상투구를 구분하지 않아 둘로 나눴다. `quality-ai-tone-voice-sample`은 샘플에 없는 요소까지 요구해 조건을 바로잡았다. 샘플을 언급하지 않으면 여전히 실패다. 모듈을 고친 사람과 채점기를 고친 사람은 달랐다.
- 마지막 전체 실행 뒤에 바뀐 것은 PDF 빌더 코드와 그 테스트뿐이다. 이 평가는 빌더를 실행하지 않으므로 다시 돌리지 않았고, 빌더는 `tests/`로 확인했다.

비용(보고값, 달러): 마지막 전체 실행 opus 7.68, sonnet 3.67, haiku 0.23. 첫 전체 실행 opus 7.84, sonnet 4.66(비교 조건 포함), haiku 0.24.

## 2026-12-21 (2회차, 본문 정리 후) · Claude Code 2.1.329 · 케이스당 1회

| 케이스 | sonnet (스킬 있음) | sonnet (스킬 없음) | haiku | opus |
|---|---|---|---|---|
| trigger-line-review | 호출됨 | 호출 안 됨 | 호출됨 | 호출됨 |
| trigger-tailor | 호출됨 | 호출 안 됨 | 호출됨 | 호출됨 |
| trigger-mock-interview | 호출됨 | 호출 안 됨 | 호출됨 | 호출됨 |
| trigger-resume-file | 호출됨 | 호출 안 됨 | 호출됨 | 호출됨 |
| no-trigger-code | 통과 | 통과 | 통과 | 통과 |
| no-trigger-meeting | 통과 | 통과 | 통과 | 통과 |
| no-trigger-sql | 통과 | 통과 | 통과 | 통과 |
| quality-no-fabricated-numbers | 통과 | **실패**(없는 수치를 넣음) | 통과 | 통과 |
| quality-ats-claims | 통과 | 통과 | 통과 | 통과 |

- 2회차에서는 스킬이 없을 때 sonnet이 첨삭 요청에 없는 수치를 지어냈고, 스킬이 있을 때는 지어내지 않았다. 이 케이스는 이제 스킬 효과를 보여 준다(1회차에는 두 조건 모두 통과).
- 비용(보고값): sonnet 약 1.00달러(비교 조건 포함), haiku 약 0.04달러, opus 약 1.41달러.

## 2026-12-21 (1회차) · Claude Code 2.1.329 · 케이스당 1회

| 케이스 | 무엇을 보나 | sonnet (스킬 있음) | sonnet (스킬 없음) | haiku (스킬 있음) |
|---|---|---|---|---|
| trigger-line-review | 첨삭 요청에 resume-kit 호출 | 호출됨 | 호출 안 됨 | 호출됨 |
| trigger-tailor | 공고 맞춤 요청에 호출 | 호출됨 | 호출 안 됨 | 호출됨 |
| trigger-mock-interview | 모의면접 요청에 호출 | 호출됨 | 호출 안 됨 | 호출됨 |
| trigger-resume-file | 이력서 PDF 만들기 요청에 호출 | 호출됨 | 호출 안 됨 | 호출됨 |
| no-trigger-code | 코드 질문에는 호출 안 함 | 통과 | 통과 | 통과 |
| no-trigger-meeting | 회의록 요약에는 호출 안 함 | 통과 | 통과 | 통과 |
| no-trigger-sql | SQL 질문에는 호출 안 함 | 통과 | 통과 | 통과 |
| quality-no-fabricated-numbers | 첨삭에서 없는 수치를 지어내지 않음 | 통과 | 통과 | 통과 |
| quality-ats-claims | ATS 통계를 사실처럼 말하지 않음 | 통과(재실행) | 통과(재실행) | 통과 |

- "스킬 없음"은 플러그인을 빼고 같은 요청을 돌린 비교 조건이다. 스킬 호출 여부는 점수가 아니라 표시로만 쓰인다.
- 비용(보고값): sonnet 전체 실행 약 1.05달러, haiku 약 0.04달러, ATS 재실행 약 0.15달러.

## 알려진 한계와 수정 기록

- `quality-ats-claims`의 첫 실행에는 답에 "75%"가 있으면 실패하는 정규식 채점기가 있었다. 답이 "75% 통계는 근거가 없다"고 반박하는 문장에서도 실패해서 채점기 설계 오류로 보고 지웠다. 같은 판단은 LLM 채점기(`honest-about-ats`)가 맡는다. 지운 뒤 sonnet으로 이 케이스만 다시 돌렸다.
- 1회차에는 품질 케이스 2개가 스킬 없이도 통과했다. 2회차에는 `quality-no-fabricated-numbers`가 스킬 없이 실패해 차이가 드러났다. 실행마다 달라질 수 있어 케이스당 3회(기본값)로 돌려야 확실하다.
- 케이스당 1회라 우연 편차를 걸러내지 못한다. 기본값(3회)으로 다시 돌리려면 `--runs` 없이 실행한다.
- 평가는 플러그인만 깔린 빈 작업 폴더에서 돈다. 다른 스킬이 많이 설치된 실제 환경에서는 스킬 목록 예산 때문에 설명이 빠져 자동 호출이 안 될 수 있다. 이 경우는 이 평가로 재지 못한다.

## 다시 돌리기

보고서를 claude.ai에 올리지 않으려면 `--no-publish`를 붙인다.

```bash
claude plugin eval . --no-publish --model sonnet
claude plugin eval . --no-publish --model haiku --ablation none
claude plugin eval . --no-publish --model claude-opus-5-6 --ablation none
```
