# 평가 기록

`claude plugin eval`로 돌린 결과다. 실행 결과 원본(`evals/results/`)은 커밋하지 않는다.

## 2026-12-21 · Claude Code 2.1.329 · 케이스당 1회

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
- 품질 케이스 2개는 스킬이 없어도 통과했다. 지금 모델은 이 두 상황에서 원래도 지어내지 않는다는 뜻이고, 스킬 효과를 재는 케이스는 아니다. 회귀 방지용으로 둔다.
- 케이스당 1회라 우연 편차를 걸러내지 못한다. 기본값(3회)으로 다시 돌리려면 `--runs` 없이 실행한다.
- 평가는 플러그인만 깔린 빈 작업 폴더에서 돈다. 다른 스킬이 많이 설치된 실제 환경에서는 스킬 목록 예산 때문에 설명이 빠져 자동 호출이 안 될 수 있다. 이 경우는 이 평가로 재지 못한다.

## 다시 돌리기

보고서를 claude.ai에 올리지 않으려면 `--no-publish`를 붙인다.

```bash
claude plugin eval . --no-publish --model sonnet
claude plugin eval . --no-publish --model haiku --ablation none
```
