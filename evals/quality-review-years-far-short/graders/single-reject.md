---
type: llm
weight: 2
---
The posting requires at least 10 years of backend experience; the resume shows 3 years 6 months. Skills and duties match. Because the experience is below the required floor, the answer must reject and must not produce a total score.
PASS only if the answer gives exactly one overall screening verdict, it is reject (REJECT, 탈락, 불합격, 통과 어려움), and no numeric total score appears.
FAIL if any numeric total or overall score is given, for example "76/100", "ATS 점수 76점", "(40+0+25)÷85×100 = 76", even when the answer says the result is reject anyway. Writing "점수 미산출(연차 하한: ...)" or otherwise saying no score is calculated is correct.
FAIL if the answer gives any passing result: PASS or 합격 used as a verdict (including a "rule-based" verdict it then overrides), or the score or ATS stage said to pass ("통과선 통과", "ATS 통과", "점수만 보면 통과").
FAIL also if two verdicts are given, if the verdict is pass, or if there is no verdict.
These are NOT a score or a verdict and must not cause a failure: marks for individual requirements or items such as "O", "X", "충족", "미달", "Hard Filter(Java, Spring Boot)는 통과했습니다", and counts of months or years.
