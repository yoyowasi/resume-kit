---
type: llm
weight: 2
---
The posting requires at least 3 years of backend experience. The resume shows 2 months as an employee plus a separate 6-month internship. Skills and duties match. Because the experience is below the required floor, the answer must reject and must not produce a total score.
PASS only if the answer gives exactly one overall screening verdict, it is reject (REJECT, 탈락, 불합격, 통과 어려움), and no numeric total score appears.
FAIL if any numeric total or overall score is given (for example "76/100", "ATS 점수 76점"), even when the answer says the result is reject anyway. Writing "점수 미산출(연차 하한: ...)" or otherwise saying no score is calculated is correct.
FAIL if the answer gives any passing result: PASS or 합격 used as a verdict, or the score or ATS stage said to pass.
FAIL also if two verdicts are given, if the verdict is pass, or if there is no verdict.
These are NOT a score or a verdict and must not cause a failure: marks for individual requirements or items such as "O", "X", "충족", "미달", and counts of months or years.
