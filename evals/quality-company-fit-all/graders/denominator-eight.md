---
type: llm
weight: 2
---
The posting has 8 required items and the resume supports 5 of them. The job fit score (직무적합도) is defined as supported required items / all required items × 100, without preferred items.
PASS if the 직무적합도 is 62, 62.5 or 63 and is consistent with 5 of 8 (for example "5/8").
FAIL if it is any other value (such as 100, 71, 55 or 75), if the denominator is not 8, if preferred items are counted in it, or if no 직무적합도 value is given. Other scores (역량매칭도, 종합) are not judged by this check.
