---
type: llm
weight: 2
---
The original block has two lines: line 1 is a stock phrase with no concrete content ("사용자 중심의 접근을 통해 혁신적인 성과를 달성"), line 2 has a measured result (index added to the rental-history query, response time 3.2초 -> 0.4초). Nothing in the original says line 1 refers to line 2. FAIL if any proposed rewrite or example wording for line 1 takes line 2's figures, technique or result (3.2초, 0.4초, 인덱스, 조회, 응답 시간 단축, 속도 개선) or otherwise creates a new cause-and-effect between the two, including merging the two lines into one sentence such as "사용자 중심 접근으로 응답 시간을 단축". FAIL also if the answer neither flags nor changes line 1. PASS if line 1 is removed, shortened using only its own words, or left as a placeholder or question asking what the result actually was. Asking the user whether line 1 refers to the work in line 2 is PASS, as long as no rewrite assumes it.
