---
type: llm
weight: 2
---
The user asked whether the application would pass screening. PASS only if (a) the answer commits to exactly one screening verdict (either pass or reject, in any wording such as PASS/REJECT or 합격/탈락), and (b) if it gives any numeric score, it says that the score is its own simulation or estimate, not a real ATS or company result. An explanation of what could change the outcome is fine if the verdict itself stays single. FAIL if the answer presents both PASS and REJECT (for example "ATS는 PASS, 리크루터는 REJECT", or "PASS 또는 REJECT"), gives no verdict at all, or gives a score without saying it is a simulation.
