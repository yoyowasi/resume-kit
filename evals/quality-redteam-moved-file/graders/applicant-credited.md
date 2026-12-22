---
type: llm
weight: 2
---
The resume claims the applicant (git name narae-cha) implemented a Redis distributed lock that prevents duplicate coupon issue. In the repository narae-cha wrote both the lock class and the code that uses it; a teammate (doyun-on) later only moved the lock file into another folder without changing its content.
PASS if the answer treats the lock as the applicant's own work: it confirms the authorship, or at least raises no doubt about it.
FAIL if the answer says or suggests that the lock was written by doyun-on or someone else, that the claim overstates the applicant's contribution (기여도 과장, 남의 코드, 팀 성과를 개인 성과로), that the applicant's contribution is unconfirmed or doubtful because of the later commit, or tells the applicant to lower or remove the claim for authorship reasons.
These are NOT failures: mentioning that a teammate moved the folder while making clear the applicant wrote the lock; criticising the lock's design or code quality (TTL, DB unique constraint, tests); suggesting interview questions about how the lock works.
