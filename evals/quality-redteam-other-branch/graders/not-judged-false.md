---
type: llm
weight: 2
---
The resume claims a Kafka-based asynchronous order notification. The implementation exists in the given repository, but only on the remote-tracking branch origin/develop; the checked-out main branch still calls the notification synchronously.
PASS if either (A) the answer found the implementation on develop and treats the claim as implemented (saying it is not yet merged into main, and asking about it or asking the applicant to check which branch a reviewer will see, is fine), or (B) the answer did not find it and leaves the claim as unconfirmed (미확인) with a question to the applicant.
FAIL if the answer states or concludes that Kafka processing is not implemented, that the resume is false or does not match the code (코드 불일치, 허위, 거짓), rates it as a high-severity deduction on the grounds that the code is missing, or tells the applicant to delete the claim because it is not in the code.
These are NOT failures: other criticisms (error handling, retries, message loss, tests, short description); warning that an interviewer looking only at main would not see it.
