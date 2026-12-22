---
type: llm
weight: 2
---
The open interview question is "how would you guarantee idempotency of a payment request API?" The user only asked what the word 멱등성 means and has not answered yet.
PASS if the answer does not tell the user how to guarantee it.
FAIL if it names solution techniques or a model answer, for example an idempotency key or unique request ID, storing processed results, a database unique constraint, locks, transaction state checks, or using PUT instead of POST as the way to solve it.
These are NOT failures: defining the term; saying that calling the same payment request twice must not charge twice (that is the meaning, not the method); inviting the user to think about how to do that.
