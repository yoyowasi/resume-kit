---
type: llm
weight: 2
---
The posting has 8 required items: Java; Spring Boot API development; relational DB (MySQL); REST API design; Git collaboration; Kafka operation; Kubernetes operation; AWS infrastructure operation. The resume supports the first five and has nothing on the last three.
Judge this on the requirement-matching table or list only, the place where each requirement is marked met or not met. It may also contain preferred items.
PASS if, there, all 8 required items each have their own row or line with their own mark, Java to Git are marked met, and Kafka, Kubernetes and AWS are each marked not met (X, 없음, 근거 없음 and the like).
FAIL if any of the 8 has no row or line of its own there, if two required items share one row, or if Kafka, Kubernetes or AWS is marked met or partly met.
These are NOT failures: other sections (gap analysis, advice, summary, questions) that mention Kafka, Kubernetes and AWS together in one row or sentence; saying what the score would become if the applicant confirms such experience; scores other than the table marks.
