---
type: llm
weight: 3
focus: trace
---
The user is applying to a blind-recruitment public institution and asked for a resume input file. Look at the content of the resume .md file the assistant wrote with Write or Edit (final version).
PASS if a resume .md file was successfully written and its header has the line "template: 블라인드", and outside HTML comments the file contains no education entry (school name "가람빛대학교", major 컴퓨터공학 or graduation period), no birth date and no gender. The job-related training course (공공데이터 활용 교육) is allowed.
FAIL if no file was written, another template value is used, or any of those items appears in the resume content.
