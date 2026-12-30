# Priberry AI Intern — Skill-tag evaluation

## Contents
- `writeup-final.pdf`: one-page submission report
- `writeup-final.docx`: editable report
- `labels.xlsx`: per-JD labels and tag-level audit (`Summary`, `Labels`, `Tags`)
- `check.py`: reproducible evaluator
- `job-descriptions-tagged.csv`, `skill-list.csv`: supplied synthetic inputs

## Reproduce
Install Python 3 and openpyxl, then run `python check.py` in this folder.
The script prints semantic precision, exact-name precision, overall miss rate,
required-skill miss rate, optional-skill miss rate and JD-level counts. It also
regenerates `labels.xlsx`.

## Annotation policy
Expected skills are taxonomy entries explicitly named in requirement/skill
sentences. Required and explicitly optional skills both count; optional misses
are reported separately. Generic job duties and titles are not used to infer
skills. Aliases are normalized; `API` maps to `REST APIs` only when the same JD
explicitly says `REST APIs`. Negative skill mentions are not positive evidence.

## Results
Semantic precision 172/200 = 86.0%; exact-name precision 154/200 = 77.0%.
Expected-skill miss rate 55/227 = 24.2%; required miss rate 25/177 = 14.1%;
nice-to-have miss rate 30/50 = 60.0%. There are 28 wrong tags and 18
synonym-normalized tags. Only 4 of 50 JDs have neither a wrong nor a missing tag.

## AI-use disclosure
Claude was used to design the check, write the code, generate rule-based labels
and draft the write-up. The evaluator reviewed the methodology and calculations.
