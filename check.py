"""
Priberry AI Intern work sample: skill-tag audit.
Run from this folder:
    python check.py

Inputs:
    job-descriptions-tagged.csv
    skill-list.csv

Output:
    labels.xlsx (Summary, Labels and Tags sheets)

Annotation policy:
- Only skills named in requirement/skill sentences are gold labels.
- Required and explicitly optional skills are both expected tags, but reported separately.
- Synonyms are normalized; API -> REST APIs is contextual and only allowed when
  the same description explicitly mentions REST APIs.
- A skill mention in a negative context (e.g. "Java is not required") must not
  be treated as a positive requirement. The supplied synthetic dataset does not
  contain such negative skill clauses; this is included as a safeguard.
"""
import csv
import re
import math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

with open("skill-list.csv", encoding="utf-8-sig", newline="") as f:
    skills = [r["skill"] for r in csv.DictReader(f)]

ALIASES = {
    "Node": "Node.js",
    "Excel": "Microsoft Excel",
    "JS": "JavaScript",
    "Postgres": "PostgreSQL",
    "ML": "Machine Learning",
    "Financial Modeling": "Financial Modelling",
    "Social Media": "Social Media Marketing",
}
OPTIONAL = re.compile(r"nice to have|bonus|is a plus", re.I)
NEGATIVE = re.compile(
    r"\b(?:not required|not needed|no experience with|don't need|do not need|"
    r"not necessary|without)\b", re.I
)
REQUIREMENT_SENTENCE = re.compile(
    r"you will use|we need|comfortable with|required:|nice to have|bonus|is a plus",
    re.I,
)

def mentions_skill(sentence, skill):
    pattern = r"(?<![\w+])" + re.escape(skill) + r"(?![\w+])"
    return re.search(pattern, sentence, re.I) is not None

def gold(description):
    """Return canonical expected skills and their required/optional status."""
    body = description.split("Good communication")[0]
    sentences = re.split(r"(?<=[.])\s+(?=[A-Z])", body)
    found = {}
    for sentence in sentences:
        if not REQUIREMENT_SENTENCE.search(sentence):
            continue
        optional_sentence = bool(OPTIONAL.search(sentence))
        remaining = sentence
        for skill in sorted(skills, key=len, reverse=True):
            pattern = r"(?<![\w+])" + re.escape(skill) + r"(?![\w+])"
            match = re.search(pattern, remaining, re.I)
            if not match:
                continue
            # Check a local context window so a negated mention is not treated
            # as a positive skill requirement. No such negations occur in this set.
            context = remaining[max(0, match.start()-45):min(len(remaining), match.end()+35)]
            is_negative = bool(
                re.search(r"\b(?:not required|not needed|not necessary)\b", context, re.I)
                or re.search(r"\bno experience with\b", context, re.I)
            )
            if not is_negative:
                found[skill] = "nice-to-have" if optional_sentence else "required"
            remaining = remaining[:match.start()] + " " * (match.end()-match.start()) + remaining[match.end():]
    return found

def normalize_tag(raw, description):
    """Normalize a model tag, with a contextual API alias."""
    if raw == "API":
        return "REST APIs" if mentions_skill(description, "REST APIs") else None
    return ALIASES.get(raw, raw)

rows, tag_rows = [], []
with open("job-descriptions-tagged.csv", encoding="utf-8-sig", newline="") as f:
    for record in csv.DictReader(f):
        expected = gold(record["description"])
        right, wrong, hit = [], [], set()
        for raw in [t.strip() for t in record["model_tags"].split(";") if t.strip()]:
            canonical = normalize_tag(raw, record["description"])
            ok = canonical is not None and canonical in expected and canonical not in hit
            if ok:
                hit.add(canonical)
                right.append(raw)
                kind = "exact" if raw == canonical else "synonym"
                tag_rows.append([
                    record["jd_id"], raw, canonical, "right", kind, expected[canonical]
                ])
            else:
                wrong.append(raw)
                kind = (
                    "unrelated list skill"
                    if canonical in skills
                    else "not on skill list / invalid alias"
                )
                tag_rows.append([record["jd_id"], raw, canonical or raw, "wrong", kind, ""])
        missing = [skill for skill in expected if skill not in hit]
        for skill in missing:
            tag_rows.append([
                record["jd_id"], "", skill, "missing", "missed", expected[skill]
            ])
        rows.append([
            record["jd_id"], record["title"], record["description"],
            record["model_tags"], "; ".join(right), "; ".join(wrong),
            "; ".join(f"{skill} ({expected[skill]})" for skill in missing)
        ])

def count(predicate):
    return sum(1 for row in tag_rows if predicate(row))

tp = count(lambda row: row[3] == "right")
fp = count(lambda row: row[3] == "wrong")
fn = count(lambda row: row[3] == "missing")
synonyms = count(lambda row: row[4] == "synonym")
required_missed = count(lambda row: row[3] == "missing" and row[5] == "required")
required_found = count(lambda row: row[3] == "right" and row[5] == "required")
optional_missed = count(lambda row: row[3] == "missing" and row[5] == "nice-to-have")
optional_found = count(lambda row: row[3] == "right" and row[5] == "nice-to-have")

def wilson(k, n, z=1.96):
    if n == 0:
        return "n/a"
    p = k / n
    d = 1 + z*z/n
    center = (p + z*z/(2*n)) / d
    half = z * math.sqrt(p*(1-p)/n + z*z/(4*n*n)) / d
    return f"{100*p:.1f}% ({k}/{n}), 95% CI {100*(center-half):.0f}-{100*(center+half):.0f}%"

print("Semantic tag precision:", wilson(tp, tp+fp))
print("Exact-name tag precision:", wilson(tp-synonyms, tp+fp))
print("All expected skills missed:", wilson(fn, tp+fn))
print("Required skills missed:", wilson(required_missed, required_found+required_missed))
print("Nice-to-have skills missed:", wilson(optional_missed, optional_found+optional_missed))
print("Wrong tags:", fp, "| Synonym-normalized tags:", synonyms)
print("Perfect descriptions:", sum(not row[5] and not row[6] for row in rows))
print("Descriptions with a miss:", sum(bool(row[6]) for row in rows))
print("Descriptions with a wrong tag:", sum(bool(row[5]) for row in rows))

wb = Workbook()
def add_sheet(ws, header, data, widths):
    ws.append(header)
    for item in data:
        ws.append(item)
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, size=10)
        cell.fill = PatternFill("solid", fgColor="DDEBF7")
    for i, width in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = width
    ws.freeze_panes = "B2"

summary = wb.active
summary.title = "Summary"
summary_data = [
    ["Right tags", '=COUNTIF(Tags!D:D,"right")'],
    ["Wrong tags", '=COUNTIF(Tags!D:D,"wrong")'],
    ["Missed skills", '=COUNTIF(Tags!D:D,"missing")'],
    ["Right only via synonym", '=COUNTIF(Tags!E:E,"synonym")'],
    ["Tags right (meaning)", "=B2/(B2+B3)"],
    ["Tags right (exact list name)", "=(B2-B5)/(B2+B3)"],
    ["Skills missed (all)", "=B4/(B2+B4)"],
    ["Required skills missed", '=COUNTIFS(Tags!D:D,"missing",Tags!F:F,"required")/COUNTIF(Tags!F:F,"required")'],
    ["Nice-to-have skills missed", '=COUNTIFS(Tags!D:D,"missing",Tags!F:F,"nice-to-have")/COUNTIF(Tags!F:F,"nice-to-have")'],
]
add_sheet(summary, ["Measure", "Value"], summary_data, [34, 18])
for cell in ["B6", "B7", "B8", "B9", "B10"]:
    summary[cell].number_format = "0.0%"
add_sheet(
    wb.create_sheet("Labels"),
    ["jd_id", "title", "description", "model_tags", "right", "wrong", "missing"],
    rows, [10, 25, 72, 38, 38, 28, 38]
)
tags_ws = wb.create_sheet("Tags")
add_sheet(
    tags_ws,
    ["jd_id", "model tag", "list skill", "verdict", "type", "required / nice-to-have"],
    tag_rows, [10, 24, 26, 12, 30, 25]
)
tags_ws.auto_filter.ref = tags_ws.dimensions
wb.properties.creator = ""
wb.properties.title = "Anonymous skill-tag evaluation"
wb.save("labels.xlsx")
