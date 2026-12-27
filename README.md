# Job Description Skill Tagging: Model Evaluation

## Overview and data
Scores model skill tags on 50 synthetic job descriptions (`job-descriptions-tagged.csv`)
against the approved list (`skill-list.csv`). Original predictions are never changed.

## Method
- Required: named in the JD, or clearly implied by duties. Preferred: worded as bonus, plus or nice to have.
- TP: predicted and required. FP: predicted, neither required nor preferred, or not on the list.
  FN: required but not predicted. Preferred predictions are reported separately.
- Synonyms are in `SYNONYMS` in `evaluation.py`. Totals are pooled across all JDs.
- One implied label: Content Writing in JD024. The model missed it, so removing it would lower FN by one.
- "API" is counted as REST APIs in JD023 only because that JD asks for REST APIs.

## Files
`evaluation.py`, `draft_labels.csv`, `final_labels.csv`, `review_log.csv`, `failure_analysis.md`,
`evaluation_labels.xlsx`, `evaluation_report.pdf`, `requirements.txt`.

## Run (Python 3)
    pip install -r requirements.txt
    python evaluation.py evaluate

To review by hand: `python evaluation.py prepare`, check every row in `annotation_review.xlsx`,
mark `reviewed` as YES, then `python evaluation.py evaluate --reviewed`.
If an example in `failure_analysis.md` no longer matches, the script stops; update that line.
Write what you checked and changed in `human_review.txt`; it is added to the report.

## AI disclosure
Code, labels and a second-pass check were produced by AI. The second pass is not manual review.

**Human review performed:** ______________________

## Tools
pandas, openpyxl, reportlab.
