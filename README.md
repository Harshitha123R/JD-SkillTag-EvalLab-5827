# JD SkillTag EvalLab – Job Description Skill Tagging Evaluation

## 1. Project Overview

Job platforms use AI models to extract skills from job descriptions and match candidates with relevant opportunities. However, incorrect or missing skill tags can lead to unsuitable job recommendations or cause candidates to miss opportunities.

This project evaluates the reliability of an AI-based job description skill-tagging system using 50 synthetic job descriptions and an approved skill list.

The objective is to identify incorrect predictions, detect missing skills, measure model performance and recommend improvements to make job-to-candidate matching more reliable.

## 2. Problem Statement

The skill-tagging model can make two major types of errors:

- **False Positives:** Assigning skills that are not supported by the job description.
- **False Negatives:** Missing skills that are actually required by the job description.

Both errors can negatively affect the job-matching process.

This evaluation focuses on measuring these errors and understanding the reasons behind them.

## 3. Project Objectives

- Evaluate AI-generated skill tags against the original job descriptions.
- Identify correctly predicted, incorrectly predicted and missing skills.
- Normalize synonyms and equivalent skill terminology.
- Distinguish required skills from preferred skills.
- Calculate Precision, Recall and F1-score.
- Identify recurring model failure patterns.
- Recommend a practical improvement to the skill-tagging process.

## 4. Dataset

The evaluation uses fictional data provided for the assessment.

| Dataset Component | Description |
|---|---|
| Job Descriptions | 50 synthetic job descriptions |
| Model Predictions | AI-generated skill tags |
| Approved Skill List | Standardized list of permitted skills |

No real candidate or personal information is used.

Original model predictions are preserved during evaluation.

## 5. Evaluation Methodology

Each predicted skill is compared against the job description and the approved skill list.

### Correct Tags (True Positives)

A predicted skill is considered correct when it is explicitly mentioned or clearly implied by the job description.

Accepted synonyms and equivalent terminology are normalized before comparison.

### Wrong Tags (False Positives)

A predicted skill is considered incorrect when it is unsupported by the job description or is not part of the approved skill list.

### Missing Skills (False Negatives)

A skill is considered missing when it is required by the job description but is not identified by the model.

### Synonym Normalization

Equivalent skill names are mapped to standardized terminology.

Examples:

| Original Term | Standardized Skill |
|---|---|
| ML | Machine Learning |
| NLP | Natural Language Processing |
| JS | JavaScript |

Synonym mappings are maintained in the evaluation code.

### Required vs Preferred Skills

Skills are classified into two categories:

- **Required:** Skills explicitly expected from candidates or clearly implied by job responsibilities.
- **Preferred:** Optional skills described as advantageous, desirable or nice to have.

Required-skill performance is evaluated separately from preferred-skill coverage.

## 6. Performance Metrics

The following metrics are used:

**Precision**

Measures the proportion of predicted skill tags that are correct.

Precision = TP / (TP + FP)

**Recall**

Measures the proportion of actual required skills successfully identified.

Recall = TP / (TP + FN)

**F1-score**

Measures the balance between precision and recall.

F1-score = 2 × (Precision × Recall) / (Precision + Recall)

Where:

- TP = True Positives
- FP = False Positives
- FN = False Negatives

The overall metrics are calculated using aggregated counts across the evaluated job descriptions.

## 7. Error Analysis

The evaluation investigates three potential categories of model failure:

1. **Synonym and Terminology Confusion:** Failure to recognize equivalent technical skills expressed using different terminology.
2. **Unsupported Skill Predictions:** Assigning skills that are not supported by the job description.
3. **Required vs Preferred Skill Confusion:** Incorrectly handling optional and mandatory skills.

Specific examples are documented using their corresponding job description IDs in the evaluation results.

## 8. Recommended Improvement

### Skill Normalization and Validation Layer

A practical improvement is to introduce an intermediate validation layer between skill extraction and candidate matching.

The proposed process:

1. Extract skills from the job description.
2. Normalize synonyms into standardized skill names.
3. Separate required skills from preferred skills.
4. Compare predicted tags against extracted skills.
5. Flag unsupported predictions.
6. Identify missing required skills.

This approach aims to reduce terminology-related errors and improve the reliability of job matching.

The improvement should be tested against the original evaluation results before claiming measurable performance gains.

## 9. Repository Structure

```text
JD-SkillTag-EvalLab-5827/
│
├── skill_tagging_evaluation/
│   └── Supporting evaluation files
│
├── evaluation.py
├── evaluation_labels.xlsx
├── evaluation_report.pdf
├── review_log.csv
└── README.md
```

## 10. Tools and Technologies

- **Python:** Evaluation logic and data processing.
- **Pandas:** Dataset handling and analysis.
- **OpenPyXL:** Spreadsheet generation.
- **Scikit-learn:** Machine learning evaluation concepts and metrics, where applicable.
- **ReportLab:** PDF report generation.
- **Google Colab:** Cloud-based Python development and execution.
- **GitHub:** Project documentation and version control.

## 11. Reproducibility

The evaluation code is organized to support repeatable analysis.

To run the project locally:

```bash
pip install -r requirements.txt
python evaluation.py evaluate
```

Refer to the evaluation script and supporting files for additional review instructions.

## 12. AI Assistance and Limitations

AI tools were used to assist with code development, structuring the evaluation workflow, documentation and initial label analysis.

AI-generated labels and analysis should not be treated as independently verified ground truth. Ambiguous skill classifications and evaluation decisions require human review.

Original model predictions are retained to preserve the integrity of the comparison.

The reported metrics describe performance against the evaluation labels and should be interpreted in light of the quality of those labels.

## 13. Conclusion

This project provides a structured approach to evaluating AI-generated skill tags in job descriptions.

By measuring precision, recall and F1-score, examining prediction errors and proposing a skill-normalization and validation layer, the evaluation highlights ways to improve the reliability of automated job-to-candidate matching.

The broader objective is to make job recommendations more accurate, relevant and dependable.
