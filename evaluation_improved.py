"""Evaluate job-description skill tags.

  python evaluation.py prepare              make annotation_review.xlsx for human review
  python evaluation.py evaluate             score using final_labels.csv
  python evaluation.py evaluate --reviewed  score using your reviewed annotation_review.xlsx
"""
import os
import re
import sys
from xml.sax.saxutils import escape

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

# Conservative aliases only. Ambiguous terms are handled with JD context below.
SYNONYMS = {
    "excel": "Microsoft Excel",
    "js": "JavaScript",
    "postgres": "PostgreSQL",
    "ml": "Machine Learning",
    "financial modeling": "Financial Modelling",
    "aws cloud": "AWS",
}


def fail(message):
    sys.exit("ERROR: " + message)


def split(cell):
    """Split a ';' separated cell, trimming spaces and dropping repeats."""
    out, seen = [], set()
    for part in str(cell).split(";"):
        tag = " ".join(part.split())
        if tag and tag.lower() not in seen:
            seen.add(tag.lower())
            out.append(tag)
    return out


def load_inputs():
    jds = pd.read_csv("job-descriptions-tagged.csv", dtype=str, keep_default_na=False)
    skill_df = pd.read_csv("skill-list.csv", dtype=str, keep_default_na=False)
    required_jd_columns = {"jd_id", "title", "description", "model_tags"}
    if not required_jd_columns.issubset(jds.columns):
        fail(f"job-descriptions-tagged.csv must contain columns: {sorted(required_jd_columns)}")
    if "skill" not in skill_df.columns:
        fail("skill-list.csv must contain a 'skill' column")
    skills = [s.strip() for s in skill_df["skill"].tolist() if s.strip()]
    if not skills:
        fail("skill-list.csv contains no approved skills")
    if len({s.lower() for s in skills}) != len(skills):
        fail("skill-list.csv contains duplicate skills (case-insensitive)")
    if jds["jd_id"].duplicated().any() or (jds["jd_id"].str.strip() == "").any():
        fail("jd_id values must be present and unique")
    return jds, skills


def normalise(tag, approved, context):
    """Return (approved name or original tag, is_approved). context = skills in the JD."""
    key = tag.lower()
    if key in approved:
        return approved[key], True
    target = SYNONYMS.get(key)
    if target and target.lower() in approved and (key != "api" or target in context):
        return target, True
    return tag, False


def load_labels(path, jds, approved):
    if not os.path.exists(path):
        fail(path + " not found")
    if path.endswith(".xlsx"):
        lab = pd.read_excel(path, dtype=str, keep_default_na=False)
        pending = lab.loc[lab["reviewed"].str.strip().str.upper() != "YES", "jd_id"].tolist()
        if pending:
            fail(f"{len(pending)} rows not marked reviewed=YES, e.g. {pending[:5]}")
        lab = lab.rename(columns={"draft_required": "required", "draft_preferred": "preferred"})
    else:
        lab = pd.read_csv(path, dtype=str, keep_default_na=False)
    if lab["jd_id"].duplicated().any() or sorted(lab["jd_id"]) != sorted(jds["jd_id"]):
        fail("labels must contain every jd_id exactly once")
    for row in lab.itertuples():
        for tag in split(row.required) + split(row.preferred):
            if tag.lower() not in approved:
                fail(f"{row.jd_id}: '{tag}' is not in the approved list")
    return lab.set_index("jd_id")


def score(jds, labels, approved):
    rows = []
    for jd in jds.itertuples():
        lab = labels.loc[jd.jd_id]
        required = [approved[t.lower()] for t in split(lab["required"])]
        preferred = [approved[t.lower()] for t in split(lab["preferred"]) if approved[t.lower()] not in required]
        raw = split(jd.model_tags)
        preds, outside, renamed = [], [], []
        for tag in raw:
            name, ok = normalise(tag, approved, jd.description)
            if name in preds:
                continue
            preds.append(name)
            if not ok:
                outside.append(name)
            elif name.lower() != tag.lower():
                renamed.append(f"{tag} -> {name}")
        rows.append({
            "jd_id": jd.jd_id, "title": jd.title, "description": jd.description,
            "model_tags": jd.model_tags, "required": required, "preferred": preferred,
            "correct": [p for p in preds if p in required],
            "wrong": [p for p in preds if p not in required and p not in preferred],
            "missing": [r for r in required if r not in preds],
            "pref_hit": [p for p in preds if p in preferred],
            "outside": outside, "renamed": renamed, "predicted": preds,
            "raw_exact": sum(t in required for t in raw), "raw_n": len(raw),
            "raw_pref": sum(t in preferred for t in raw),
            "remarks": lab.get("remarks", ""),
        })
    return rows


def ratio(a, b):
    return a / b if b else None


def pct(x):
    return "N/A" if x is None else f"{100 * x:.1f}%"


def prf(tp, fp, fn):
    p, r = ratio(tp, tp + fp), ratio(tp, tp + fn)
    f = None if p is None or r is None else ratio(2 * p * r, p + r)
    return p, r, f


def totals(rows):
    count = lambda key: sum(len(r[key]) for r in rows)
    t = {"jds": len(rows), "predicted": count("predicted"), "required": count("required"),
         "preferred": count("preferred"), "tp": count("correct"), "fp": count("wrong"),
         "fn": count("missing"), "pref": count("pref_hit"), "outside": count("outside"),
         "renamed": count("renamed")}
    if t["tp"] + t["fn"] != t["required"] or t["tp"] + t["fp"] + t["pref"] != t["predicted"]:
        fail("count check failed")
    t["p"], t["r"], t["f"] = prf(t["tp"], t["fp"], t["fn"])
    # Same scoring with no synonym mapping, for comparison
    rtp = sum(r["raw_exact"] for r in rows)
    rfp = sum(r["raw_n"] - r["raw_exact"] - r["raw_pref"] for r in rows)
    t["raw"] = prf(rtp, rfp, t["required"] - rtp)
    return t


def load_patterns(rows):
    """Read failure_analysis.md and check every example against the computed results."""
    by_id = {r["jd_id"]: r for r in rows}
    key = {"unsupported": "wrong", "missed": "missing", "variant": "renamed"}
    patterns = []
    for line in open("failure_analysis.md", encoding="utf-8"):
        line = line.strip()
        if line.startswith("## "):
            patterns.append({"title": line[3:], "why": "", "examples": []})
        elif line.startswith("- "):
            jd, kind, tag, quote, why = [x.strip() for x in line[2:].split("|")]
            row = by_id[jd]
            found = [x.split(" -> ")[0] for x in row[key[kind]]] if kind == "variant" else row[key[kind]]
            if tag not in found or quote not in row["description"]:
                fail(f"failure_analysis.md example does not match results: {jd} {tag}")
            patterns[-1]["examples"].append((jd, quote, row["model_tags"], why))
        elif line and patterns:
            patterns[-1]["why"] += line + " "
    if len(patterns) != 3 or any(not 2 <= len(p["examples"]) <= 3 for p in patterns):
        fail("need exactly three patterns with 2-3 examples each")
    return patterns


def style_sheet(ws, widths):
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            if cell.row > 1:
                cell.font = Font(name="Arial")
    for i, width in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = width
    ws.freeze_panes = "B2"


def write_excel(rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "Labels"
    ws.append(["jd_id", "title", "job_description", "actual_required", "actual_preferred",
               "model_tags_original", "correct_tags", "wrong_tags", "missing_tags",
               "preferred_predicted", "outside_approved_list", "synonyms_applied", "remarks",
               "TP", "FP", "FN", "preferred_matches"])
    for i, r in enumerate(rows, 2):
        j = lambda k: "; ".join(r[k])
        # Count formulas: number of ';' separated items in the cell
        n = lambda c: f'=IF({c}{i}="",0,LEN({c}{i})-LEN(SUBSTITUTE({c}{i},";",""))+1)'
        ws.append([r["jd_id"], r["title"], r["description"], j("required"), j("preferred"),
                   r["model_tags"], j("correct"), j("wrong"), j("missing"), j("pref_hit"),
                   j("outside"), j("renamed"), r["remarks"], n("G"), n("H"), n("I"), n("J")])
    style_sheet(ws, [9, 22, 60, 30, 24, 34, 30, 26, 26, 20, 22, 30, 36, 6, 6, 6, 12])

    s = wb.create_sheet("Summary")
    last = len(rows) + 1
    s.append(["Measure", "Value"])
    for name, formula in [
        ("Job descriptions evaluated", f"=COUNTA(Labels!A2:A{last})"),
        ("Correct tags (TP)", f"=SUM(Labels!N2:N{last})"),
        ("Wrong tags (FP)", f"=SUM(Labels!O2:O{last})"),
        ("Missing required (FN)", f"=SUM(Labels!P2:P{last})"),
        ("Preferred matches", f"=SUM(Labels!Q2:Q{last})"),
        ("Total actual required", "=B3+B5"),
        ("Total predicted tag instances", "=B3+B4+B6"),
        ("Precision", '=IF(B3+B4=0,"N/A",B3/(B3+B4))'),
        ("Recall", '=IF(B3+B5=0,"N/A",B3/(B3+B5))'),
        ("F1-score", '=IF(2*B3+B4+B5=0,"N/A",2*B3/(2*B3+B4+B5))'),
        ("Total preferred skills", sum(len(r["preferred"]) for r in rows)),
        ("Preferred coverage", '=IF(B12=0,"N/A",B6/B12)')]:
        s.append([name, formula])
    for cell in ("B9", "B10", "B11", "B13"):
        s[cell].number_format = "0.0%"
    style_sheet(s, [30, 14])

    m = wb.create_sheet("Synonym map")
    m.append(["variant", "approved_skill"])
    for k, v in SYNONYMS.items():
        m.append([k, v])
    style_sheet(m, [24, 30])
    wb.save("evaluation_labels.xlsx")


def write_pdf(t, patterns, reviewed):
    body = ParagraphStyle("b", fontName="Helvetica", fontSize=8, leading=9.6, spaceAfter=1.5)
    head = ParagraphStyle("h", parent=body, fontName="Helvetica-Bold", fontSize=9.2,
                          leading=11, spaceBefore=3, textColor="#1F4E78")
    title = ParagraphStyle("t", parent=head, fontSize=13, leading=16)
    story = [Paragraph("Job Description Skill Tagging: Model Evaluation", title)]
    H = lambda x: story.append(Paragraph(x, head))
    P = lambda x: story.append(Paragraph(x, body))

    H("Objective and method")
    P(f"Assess the accuracy of model skill tags on {t['jds']} fictional job descriptions against an approved "
      "skill list. Labels come from skills named in each JD or clearly implied by duties; explicit optional "
      "wording (bonus, plus, nice to have) makes a skill preferred. Metrics use totals across all JDs.")
    P("<b>Correct (TP):</b> predicted and required. <b>Wrong (FP):</b> predicted, neither required nor "
      "preferred, including tags outside the list. <b>Missing (FN):</b> required but not predicted. "
      "<b>Preferred</b> predictions are excluded from TP and FP and reported separately.")
    used = ", ".join(f"{k} to {v}" for k, v in SYNONYMS.items())
    P(f"<b>Synonyms</b> (case and spacing normalised): {used}. Ambiguous aliases such as node, api and social media are mapped only when the JD explicitly supports the full skill.")

    H("Results")
    data = [["JDs", "Predicted", "Required", "TP", "FP", "FN", "Precision", "Recall", "F1"],
            [t["jds"], t["predicted"], t["required"], t["tp"], t["fp"], t["fn"],
             pct(t["p"]), pct(t["r"]), pct(t["f"])]]
    table = Table(data, colWidths=[20 * mm] * 9)
    table.setStyle(TableStyle([("FONT", (0, 0), (-1, -1), "Helvetica", 8),
                               ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 8),
                               ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                               ("GRID", (0, 0), (-1, -1), 0.4, "#999999")]))
    story.append(table)
    P(f"Preferred coverage: {t['pref']} of {t['preferred']} ({pct(ratio(t['pref'], t['preferred']))}). "
      f"Without synonym mapping: precision {pct(t['raw'][0])}, recall {pct(t['raw'][1])}, F1 {pct(t['raw'][2])}. "
      f"Tags outside the approved list after mapping: {t['outside']}.")

    H("Three failure patterns")
    for n, p in enumerate(patterns, 1):
        P(f"<b>{n}. {escape(p['title'])}.</b> {escape(p['why'])}")
        for jd, quote, tags, why in p["examples"]:
            P(f"<b>{jd}</b> JD: \"{escape(quote)}\" Model: <i>{escape(tags)}</i>. {escape(why)}")

    H("Recommended improvement (proposed, not tested)")
    P("Add a <b>skill normalisation and validation layer</b>: extract skills with evidence, map variants to "
      "approved names, separate required from preferred, then compare with model tags, reject unlisted or "
      "unsupported ones and flag missing required ones for review. Do this first because it sits after the "
      "existing model and needs no retraining. It directly addresses name variants and unlisted tags; "
      "unsupported listed tags and missed skills improve only if the extraction step is accurate. "
      "No before/after results are claimed.")

    H("Limitations and AI disclosure")
    P("The JDs are short, templated and synthetic, so results may not carry over to real postings. The model "
      "output has no required/preferred field, so confusion between the two cannot be measured directly.")
    note = "[Student to state any human review performed.]"
    if os.path.exists("human_review.txt"):
        note = open("human_review.txt", encoding="utf-8").read().strip() or note
    source = "Labels were read from the reviewed annotation sheet. " if reviewed else ""
    P("Code, labels and a second-pass check were produced by AI. " + source + escape(note))

    doc = SimpleDocTemplate("evaluation_report.pdf", pagesize=A4, leftMargin=13 * mm,
                            rightMargin=13 * mm, topMargin=10 * mm, bottomMargin=10 * mm,
                            title="Skill Tagging Evaluation", author="Anonymous")
    doc.build(story)
    if doc.page > 1:
        os.remove("evaluation_report.pdf")
        fail("report is longer than one page")


def prepare(jds):
    if os.path.exists("annotation_review.xlsx"):
        fail("annotation_review.xlsx already exists; not overwriting it")
    d = pd.read_csv("draft_labels.csv", dtype=str, keep_default_na=False)
    d = d.rename(columns={"required": "draft_required", "preferred": "draft_preferred"})
    m = jds[["jd_id", "description", "model_tags"]].merge(d, on="jd_id", validate="one_to_one")
    m["remarks"], m["reviewed"] = "", ""
    wb = Workbook()
    ws = wb.active
    ws.append(list(m.columns))
    for row in m.itertuples(index=False):
        ws.append(list(row))
    style_sheet(ws, [9, 60, 34, 30, 24, 50, 30, 10])
    wb.save("annotation_review.xlsx")
    print("Created annotation_review.xlsx")


def main():
    os.chdir(os.path.dirname(os.path.abspath(__file__)))
    args = sys.argv[1:]
    jds, skills = load_inputs()
    if args == ["prepare"]:
        return prepare(jds)
    if not args or args[0] != "evaluate" or args[1:] not in ([], ["--reviewed"]):
        fail("usage: python evaluation.py prepare | evaluate [--reviewed]")
    reviewed = bool(args[1:])
    approved = {s.lower(): s for s in skills}
    labels = load_labels("annotation_review.xlsx" if reviewed else "final_labels.csv", jds, approved)
    rows = score(jds, labels, approved)
    t = totals(rows)
    patterns = load_patterns(rows)
    write_excel(rows)
    write_pdf(t, patterns, reviewed)
    for k in ("jds", "predicted", "required", "preferred", "tp", "fp", "fn", "pref", "outside", "renamed"):
        print(f"{k:10} {t[k]}")
    print("precision ", pct(t["p"]), "\nrecall    ", pct(t["r"]), "\nF1        ", pct(t["f"]))
    print("no-synonym P/R/F1:", ", ".join(pct(x) for x in t["raw"]))
    print("\\nNOTE: Metrics measure agreement with the supplied evaluation labels.")
    print("They do not independently prove that every reference label is correct.")


if __name__ == "__main__":
    main()
