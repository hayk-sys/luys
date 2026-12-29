"""Build the lead workbook and CSV exports from data/leads.json.

Usage: python -m leadwatch.build_workbook [--data data/leads.json] [--out out]
Scores and classifications are spreadsheet formulas, so editing a score on
MASTER DATABASE moves the company between tabs.
"""
import argparse, csv, json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from .rules import CALL_CHECKS, CALL_NOW, GATES, classify, norm_domain

ROOT = Path(__file__).resolve().parent.parent
TITLE = "Q1 2027 — High-Urgency AI Automation Buyers"
M = "'MASTER DATABASE'"
FIRST, LAST, TAB_ROWS = 3, 302, 100
FONT = "Arial"
TAGS = [("seeking_help", "ACTIVELY SEEKING HELP"), ("failed_implementation", "FAILED IMPLEMENTATIONS"),
        ("losing_revenue", "LOSING REVENUE"), ("backlog", "OPERATIONAL BACKLOGS"),
        ("deadline", "URGENT DEADLINES"), ("funded", "FUNDED PRIVATE COMPANIES")]
CHECK_LABELS = ["Phone verified", "Named decision-maker", "Still unresolved", "Quick demo possible", "Contact allowed"]
STAGES = ["Not contacted", "Attempted", "Connected", "Discovery booked", "Demo done", "Proposal sent", "Won", "Lost", "Nurture"]

# (header, key, width); None key means a formula filled in below
FIELDS = [
    ("Company", "company", 30), ("Domain", "domain", 24), ("Classification", None, 20), ("Lead score", None, 11),
    *[(k.capitalize() if k != "access" else "Access", "s:" + k, 11) for k in GATES],
    *[(lab, "c:" + k, 13) for lab, k in zip(CHECK_LABELS, CALL_CHECKS)],
    ("Duplicate check", None, 14),
    ("Decision-maker", "dm", 24), ("Title", "dm_title", 26), ("Telephone", "company_phone", 22), ("Email", "dm_email", 28),
    ("LinkedIn", "dm_linkedin", 24), ("Alternate contact", "alt_contact", 26), ("Contact source", "contact_source", 30),
    ("Contact restrictions", "contact_restrictions", 34), ("Location", "loc", 22), ("Industry", "industry", 24),
    ("Employees", "employees", 18), ("Revenue", "revenue", 18), ("Ownership", "ownership", 26), ("Locations", "locations", 24),
    ("Capacity evidence", "capacity_evidence", 34), ("Problem", "problem", 42), ("Primary signal", "primary_signal", 36),
    ("Signal date", "signal_date", 13), ("Quote or excerpt", "quote", 40), ("Source", "source_url", 32), ("Second source", "secondary_url", 32),
    ("Evidence of harm", "harm_evidence", 36), ("Why urgent", "urgency_evidence", 36), ("Management awareness", "mgmt_awareness", 28),
    ("Attempted solutions", "attempted_solutions", 28), ("Evidence they would buy outside help", "outsource_evidence", 32),
    ("Current workaround", "current_workaround", 26), ("Current technology", "tech_stack", 24), ("Why unresolved", "why_unresolved", 30),
    ("Why now", "why_now", 30), ("Deadline", "deadline", 22), ("Consequence of waiting", "consequence", 28),
    ("Evidence it is still active", "active_evidence", 30), ("Last verified", "last_verified", 13), ("Contradicting evidence", "contradictions", 40),
    ("Proposed solution", "solution", 36), ("First version", "mvp", 30), ("Integrations", "integrations", 24),
    ("Human oversight", "human_oversight", 24), ("Privacy and compliance", "compliance", 28), ("Estimated timeline", "timeline", 18),
    ("Estimated value low (USD)", "value_low", 14), ("Estimated value high (USD)", "value_high", 14), ("Demo to show", "demo", 30),
    ("ROI calculation and assumptions", "roi", 40), ("Opening question", "opener", 42), ("Discovery question 1", "q0", 32),
    ("Discovery question 2", "q1", 32), ("Discovery question 3", "q2", 32), ("Likely objection", "objection", 28), ("Response", "response", 32),
    ("Close", "close", 30), ("Reasons it could fail", "fail_reasons", 30), ("Verify on the call", "verify_on_call", 30),
    ("Email draft", "email", 48), ("LinkedIn draft", "linkedin", 40), ("Score reasoning", "score_why", 42), ("Confidence", "confidence", 14),
    ("Verified facts", "verified_facts", 36), ("Hypotheses", "hypotheses", 32), ("Missing information", "missing", 32),
    ("All sources", "all_sources", 40),
]
COL = {h: L(i + 1) for i, (h, _, _) in enumerate(FIELDS)}
TAGCOL = {t: L(len(FIELDS) + 1 + i) for i, (t, _) in enumerate(TAGS)}
KEYCOL = {"class": L(len(FIELDS) + len(TAGS) + 1), **{t: L(len(FIELDS) + len(TAGS) + 2 + i) for i, (t, _) in enumerate(TAGS)}}

CALL_COLS = [("Company", 28), ("Decision-maker", 22), ("Telephone", 20), ("Location", 20), ("Problem", 40), ("Why urgent", 34),
             ("Evidence", 34), ("Estimated deal value", 18), ("Opening question", 42), ("Lead score", 10), ("Source", 14)]
CATEGORY_COLS = [CALL_COLS[0], ("Classification", 20), *CALL_COLS[1:]]
PIPELINE = ["Company", "Decision-maker", "Contact status", "First call date", "Last contact date", "Call outcome", "Meeting booked",
            "Meeting date", "Discovery notes", "Proposal value", "Next action", "Next follow-up date", "Deal stage",
            "Expected close date", "Closed revenue", "Lost reason"]


def value(c, key):
    if key.startswith("s:"): return c["scores"][key[2:]]
    if key == "c:named_dm" and c.get("dm_last"): return "Yes"
    if key.startswith("c:"): return "Yes" if key[2:] in c.get("checks", []) else ""  # blank: not checked yet
    if key == "dm": return f'{c.get("dm_first", "")} {c.get("dm_last", "")}'.strip()
    if key == "loc": return ", ".join(x for x in (c.get("city"), c.get("state"), c.get("country")) if x)
    if key in ("q0", "q1", "q2"): return (c.get("questions") or ["", "", ""])[int(key[1])]
    if key == "all_sources": return "\n".join(s["url"] for s in c.get("sources", []))
    if key == "domain": return norm_domain(c.get("domain", ""))
    return c.get(key, "")


def put(ws, r, c, v, link=False):
    cell = ws.cell(r, c, v)
    if isinstance(v, str) and v[:1] in "=+-@" and v: cell.data_type = "s"
    cell.font = Font(name=FONT, size=10, color="1155CC" if link else None, underline="single" if link else None)
    cell.alignment = Alignment(vertical="top", wrap_text=True)
    if link: cell.hyperlink = link
    return cell


def formula(ws, r, c, f):
    cell = put(ws, r, c, "")
    cell.value = f
    return cell


def setup(ws, headers, note, last_row):
    formula(ws, 1, 1, note) if note.startswith("=") else put(ws, 1, 1, note)
    ws["A1"].alignment = Alignment(wrap_text=False, vertical="center")
    ws["A1"].font = Font(name=FONT, size=10, italic=True, color="555555")
    for i, (h, w) in enumerate(headers, 1):
        c = ws.cell(2, i, h)
        c.font = Font(name=FONT, size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3A5F")
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[2].height = 32
    ws.freeze_panes = "B3"
    ws.auto_filter.ref = f"A2:{L(len(headers))}{last_row}"
    ws.sheet_view.showGridLines = False


def color_classes(ws, col, last):
    for text, color in [("CALL IMMEDIATELY", "F4B6B0"), ("HIGH PRIORITY", "FBD9A8"), ("QUALIFIED", "CDE8C9"),
                        ("MONITOR ONLY", "FFF2B8"), ("EXCLUDE", "E3E3E3")]:
        ws.conditional_formatting.add(f"{col}3:{col}{last}", FormulaRule(
            formula=[f'${col}3="{text}"'], fill=PatternFill("solid", bgColor=color, fgColor=color)))


def class_formula(r):
    s = {k: f"{COL['Access' if k == 'access' else k.capitalize()]}{r}" for k in GATES}
    t = f"{COL['Lead score']}{r}"
    gates = ",".join(f"{s[k]}<{v}" for k, v in GATES.items())
    extra = ",".join([f"{s[k]}>={v}" for k, v in CALL_NOW.items()] + [f'{COL[c]}{r}="Yes"' for c in CHECK_LABELS])
    return (f'=IF(A{r}="","",IF({t}<60,"EXCLUDE",IF(OR({t}<70,{gates}),"MONITOR ONLY",'
            f'IF(AND({t}>=90,{extra}),"CALL IMMEDIATELY",IF({t}>=80,"HIGH PRIORITY","QUALIFIED")))))')


def master(ws, leads):
    headers = [(h, w) for h, _, w in FIELDS] + [("Tag: " + n.capitalize(), 14) for _, n in TAGS] + [("Sort key", 10)] * (len(TAGS) + 1)
    setup(ws, headers, "Every company scored after central review. Change a score or a Yes/No and the other tabs update. Below 60 is not a lead. A blank Yes/No means nobody has checked it yet.", LAST)
    cl, sc = COL["Classification"], COL["Lead score"]
    for r in range(FIRST, LAST + 1):
        c = leads[r - FIRST] if r - FIRST < len(leads) else None
        for i, (h, key, _) in enumerate(FIELDS, 1):
            if key is None:
                f = {"Classification": class_formula(r),
                     "Lead score": f'=IF(A{r}="","",SUM({COL["Severity"]}{r}:{COL["Access"]}{r}))',
                     "Duplicate check": f'=IF(B{r}="","",IF(COUNTIF(B${FIRST}:B${LAST},B{r})>1,"DUPLICATE","OK"))'}[h]
                formula(ws, r, i, f)
            elif c:
                v = value(c, key)
                link = v if isinstance(v, str) and v.startswith("http") and " " not in v and "\n" not in v else False
                if key == "dm_email" and "@" in str(v): link = "mailto:" + v
                put(ws, r, i, v, link)
        for t, _ in TAGS:
            if c: put(ws, r, len(FIELDS) + 1 + [x for x, _ in TAGS].index(t), "Yes" if t in c.get("tags", []) else "")
        group = f'IF(OR({cl}{r}="MONITOR ONLY",{cl}{r}="EXCLUDE"),"WATCH",{cl}{r})'
        # rank = companies in the same group that sort above this one, plus one
        def rank(col, crit):
            return (f'COUNTIFS({col}${FIRST}:{col}${LAST},{crit},{sc}${FIRST}:{sc}${LAST},">"&{sc}{r})'
                    f'+COUNTIFS({col}${FIRST}:{col}{r},{crit},{sc}${FIRST}:{sc}{r},{sc}{r})')
        watch = "+".join(f"({x})" for x in (rank(cl, '"MONITOR ONLY"'), rank(cl, '"EXCLUDE"')))
        formula(ws, r, len(FIELDS) + len(TAGS) + 1,
                f'=IF(A{r}="","",{group}&"|"&IF({group}="WATCH",{watch},{rank(cl, f"{cl}{r}")}))')
        for i, (t, _) in enumerate(TAGS):
            tc = TAGCOL[t]
            formula(ws, r, len(FIELDS) + len(TAGS) + 2 + i, f'=IF({tc}{r}="Yes","{t}|"&{rank(tc, chr(34) + "Yes" + chr(34))},"")')
        if c: ws.row_dimensions[r].height = 78
    for k in KEYCOL.values(): ws.column_dimensions[k].hidden = True
    for h in ("Estimated value low (USD)", "Estimated value high (USD)"):
        for r in range(FIRST, LAST + 1): ws[f"{COL[h]}{r}"].number_format = '"$"#,##0'
    yn = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(yn)
    yn.add(f'{COL[CHECK_LABELS[0]]}{FIRST}:{COL[CHECK_LABELS[-1]]}{LAST}')
    color_classes(ws, cl, LAST)
    ws.conditional_formatting.add(f'{COL["Duplicate check"]}3:{COL["Duplicate check"]}{LAST}', FormulaRule(
        formula=[f'{COL["Duplicate check"]}3="DUPLICATE"'], fill=PatternFill("solid", bgColor="F4B6B0", fgColor="F4B6B0")))


def lookup_tab(ws, cols, keycol, key, note):
    setup(ws, cols, note, 2 + TAB_ROWS)
    for r in range(3, 3 + TAB_ROWS):
        match = f'MATCH("{key}|"&(ROW()-2),{M}!${keycol}${FIRST}:${keycol}${LAST},0)'
        idx = lambda h: f"INDEX({M}!${COL[h]}${FIRST}:${COL[h]}${LAST},{match})"
        for i, (h, _) in enumerate(cols, 1):
            if h == "Source": f = f'=IFERROR(IF(LEFT({idx("Source")},4)="http",HYPERLINK({idx("Source")},"Open source"),{idx("Source")}&""),"")'
            elif h == "Estimated deal value":
                f = f'=IFERROR(TEXT({idx("Estimated value low (USD)")},"$#,##0")&" to "&TEXT({idx("Estimated value high (USD)")},"$#,##0"),"")'
            elif h == "Lead score": f = f'=IFERROR({idx(h)},"")'
            else: f = f'=IFERROR({idx({"Evidence": "Primary signal"}.get(h, h))}&"","")'
            c = formula(ws, r, i, f)
            if h == "Source": c.font = Font(name=FONT, size=10, color="1155CC", underline="single")
    if any(h == "Classification" for h, _ in cols): color_classes(ws, "B", 2 + TAB_ROWS)


def plain_tab(ws, cols, rows, note, extra=50):
    setup(ws, [(h, w) for h, _, w in cols], note, max(len(rows) + 2, 3) + extra)
    for r, row in enumerate(rows, 3):
        for i, (_, k, _) in enumerate(cols, 1):
            v = row.get(k) or ""
            put(ws, r, i, v, v if str(v).startswith("http") else False)


def build(data, path):
    wb = Workbook()
    wb.properties.title = TITLE
    count = lambda c: f'COUNTIF({M}!${COL["Classification"]}${FIRST}:${COL["Classification"]}${LAST},"{c}")'
    ws = wb.active; ws.title = "CALL TODAY"
    lookup_tab(ws, CALL_COLS, KEYCOL["class"], "CALL IMMEDIATELY",
               f'="Score 90 or more and every gate passed. Leads meeting the bar: "&{count("CALL IMMEDIATELY")}')
    for name, cls, band in [("HOT PROSPECTS", "HIGH PRIORITY", "80 to 89"), ("QUALIFIED PROSPECTS", "QUALIFIED", "70 to 79")]:
        lookup_tab(wb.create_sheet(name), CALL_COLS, KEYCOL["class"], cls, f'="Score {band} and every gate passed. Leads meeting the bar: "&{count(cls)}')
    for t, name in TAGS:
        lookup_tab(wb.create_sheet(name), CATEGORY_COLS, KEYCOL[t], t, "Scored companies with this signal. Check Classification: MONITOR ONLY and EXCLUDE are not leads.")
    mws = wb.create_sheet("MASTER DATABASE")
    lookup_tab(wb.create_sheet("MONITOR"), CATEGORY_COLS, KEYCOL["class"], "WATCH",
               "Watch list, not leads. Score 60 to 69 shows MONITOR ONLY. Below 60 shows EXCLUDE and is kept only so changes are noticed.")
    master(mws, data["leads"])
    plain_tab(wb.create_sheet("RESEARCH SOURCES"), [("Source", "source", 36), ("Link", "url", 44), ("What was covered", "covered", 50), ("Result", "result", 56)],
              data["sources"], f'Research as of {data["as_of"]}.')
    plain_tab(wb.create_sheet("REJECTED LEADS"), [("Company", "company", 34), ("Domain", "domain", 26), ("Reason", "reason", 80), ("Source", "source_url", 50)],
              data["rejected"], "Checked and rejected, so they are not researched twice.")
    p = wb.create_sheet("SALES PIPELINE")
    setup(p, [(h, 30 if h in ("Company", "Discovery notes", "Next action") else 17) for h in PIPELINE], "Add a company here when you first call it.", 302)
    for col, opts in [("Contact status", ["Not contacted", "Attempted", "Reached", "Do not contact"]), ("Meeting booked", ["Yes", "No"]), ("Deal stage", STAGES),
                      ("Call outcome", ["No answer", "Voicemail", "Gatekeeper", "Spoke, interested", "Spoke, not interested", "Wrong number"])]:
        dv = DataValidation(type="list", formula1='"%s"' % ",".join(o.replace(", ", " - ") for o in opts), allow_blank=True)
        x = L(PIPELINE.index(col) + 1); p.add_data_validation(dv); dv.add(f"{x}3:{x}302")
    for i, h in enumerate(PIPELINE, 1):
        for r in range(3, 303):
            if "date" in h: p.cell(r, i).number_format = "yyyy-mm-dd"
            if h in ("Proposal value", "Closed revenue"): p.cell(r, i).number_format = '"$"#,##0'
    g = L(PIPELINE.index("Deal stage") + 1)
    for v, color in (("Won", "CDE8C9"), ("Lost", "E3E3E3")):
        p.conditional_formatting.add(f"A3:P302", FormulaRule(formula=[f'${g}3="{v}"'], fill=PatternFill("solid", bgColor=color, fgColor=color)))
    plain_tab(wb.create_sheet("REVIEW QUEUE"),
              [("Company", "company", 30), ("Domain", "domain", 24), ("Location", "location", 20), ("Decision-maker", "dm", 20), ("Title", "title", 20),
               ("Telephone", "phone", 16), ("Contact source", "contact_source", 26), ("Signal date", "signal_date", 13), ("Signal", "signal", 60),
               ("Question that would settle it", "question", 44), ("Source", "source_url", 40), ("Reviewed by", "reviewed", 14), ("Decision", "decision", 14)],
              data["review"], "Unscored and unconfirmed. Do not state these problems as fact on a call.")
    wb.save(path)


def write(path, header, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f); w.writerow(header)
        w.writerows([["'" + x if isinstance(x, str) and x[:1] in "=+-@" and x else x for x in r] for r in rows])


def exports(data, out):
    leads = [(c, *classify(c["scores"], c.get("checks", []))) for c in data["leads"]]
    write(out / "q1-2027-master.csv", [h for h, _, _ in FIELDS if h != "Duplicate check"],
          [[cls if h == "Classification" else total if h == "Lead score" else value(c, k) for h, k, _ in FIELDS if h != "Duplicate check"] for c, total, cls in leads])
    keys = ["company", "domain", "location", "dm", "title", "phone", "contact_source", "signal_date", "signal", "question", "source_url"]
    write(out / "q1-2027-review-queue.csv", [k.replace("_", " ").capitalize() for k in keys], [[r[k] for k in keys] for r in data["review"]])
    write(out / "q1-2027-hubspot.csv",
          ["First Name", "Last Name", "Email", "Phone Number", "Job Title", "Company Name", "Company Domain Name", "Website URL", "City", "State/Region", "Country/Region", "Lead Score", "Lead Classification", "Message"],
          [[c["dm_first"], c["dm_last"], c["dm_email"], c["company_phone"].split(";")[0].replace(" main", ""), c["dm_title"], c["company"], norm_domain(c["domain"]),
            "https://" + norm_domain(c["domain"]), c["city"], c["state"], c["country"], t, cls, f'{c["primary_signal"]} Source: {c["source_url"]}'] for c, t, cls in leads])
    ROOT.joinpath("data").mkdir(exist_ok=True)
    known = [[c["company"], norm_domain(c["domain"]), c["source_url"]] for c in data["leads"]]
    known += [[r["company"], norm_domain(r["domain"]), r["source_url"]] for r in data["review"]]
    # rejected companies stay for deduplication only, so they get no page to recheck
    known += [[r["company"], norm_domain(r["domain"]), ""] for r in data["rejected"] if r.get("domain")]
    with open(ROOT / "data/known_companies.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(["company", "domain", "source_url"]); w.writerows(known)


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--data", default=ROOT / "data/leads.json"); p.add_argument("--out", default=ROOT / "out")
    a = p.parse_args()
    data = json.loads(Path(a.data).read_text(encoding="utf-8"))
    data["leads"].sort(key=lambda c: -sum(c["scores"].values()))
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    build(data, out / "Q1-2027-High-Urgency-AI-Automation-Buyers.xlsx"); exports(data, out)
    print("Wrote", out)


if __name__ == "__main__":
    main()
