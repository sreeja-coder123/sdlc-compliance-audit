# SDLC Process Compliance Audit & Quality Metrics Tracker

A learning project. It audits a sample software project against a 20-point checklist covering five
SDLC phases and builds an Excel report. **All data is simulated.**

## Run
    pip install -r requirements.txt
    python audit.py
Open `audit_report.xlsx`: Checklist, Summary, Findings, Metrics.

## How it works
1. `data/audit_checklist.csv`: each check is marked Yes, Partial, No or NA, with severity, owner, due date and status.
2. `audit.py` reads the data and writes formulas into Excel.
3. Compliance % = (Yes + 0.5 x Partial) / applicable checks.
4. Every Partial or No becomes a finding, sorted by severity.
5. Sprint metrics: completion % = completed / planned points; defect closure % = closed / found.

## Sample result
Overall compliance 60%, 10 findings, 7 open. Release is the weakest phase (37.5%).

## Terms to know
- **Process audit:** checking whether the team followed the agreed process.
- **Finding:** a gap found in the audit, with an owner and a due date.
- **Closure:** the gap is fixed and the fix is verified.
- **Waterfall:** phases run one after another. **Scrum:** work is delivered in short sprints.
- **SEPG:** the group that maintains and improves the organisation's processes.

## Likely interview questions
- *Why is Partial counted as half?* It is a simple scoring choice made for this project.
- *What would you fix first?* Open High findings, such as missing peer review before merge.
- *Is this real company data?* No, it is simulated to practise the audit method.
