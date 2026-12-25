"""SDLC process compliance audit: reads two CSV files and builds an Excel report."""
import csv
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment

def read(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))

def style(ws, widths):
    for row in ws.iter_rows():
        for cell in row:
            cell.font = Font(name="Arial")
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
    for i, width in enumerate(widths):
        ws.column_dimensions["ABCDEFGH"[i]].width = width

checks = read("data/audit_checklist.csv")
sprints = read("data/sprint_metrics.csv")

# Stop early if a result was typed wrongly
for c in checks:
    if c["result"] not in ("Yes", "No", "Partial", "NA"):
        raise SystemExit(f"Check {c['id']}: result must be Yes, No, Partial or NA")

wb = Workbook()
ws = wb.active
ws.title = "Checklist"
ws.append(list(checks[0].keys()))
for c in checks:
    ws.append([int(c["id"])] + list(c.values())[1:])
style(ws, [6, 16, 42, 10, 10, 18, 13, 15])
last = ws.max_row

# Compliance % = (Yes + half of Partial) / applicable checks
s = wb.create_sheet("Summary")
s.append(["Phase", "Yes", "Partial", "No", "Compliance %"])
phases = list(dict.fromkeys(c["phase"] for c in checks))
for r, phase in enumerate(phases, start=2):
    count = lambda v: f'=COUNTIFS(Checklist!$B$2:$B${last},$A{r},Checklist!$D$2:$D${last},"{v}")'
    s.append([phase, count("Yes"), count("Partial"), count("No"),
              f"=IFERROR((B{r}+0.5*C{r})/SUM(B{r}:D{r}),0)"])
end = len(phases) + 1
t = end + 1
s.append(["Overall"] + [f"=SUM({x}2:{x}{end})" for x in "BCD"]
         + [f"=IFERROR((B{t}+0.5*C{t})/SUM(B{t}:D{t}),0)"])
for r in range(2, t + 1):
    s[f"E{r}"].number_format = "0.0%"
style(s, [16, 8, 10, 8, 16])

# Findings = every check that is not fully met
f = wb.create_sheet("Findings")
f.append(["id", "phase", "finding", "severity", "owner", "due_date", "status"])
order = {"High": 0, "Medium": 1, "Low": 2}
bad = [c for c in checks if c["result"] in ("No", "Partial")]
for c in sorted(bad, key=lambda c: order.get(c["severity"], 3)):
    gap = "Not met" if c["result"] == "No" else "Partly met"
    f.append([int(c["id"]), c["phase"], f"{gap}: {c['check']}", c["severity"],
              c["owner"], c["due_date"], c["finding_status"]])
style(f, [6, 16, 52, 10, 18, 13, 10])

m = wb.create_sheet("Metrics")
m.append(["Sprint", "Planned", "Completed", "Defects found", "Defects closed",
          "Completion %", "Defect closure %"])
for r, x in enumerate(sprints, start=2):
    m.append([x["sprint"]] + [int(v) for v in list(x.values())[1:]]
             + [f"=IFERROR(C{r}/B{r},0)", f"=IFERROR(E{r}/D{r},0)"])
    m[f"F{r}"].number_format = m[f"G{r}"].number_format = "0.0%"
style(m, [12, 10, 12, 15, 15, 15, 18])

chart = BarChart()
chart.title = "Planned vs completed points"
chart.add_data(Reference(m, min_col=2, max_col=3, min_row=1, max_row=m.max_row), titles_from_data=True)
chart.set_categories(Reference(m, min_col=1, min_row=2, max_row=m.max_row))
chart.roundedCorners = False
chart.title.overlay = False
chart.legend.overlay = False
chart.x_axis.delete = chart.y_axis.delete = False
m.add_chart(chart, "A9")

wb.save("audit_report.xlsx")

score = sum({"Yes": 1, "Partial": 0.5}.get(c["result"], 0) for c in checks)
total = sum(c["result"] != "NA" for c in checks)
print(f"Checks: {len(checks)}")
print(f"Overall compliance: {score / total:.1%}")
print(f"Findings: {len(bad)} (open: {sum(c['finding_status'] == 'Open' for c in bad)})")
print("Report saved: audit_report.xlsx")
