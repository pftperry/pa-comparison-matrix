"""Build the IC Override Audit Log workbook.

Output: ic-override-audit-log.xlsx — designed for upload to Google Sheets
(File → Import → Replace spreadsheet) and publication via File → Share →
Publish to web. All formulas use functions supported by both Excel and
Google Sheets.
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule

OUTPUT = "ic-override-audit-log.xlsx"

# ---------- Style helpers ----------
HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
SECTION_FILL = PatternFill("solid", fgColor="E7EEF7")
SECTION_FONT = Font(bold=True, size=12, color="1F3A5F")
FORMULA_FILL = PatternFill("solid", fgColor="FFF8E1")
INPUT_FILL = PatternFill("solid", fgColor="FFFFFF")
THIN = Side(style="thin", color="C9D1D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)


def style_header_row(ws, row, n_cols):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def apply_borders(ws, first_row, last_row, n_cols):
    for r in range(first_row, last_row + 1):
        for c in range(1, n_cols + 1):
            ws.cell(row=r, column=c).border = BORDER
            ws.cell(row=r, column=c).alignment = WRAP_TOP


wb = Workbook()

# =====================================================================
# Sheet 1: README
# =====================================================================
ws = wb.active
ws.title = "README"
ws.sheet_view.showGridLines = False

ws.column_dimensions["A"].width = 4
ws.column_dimensions["B"].width = 110

ws["B2"] = "IC Override Audit Log"
ws["B2"].font = Font(size=20, bold=True, color="1F3A5F")

ws["B3"] = (
    "A decision-override calibration tool for investment committees. "
    "Compares each AI-assisted recommendation to the final human decision, "
    "captures the evidence behind any override, and flags weak or unsupported "
    "decision changes for review."
)
ws["B3"].alignment = WRAP_TOP
ws["B3"].font = Font(size=11, color="586069", italic=True)
ws.row_dimensions[3].height = 45

readme_sections = [
    ("Purpose", [
        "Turn qualitative IC judgment into an auditable record.",
        "Distinguish aligned decisions, justified overrides, and weak / unsupported overrides.",
        "Surface unresolved evidence gaps that warrant follow-up before close.",
        "Scope: decision-override calibration only. Not a screening, diligence, or value-creation tool.",
    ]),
    ("How to use", [
        "1. Open the 'Override Audit Log' sheet.",
        "2. Enter one row per IC decision. White cells are inputs; amber cells are formulas — do not overwrite.",
        "3. Use the dropdowns to keep field values consistent with the Field Definitions sheet.",
        "4. Review the Alignment, Override Quality, and Audit Action columns at the right of each row.",
        "5. Keep records anonymized: use synthetic deal IDs, archetypes, and sector buckets — no PII or live deal names.",
    ]),
    ("Publishing to Google Sheets", [
        "1. In Google Drive: New → Google Sheets → blank sheet.",
        "2. File → Import → Upload → select ic-override-audit-log.xlsx → Replace spreadsheet.",
        "3. File → Share → Publish to web → Entire document → Publish.",
        "4. Copy the public URL. Verify in an incognito window that formulas and conditional formatting render without sign-in.",
        "5. Optionally also set Share → 'Anyone with the link can view' so the live URL works the same way.",
    ]),
    ("Flag logic (visible in columns L–N of the log)", [
        "Alignment = Aligned when AI recommendation equals final decision; otherwise Override.",
        "Override Quality = Aligned / Aligned – Evidence Gap / Justified Override / Borderline Override / Weak Override / Unsupported Override.",
        "Justified = override with High evidence strength and a documented reason.",
        "Weak = override with Low evidence strength even if a reason is documented.",
        "Unsupported = override with no documented reason (blank, 'n/a', or 'none').",
        "Audit Action = OK / Review / Escalate, derived from Override Quality.",
    ]),
    ("Data integrity notes", [
        "All deal records in this workbook are synthetic. Any resemblance to actual transactions is coincidental.",
        "Outcome / Status is a placeholder field — populate post-close or quarterly as outcomes become known.",
        "Do not delete the header row or the formula columns; conditional formatting depends on them.",
    ]),
]

row = 5
for title, bullets in readme_sections:
    ws.cell(row=row, column=2, value=title).font = SECTION_FONT
    ws.cell(row=row, column=2).fill = SECTION_FILL
    ws.cell(row=row, column=2).alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = 22
    row += 1
    for b in bullets:
        c = ws.cell(row=row, column=2, value="•  " + b)
        c.alignment = WRAP_TOP
        ws.row_dimensions[row].height = 18
        row += 1
    row += 1

# =====================================================================
# Sheet 2: Field Definitions
# =====================================================================
fd = wb.create_sheet("Field Definitions")
fd.sheet_view.showGridLines = False

fd.column_dimensions["A"].width = 26
fd.column_dimensions["B"].width = 18
fd.column_dimensions["C"].width = 55
fd.column_dimensions["D"].width = 45

fd["A1"] = "Field"
fd["B1"] = "Type"
fd["C1"] = "Definition"
fd["D1"] = "Allowed values / examples"
style_header_row(fd, 1, 4)

field_rows = [
    ("Decision ID", "Input", "Synthetic identifier for each IC decision record.", "IC-2026-001, IC-2026-002, …"),
    ("Decision Date", "Input", "Date the IC took the recorded action.", "YYYY-MM-DD"),
    ("Deal Archetype", "Input (dropdown)", "Transaction shape, used to slice override patterns.",
     "Platform Buyout, Bolt-on Acquisition, Carve-out, Recapitalization, Growth Equity, Minority Investment"),
    ("Sector Bucket", "Input (dropdown)", "Anonymized sector grouping. Avoid naming live targets.",
     "Industrial Services, B2B Software, Healthcare Services, Specialty Distribution, Tech-Enabled Services, Consumer Goods"),
    ("AI Recommendation", "Input (dropdown)", "Recommendation produced by the AI screening / diligence assistant.",
     "Buy, Decline, Defer"),
    ("AI Confidence", "Input (dropdown)", "Model-reported confidence in its recommendation.",
     "High, Medium, Low"),
    ("Evidence Strength", "Input (dropdown)", "Strength of the evidence the committee relied on for the final decision.",
     "High, Medium, Low, Unknown"),
    ("Final IC Decision", "Input (dropdown)", "Recorded committee outcome at the meeting.",
     "Buy, Decline, Defer"),
    ("Override Reason", "Input (free text)",
     "Documented rationale when the final decision differs from the AI recommendation. Leave blank only if no override occurred.",
     "Examples: 'Channel-check conflict', 'Customer concentration above threshold', 'Macro deferral', 'Diligence not yet complete'"),
    ("Risk Category", "Input (dropdown)", "Primary risk theme tied to the decision or override.",
     "Market, Operational, Financial, Regulatory, Diligence Gap, Management, None"),
    ("Outcome / Status", "Input (dropdown, placeholder)",
     "Post-decision status. Update as outcomes become known.",
     "Pending, Closed – Won, Closed – Lost, Withdrawn, Monitoring, Re-routed"),
    ("Alignment Flag", "Formula", "Aligned when AI rec equals final decision; Override otherwise.",
     "Aligned | Override"),
    ("Override Quality", "Formula",
     "Calibration label combining alignment, evidence strength, and reason completeness.",
     "Aligned | Aligned – Evidence Gap | Justified Override | Borderline Override | Weak Override | Unsupported Override"),
    ("Audit Action", "Formula",
     "Recommended follow-up for the audit trail.",
     "OK | Review | Escalate"),
]

for i, (f, t, d, v) in enumerate(field_rows, start=2):
    fd.cell(row=i, column=1, value=f).font = Font(bold=True)
    fd.cell(row=i, column=2, value=t)
    fd.cell(row=i, column=3, value=d)
    fd.cell(row=i, column=4, value=v)
    for c in range(1, 5):
        fd.cell(row=i, column=c).alignment = WRAP_TOP
        fd.cell(row=i, column=c).border = BORDER
    fd.row_dimensions[i].height = 38

# =====================================================================
# Sheet 3: Flag Reference
# =====================================================================
fr = wb.create_sheet("Flag Reference")
fr.sheet_view.showGridLines = False
fr.column_dimensions["A"].width = 30
fr.column_dimensions["B"].width = 70
fr.column_dimensions["C"].width = 22

fr["A1"] = "Override Quality"
fr["B1"] = "Meaning"
fr["C1"] = "Audit Action"
style_header_row(fr, 1, 3)

flag_rows = [
    ("Aligned", "AI recommendation matches the final IC decision and evidence strength is Medium or higher.", "OK"),
    ("Aligned – Evidence Gap", "AI and IC agree, but evidence strength is Low or Unknown. Re-confirm before close.", "Review"),
    ("Justified Override", "IC overrode the AI recommendation, evidence strength is High, and a reason is documented.", "OK"),
    ("Borderline Override", "Override with Medium evidence strength and a documented reason. Calibration candidate.", "Review"),
    ("Weak Override", "Override with Low or Unknown evidence strength, even if a reason is documented.", "Escalate"),
    ("Unsupported Override", "Override with no documented reason (blank, 'n/a', or 'none'). Highest audit priority.", "Escalate"),
]
for i, (q, m, a) in enumerate(flag_rows, start=2):
    fr.cell(row=i, column=1, value=q).font = Font(bold=True)
    fr.cell(row=i, column=2, value=m)
    fr.cell(row=i, column=3, value=a).alignment = CENTER
    for c in range(1, 4):
        fr.cell(row=i, column=c).border = BORDER
        if c != 3:
            fr.cell(row=i, column=c).alignment = WRAP_TOP
    fr.row_dimensions[i].height = 34

# =====================================================================
# Sheet 4: Override Audit Log
# =====================================================================
log = wb.create_sheet("Override Audit Log")
log.sheet_view.showGridLines = False
log.freeze_panes = "A2"

headers = [
    "Decision ID",        # A
    "Decision Date",      # B
    "Deal Archetype",     # C
    "Sector Bucket",      # D
    "AI Recommendation",  # E
    "AI Confidence",      # F
    "Evidence Strength",  # G
    "Final IC Decision",  # H
    "Override Reason",    # I
    "Risk Category",      # J
    "Outcome / Status",   # K
    "Alignment Flag",     # L  (formula)
    "Override Quality",   # M  (formula)
    "Audit Action",       # N  (formula)
]

for col_idx, h in enumerate(headers, start=1):
    log.cell(row=1, column=col_idx, value=h)
style_header_row(log, 1, len(headers))
log.row_dimensions[1].height = 34

widths = [13, 13, 20, 22, 17, 13, 17, 17, 42, 16, 18, 13, 22, 14]
for i, w in enumerate(widths, start=1):
    log.column_dimensions[get_column_letter(i)].width = w

# Synthetic records — 12 rows spanning Buy / Decline / Defer with varied
# override reasons and evidence levels.
records = [
    ("IC-2026-001", "2026-01-14", "Platform Buyout",       "Industrial Services",      "Buy",     "High",   "High",    "Buy",     "",                                                                "Operational",   "Closed – Won"),
    ("IC-2026-002", "2026-01-21", "Bolt-on Acquisition",   "Specialty Distribution",   "Buy",     "Medium", "Medium",  "Defer",   "Channel-check uncovered top-2 customer at risk of insourcing.",   "Market",        "Monitoring"),
    ("IC-2026-003", "2026-01-28", "Carve-out",             "B2B Software",             "Decline", "High",   "High",    "Decline", "",                                                                "Regulatory",    "Closed – Lost"),
    ("IC-2026-004", "2026-02-04", "Growth Equity",         "Healthcare Services",      "Defer",   "Medium", "Low",     "Buy",     "Sponsor competitive dynamics — partner pushed to act.",           "Market",        "Pending"),
    ("IC-2026-005", "2026-02-11", "Recapitalization",      "Consumer Goods",           "Decline", "Medium", "Medium",  "Defer",   "Awaiting Q4 audited financials before final call.",               "Financial",     "Pending"),
    ("IC-2026-006", "2026-02-18", "Platform Buyout",       "Tech-Enabled Services",    "Buy",     "Low",    "Low",     "Decline", "",                                                                "Diligence Gap", "Withdrawn"),
    ("IC-2026-007", "2026-02-25", "Minority Investment",   "B2B Software",             "Buy",     "High",   "High",    "Decline", "Management depth concerns surfaced in reference calls.",          "Management",    "Closed – Lost"),
    ("IC-2026-008", "2026-03-04", "Bolt-on Acquisition",   "Industrial Services",      "Buy",     "High",   "Medium",  "Buy",     "",                                                                "Operational",   "Closed – Won"),
    ("IC-2026-009", "2026-03-11", "Carve-out",             "Healthcare Services",      "Defer",   "Low",    "Unknown", "Defer",   "",                                                                "Diligence Gap", "Pending"),
    ("IC-2026-010", "2026-03-18", "Platform Buyout",       "Specialty Distribution",   "Decline", "Medium", "Medium",  "Buy",     "n/a",                                                              "Market",        "Re-routed"),
    ("IC-2026-011", "2026-03-25", "Growth Equity",         "Tech-Enabled Services",    "Buy",     "High",   "High",    "Defer",   "Valuation outside fund's return-on-deployed-capital band.",       "Financial",     "Monitoring"),
    ("IC-2026-012", "2026-04-01", "Recapitalization",      "Consumer Goods",           "Decline", "Low",    "Low",     "Buy",     "Partner relationship with seller — limited written diligence.",   "Management",    "Pending"),
]

# Formulas — Excel/Google Sheets compatible
def alignment_formula(r):
    return (f'=IF(OR(E{r}="",H{r}=""),"",IF(E{r}=H{r},"Aligned","Override"))')

def quality_formula(r):
    return (
        f'=IF(L{r}="","",'
        f'IF(L{r}="Aligned",'
        f'IF(OR(G{r}="Low",G{r}="Unknown"),"Aligned – Evidence Gap","Aligned"),'
        f'IF(OR(TRIM(I{r})="",LOWER(TRIM(I{r}))="n/a",LOWER(TRIM(I{r}))="none"),"Unsupported Override",'
        f'IF(G{r}="High","Justified Override",'
        f'IF(G{r}="Medium","Borderline Override","Weak Override")))))'
    )

def action_formula(r):
    return (
        f'=IF(M{r}="","",'
        f'IF(OR(M{r}="Unsupported Override",M{r}="Weak Override"),"Escalate",'
        f'IF(OR(M{r}="Borderline Override",M{r}="Aligned – Evidence Gap"),"Review","OK")))'
    )

for i, rec in enumerate(records, start=2):
    for col_idx, val in enumerate(rec, start=1):
        cell = log.cell(row=i, column=col_idx, value=val)
        cell.alignment = WRAP_TOP
        cell.fill = INPUT_FILL
    log.cell(row=i, column=12, value=alignment_formula(i))
    log.cell(row=i, column=13, value=quality_formula(i))
    log.cell(row=i, column=14, value=action_formula(i))
    for fc in (12, 13, 14):
        log.cell(row=i, column=fc).fill = FORMULA_FILL
        log.cell(row=i, column=fc).font = Font(bold=True)
        log.cell(row=i, column=fc).alignment = CENTER
    log.row_dimensions[i].height = 42

# Extend formulas to 10 additional empty rows so users can append without
# recreating formulas. Inputs left blank; formulas guard against empty rows.
last_filled = len(records) + 1
for r in range(last_filled + 1, last_filled + 11):
    log.cell(row=r, column=12, value=alignment_formula(r)).fill = FORMULA_FILL
    log.cell(row=r, column=13, value=quality_formula(r)).fill = FORMULA_FILL
    log.cell(row=r, column=14, value=action_formula(r)).fill = FORMULA_FILL
    for fc in (12, 13, 14):
        log.cell(row=r, column=fc).font = Font(bold=True, color="9B9B9B")
        log.cell(row=r, column=fc).alignment = CENTER
    log.row_dimensions[r].height = 28

apply_borders(log, 1, last_filled + 10, len(headers))

# ---------- Data validation (dropdowns) ----------
last_row = last_filled + 10

def add_dv(col_letter, options):
    formula = '"' + ",".join(options) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    dv.add(f"{col_letter}2:{col_letter}{last_row}")
    log.add_data_validation(dv)

add_dv("C", ["Platform Buyout", "Bolt-on Acquisition", "Carve-out",
             "Recapitalization", "Growth Equity", "Minority Investment"])
add_dv("D", ["Industrial Services", "B2B Software", "Healthcare Services",
             "Specialty Distribution", "Tech-Enabled Services", "Consumer Goods"])
add_dv("E", ["Buy", "Decline", "Defer"])
add_dv("F", ["High", "Medium", "Low"])
add_dv("G", ["High", "Medium", "Low", "Unknown"])
add_dv("H", ["Buy", "Decline", "Defer"])
add_dv("J", ["Market", "Operational", "Financial", "Regulatory",
             "Diligence Gap", "Management", "None"])
add_dv("K", ["Pending", "Closed – Won", "Closed – Lost", "Withdrawn",
             "Monitoring", "Re-routed"])

# ---------- Conditional formatting on flag columns ----------
def cf_rule(text, fill_hex, font_hex="000000", bold=False):
    return FormulaRule(
        formula=[f'$M2="{text}"'],
        fill=PatternFill("solid", fgColor=fill_hex),
        font=Font(color=font_hex, bold=bold),
    )

# Override Quality column (M)
cf_range = f"M2:M{last_row}"
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Aligned"'], fill=PatternFill("solid", fgColor="D4EDDA")))
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Aligned – Evidence Gap"'], fill=PatternFill("solid", fgColor="FFF3CD")))
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Justified Override"'], fill=PatternFill("solid", fgColor="CCE5FF")))
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Borderline Override"'], fill=PatternFill("solid", fgColor="FFE0B2")))
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Weak Override"'], fill=PatternFill("solid", fgColor="F8D7DA"),
    font=Font(bold=True, color="721C24")))
log.conditional_formatting.add(cf_range, FormulaRule(
    formula=[f'$M2="Unsupported Override"'], fill=PatternFill("solid", fgColor="DC3545"),
    font=Font(bold=True, color="FFFFFF")))

# Audit Action column (N)
action_range = f"N2:N{last_row}"
log.conditional_formatting.add(action_range, FormulaRule(
    formula=[f'$N2="OK"'], fill=PatternFill("solid", fgColor="D4EDDA")))
log.conditional_formatting.add(action_range, FormulaRule(
    formula=[f'$N2="Review"'], fill=PatternFill("solid", fgColor="FFF3CD")))
log.conditional_formatting.add(action_range, FormulaRule(
    formula=[f'$N2="Escalate"'], fill=PatternFill("solid", fgColor="DC3545"),
    font=Font(bold=True, color="FFFFFF")))

# =====================================================================
# Sheet 5: Summary
# =====================================================================
summary = wb.create_sheet("Summary")
summary.sheet_view.showGridLines = False
summary.column_dimensions["A"].width = 32
summary.column_dimensions["B"].width = 14

summary["A1"] = "Calibration Summary"
summary["A1"].font = Font(size=16, bold=True, color="1F3A5F")
summary.merge_cells("A1:B1")

summary["A3"] = "Metric"
summary["B3"] = "Count"
style_header_row(summary, 3, 2)

metrics = [
    ("Total decisions recorded",   f'=COUNTA(\'Override Audit Log\'!A2:A{last_row})'),
    ("Aligned (incl. evidence gap)", f'=COUNTIF(\'Override Audit Log\'!L2:L{last_row},"Aligned")'),
    ("Overrides",                  f'=COUNTIF(\'Override Audit Log\'!L2:L{last_row},"Override")'),
    ("Justified Overrides",        f'=COUNTIF(\'Override Audit Log\'!M2:M{last_row},"Justified Override")'),
    ("Borderline Overrides",       f'=COUNTIF(\'Override Audit Log\'!M2:M{last_row},"Borderline Override")'),
    ("Weak Overrides",             f'=COUNTIF(\'Override Audit Log\'!M2:M{last_row},"Weak Override")'),
    ("Unsupported Overrides",      f'=COUNTIF(\'Override Audit Log\'!M2:M{last_row},"Unsupported Override")'),
    ("Aligned – Evidence Gap",     f'=COUNTIF(\'Override Audit Log\'!M2:M{last_row},"Aligned – Evidence Gap")'),
    ("Escalate (audit action)",    f'=COUNTIF(\'Override Audit Log\'!N2:N{last_row},"Escalate")'),
    ("Review (audit action)",      f'=COUNTIF(\'Override Audit Log\'!N2:N{last_row},"Review")'),
]
for i, (label, formula) in enumerate(metrics, start=4):
    summary.cell(row=i, column=1, value=label)
    c = summary.cell(row=i, column=2, value=formula)
    c.alignment = CENTER
    c.font = Font(bold=True)
    c.fill = FORMULA_FILL
    summary.cell(row=i, column=1).border = BORDER
    summary.cell(row=i, column=2).border = BORDER
    summary.row_dimensions[i].height = 20

# Reorder so README is first
wb._sheets = [wb["README"], wb["Field Definitions"], wb["Flag Reference"],
              wb["Override Audit Log"], wb["Summary"]]

wb.save(OUTPUT)
print(f"Wrote {OUTPUT}")
