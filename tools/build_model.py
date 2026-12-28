"""Builds model.xlsx: inputs from published FY2025 results, analysis and a scenario grid, all as formulas."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.comments import Comment

F = "Arial"
BLUE = Font(name=F, size=10, color="0000FF")
BLACK = Font(name=F, size=10)
GREEN = Font(name=F, size=10, color="008000")
BOLD = Font(name=F, size=10, bold=True)
HEAD = Font(name=F, size=10, bold=True, color="FFFFFF")
HFILL = PatternFill("solid", fgColor="0B4F6C")
YEL = PatternFill("solid", fgColor="FFFF00")
thin = Side(style="thin", color="C9D8E0")
BOX = Border(top=thin, bottom=thin, left=thin, right=thin)
PCT, NUM = "0.0%", "#,##0;(#,##0);-"

BANKS = [
 # name, currency, revenue, costs, C/I 2024, return metric, return, target, target note, source
 ("UBS", "USD m", 49573, 40197, 41239/48611, "RoCET1", 0.108, 0.67, "Ambition of ~67% by 2028",
  "UBS 4Q25 report, key figures; press release 4 Feb 2026. 2024: 41,239 / 48,611."),
 ("Deutsche Bank", "EUR m", 32100, 20700, 0.76, "RoTE", 0.103, 0.60, "Target below 60% by 2028",
  "Deutsche Bank media release 29 Jan 2026 and Annual Report release 12 Mar 2026."),
 ("BNP Paribas", "EUR m", 51223, 31374, None, "RoTE", 0.116, 0.56, "Target below 56% by 2028",
  "BNP Paribas press release 5 Feb 2026. 2024 derived from published growth rates."),
 ("Barclays", "GBP m", 29100, 17700, 0.62, "RoTE", 0.113, 0.53, "Low 50s by 2028; 53% assumed",
  "Barclays 2025 Results Announcement 10 Feb 2026 and results call."),
 ("Santander", "EUR m", 62390, 25725, 0.418, "RoTE post-AT1", 0.163, None, "No cost/income target used",
  "Santander 4Q25 shareholder report: total income less net operating income."),
]

wb = Workbook()
# ---------------- Inputs
ws = wb.active; ws.title = "Inputs"
ws["A1"] = "Inputs: published FY2025 results"; ws["A1"].font = Font(name=F, size=14, bold=True)
ws["A2"] = "Blue = figure taken from a published source. Yellow = assumption you can change. Black = formula."; ws["A2"].font = BLACK
hdr = ["Bank", "Currency", "Revenue 2025", "Operating costs 2025", "Cost/income 2024", "Return metric", "Return 2025", "Cost/income target 2028", "Target as published", "Source"]
for c, h in enumerate(hdr, 1):
    x = ws.cell(4, c, h); x.font = HEAD; x.fill = HFILL; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BOX
for r, b in enumerate(BANKS, 5):
    for c, v in enumerate(b, 1):
        x = ws.cell(r, c, v); x.border = BOX
        x.font = BLUE if c in (3, 4, 5, 7, 8) else BLACK
        if c in (3, 4): x.number_format = NUM
        if c in (5, 7, 8): x.number_format = PCT
ws["E7"] = "=(31374/1.039)/(51223/1.049)"; ws["E7"].font = BLACK; ws["E7"].number_format = PCT
ws["E7"].comment = Comment("Derived: 2025 costs and revenues divided by their published growth (+3.9% and +4.9%).", "Model")
ws["H8"].fill = YEL
ws["H8"].comment = Comment("Barclays guides to a cost: income ratio in the low 50s for 2028. 53% is an assumption.", "Model")
ws["A11"] = "UBS: integration"; ws["A11"].font = BOLD
rows = [("Integration-related expenses and PPA effects, 2025 (USD m)", 4422, "UBS Annual Report 2025, Group performance."),
        ("Expense related to the Swisscard transactions, 2025 (USD m)", 180, "UBS Annual Report 2025, Group performance."),
        ("Underlying cost/income ratio 2025, as published", 0.752, "UBS results release, 4 Feb 2026 (selected financials FY25)."),
        ("Years to target (2025 to 2028)", 3, "Assumption.")]
for r, (l, v, s) in enumerate(rows, 12):
    ws.cell(r, 1, l).font = BLACK; x = ws.cell(r, 3, v); x.font = BLUE; ws.cell(r, 10, s).font = BLACK
    x.number_format = PCT if isinstance(v, float) else NUM
ws["C15"].fill = YEL
ws["A17"] = "Return metrics are not the same across banks (UBS reports return on CET1 capital, the others return on tangible equity), so they are shown for context and not compared."
ws["A17"].font = Font(name=F, size=9, italic=True)
for col, w in zip("ABCDEFGHIJ", (30, 10, 14, 16, 12, 14, 12, 14, 30, 80)): ws.column_dimensions[col].width = w
ws.row_dimensions[4].height = 30

# ---------------- Analysis
an = wb.create_sheet("Analysis")
an["A1"] = "Cost/income ratio: where each bank stands and what its 2028 target requires"; an["A1"].font = Font(name=F, size=14, bold=True)
hdr = ["Bank", "Cost/income 2025", "Change vs 2024 (points)", "Gap to UBS (points)", "Target 2028", "Points to target",
       "Cost cut needed at flat revenue", "Revenue growth needed at flat costs", "Required jaws per year"]
for c, h in enumerate(hdr, 1):
    x = an.cell(3, c, h); x.font = HEAD; x.fill = HFILL; x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BOX
for i in range(5):
    r, s = 4 + i, 5 + i
    f = [f"=Inputs!A{s}", f"=Inputs!D{s}/Inputs!C{s}", f"=(B{r}-Inputs!E{s})*100", f"=(B{r}-$B$4)*100", f'=IF(Inputs!H{s}="","",Inputs!H{s})',
         f'=IF(E{r}="","",(B{r}-E{r})*100)', f'=IF(E{r}="","",1-E{r}/B{r})', f'=IF(E{r}="","",B{r}/E{r}-1)', f'=IF(E{r}="","",1-(E{r}/B{r})^(1/Inputs!$C$15))']
    for c, v in enumerate(f, 1):
        x = an.cell(r, c, v); x.border = BOX; x.font = GREEN if c in (1, 5) else BLACK
        x.number_format = PCT if c in (2, 5, 7, 8, 9) else "0.0"
an["A10"] = "Required jaws per year = how much slower costs must grow than revenues, every year, to reach the target: 1 - (target / current)^(1 / years)."; an["A10"].font = Font(name=F, size=9, italic=True)

an["A12"] = "UBS: how much of the gap is the Credit Suisse integration"; an["A12"].font = BOLD
lines = [("Cost/income 2025, reported", "=B4", PCT),
         ("Integration-related and Swisscard items (USD m)", "=Inputs!C12+Inputs!C13", NUM),
         ("Cost/income 2025 without those items (reported revenue)", "=(Inputs!D5-B14)/Inputs!C5", PCT),
         ("Target 2028", "=E4", PCT),
         ("Gap to target, reported (points)", "=(B13-B16)*100", "0.0"),
         ("Of which integration-related items (points)", "=(B13-B15)*100", "0.0"),
         ("Share of the gap explained by those items", "=B18/B17", PCT),
         ("Remaining gap (points)", "=(B15-B16)*100", "0.0"),
         ("Remaining cost reduction at flat revenue (USD m)", "=(B15-B16)*Inputs!C5", NUM),
         ("Required jaws per year without those items", "=1-(B16/B15)^(1/Inputs!C15)", PCT)]
for r, (l, f, nf) in enumerate(lines, 13):
    an.cell(r, 1, l).font = BLACK; x = an.cell(r, 2, f); x.font = BLACK; x.number_format = nf; x.border = BOX
an["A24"] = "The published underlying ratio (Inputs C14) also adjusts revenues, so it differs from row 15, which only removes the cost items."; an["A24"].font = Font(name=F, size=9, italic=True)
an.column_dimensions["A"].width = 52
for col in "BCDEFGHI": an.column_dimensions[col].width = 16
an.row_dimensions[3].height = 44

# ---------------- Scenarios
sc = wb.create_sheet("UBS scenarios")
sc["A1"] = "UBS cost/income ratio in 2028 by annual growth of revenues and costs"; sc["A1"].font = Font(name=F, size=14, bold=True)
sc["A2"] = "Starting point"; sc["B2"] = "=Analysis!B4"; sc["B2"].number_format = PCT; sc["B2"].font = GREEN
sc["A3"] = "Target"; sc["B3"] = "=Analysis!E4"; sc["B3"].number_format = PCT; sc["B3"].font = GREEN
sc["A4"] = "Years"; sc["B4"] = "=Inputs!C15"; sc["B4"].font = GREEN
sc["A6"] = "Costs per year (down) / Revenues per year (across)"; sc["A6"].font = BOLD
revs = [0, 0.01, 0.02, 0.03, 0.04, 0.05, 0.06]; costs = [-0.06, -0.05, -0.04, -0.03, -0.02, -0.01, 0, 0.01, 0.02]
for j, g in enumerate(revs):
    x = sc.cell(7, 2 + j, g); x.font = BLUE; x.number_format = PCT; x.fill = YEL; x.border = BOX
for i, g in enumerate(costs):
    x = sc.cell(8 + i, 1, g); x.font = BLUE; x.number_format = PCT; x.fill = YEL; x.border = BOX
    for j in range(len(revs)):
        col = chr(ord("B") + j)
        y = sc.cell(8 + i, 2 + j, f"=$B$2*((1+$A{8+i})/(1+{col}$7))^$B$4"); y.number_format = PCT; y.font = BLACK; y.border = BOX
sc.conditional_formatting.add("B8:H16", CellIsRule(operator="lessThanOrEqual", formula=["$B$3"], fill=PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")))
sc["A18"] = "Green cells reach the target. Change the yellow growth rates to test other cases."; sc["A18"].font = Font(name=F, size=9, italic=True)
sc.column_dimensions["A"].width = 46
for col in "BCDEFGH": sc.column_dimensions[col].width = 11
wb.save("model.xlsx")
