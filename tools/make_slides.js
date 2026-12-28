const pptxgen = require("pptxgenjs");
const { applyTheme } = require(process.env.APPLY_THEME || "./apply_theme.js");
const THEME = { name: "Plain", headFontFace: "Calibri", bodyFontFace: "Calibri",
  colors: { dk1: "1A1A1A", lt1: "FFFFFF", dk2: "0B4F6C", lt2: "EEF4F7", accent1: "0B4F6C", accent2: "E0701C",
            accent3: "8C8C8C", accent4: "BFBFBF", accent5: "2E7D5B", accent6: "7A4E9C", hlink: "0B4F6C", folHlink: "7A4E9C" } };
const BLUE = "0B4F6C", ORANGE = "E0701C", GREY = "9DB7C4";
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "UBS and the efficiency gap with European peers";
pres.author = "Miguel Requena Micó";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;
const SRC = "Source: FY2025 results published by each bank (January to March 2026). Own calculations; see model.xlsx.";

pres.defineSlideMaster({ title: "TITLE", background: { color: C.text2 }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.3, w: 11.7, h: 1.6, fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
  { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.1, w: 11.7, h: 1.4, fontSize: 20, color: C.background2, valign: "top", align: "left", margin: 0 }, text: "" } } ] });
pres.defineSlideMaster({ title: "CONTENT", background: { color: C.background2 }, objects: [
  { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 0.5, w: 11.7, h: 1.0, fontSize: 30, bold: true, color: C.text2, valign: "top", align: "left", margin: 0 }, text: "" } },
  { text: { text: SRC, options: { x: 0.8, y: 6.9, w: 10.8, h: 0.3, fontSize: 10, color: "5F7480", margin: 0 } } } ],
  slideNumber: { x: 12.0, y: 6.9, w: 0.5, h: 0.3, fontSize: 10, color: "5F7480", align: "right" } });

const chartBase = () => ({ catAxisLabelColor: "1A1A1A", valAxisLabelColor: "5F7480", catAxisLabelFontSize: 12, valAxisLabelFontSize: 11,
  catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", dataLabelFontFace: "+mn-lt", dataLabelColor: "1A1A1A", dataLabelFontSize: 12,
  valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, showValue: true, dataLabelPosition: "outEnd",
  dataLabelFormatCode: "0.0", valAxisMinVal: 0, valAxisHidden: true, valAxisLineShow: false, barDir: "bar", catAxisOrientation: "maxMin", barGapWidthPct: 60 });
const points = (s, items, x, y, w) => s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1, paraSpaceAfter: 10 } })),
  { x, y, w, h: 4.6, fontSize: 16, color: C.text1, valign: "top", margin: 0, isTextBox: true });
const sub = (s, t) => s.addText(t, { x: 0.8, y: 1.6, w: 7.4, h: 0.35, fontSize: 14, color: C.text2, margin: 0, isTextBox: true });

pres.addSection({ title: "Analysis" });
let s = pres.addSlide({ masterName: "TITLE", sectionTitle: "Analysis" });
s.addText("UBS and the efficiency gap with European peers", { placeholder: "title" });
s.addText("What it takes to reach a 67% cost/income ratio by 2028\nMiguel Requena Micó, December 2026", { placeholder: "body" });
s.addNotes("A short analysis of published FY2025 results for UBS and four large European banks.");

s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Analysis" });
s.addText("UBS spends 81 cents to earn a dollar; its peers spend 41 to 65", { placeholder: "title" });
sub(s, "Cost/income ratio, full year 2025 (%)");
s.addChart(pres.charts.BAR, [{ name: "Cost/income 2025", labels: ["UBS", "Deutsche Bank", "BNP Paribas", "Barclays", "Santander"], values: [81.1, 64.5, 61.2, 60.8, 41.2] }],
  { x: 0.6, y: 2.0, w: 7.6, h: 4.5, ...chartBase(), chartColors: [BLUE, GREY, GREY, GREY, GREY], valAxisMaxVal: 100 });
points(s, ["UBS is 17 to 20 points above Deutsche Bank, BNP Paribas and Barclays.",
           "Part of the gap is business mix: wealth management carries more staff cost per unit of revenue than retail lending, which is Santander's core.",
           "Part is temporary: UBS is still paying to integrate Credit Suisse."], 8.7, 2.1, 3.8);
s.addNotes("Ratios are operating costs over revenues as published. Mix matters: Santander is a retail bank, UBS a wealth manager.");

s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Analysis" });
s.addText("Two thirds of the gap to target is the Credit Suisse integration", { placeholder: "title" });
sub(s, "UBS cost/income ratio (%)");
s.addChart(pres.charts.BAR, [{ name: "UBS", labels: ["2025, reported", "2025, without integration items", "2028 ambition"], values: [81.1, 71.8, 67.0] }],
  { x: 0.6, y: 2.0, w: 7.6, h: 3.9, ...chartBase(), chartColors: [BLUE, ORANGE, GREY], valAxisMaxVal: 100, barGapWidthPct: 70 });
points(s, ["UBS booked USD 4.6bn of integration-related and one-off items in 2025.",
           "Without them the ratio is 71.8%. They explain 9.3 of the 14.1 points to the 2028 ambition.",
           "The remaining 4.8 points equal USD 2.4bn of costs at today's revenue."], 8.7, 2.1, 3.8);
s.addNotes("The 71.8% removes the cost items only and keeps reported revenue. UBS's own underlying ratio, 75.2%, also adjusts revenue.");

s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Analysis" });
s.addText("Once integration ends, UBS's task is the same size as its peers'", { placeholder: "title" });
sub(s, "Points per year that costs must grow slower than revenues to hit the 2028 target");
s.addChart(pres.charts.BAR, [{ name: "Required jaws", labels: ["UBS, reported", "Barclays", "BNP Paribas", "Deutsche Bank", "UBS, without integration items"], values: [6.2, 4.5, 2.9, 2.4, 2.3] }],
  { x: 0.6, y: 2.0, w: 7.6, h: 4.5, ...chartBase(), chartColors: [BLUE, GREY, GREY, GREY, ORANGE], valAxisMaxVal: 8 });
points(s, ["On reported figures UBS needs the widest jaws of the group: 6.2 points a year.",
           "Without integration items it needs 2.3, in line with Deutsche Bank (2.4) and BNP Paribas (2.9).",
           "Barclays' figure uses 53% for its \"low 50s\" guidance."], 8.7, 2.1, 3.8);
s.addNotes("Jaws: revenue growth minus cost growth. Computed as 1 minus (target over current) to the power of one third.");

s = pres.addSlide({ masterName: "CONTENT", sectionTitle: "Analysis" });
s.addText("Conclusions and limits", { placeholder: "title" });
s.addText("Conclusions", { x: 0.8, y: 1.7, w: 5.6, h: 0.4, fontSize: 18, bold: true, color: C.accent2, margin: 0, isTextBox: true });
points(s, ["UBS's efficiency gap is large on paper, but most of the distance to its own target closes when integration costs end.",
           "What is left, 2.3 points of jaws a year, matches the effort Deutsche Bank and BNP Paribas have set themselves.",
           "On reported figures, flat costs are not enough even with 6% revenue growth a year; 4% growth with costs down 3% a year reaches 67%."], 0.8, 2.25, 5.5);
s.addText("Limits", { x: 7.0, y: 1.7, w: 5.5, h: 0.4, fontSize: 18, bold: true, color: C.accent2, margin: 0, isTextBox: true });
points(s, ["One year of group figures; no divisional detail.",
           "Banks define costs and adjustments differently, so ratios are comparable only roughly.",
           "Targets are the banks' own and not forecasts. This is not investment advice."], 7.0, 2.25, 5.5);
s.addNotes("The scenario grid in the Excel model shows which combinations of revenue and cost growth reach 67%.");

(async () => { await pres.writeFile({ fileName: "slides.pptx" }); await applyTheme("slides.pptx", THEME); })();
