const pptxgen = require("pptxgenjs");

const NAVY = "1F3864";
const NAVY_LIGHT = "2E5395";
const ACCENT = "C00000";
const GRAY = "595959";
const LIGHTGRAY = "F2F2F2";
const WHITE = "FFFFFF";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.3 x 7.5 in

// ---------------------------------------------------------------- Slide 1 --
const s1 = pres.addSlide();
s1.background = { color: NAVY };

s1.addText("Enterprise Identity Data\nReconciliation & Risk Assessment", {
  x: 0.7, y: 1.7, w: 9.5, h: 2.2,
  fontFace: "Calibri", fontSize: 34, bold: true, color: WHITE, align: "left",
  lineSpacingMultiple: 1.1,
});
s1.addText("Reconciling internal system identity records against the corporate HR system of record to surface orphan accounts, attribute drift, and unmatched access", {
  x: 0.7, y: 3.9, w: 9.3, h: 0.9,
  fontFace: "Calibri", fontSize: 15, color: "C9D6EE", align: "left",
});

s1.addShape(pres.ShapeType.rect, { x: 0.7, y: 4.95, w: 2.4, h: 0.04, fill: { color: ACCENT } });

s1.addText([
  { text: "Tools: ", options: { bold: true, color: WHITE } },
  { text: "MS Excel (INDEX/MATCH, VLOOKUP, Conditional Formatting) \u00b7 Power Pivot Data Model \u00b7 Pivot Charts", options: { color: "C9D6EE" } },
], { x: 0.7, y: 5.25, w: 9.5, h: 0.5, fontFace: "Calibri", fontSize: 13 });

s1.addText("Rudrani Mondal  |  github.com/rudrani07789", {
  x: 0.7, y: 6.8, w: 6, h: 0.4, fontFace: "Calibri", fontSize: 11, color: "8FA6CC",
});

// ---------------------------------------------------------------- Slide 2 --
const s2 = pres.addSlide();
s2.background = { color: WHITE };

s2.addText("Key Findings", {
  x: 0.6, y: 0.35, w: 8, h: 0.6, fontFace: "Calibri", fontSize: 26, bold: true, color: NAVY,
});
s2.addText("494 internal system accounts reconciled against 480 active HR records", {
  x: 0.6, y: 0.95, w: 9, h: 0.4, fontFace: "Calibri", fontSize: 13, color: GRAY, italics: true,
});

// KPI cards
const kpis = [
  { label: "Orphan Account\nRisks", value: "2", note: "Enabled after HR termination", color: ACCENT },
  { label: "Department\nMismatches", value: "39", note: "Stale JML \u201cMover\u201d sync", color: "BF8F00" },
  { label: "Accounts With\nNo HR Match", value: "14", note: "Service / contractor accounts", color: NAVY_LIGHT },
];
const cardW = 3.65, cardGap = 0.35, startX = 0.6;
kpis.forEach((k, i) => {
  const x = startX + i * (cardW + cardGap);
  s2.addShape(pres.ShapeType.roundRect, {
    x, y: 1.55, w: cardW, h: 2.05, rectRadius: 0.08,
    fill: { color: LIGHTGRAY }, line: { type: "none" },
    shadow: { type: "outer", color: "808080", opacity: 0.25, blur: 6, offset: 2, angle: 90 },
  });
  s2.addText(k.value, { x, y: 1.7, w: cardW, h: 0.9, align: "center", fontFace: "Calibri", fontSize: 44, bold: true, color: k.color });
  s2.addText(k.label, { x, y: 2.55, w: cardW, h: 0.6, align: "center", fontFace: "Calibri", fontSize: 13, bold: true, color: NAVY, lineSpacingMultiple: 1.0 });
  s2.addText(k.note, { x: x + 0.15, y: 3.2, w: cardW - 0.3, h: 0.35, align: "center", fontFace: "Calibri", fontSize: 10, color: GRAY });
});

// Native chart: mismatches by top departments
s2.addText("Department Mismatches \u2014 Top Contributors", {
  x: 0.6, y: 4.0, w: 6, h: 0.4, fontFace: "Calibri", fontSize: 14, bold: true, color: NAVY,
});
const chartData = [{
  name: "Mismatches",
  labels: ["Marketing", "Sales", "Procurement", "Finance", "Customer Support"],
  values: [7, 6, 6, 4, 4],
}];
s2.addChart(pres.ChartType.bar, chartData, {
  x: 0.6, y: 4.4, w: 5.9, h: 2.6,
  barDir: "col",
  chartColors: [NAVY_LIGHT],
  showTitle: false,
  showLegend: false,
  showValue: true,
  dataLabelPosition: "outEnd",
  dataLabelColor: NAVY,
  dataLabelFontSize: 11,
  catAxisLabelFontSize: 10,
  catAxisLabelColor: GRAY,
  valAxisLabelColor: GRAY,
  valAxisLabelFontSize: 10,
  valGridLine: { color: "E0E0E0", size: 0.75 },
  catGridLine: { style: "none" },
});

// Takeaway box
s2.addShape(pres.ShapeType.roundRect, {
  x: 6.85, y: 4.4, w: 5.85, h: 2.6, rectRadius: 0.08,
  fill: { color: NAVY }, line: { type: "none" },
});
s2.addText("What this means", { x: 7.15, y: 4.6, w: 5.3, h: 0.4, fontFace: "Calibri", fontSize: 14, bold: true, color: WHITE });
s2.addText([
  { text: "Orphan accounts ", options: { bold: true, color: WHITE } },
  { text: "represent the highest-severity gap \u2014 active access surviving employee termination.", options: { color: "C9D6EE" }, breakLine: true },
  { text: "Department mismatches ", options: { bold: true, color: WHITE } },
  { text: "concentrate in Marketing and Sales, pointing to a Mover-stage sync issue for those teams specifically.", options: { color: "C9D6EE" } },
], { x: 7.15, y: 5.05, w: 5.3, h: 1.8, fontFace: "Calibri", fontSize: 12, lineSpacingMultiple: 1.25, paraSpaceAfter: 10 });

// ---------------------------------------------------------------- Slide 3 --
const s3 = pres.addSlide();
s3.background = { color: WHITE };

s3.addText("Recommendations & Risk Reduction", {
  x: 0.6, y: 0.35, w: 9, h: 0.6, fontFace: "Calibri", fontSize: 26, bold: true, color: NAVY,
});
s3.addText("Turning the reconciliation model into a repeatable governance control", {
  x: 0.6, y: 0.95, w: 9.5, h: 0.4, fontFace: "Calibri", fontSize: 13, color: GRAY, italics: true,
});

const recs = [
  {
    title: "1. Automate offboarding disable checks",
    body: "Run the Orphan Account Risk formula on a scheduled basis (e.g., nightly) against live HRIS and directory exports, and route any \u201cORPHAN RISK\u201d row directly to the identity team's ticket queue.",
  },
  {
    title: "2. Fix the Mover sync gap for Marketing & Sales",
    body: "39 department mismatches, concentrated in two teams, indicate a targeted JML \u201cMover\u201d workflow defect rather than a system-wide issue \u2014 prioritize root-cause there first.",
  },
  {
    title: "3. Formalize ownership for unmatched accounts",
    body: "14 accounts have no HR record at all. Require an documented business owner and expiry date for every service/contractor account so it is included in future reconciliation cycles.",
  },
];

let y = 1.85;
recs.forEach((r) => {
  s3.addShape(pres.ShapeType.rect, { x: 0.6, y: y + 0.08, w: 0.06, h: 1.25, fill: { color: ACCENT } });
  s3.addText(r.title, { x: 0.9, y, w: 11.6, h: 0.4, fontFace: "Calibri", fontSize: 15, bold: true, color: NAVY });
  s3.addText(r.body, { x: 0.9, y: y + 0.42, w: 11.6, h: 0.85, fontFace: "Calibri", fontSize: 12.5, color: GRAY, lineSpacingMultiple: 1.2 });
  y += 1.55;
});

s3.addShape(pres.ShapeType.roundRect, {
  x: 0.6, y: 6.35, w: 12.1, h: 0.75, rectRadius: 0.06, fill: { color: LIGHTGRAY }, line: { type: "none" },
});
s3.addText([
  { text: "Impact:  ", options: { bold: true, color: NAVY } },
  { text: "Reduces standing offboarding risk exposure and gives leadership a recurring, auditable view of identity data quality across systems.", options: { color: GRAY } },
], { x: 0.85, y: 6.35, w: 11.6, h: 0.75, fontFace: "Calibri", fontSize: 12.5, valign: "middle" });

pres.writeFile({ fileName: "Executive_Summary_Deck.pptx" }).then(() => console.log("deck written"));
