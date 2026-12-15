const pptxgen = require("pptxgenjs");
const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
const NAVY = "1F3864", BLUE = "2E75B6", LBLUE = "DEEBF7", GREY = "BFBFBF", TXT = "262626", FONT = "Calibri";

const s = pptx.addSlide();
s.background = { color: "FFFFFF" };

// Title + rule
s.addText("MSTI Expansion Plan : Flow of Key Dates", {
  x: 0.4, y: 0.22, w: 12.5, h: 0.5, fontFace: FONT, fontSize: 22, bold: true, color: NAVY, margin: 0,
});
s.addShape(pptx.ShapeType.line, { x: 0.4, y: 0.78, w: 12.53, h: 0, line: { color: NAVY, width: 1 } });

// Dates (flow)
const dates = [
  { d: "04 Jul 2025", t: "MSTI Expansion Plan", e: "MSTI Expansion Plan presented to MSIL Management" },
  { d: "Mar 2026", t: "RVSF Tie-Up Model", e: "MSTI guided to tie up with RVSFs (MSTI Alliance)" },
  { d: "20 Nov 2026", t: "EPR on ELV Rule Amendment", e: "Plant scrap not allowed for EPR certificates" },
  { d: "17 Dec 2026", t: "EC Meeting", e: "EC Meeting – EPR on ELV Compliance Proposal" },
];

const X0 = 0.4, W = 12.53, GAP = 0.2;
const BW = (W - GAP * 3) / 4;           // box width
const cx = i => X0 + i * (BW + GAP) + BW / 2;

// Arrow line through date markers
const AY = 1.55;
s.addShape(pptx.ShapeType.line, {
  x: X0 + 0.1, y: AY, w: W - 0.1, h: 0,
  line: { color: BLUE, width: 3, endArrowType: "triangle" },
});

dates.forEach((o, i) => {
  // date label above arrow
  s.addText(o.d, {
    x: cx(i) - 1.2, y: 0.92, w: 2.4, h: 0.38, fontFace: FONT, fontSize: 16, bold: true,
    color: NAVY, align: "center", valign: "middle", margin: 0,
  });
  // marker on arrow
  s.addShape(pptx.ShapeType.ellipse, {
    x: cx(i) - 0.11, y: AY - 0.11, w: 0.22, h: 0.22,
    fill: { color: i === 0 ? NAVY : "FFFFFF" }, line: { color: NAVY, width: 2 },
  });
  // event caption below arrow
  s.addText(o.e, {
    x: cx(i) - BW / 2, y: 1.74, w: BW, h: 0.42, fontFace: FONT, fontSize: 10.5, italic: true,
    color: "404040", align: "center", valign: "top", margin: 0,
  });
  // connector from arrow to box
  s.addShape(pptx.ShapeType.line, {
    x: cx(i), y: 2.18, w: 0, h: 0.17, line: { color: GREY, width: 1, dashType: "dash" },
  });
});

// Boxes
const BY = 2.35, BH = 4.55, HH = 0.36;
dates.forEach((o, i) => {
  const x = X0 + i * (BW + GAP);
  s.addShape(pptx.ShapeType.rect, { x, y: BY, w: BW, h: BH, fill: { color: "FFFFFF" }, line: { color: GREY, width: 0.75 } });
  s.addShape(pptx.ShapeType.rect, { x, y: BY, w: BW, h: HH, fill: { color: BLUE }, line: { color: BLUE, width: 0.75 } });
  s.addText(o.t, {
    x, y: BY, w: BW, h: HH, fontFace: FONT, fontSize: 12, bold: true, color: "FFFFFF",
    align: "center", valign: "middle", margin: 0,
  });
});

// Box 1 content – MSTI expansion plan as tables
const bx = X0 + 0.08, bw = BW - 0.16;
const hdr = t => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: NAVY }, align: "center" } });
const c = (t, o = {}) => ({ text: t, options: { align: "center", ...o } });
const tOpt = { x: bx, w: bw, fontFace: FONT, fontSize: 8, color: TXT, valign: "middle",
  border: { type: "solid", pt: 0.5, color: GREY }, margin: [1, 3, 1, 3] };

s.addText("ELV collection: MSIL target vs MSTI plan (Nos/yr)", { x: bx, y: BY + HH + 0.06, w: bw, h: 0.22,
  fontFace: FONT, fontSize: 9, bold: true, color: NAVY, margin: 0 });
const rowsA = [
  ["FY25-26", "42,163", "14,100", "33%"],
  ["FY26-27", "50,850", "21,600", "42%"],
  ["FY27-28", "56,945", "38,200", "67%"],
  ["FY28-29", "57,772", "64,400", "111%"],
  ["FY29-30", "69,663", "1,05,000", "151%"],
  ["FY30-31", "1,47,256", "1,50,600", "102%"],
  ["FY31-32", "1,30,821", "1,96,200", "150%"],
];
s.addTable([[hdr("FY"), hdr("MSIL Target"), hdr("MSTI Plan"), hdr("Ach. %")],
  ...rowsA.map(r => r.map((v, j) => c(v, j === 3 && parseInt(v) >= 100 ? { bold: true, color: "00B050" } : {})))],
  { ...tOpt, y: BY + HH + 0.3, colW: [0.72, 0.8, 0.8, bw - 2.32], rowH: 0.185 });

const yB = BY + HH + 0.3 + 0.185 * 8 + 0.07;
s.addText("Rollout (SOP): 15 facilities by FY31-32", { x: bx, y: yB, w: bw, h: 0.22,
  fontFace: FONT, fontSize: 9, bold: true, color: NAVY, margin: 0 });
const rowsB = [
  ["Existing", "Noida", "–"],
  ["FY26-27", "Kadi*, Bangalore", "–"],
  ["FY27-28", "Ahmedabad*, Kharkhoda*", "Kochi, Hyderabad, Ludhiana, Chennai"],
  ["FY28-29", "Kolkata", "Jaipur, Assam"],
  ["FY29-32", "Mumbai, Manesar*, Lucknow", "–"],
];
s.addTable([[hdr("SOP"), hdr("MSTI Own (9)"), hdr("Franchisee (6)")],
  ...rowsB.map(r => [c(r[0]), c(r[1]), c(r[2])])],
  { ...tOpt, y: yB + 0.24, colW: [0.58, 1.12, bw - 1.70], rowH: 0.185 });

s.addText([
  { text: "* Integrated facility; others ELV only", options: { breakLine: true, color: "7F7F7F" } },
  { text: "Risk: target met by ELV alone only from FY28-29; till then depends on plant scrap (100% → 25%)", options: { bold: true, color: "C00000" } },
], { x: bx, y: BY + BH - 0.44, w: bw, h: 0.4, fontFace: FONT, fontSize: 8, valign: "bottom", margin: 0 });

// Source + footer
s.addText("Source : MSTI Expansion Plan as explained by MSTI Management to MSIL Management (04 Jul 2025); EC Meeting deck (Dec 2026)", {
  x: 0.4, y: 6.98, w: 12.5, h: 0.22, fontFace: FONT, fontSize: 8, color: "7F7F7F", margin: 0,
});
s.addText("Corporate Planning", { x: 0.4, y: 7.22, w: 3, h: 0.2, fontFace: FONT, fontSize: 10, color: "404040", margin: 0 });
s.addText("Confidential", { x: 10.9, y: 7.22, w: 2, h: 0.2, fontFace: FONT, fontSize: 10, color: "404040", align: "right", margin: 0 });

// ===== Additional slides (appended after slide 1) =====
const DGREY = "404040", RED = "C00000", GREEN = "00B050";
const TBL = { fontFace: FONT, fontSize: 9, color: TXT, valign: "middle", border: { type: "solid", pt: 0.5, color: GREY }, margin: [2, 4, 2, 4] };
const H = (t, o = {}) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: NAVY }, align: "center", ...o } });
const C = (t, o = {}) => ({ text: String(t), options: { align: "center", ...o } });
const L = (t, o = {}) => ({ text: String(t), options: { align: "left", ...o } });

function frame(title, source) {
  const sl = pptx.addSlide();
  sl.background = { color: "FFFFFF" };
  sl.addText(title, { x: 0.4, y: 0.22, w: 12.5, h: 0.5, fontFace: FONT, fontSize: 22, bold: true, color: NAVY, margin: 0 });
  sl.addShape(pptx.ShapeType.line, { x: 0.4, y: 0.78, w: 12.53, h: 0, line: { color: NAVY, width: 1 } });
  sl.addText("Source : " + source, { x: 0.4, y: 6.98, w: 12.5, h: 0.22, fontFace: FONT, fontSize: 8, color: "7F7F7F", margin: 0 });
  sl.addText("Corporate Planning", { x: 0.4, y: 7.22, w: 3, h: 0.2, fontFace: FONT, fontSize: 10, color: DGREY, margin: 0 });
  sl.addText("Confidential", { x: 10.9, y: 7.22, w: 2, h: 0.2, fontFace: FONT, fontSize: 10, color: DGREY, align: "right", margin: 0 });
  return sl;
}
function panel(sl, x, y, w, h, title) {
  sl.addShape(pptx.ShapeType.rect, { x, y, w, h, fill: { color: "FFFFFF" }, line: { color: GREY, width: 0.75 } });
  sl.addShape(pptx.ShapeType.rect, { x, y, w, h: 0.32, fill: { color: BLUE }, line: { color: BLUE, width: 0.75 } });
  sl.addText(title, { x: x + 0.1, y, w: w - 0.2, h: 0.32, fontFace: FONT, fontSize: 11.5, bold: true, color: "FFFFFF", valign: "middle", margin: 0 });
}
function message(sl, text, y = 6.42) {
  sl.addShape(pptx.ShapeType.rect, { x: 0.4, y, w: 12.53, h: 0.46, fill: { color: LBLUE }, line: { color: BLUE, width: 0.75 } });
  sl.addText(text, { x: 0.55, y, w: 12.25, h: 0.46, fontFace: FONT, fontSize: 12, bold: true, color: NAVY, valign: "middle", margin: 0 });
}
function numCards(sl, x, y, w, items, ch = 0.62, gap = 0.08) {
  items.forEach((it, i) => {
    const yy = y + i * (ch + gap);
    sl.addShape(pptx.ShapeType.rect, { x, y: yy, w, h: ch, fill: { color: "FFFFFF" }, line: { color: GREY, width: 0.75 } });
    sl.addShape(pptx.ShapeType.rect, { x, y: yy, w: 0.42, h: ch, fill: { color: NAVY }, line: { color: NAVY, width: 0.75 } });
    sl.addText(String(i + 1), { x, y: yy, w: 0.42, h: ch, fontFace: FONT, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle", margin: 0 });
    sl.addText([
      { text: it[0], options: { bold: true, color: NAVY, fontSize: 10.5, breakLine: true } },
      { text: it[1], options: { color: TXT, fontSize: 9.5 } },
    ], { x: x + 0.5, y: yy, w: w - 0.56, h: ch, fontFace: FONT, valign: "middle", margin: 0 });
  });
}
const colChart = (o) => ({
  x: o.x, y: o.y, w: o.w, h: o.h, barDir: "col", barGapWidthPct: 60,
  chartColors: o.colors || [BLUE], catAxisLabelFontSize: 8, valAxisLabelFontSize: 8, catAxisLabelFontFace: FONT, valAxisLabelFontFace: FONT,
  valGridLine: { color: "E7E6E6", size: 0.5 }, valAxisLineShow: false,
  showLegend: !!o.legend, legendPos: "t", legendFontSize: 8, legendFontFace: FONT,
  showValue: o.showValue !== false, dataLabelFontSize: 7.5, dataLabelFontFace: FONT, dataLabelColor: DGREY, dataLabelPosition: "outEnd",
  dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0",
});


// ---------- Slide : Plan (FY 25-26 to FY 27-28) vs Status ----------
{
  const sl = frame("MSTI Expansion Plan : Plan (FY 25-26 to FY 27-28) & Status",
    "MSTI Expansion Plan as explained by MSTI Management to MSIL Management (04 Jul 2025); Plan vs Actual (FY 26-27 actual till Nov'26); EC Meeting deck (Dec 2026)");
  const G = (t, o = {}) => ({ text: t, options: { bold: true, color: NAVY, fill: { color: LBLUE }, align: "center", valign: "middle", ...o } });
  const st = (t, c = TXT, b = false) => L(t, { color: c, bold: b });
  const own = [
    ["1", "Noida", "ELV", "Existing", "14,100", "19,800", "21,600", st("FY 25-26: 6,900 (~49%)  |  FY 26-27: 5,692 till Nov'26 (~29%)", RED, true)],
    ["2", "Kadi (TTRI-GJ)", "Integrated", "Apr'26", "–", "300", "600", st("SOP due Apr'26 – not started; 0 ELV till Nov'26", RED, true)],
    ["3", "Bangalore", "ELV", "Oct'26", "–", "1,500", "6,000", st("SOP due Oct'26 – not started; 0 ELV till Nov'26", RED, true)],
    ["4", "Ahmedabad", "Integrated", "Apr'27", "–", "–", "3,000", st("SOP due Apr'27 – yet to start")],
    ["5", "Kharkhoda", "Integrated", "Oct'27", "–", "–", "3,000", st("SOP due Oct'27 – yet to start")],
  ];
  const fr = ["A", "B", "C", "D"].map(x => [x, "Franchise RVSF – " + x, "Franchisee", "Apr'27", "–", "–", "1,000"]);
  const rows = [
    [H("Type", { rowspan: 2 }), H("S.N", { rowspan: 2 }), H("Location", { rowspan: 2 }), H("Facility", { rowspan: 2 }), H("SOP", { rowspan: 2 }),
     H("Plan – ELV collection (Nos)", { colspan: 3 }), H("Status (Actual)", { rowspan: 2 })],
    [H("FY 25-26"), H("FY 26-27"), H("FY 27-28")],
  ];
  own.forEach((r, i) => rows.push([...(i === 0 ? [G("MSTI\nOwn RVSF", { rowspan: own.length })] : []),
    C(r[0]), L(r[1], { bold: true }), C(r[2]), C(r[3]), C(r[4]), C(r[5]), C(r[6]), r[7]]));
  fr.forEach((r, i) => rows.push([...(i === 0 ? [G("Franchise\nRVSF", { rowspan: fr.length })] : []),
    C(r[0]), L(r[1], { bold: true }), C(r[2]), C(r[3]), C(r[4]), C(r[5]), C(r[6]),
    ...(i === 0 ? [L("Dealer Franchise model studied (small & big RVSF) – proposal discontinued", { rowspan: fr.length, color: RED, bold: true, valign: "middle" })] : [])]));
  const T = (t) => C(t, { bold: true, fill: { color: "F2F2F2" } });
  rows.push([{ text: "Total plan", options: { colspan: 5, bold: true, align: "right", fill: { color: "F2F2F2" } } }, T("14,100"), T("21,600"), T("38,200"),
    L("Actual: 6,900 (FY 25-26) | 5,692 till Nov'26 (FY 26-27)", { bold: true, color: RED, fill: { color: "F2F2F2" } })]);
  sl.addTable(rows, { ...TBL, fontSize: 10, x: 0.4, y: 0.98, w: 12.53, colW: [1.05, 0.45, 1.75, 1.0, 0.8, 0.95, 0.95, 0.95, 4.63],
    rowH: [0.3, 0.3, 0.44, 0.44, 0.44, 0.44, 0.44, 0.4, 0.4, 0.4, 0.4, 0.4] });
  message(sl, "FY 27-28 plan needs 38,200 ELV (1.8x of FY 26-27) – but Noida is at ~29% and Kadi / Bangalore have not started");
}

// ---------- Slide 2 : Reasons for not completing plan ----------
{
  const sl = frame("MSTI Expansion Plan : Reasons for Not Achieving Plan",
    "MSTI Expansion Plan – Plan vs Actual (FY 26-27 actual till Nov'26); MSTI data – 4W ELV purchased per month; EC Meeting deck (Dec 2026)");
  // Left: plan vs actual table
  panel(sl, 0.4, 0.95, 6.2, 2.35, "Plan vs Actual – ELV collection (Nos)");
  sl.addTable([
    [H("Location"), H("SOP"), H("FY 25-26 Plan"), H("FY 25-26 Actual"), H("FY 26-27 Plan"), H("FY 26-27 Actual*")],
    [L("Noida (existing)"), C("Existing"), C("14,100"), C("6,900"), C("19,800"), C("5,692")],
    [L("Kadi (TTRI-GJ)"), C("Apr'26"), C("–"), C("–"), C("300"), C("0", { color: RED, bold: true })],
    [L("Bangalore"), C("Oct'26"), C("–"), C("–"), C("1,500"), C("0", { color: RED, bold: true })],
    [L("Total", { bold: true }), C(""), C("14,100", { bold: true }), C("6,900", { bold: true }), C("21,600", { bold: true }), C("5,692", { bold: true })],
    [L("Achievement", { bold: true, color: RED }), C(""), C(""), C("~49%", { bold: true, color: RED }), C(""), C("~26%", { bold: true, color: RED })],
  ], { ...TBL, x: 0.5, y: 1.37, w: 6.0, colW: [1.35, 0.75, 0.95, 1.0, 0.95, 1.0], rowH: 0.27 });
  sl.addText("* FY 26-27 actual till Nov'26 (8 months)", { x: 0.5, y: 3.02, w: 6.0, h: 0.2, fontFace: FONT, fontSize: 8, italic: true, color: "7F7F7F", margin: 0 });

  // Left bottom: monthly chart
  panel(sl, 0.4, 3.4, 6.2, 2.92, "MSTI ELV purchased per month (4W) – FY 25-26 vs FY 26-27");
  const mon = ["Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov"];
  sl.addChart(pptx.ChartType.bar, [
    { name: "FY 25-26", labels: mon, values: [503, 545, 646, 554, 480, 571, 841, 398] },
    { name: "FY 26-27", labels: mon, values: [590, 788, 729, 739, 376, 339, 650, 470] },
  ], colChart({ x: 0.5, y: 3.75, w: 6.0, h: 2.52, colors: ["9DC3E6", NAVY], legend: true }));
  sl.addShape(pptx.ShapeType.rect, { x: 3.55, y: 4.15, w: 1.45, h: 1.95, fill: { type: "none" }, line: { color: RED, width: 1.25, dashType: "dash" } });
  sl.addText("Drop from Aug'26", { x: 3.55, y: 3.92, w: 1.45, h: 0.2, fontFace: FONT, fontSize: 8, bold: true, color: RED, align: "center", margin: 0 });

  // Right: reasons
  panel(sl, 6.8, 0.95, 6.13, 5.37, "Key reasons");
  numCards(sl, 6.9, 1.37, 5.93, [
    ["MSIL scrappage incentive reduced", "₹25,000 → ₹10,000 per vehicle (Aug'26 onwards); ELV/month fell from ~740 (Jul) to 339–376 (Aug–Sep)"],
    ["Rajasthan state-exclusive ELV policy", "Bars ELV collection from Rajasthan – loss of ~180 ELV/month (17 MSTI collection centres in Rajasthan)"],
    ["ELV purchase price reduced by MSTI", "ELV collection is very sensitive to the price paid for the ELV"],
    ["Heavy dependence on MSIL network", "MSTI sources very few ELVs directly; any MSIL / state policy change hits volume"],
    ["New facilities not started on plan", "Kadi (SOP Apr'26) and Bangalore (SOP Oct'26): 0 ELV against plan of 300 and 1,500"],
    ["Loss-making operations", "PBT: –₹52 Mn (FY 23-24), –₹58 Mn (FY 24-25), –₹38 Mn (FY 25-26) – high fixed cost & loan interest"],
  ], 0.72, 0.1);
  message(sl, "Plan achievement only ~49% (FY 25-26) and ~26% (FY 26-27 till Nov'26) – volume is policy & price sensitive");
}

// ---------- Slide 3 : Countermeasures ----------
{
  const sl = frame("MSTI Expansion Plan : Countermeasures",
    "EC Meeting deck – EPR on ELV Compliance Proposal (Dec 2026); estimated investment is initial draft calculation");
  sl.addTable([
    [H("S.N"), H("Issue"), H("Countermeasure"), H("Owner"), H("Term"), H("Status")],
    [C("1"), L("Low ELV volume; dependence on MSTI alone"), L("RVSF Tie-Up (MSTI Alliance): tie up with reliable RVSFs; EPR certificates transferred to MSIL"), C("MSTI"), C("Short"), L("30 surveyed → 9 selected → 2 signed; target 8 by Mar'27")],
    [C("2"), L("High fixed cost & depreciation (own model)"), L("CODO model for expansion: MSIL → land + building; MSTI → equipment, approvals & operations"), C("MSIL / MSTI"), C("Medium"), L("Capex for MSTI ₹63 Cr → ₹4 Cr; loan ₹68 Cr → ₹12.5 Cr per RVSF (draft)")],
    [C("3"), L("Long-term EPR target growth"), L("Expansion of MSIL/MSTI-owned RVSFs (12,000 ELV/yr @ 70% utilisation, 500 kg steel/ELV)"), C("MSIL / MSTI"), C("Long"), L("RVSF need: 7 (FY 27-28) → 19 (FY 30-31); locations identified")],
    [C("4"), L("Shortfall in EPR certificates"), L("Source EPR certificates from RVSFs other than MSTI (Alliance members)"), C("MSIL"), C("Short"), L("Additional need 2,062 MT (FY 26-27) → 24,141 MT (FY 27-28)")],
    [C("5"), L("No owner for ELV EPR certificate purchase"), L("Assign MNS vertical to purchase EPR on ELV certificates"), C("MNS"), C("Immediate"), L("Under discussion – for EC decision", { color: RED, bold: true })],
    [C("6"), L("Weak dealer push after incentive cut"), L("Dealer motivation via BSC/NSC scheme; dealer commission & incentive from RVSF for referred ELV"), C("MNS"), C("Short"), L("Running; to be strengthened")],
    [C("7"), L("High opex at MSTI"), L("Manpower / overhead optimisation; equipment capex optimisation to cut depreciation"), C("MSTI"), C("Medium"), L("To be studied")],
  ], { ...TBL, x: 0.4, y: 0.98, w: 12.53, colW: [0.45, 2.45, 4.0, 1.15, 0.95, 3.53], rowH: [0.32, 0.6, 0.6, 0.6, 0.6, 0.6, 0.6, 0.6], fontSize: 9.5 });
  sl.addText("Dealer Franchise model was also studied (small & big RVSF) – proposal discontinued.", { x: 0.4, y: 5.95, w: 12.5, h: 0.25, fontFace: FONT, fontSize: 9, italic: true, color: "7F7F7F", margin: 0 });
  message(sl, "Short term: Tie-Up + external EPR certificates  |  Long term: own RVSFs on CODO model  |  Decision needed: owner for EPR purchase");
}

// ---------- Slide 4 : Benchmarking ----------
{
  const sl = frame("Industry Benchmarking : Other OEMs' RVSF Approach",
    "vscrap.parivahan.gov.in (data as on 30 Nov'26); RVSF capacity – Tata, Mahindra (OEM announcements); EC Meeting deck (Dec 2026)");
  panel(sl, 0.4, 0.95, 5.0, 5.37, "CD / EPR certificates – FY 25-26 (Nos)");
  sl.addChart(pptx.ChartType.bar, [{ name: "CD FY 25-26", labels: ["Tata", "Mahindra", "MSIL (MSTI)"], values: [22837, 13944, 6613] }],
    colChart({ x: 0.55, y: 1.4, w: 4.7, h: 3.3, colors: [BLUE] }));
  sl.addTable([
    [H("OEM"), H("No. of RVSF"), H("CD per RVSF")],
    [L("Tata"), C("13"), C("1,757")],
    [L("Mahindra"), C("7"), C("1,992")],
    [L("MSIL (MSTI)"), C("1"), C("6,613", { bold: true, color: GREEN })],
  ], { ...TBL, x: 0.55, y: 4.85, w: 4.7, colW: [1.7, 1.5, 1.5], rowH: 0.26 });

  panel(sl, 5.6, 0.95, 7.33, 3.25, "Operating model comparison");
  sl.addTable([
    [H("Parameter"), H("Tata – Re.Wi.Re"), H("Mahindra – CERO"), H("MSIL – MSTI")],
    [L("Model"), C("Partner-run under Tata brand (12 of 13)"), C("Own JV (Mahindra MSTC)"), C("Own JV (MSIL + Toyota Tsusho)")],
    [L("No. of RVSF"), C("13"), C("7"), C("1 (Noida)")],
    [L("Capacity (veh/yr)"), C("1,97,000*"), C("1,05,000"), C("–")],
    [L("CD FY 26-27 (YTD)"), C("21,015"), C("12,373"), C("–")],
    [L("Utilisation FY 25-26"), C("~12%"), C("~13%"), C("–")],
  ], { ...TBL, x: 5.7, y: 1.37, w: 7.13, colW: [1.55, 2.0, 1.75, 1.83], rowH: 0.36 });
  sl.addText("* Capacity of 12 sites (1 not disclosed). Mahindra at ~15,000 per plant.", { x: 5.7, y: 3.6, w: 7.1, h: 0.2, fontFace: FONT, fontSize: 8, italic: true, color: "7F7F7F", margin: 0 });

  panel(sl, 5.6, 4.32, 7.33, 2.0, "Industry status");
  sl.addText([
    { text: "Total RVSFs: 245; approved & operational: 186 (30 Nov'26)", options: { bullet: { indent: 12 }, breakLine: true } },
    { text: "Industry ELV steel collection FY 25-26: 1.28 L MT vs EPR target 2.92 L MT (–56%)", options: { bullet: { indent: 12 }, breakLine: true } },
    { text: "MSIL: MSTI collection 3,793 MT vs MSIL EPR target 19,585 MT (~81% short) in FY 25-26", options: { bullet: { indent: 12 }, breakLine: true } },
    { text: "Tata & Mahindra scale through networks (13 and 7 RVSFs), but run at low utilisation", options: { bullet: { indent: 12 } } },
  ], { x: 5.7, y: 4.7, w: 7.13, h: 1.55, fontFace: FONT, fontSize: 10, color: TXT, valign: "top", margin: 2, paraSpaceAfter: 4 });
  message(sl, "MSTI has the best output per RVSF, but other OEMs cover far more ELV volume through a wider RVSF network");
}

// ---------- Slide 5 : Tie-Up ----------
{
  const sl = frame("RVSF Tie-Up Model (MSTI Alliance) : Status",
    "EC Meeting deck – RVSF Tie-Up update (Dec 2026); MSTI data");
  panel(sl, 0.4, 0.95, 4.3, 2.75, "Progress (guided in Mar'26 meeting)");
  const fun = [["30", "Existing RVSFs surveyed", 3.9], ["9", "Reliable RVSFs selected", 3.3], ["2", "Joined the Alliance (target 8 by Mar'27)", 2.7]];
  fun.forEach((f, i) => {
    const w = f[2], x = 0.4 + (4.3 - w) / 2, y = 1.42 + i * 0.74;
    sl.addShape(pptx.ShapeType.rect, { x, y, w, h: 0.62, fill: { color: [NAVY, BLUE, "9DC3E6"][i] }, line: { color: "FFFFFF", width: 0.5 } });
    sl.addText([{ text: f[0] + "  ", options: { fontSize: 18, bold: true } }, { text: f[1], options: { fontSize: 10 } }],
      { x, y, w, h: 0.62, fontFace: FONT, color: i === 2 ? NAVY : "FFFFFF", align: "center", valign: "middle", margin: 0 });
  });

  panel(sl, 0.4, 3.82, 4.3, 2.5, "Activity status");
  sl.addTable([
    [H("Activity"), H("Status")],
    [L("Alliance concept, membership application & agreement"), C("Completed", { color: GREEN, bold: true })],
    [L("MSIL Legal team feedback"), C("Completed", { color: GREEN, bold: true })],
    [L("Agreement signed with RVSFs"), C("2 of 9", { color: RED, bold: true })],
    [L("Alliance RVSF recognised as Compliant RVSF by MNS"), C("Under study", { color: RED, bold: true })],
  ], { ...TBL, x: 0.5, y: 4.22, w: 4.1, colW: [2.9, 1.2], rowH: 0.4 });

  panel(sl, 4.9, 0.95, 8.03, 1.9, "RVSFs signed for Tie-Up");
  sl.addTable([
    [H("S.N"), H("RVSF"), H("ELV FY 25-26"), H("ELV FY 26-27"), H("EPR commitment till FY 26-27 (MT)"), H("Expected rate")],
    [C("1"), L("Sega-Tech Solution Pvt. Ltd. (Uttarakhand)"), C("8,349"), C("15,717"), C("8,400"), C("₹8–10 / kg")],
    [C("2"), L("Sri Harsha Equipments India Pvt. Ltd. (Telangana)"), C("622"), C("1,045"), C("270"), C("To be checked")],
  ], { ...TBL, x: 5.0, y: 1.35, w: 7.83, colW: [0.45, 2.9, 0.95, 0.95, 1.6, 0.98], rowH: [0.42, 0.42, 0.42] });

  panel(sl, 4.9, 2.97, 8.03, 3.35, "How the Alliance works – role & benefit");
  sl.addTable([
    [H("Party"), H("Role"), H("Benefit")],
    [L("MSIL", { bold: true }), L("IT traceability with DMS; scheme / discount for customer & dealer"), L("EPR certificates from other RVSFs; cost optimisation; less own investment")],
    [L("MSTI", { bold: true }), L("Selects & audits RVSFs; commercial settlement; EPR trading coordination"), L("Membership fee (₹20,000/month) + royalty")],
    [L("Member RVSF", { bold: true }), L("Takes ELV, issues CoD; sells material to defined recyclers; transfers EPR certificates to MSIL"), L("More ELV via MSIL dealers; better utilisation; used-parts sales support")],
    [L("Dealer", { bold: true }), L("Feeds ELV to MSTI / member RVSF; exchanges CoD with customer"), L("BSC/NSC benefits; standard pricing; more new-car sales")],
  ], { ...TBL, x: 5.0, y: 3.37, w: 7.83, colW: [1.25, 3.3, 3.28], rowH: [0.3, 0.6, 0.55, 0.65, 0.55], fontSize: 9 });
  message(sl, "Expected from 9 Alliance RVSFs in FY 27-28: ~10,000 MT vs 24,141 MT extra needed – tie-ups must increase significantly");
}

// ---------- Slide 6 : About MSTI ----------
{
  const sl = frame("About MSTI (Maruti Suzuki Toyotsu India) : Business & Financials",
    "EC Meeting deck – MSTI Business & MSTI Financials Analysis (Dec 2026); Feasibility Study 2019–2024; Rs. Million");
  panel(sl, 0.4, 0.95, 4.1, 2.55, "Company snapshot");
  sl.addTable([
    [L("Structure", { bold: true }), L("JV – MSIL 50% equity, with Toyota Tsusho")],
    [L("Facility", { bold: true }), L("RVSF at Noida (UP)")],
    [L("Start of operation", { bold: true }), L("Nov 2021")],
    [L("MSIL role (SHA)", { bold: true }), L("Facilitate & supply ELV to MSTI")],
    [L("MSIL equity", { bold: true }), L("₹75 Mn (Jul'18) → ₹150 Mn (Mar'19) → ₹220.5 Mn (May'20)")],
  ], { ...TBL, x: 0.5, y: 1.37, w: 3.9, colW: [1.3, 2.6], rowH: [0.34, 0.34, 0.34, 0.34, 0.5] });

  panel(sl, 0.4, 3.62, 4.1, 2.7, "Feasibility study (2019–2024)");
  sl.addTable([
    [H("Item"), H("Unit"), H("Value")],
    [L("Target ELV / month"), C("Nos"), C("300")],
    [L("Breakeven ELV / month"), C("Nos"), C("220")],
    [L("Annual turnover"), C("Rs Mn"), C("82.14")],
    [L("PBT"), C("Rs Mn"), C("0.84")],
    [L("IRR"), C("%"), C("2")],
  ], { ...TBL, x: 0.5, y: 4.02, w: 3.9, colW: [1.9, 0.9, 1.1], rowH: 0.3 });
  sl.addText("Equity rise ₹150 → ₹220.5 Mn: building +₹124 Mn, land +₹10 Mn", { x: 0.5, y: 5.88, w: 3.9, h: 0.36, fontFace: FONT, fontSize: 8.5, italic: true, color: "7F7F7F", margin: 0 });

  panel(sl, 4.7, 0.95, 8.23, 3.2, "MSTI financials – Noida (Rs. Million)");
  const r = (lab, k, v, o = {}) => [L(lab, o), C(k, o), ...v.map(x => C(x, { ...o, color: String(x).startsWith("-") ? RED : (o.color || TXT) }))];
  sl.addTable([
    [H("Financial year"), H(""), H("FY 23-24"), H("FY 24-25"), H("FY 25-26"), H("FY 26-27 (H1)")],
    r("Sales", "A", ["144", "252", "298", "233"]),
    r("Purchase cost (material + operations)", "B", ["121", "221", "244", "212"]),
    r("Gross profit", "C=A-B", ["23", "31", "54", "21"], { bold: true }),
    r("Fixed cost", "D", ["70", "80", "84", "20"]),
    r("Operating profit", "E=C-D", ["-47", "-49", "-30", "1"], { bold: true }),
    [L("Interest expense / (income)"), C("F"), C("5"), C("9"), C("8"), C("-6")],
    r("Profit before tax", "G=E-F", ["-52", "-58", "-38", "-4"], { bold: true }),
  ], { ...TBL, x: 4.8, y: 1.37, w: 8.03, colW: [2.75, 0.9, 1.05, 1.05, 1.05, 1.23], rowH: 0.33 });

  panel(sl, 4.7, 4.27, 8.23, 2.05, "Findings");
  numCards(sl, 4.8, 4.67, 8.03, [
    ["Low gross profit", "Low realisation from sale of used parts; ELV buying price sensitive"],
    ["High fixed cost & interest", "High depreciation, manpower cost and long-term loan interest"],
  ].map(x => x), 0.55, 0.08);
  message(sl, "MSTI has made losses in each of the last 3 years and depends on MSIL for ELV – fixed cost must come down (CODO, manpower, capex)");
}

pptx.writeFile({ fileName: "/home/claude/build/MSTI_Expansion_Date_Flow.pptx" }).then(f => console.log("ok", f));
