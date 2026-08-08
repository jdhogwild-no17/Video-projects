const pptxgen = require("pptxgenjs");
const path = require("path");

const A = (f) => path.join(__dirname, "assets", f);

// ---------- palette ----------
const NAVY = "21295C";      // dark bg / headline text
const DEEPBLUE = "065A82";  // primary
const TEAL = "1C7293";      // secondary / icon circles
const GOLD = "FFC145";      // accent
const WHITE = "FFFFFF";
const TINT = "EAF3F6";      // light card fill
const TINT2 = "DCEAF0";     // slightly darker tint for alternating cards
const MUTED = "5C6B8A";     // captions / muted text
const RED = "B85042";       // mistakes / wrong
const GREEN = "3C8B6C";     // correct

const FONT_HEAD = "Cambria";
const FONT_BODY = "Calibri";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
const PW = 13.333, PH = 7.5;

let pageNum = 0;
function footer(slide, label, dark) {
  pageNum++;
  slide.addText(label || "YEAR 7 • MEASUREMENT", {
    x: 0.6, y: 7.14, w: 6, h: 0.3, fontFace: FONT_BODY, fontSize: 9,
    color: dark ? "9AA6D1" : MUTED, align: "left",
  });
  slide.addText(String(pageNum), {
    x: PW - 1.1, y: 7.14, w: 0.6, h: 0.3, fontFace: FONT_BODY, fontSize: 9,
    color: dark ? "9AA6D1" : MUTED, align: "right",
  });
}

function iconCircle(slide, { x, y, d = 0.72, icon, bg = TEAL, pad = 0.19 }) {
  slide.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color: bg }, line: { type: "none" } });
  const inset = pad;
  slide.addImage({ path: A(icon), x: x + inset, y: y + inset, w: d - inset * 2, h: d - inset * 2 });
}

function header(slide, { kicker, title, icon, dark = false, iconBg }) {
  const textColor = dark ? WHITE : NAVY;
  const kickerColor = dark ? GOLD : TEAL;
  iconCircle(slide, { x: 0.6, y: 0.5, d: 0.68, icon, bg: iconBg || (dark ? GOLD : TEAL), pad: dark ? 0.16 : 0.16 });
  slide.addText(kicker.toUpperCase(), {
    x: 1.5, y: 0.46, w: 10, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12.5,
    color: kickerColor, charSpacing: 2,
  });
  slide.addText(title, {
    x: 1.5, y: 0.74, w: 11.2, h: 0.62, fontFace: FONT_HEAD, bold: true, fontSize: 30, color: textColor,
  });
}

function bgSlide(dark) {
  const slide = pres.addSlide();
  slide.background = { color: dark ? NAVY : WHITE };
  return slide;
}

// ---------- unit ladder ----------
function drawLadder(slide, { x, y, units, factors, boxW = 1.9, boxH = 0.95, gap, boxColor = DEEPBLUE, textColor = WHITE }) {
  const n = units.length;
  const totalArrow = gap !== undefined ? gap : 1.35;
  for (let i = 0; i < n; i++) {
    const bx = x + i * (boxW + totalArrow);
    slide.addShape(pres.ShapeType.roundRect, {
      x: bx, y, w: boxW, h: boxH, rectRadius: 0.1,
      fill: { color: boxColor }, line: { type: "none" },
      shadow: { type: "outer", color: "1A1A2E", opacity: 0.25, blur: 6, offset: 2, angle: 90 },
    });
    slide.addText(units[i], {
      x: bx, y, w: boxW, h: boxH, align: "center", valign: "middle",
      fontFace: FONT_HEAD, bold: true, fontSize: 24, color: textColor,
    });
    if (i < n - 1) {
      const ax = bx + boxW;
      const aw = totalArrow;
      const midY = y + boxH / 2;
      // forward arrow (multiply) above
      slide.addShape(pres.ShapeType.rightArrow, {
        x: ax + 0.08, y: midY - 0.42, w: aw - 0.16, h: 0.22,
        fill: { color: GOLD }, line: { type: "none" },
      });
      slide.addText(`×${factors[i]}`, {
        x: ax, y: midY - 0.72, w: aw, h: 0.28, align: "center",
        fontFace: FONT_BODY, bold: true, fontSize: 13, color: NAVY,
      });
      // backward arrow (divide) below
      slide.addShape(pres.ShapeType.leftArrow, {
        x: ax + 0.08, y: midY + 0.2, w: aw - 0.16, h: 0.22,
        fill: { color: "9FB8C4" }, line: { type: "none" },
      });
      slide.addText(`÷${factors[i]}`, {
        x: ax, y: midY + 0.44, w: aw, h: 0.28, align: "center",
        fontFace: FONT_BODY, bold: true, fontSize: 13, color: MUTED,
      });
    }
  }
}

function card(slide, { x, y, w, h, fill = TINT, radius = 0.12 }) {
  slide.addShape(pres.ShapeType.roundRect, {
    x, y, w, h, rectRadius: radius, fill: { color: fill }, line: { type: "none" },
  });
}

function bullets(slide, items, opts) {
  slide.addText(
    items.map((t, i) => ({ text: t, options: { bullet: { code: "25CF", indent: 18 }, breakLine: i !== items.length - 1, paraSpaceAfter: 10 } })),
    Object.assign({ fontFace: FONT_BODY, fontSize: 15, color: NAVY, valign: "top" }, opts)
  );
}

// =====================================================================
// SLIDE 1 — TITLE
// =====================================================================
{
  const s = bgSlide(true);
  // decorative ruler tick marks along bottom
  for (let i = 0; i < 24; i++) {
    const tx = i * (PW / 24);
    const th = i % 4 === 0 ? 0.3 : 0.16;
    s.addShape(pres.ShapeType.rect, { x: tx, y: PH - th, w: 0.03, h: th, fill: { color: "3A4482" }, line: { type: "none" } });
  }
  iconCircle(s, { x: PW / 2 - 0.55, y: 1.15, d: 1.1, icon: "ruler.png", bg: GOLD, pad: 0.26 });
  s.addText("CONVERTING UNITS OF MEASUREMENT", {
    x: 0.8, y: 2.55, w: PW - 1.6, h: 1.1, align: "center", fontFace: FONT_HEAD, bold: true,
    fontSize: 40, color: WHITE,
  });
  s.addText("Length • Mass • Capacity • Area • Volume", {
    x: 0.8, y: 3.62, w: PW - 1.6, h: 0.5, align: "center", fontFace: FONT_BODY, fontSize: 18, color: "CADCFC",
  });
  card(s, { x: PW / 2 - 2.6, y: 4.35, w: 5.2, h: 0.62, fill: "2C3670" });
  s.addText("YEAR 7 MATHEMATICS  –  AUSTRALIAN CURRICULUM", {
    x: PW / 2 - 2.6, y: 4.35, w: 5.2, h: 0.62, align: "center", valign: "middle",
    fontFace: FONT_BODY, bold: true, fontSize: 13, color: GOLD, charSpacing: 1,
  });
  s.addNotes(
    "Welcome back, everyone! Today we're building one of the most useful skills in all of maths and " +
    "science: converting units of measurement. By the end of this video, you'll be able to confidently " +
    "switch between millimetres and kilometres, grams and kilograms, millilitres and litres – and even " +
    "square and cubic units. Let's get started."
  );
  footer(s, "YEAR 7 MEASUREMENT", true);
}

// =====================================================================
// SLIDE 2 — LEARNING GOALS
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Learning Intentions", title: "What You'll Be Able To Do", icon: "target.png" });

  const goals = [
    "Convert between metric units of length (km, m, cm, mm)",
    "Convert between metric units of mass (kg, g, mg)",
    "Convert between metric units of capacity (kL, L, mL)",
    "Convert between units of area (cm² ↔ m²) and volume (cm³ ↔ m³)",
    "Choose sensible units and spot unit-conversion errors",
  ];
  const cardX = 0.6, cardY = 1.75, cardW = 7.6, cardH = 4.9;
  card(s, { x: cardX, y: cardY, w: cardW, h: cardH });
  goals.forEach((g, i) => {
    const gy = cardY + 0.35 + i * 0.92;
    s.addShape(pres.ShapeType.ellipse, { x: cardX + 0.4, y: gy, w: 0.4, h: 0.4, fill: { color: DEEPBLUE }, line: { type: "none" } });
    s.addText(String(i + 1), { x: cardX + 0.4, y: gy, w: 0.4, h: 0.4, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 14, color: WHITE });
    s.addText(g, { x: cardX + 1.0, y: gy - 0.08, w: cardW - 1.4, h: 0.7, fontFace: FONT_BODY, fontSize: 14.5, color: NAVY, valign: "middle" });
  });

  const panelX = 8.5, panelY = 1.75, panelW = 4.23, panelH = 4.9;
  card(s, { x: panelX, y: panelY, w: panelW, h: panelH, fill: NAVY });
  s.addText("CURRICULUM LINKS", { x: panelX + 0.35, y: panelY + 0.3, w: panelW - 0.7, h: 0.35, fontFace: FONT_BODY, bold: true, fontSize: 13, color: GOLD, charSpacing: 1.5 });
  const links = [
    { code: "AC9M6M01", d: "Foundation: converting common metric units – today's quick revision" },
    { code: "AC9M7M01", d: "Area of rectangles, triangles & parallelograms – needs matching units" },
    { code: "AC9M7M02", d: "Volume of right prisms – needs matching cubic units" },
  ];
  links.forEach((l, i) => {
    const ly = panelY + 0.85 + i * 1.3;
    s.addText(l.code, { x: panelX + 0.35, y: ly, w: panelW - 0.7, h: 0.32, fontFace: FONT_BODY, bold: true, fontSize: 15, color: WHITE });
    s.addText(l.d, { x: panelX + 0.35, y: ly + 0.34, w: panelW - 0.7, h: 0.85, fontFace: FONT_BODY, fontSize: 11.5, color: "CADCFC" });
  });
  footer(s);
  s.addNotes(
    "Here's what we're aiming for. This lesson revises the metric conversions you met back in Year 6 – " +
    "that's curriculum code AC9M6M01 – and then extends them to area and volume, which you need for " +
    "AC9M7M01 and AC9M7M02 later this term. Unit conversion isn't a stand-alone trick – it's the skill " +
    "that makes every area, volume and capacity problem actually work."
  );
}

// =====================================================================
// SLIDE 3 — HOOK / REAL WORLD PROBLEM
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Why It Matters", title: "Getting It Wrong Can Cost You", icon: "lightbulb.png" });

  const rows = [
    { icon: "ruler.png", h: "Construction", t: "A builder orders 2000 mm of framing timber. The invoice lists 2 m. Is that the right amount, or did someone make an error?" },
    { icon: "tint.png", h: "Medicine", t: "A nurse must give a patient 500 mL of fluid, but the pump is programmed in litres. Enter the wrong number and the dose is out by 1000×." },
    { icon: "flag.png", h: "Sport & Science", t: "A 400 m race, a 5 km fun run, a rocket burning fuel measured in kilolitres — every result depends on converting correctly." },
  ];
  const startY = 1.85;
  rows.forEach((r, i) => {
    const ry = startY + i * 1.62;
    card(s, { x: 0.6, y: ry, w: 12.1, h: 1.4, fill: i % 2 === 0 ? TINT : TINT2 });
    iconCircle(s, { x: 0.95, y: ry + 0.34, d: 0.72, icon: r.icon, bg: DEEPBLUE });
    s.addText(r.h, { x: 1.95, y: ry + 0.14, w: 3, h: 0.4, fontFace: FONT_HEAD, bold: true, fontSize: 16, color: NAVY });
    s.addText(r.t, { x: 1.95, y: ry + 0.5, w: 10.4, h: 0.8, fontFace: FONT_BODY, fontSize: 13.5, color: NAVY, valign: "top" });
  });
  footer(s);
  s.addNotes(
    "Here's the thing about units: get them wrong, and the consequences are real. A construction order that's " +
    "out by a factor of ten wastes materials and money. A medicine dose that's out by a factor of a thousand can " +
    "be dangerous. Even in sport and science, results only make sense when everyone's using — and converting — " +
    "units the same way. That's exactly what we're mastering today."
  );
}

// =====================================================================
// SLIDE 4 — METRIC SYSTEM OVERVIEW
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "The Big Idea", title: "The Metric System Is Base-10", icon: "grid.png" });

  s.addText(
    "The metric system is built entirely on powers of ten. Moving between units is always ×10, ×100, ×1000 " +
    "(or the reverse: ÷10, ÷100, ÷1000) — the same skill as shifting a decimal point.",
    { x: 0.6, y: 1.7, w: 12.1, h: 0.7, fontFace: FONT_BODY, fontSize: 15, color: NAVY }
  );

  const cols = [
    { icon: "ruler.png", title: "Length", units: "km  →  m  →  cm  →  mm" },
    { icon: "weight.png", title: "Mass", units: "kg  →  g  →  mg" },
    { icon: "tint.png", title: "Capacity", units: "kL  →  L  →  mL" },
  ];
  const cw = 3.85, gap = 0.3, startX = 0.6, cy = 2.65, ch = 2.2;
  cols.forEach((c, i) => {
    const cx = startX + i * (cw + gap);
    card(s, { x: cx, y: cy, w: cw, h: ch, fill: TINT });
    iconCircle(s, { x: cx + cw / 2 - 0.36, y: cy + 0.28, d: 0.72, icon: c.icon, bg: TEAL });
    s.addText(c.title, { x: cx, y: cy + 1.12, w: cw, h: 0.4, align: "center", fontFace: FONT_HEAD, bold: true, fontSize: 18, color: NAVY });
    s.addText(c.units, { x: cx + 0.15, y: cy + 1.55, w: cw - 0.3, h: 0.5, align: "center", fontFace: FONT_BODY, bold: true, fontSize: 14.5, color: DEEPBLUE });
  });

  card(s, { x: 0.6, y: 5.15, w: 12.1, h: 1.4, fill: NAVY });
  s.addText("THE RULE OF THUMB", { x: 0.95, y: 5.35, w: 5, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: GOLD, charSpacing: 1.5 });
  s.addText(
    "Bigger unit → smaller unit:  MULTIPLY.        Smaller unit → bigger unit:  DIVIDE.",
    { x: 0.95, y: 5.68, w: 11.4, h: 0.75, fontFace: FONT_BODY, bold: true, fontSize: 18, color: WHITE }
  );
  footer(s);
  s.addNotes(
    "The metric system was designed to make this easy — everything is connected by powers of ten. Length runs " +
    "kilometres, metres, centimetres, millimetres. Mass runs kilograms, grams, milligrams. Capacity runs " +
    "kilolitres, litres, millilitres. And there's one rule that covers every single conversion: going from a " +
    "bigger unit to a smaller unit, you multiply, because you need more of the smaller units to describe the " +
    "same amount. Going from a smaller unit to a bigger one, you divide."
  );
}

// =====================================================================
// SLIDE 5 — LENGTH LADDER
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Step 1 · Length", title: "Kilometres to Millimetres", icon: "ruler.png" });
  drawLadder(s, { x: 0.75, y: 2.35, units: ["km", "m", "cm", "mm"], factors: [1000, 100, 10], boxW: 1.85, gap: 1.55, boxColor: DEEPBLUE });
  card(s, { x: 0.6, y: 4.55, w: 12.1, h: 1.9, fill: TINT });
  bullets(s, [
    "1 km = 1000 m       1 m = 100 cm       1 cm = 10 mm",
    "Moving right (big → small) — multiply by the factor above the arrow",
    "Moving left (small → big) — divide by the factor below the arrow",
  ], { x: 0.95, y: 4.8, w: 11.4, h: 1.5 });
  footer(s);
  s.addNotes(
    "Let's put length on the ladder. A kilometre splits into a thousand metres. A metre splits into a hundred " +
    "centimetres. A centimetre splits into ten millimetres. Notice the gold arrows pointing right — those are " +
    "your multiply steps — and the grey arrows pointing left — those are your divide steps. Once you know this " +
    "ladder, every length conversion is just picking the right arrows."
  );
}

// =====================================================================
// SLIDE 6 — WORKED EXAMPLE: LENGTH
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Worked Example", title: "Length in Action", icon: "ruler.png" });

  function workedCard(x, y, w, h, label, question, steps, answer) {
    card(s, { x, y, w, h, fill: TINT });
    s.addText(label, { x: x + 0.35, y: y + 0.22, w: w - 0.6, h: 0.32, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
    s.addText(question, { x: x + 0.35, y: y + 0.55, w: w - 0.6, h: 0.5, fontFace: FONT_HEAD, bold: true, fontSize: 16, color: NAVY });
    s.addText(steps, { x: x + 0.35, y: y + 1.1, w: w - 0.6, h: h - 1.7, fontFace: FONT_BODY, fontSize: 13.5, color: NAVY });
    card(s, { x: x + 0.35, y: y + h - 0.62, w: w - 0.7, h: 0.42, fill: DEEPBLUE });
    s.addText(answer, { x: x + 0.35, y: y + h - 0.62, w: w - 0.7, h: 0.42, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 15, color: WHITE });
  }

  workedCard(0.6, 1.85, 5.95, 4.85, "EXAMPLE A · BIG → SMALL",
    "Convert 4.5 km to metres",
    "km → m is one step right on the ladder, so we multiply by 1000.\n\n4.5 × 1000 = 4500\n\n(Shift the decimal point 3 places right.)",
    "4.5 km = 4500 m");

  workedCard(6.78, 1.85, 5.95, 4.85, "EXAMPLE B · SMALL → BIG",
    "Convert 250 cm to metres",
    "cm → m is one step left on the ladder, so we divide by 100.\n\n250 ÷ 100 = 2.5\n\n(Shift the decimal point 2 places left.)",
    "250 cm = 2.5 m");

  footer(s);
  s.addNotes(
    "Let's try two real conversions. First, 4.5 kilometres to metres — kilometres to metres is one step to the " +
    "right on our ladder, so we multiply by 1000, giving 4500 metres. Second, 250 centimetres to metres — that's " +
    "one step to the left, so we divide by 100, giving 2.5 metres. Notice both times we're really just moving " +
    "the decimal point the matching number of places."
  );
}

// =====================================================================
// SLIDE 7 — MASS
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Step 2 · Mass", title: "Kilograms to Milligrams", icon: "weight.png" });
  drawLadder(s, { x: 2.0, y: 2.2, units: ["kg", "g", "mg"], factors: [1000, 1000], boxW: 2.0, gap: 2.3, boxColor: TEAL });

  card(s, { x: 0.6, y: 4.3, w: 12.1, h: 2.15, fill: TINT });
  s.addText("WORKED EXAMPLE", { x: 0.95, y: 4.5, w: 6, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
  s.addText("A vet prescribes 0.5 g of medicine per kilogram of body weight for a 20 kg dog. The dose\nsyringe is marked in milligrams (mg). How many mg total?", {
    x: 0.95, y: 4.82, w: 11.4, h: 0.85, fontFace: FONT_BODY, fontSize: 14, color: NAVY,
  });
  s.addText([
    { text: "Total dose = 0.5 g × 20 = 10 g.   ", options: { bold: false } },
    { text: "Convert g → mg: multiply by 1000.   10 × 1000 = ", options: { bold: false } },
    { text: "10 000 mg", options: { bold: true, color: DEEPBLUE } },
  ], { x: 0.95, y: 5.6, w: 11.4, h: 0.7, fontFace: FONT_BODY, fontSize: 14.5, color: NAVY });
  footer(s);
  s.addNotes(
    "Mass works exactly the same way, just with two steps instead of three: kilograms to grams is times 1000, " +
    "grams to milligrams is another times 1000. Let's use that vet scenario from earlier — 0.5 grams per " +
    "kilogram for a 20 kilogram dog is 10 grams total. Converting grams to milligrams, we multiply by 1000, " +
    "giving 10 thousand milligrams. That's the number the nurse or vet actually needs to set on the syringe."
  );
}

// =====================================================================
// SLIDE 8 — CAPACITY
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Step 3 · Capacity", title: "Kilolitres to Millilitres", icon: "tint.png" });
  drawLadder(s, { x: 2.0, y: 2.2, units: ["kL", "L", "mL"], factors: [1000, 1000], boxW: 2.0, gap: 2.3, boxColor: DEEPBLUE });

  card(s, { x: 0.6, y: 4.3, w: 12.1, h: 2.15, fill: TINT });
  s.addText("WORKED EXAMPLE", { x: 0.95, y: 4.5, w: 6, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
  s.addText("A backyard pool holds 8.2 kL of water. The pool pump display only shows litres.\nHow many litres is that?", {
    x: 0.95, y: 4.82, w: 11.4, h: 0.85, fontFace: FONT_BODY, fontSize: 14, color: NAVY,
  });
  s.addText([
    { text: "kL → L is one step right: multiply by 1000.   8.2 × 1000 = ", options: {} },
    { text: "8200 L", options: { bold: true, color: DEEPBLUE } },
  ], { x: 0.95, y: 5.6, w: 11.4, h: 0.7, fontFace: FONT_BODY, fontSize: 14.5, color: NAVY });
  footer(s);
  s.addNotes(
    "Capacity follows the identical pattern — kilolitres, litres, millilitres, each step a factor of 1000. A " +
    "backyard pool holding 8.2 kilolitres: multiply by 1000 to get litres, and that's 8200 litres on the pump " +
    "display. Same ladder, same rule, different unit."
  );
}

// =====================================================================
// SLIDE 9 — COMMON MISTAKES
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Watch Out", title: "Common Mistakes", icon: "alert.png", iconBg: RED });

  const mistakes = [
    { wrong: "Multiplying when going small → big (or dividing the other way)", right: "Ask: is the new unit bigger or smaller? Bigger unit needs a SMALLER number." },
    { wrong: "Shifting the decimal point the wrong number of places", right: "Count the zeros in the conversion factor — that's exactly how many places to shift." },
    { wrong: "Adding or subtracting lengths, masses or capacities in different units", right: "Convert everything to the SAME unit first, then calculate." },
  ];
  const startY = 1.85;
  mistakes.forEach((m, i) => {
    const ry = startY + i * 1.62;
    card(s, { x: 0.6, y: ry, w: 5.95, h: 1.4, fill: "FBEAE7" });
    iconCircle(s, { x: 0.85, y: ry + 0.34, d: 0.72, icon: "times.png", bg: RED });
    s.addText(m.wrong, { x: 1.75, y: ry + 0.16, w: 4.6, h: 1.1, fontFace: FONT_BODY, fontSize: 12.5, color: NAVY, valign: "middle" });

    card(s, { x: 6.78, y: ry, w: 5.95, h: 1.4, fill: "E7F3EC" });
    iconCircle(s, { x: 7.03, y: ry + 0.34, d: 0.72, icon: "check.png", bg: GREEN });
    s.addText(m.right, { x: 7.93, y: ry + 0.16, w: 4.6, h: 1.1, fontFace: FONT_BODY, fontSize: 12.5, color: NAVY, valign: "middle" });
  });
  footer(s);
  s.addNotes(
    "Before we move on, let's flag the three mistakes that trip students up most. One: multiplying and dividing " +
    "the wrong way around — always check whether your new unit is bigger or smaller. Two: shifting the decimal " +
    "point the wrong number of places — the number of zeros in your conversion factor tells you exactly how far " +
    "to shift. And three: trying to add or subtract measurements in different units without converting first. " +
    "Always get everything into the same unit before you calculate."
  );
}

// =====================================================================
// SLIDE 10 — BRIDGE TO AREA & VOLUME
// =====================================================================
{
  const s = bgSlide(true);
  iconCircle(s, { x: PW / 2 - 0.5, y: 0.85, d: 1.0, icon: "expand.png", bg: GOLD, pad: 0.24 });
  s.addText("NOW LET'S GO 2D & 3D", { x: 0.8, y: 2.05, w: PW - 1.6, h: 0.4, align: "center", fontFace: FONT_BODY, bold: true, fontSize: 14, color: GOLD, charSpacing: 2 });
  s.addText("Converting Area & Volume Units", { x: 0.8, y: 2.45, w: PW - 1.6, h: 0.8, align: "center", fontFace: FONT_HEAD, bold: true, fontSize: 32, color: WHITE });
  s.addText(
    "Length conversions move a line. Area conversions move a flat shape — so the conversion factor gets " +
    "squared. Volume conversions move a solid — so the factor gets cubed. This is exactly what you'll need " +
    "for area and volume formulas in AC9M7M01 and AC9M7M02.",
    { x: 1.6, y: 3.5, w: PW - 3.2, h: 1.3, align: "center", fontFace: FONT_BODY, fontSize: 15.5, color: "CADCFC" }
  );
  const chips = [
    { t: "LENGTH", f: "× 100  (linear)" },
    { t: "AREA", f: "× 100² = × 10 000" },
    { t: "VOLUME", f: "× 100³ = × 1 000 000" },
  ];
  const cw = 3.6, gap = 0.35, sx = (PW - (cw * 3 + gap * 2)) / 2, cy = 5.1;
  chips.forEach((c, i) => {
    const cx = sx + i * (cw + gap);
    card(s, { x: cx, y: cy, w: cw, h: 1.5, fill: "2C3670" });
    s.addText(c.t, { x: cx, y: cy + 0.22, w: cw, h: 0.35, align: "center", fontFace: FONT_BODY, bold: true, fontSize: 13, color: GOLD, charSpacing: 1.5 });
    s.addText(c.f, { x: cx, y: cy + 0.6, w: cw, h: 0.6, align: "center", fontFace: FONT_HEAD, bold: true, fontSize: 18, color: WHITE });
  });
  footer(s, "YEAR 7 MEASUREMENT", true);
  s.addNotes(
    "So far we've only converted lengths — one dimension. But area is two dimensions, and volume is three. " +
    "That changes the maths: when you convert a length by a factor, area converts by that factor squared, and " +
    "volume converts by that factor cubed. For example, since 1 m = 100 cm, area converts by 100 squared — ten " +
    "thousand — and volume converts by 100 cubed — one million. Let's see why."
  );
}

// =====================================================================
// SLIDE 11 — AREA CONVERSION
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Step 4 · Area", title: "Square Centimetres ↔ Square Metres", icon: "square.png" });

  // left: grid visual explanation
  card(s, { x: 0.6, y: 1.85, w: 5.6, h: 4.85, fill: TINT });
  s.addText("WHY THE FACTOR IS SQUARED", { x: 0.9, y: 2.05, w: 5, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
  s.addText("A 1 m × 1 m square has sides of 100 cm. It's filled by a 100 × 100 grid of 1 cm² squares:", {
    x: 0.9, y: 2.4, w: 5, h: 0.75, fontFace: FONT_BODY, fontSize: 13, color: NAVY,
  });
  // mini grid 8x8 representative
  const gN = 9, gx0 = 0.9, gy0 = 3.25, gcell = 0.185;
  for (let r = 0; r < gN; r++) {
    for (let c = 0; c < gN; c++) {
      s.addShape(pres.ShapeType.rect, {
        x: gx0 + c * gcell, y: gy0 + r * gcell, w: gcell - 0.015, h: gcell - 0.015,
        fill: { color: (r + c) % 2 === 0 ? DEEPBLUE : TEAL }, line: { type: "none" },
      });
    }
  }
  s.addText("… a 100 × 100 grid = 10 000 tiny squares", { x: 0.9, y: gy0 + gN * gcell + 0.12, w: 4.9, h: 0.4, fontFace: FONT_BODY, italic: true, fontSize: 12, color: MUTED });
  s.addText([
    { text: "1 m² = 100 × 100 = ", options: {} },
    { text: "10 000 cm²", options: { bold: true, color: DEEPBLUE } },
  ], { x: 0.9, y: gy0 + gN * gcell + 0.55, w: 4.9, h: 0.4, fontFace: FONT_BODY, fontSize: 15, color: NAVY });

  // right: worked example
  card(s, { x: 6.4, y: 1.85, w: 6.33, h: 4.85, fill: NAVY });
  s.addText("WORKED EXAMPLE", { x: 6.7, y: 2.1, w: 5.7, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: GOLD, charSpacing: 1 });
  s.addText("Convert 3.2 m² to cm²", { x: 6.7, y: 2.45, w: 5.7, h: 0.5, fontFace: FONT_HEAD, bold: true, fontSize: 19, color: WHITE });
  s.addText(
    "m² → cm² : multiply by 10 000\n(because 100² = 10 000)\n\n3.2 × 10 000 = 32 000",
    { x: 6.7, y: 3.1, w: 5.7, h: 1.6, fontFace: FONT_BODY, fontSize: 15, color: "CADCFC" }
  );
  card(s, { x: 6.7, y: 4.85, w: 5.7, h: 0.6, fill: GOLD });
  s.addText("3.2 m² = 32 000 cm²", { x: 6.7, y: 4.85, w: 5.7, h: 0.6, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 17, color: NAVY });
  s.addText("Going the other way (cm² → m²), divide by 10 000.", { x: 6.7, y: 5.6, w: 5.7, h: 0.5, fontFace: FONT_BODY, italic: true, fontSize: 12.5, color: "9AA6D1" });
  footer(s);
  s.addNotes(
    "Picture a square metre. Its sides are 100 centimetres long, so it's covered by a 100 by 100 grid of one " +
    "centimetre squares — that's 10 thousand of them. So 1 square metre equals 10 thousand square centimetres, " +
    "not 100. To convert 3.2 square metres to square centimetres, we multiply by 10 thousand, giving 32 thousand " +
    "square centimetres. Going the other way, from square centimetres to square metres, we divide by 10 thousand."
  );
}

// =====================================================================
// SLIDE 12 — VOLUME / CAPACITY CONVERSION
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Step 5 · Volume", title: "Cubic Centimetres, Cubic Metres & Litres", icon: "cube.png" });

  card(s, { x: 0.6, y: 1.85, w: 5.6, h: 4.85, fill: TINT });
  s.addText("WHY THE FACTOR IS CUBED", { x: 0.9, y: 2.05, w: 5, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
  s.addText(
    "A 1 m cube has edges of 100 cm, so it's packed with a 100 × 100 × 100 stack of 1 cm³ cubes:",
    { x: 0.9, y: 2.4, w: 4.9, h: 0.75, fontFace: FONT_BODY, fontSize: 13, color: NAVY }
  );
  s.addText("1 m³ = 100 × 100 × 100 =", { x: 0.9, y: 3.35, w: 4.9, h: 0.4, fontFace: FONT_BODY, fontSize: 15, color: NAVY });
  card(s, { x: 0.9, y: 3.8, w: 4.6, h: 0.65, fill: DEEPBLUE });
  s.addText("1 000 000 cm³", { x: 0.9, y: 3.8, w: 4.6, h: 0.65, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 19, color: WHITE });

  s.addText("HANDY BONUS FACT", { x: 0.9, y: 4.75, w: 4.9, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: TEAL, charSpacing: 1 });
  s.addText([
    { text: "1 cm³ = 1 mL          ", options: { bold: true, color: DEEPBLUE } },
    { text: "and", options: {} },
    { text: "          1000 cm³ = 1 L", options: { bold: true, color: DEEPBLUE } },
  ], { x: 0.9, y: 5.1, w: 4.9, h: 0.4, fontFace: FONT_BODY, fontSize: 13 });
  s.addText("This links volume directly to capacity — no separate rule needed!", { x: 0.9, y: 5.55, w: 4.9, h: 0.7, fontFace: FONT_BODY, italic: true, fontSize: 12, color: MUTED });

  card(s, { x: 6.4, y: 1.85, w: 6.33, h: 4.85, fill: NAVY });
  s.addText("WORKED EXAMPLE", { x: 6.7, y: 2.1, w: 5.7, h: 0.3, fontFace: FONT_BODY, bold: true, fontSize: 12, color: GOLD, charSpacing: 1 });
  s.addText("Convert 2500 cm³ to litres", { x: 6.7, y: 2.45, w: 5.7, h: 0.5, fontFace: FONT_HEAD, bold: true, fontSize: 19, color: WHITE });
  s.addText(
    "Step 1:  cm³ → mL  is a 1-to-1 match\n2500 cm³ = 2500 mL\n\nStep 2:  mL → L : divide by 1000\n2500 ÷ 1000 = 2.5",
    { x: 6.7, y: 3.1, w: 5.7, h: 1.7, fontFace: FONT_BODY, fontSize: 15, color: "CADCFC" }
  );
  card(s, { x: 6.7, y: 4.85, w: 5.7, h: 0.6, fill: GOLD });
  s.addText("2500 cm³ = 2.5 L", { x: 6.7, y: 4.85, w: 5.7, h: 0.6, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 17, color: NAVY });
  s.addText("m³ → cm³ : multiply by 1 000 000 (the reverse: divide)", { x: 6.7, y: 5.6, w: 5.7, h: 0.5, fontFace: FONT_BODY, italic: true, fontSize: 12.5, color: "9AA6D1" });
  footer(s);
  s.addNotes(
    "Volume takes it one dimension further. A cubic metre has edges of 100 centimetres in every direction, so " +
    "it's packed with 100 times 100 times 100 — one million — cubic centimetres. Here's a brilliant shortcut: " +
    "one cubic centimetre is exactly equal to one millilitre. So to convert 2500 cubic centimetres to litres, " +
    "first swap to millilitres for free — 2500 mL — then divide by 1000 to get 2.5 litres. That link between " +
    "volume and capacity will save you constantly."
  );
}

// =====================================================================
// SLIDE 13 — CHEAT SHEET RECAP
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Recap", title: "Your Conversion Cheat Sheet", icon: "table.png" });

  const rows = [
    ["Length", "km → m → cm → mm", "× 1000, × 100, × 10"],
    ["Mass", "kg → g → mg", "× 1000, × 1000"],
    ["Capacity", "kL → L → mL", "× 1000, × 1000"],
    ["Area", "m² → cm²", "× 10 000  (100²)"],
    ["Volume", "m³ → cm³", "× 1 000 000  (100³)"],
    ["Volume ↔ Capacity", "cm³ = mL,  1000 cm³ = 1 L", "1-to-1, then ÷ 1000"],
  ];
  const tx = 0.6, ty = 1.85, tw = 12.1, rh = 0.75;
  const colW = [3.1, 5.0, 4.0];
  // header row
  card(s, { x: tx, y: ty, w: tw, h: rh, fill: NAVY });
  const heads = ["QUANTITY", "PATH", "FACTOR (BIG → SMALL)"];
  let cx = tx;
  heads.forEach((h, i) => {
    s.addText(h, { x: cx + 0.25, y: ty, w: colW[i] - 0.3, h: rh, valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 12, color: GOLD, charSpacing: 1 });
    cx += colW[i];
  });
  rows.forEach((r, i) => {
    const ry = ty + rh * (i + 1);
    card(s, { x: tx, y: ry, w: tw, h: rh, fill: i % 2 === 0 ? TINT : TINT2 });
    let cx2 = tx;
    r.forEach((val, j) => {
      s.addText(val, {
        x: cx2 + 0.25, y: ry, w: colW[j] - 0.3, h: rh, valign: "middle",
        fontFace: FONT_BODY, bold: j === 0, fontSize: 13.5, color: j === 0 ? DEEPBLUE : NAVY,
      });
      cx2 += colW[j];
    });
  });
  footer(s);
  s.addNotes(
    "Here's everything on one page. Length steps by 10s and 100s. Mass and capacity step by 1000s. Area steps " +
    "by 10 thousand, and volume by one million, because we're squaring or cubing the linear factor. And volume " +
    "connects to capacity through that one-to-one link between cubic centimetres and millilitres. Pause here " +
    "and take a photo of this slide if you want a reference for your workbook."
  );
}

// =====================================================================
// SLIDE 14 — PAUSE & PRACTICE
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Your Turn", title: "Pause the Video & Try These", icon: "clipboard.png" });

  const qs = [
    "1.   Convert 6.3 m to centimetres.",
    "2.   Convert 45 000 mg to grams.",
    "3.   A garden bed is 2.5 m². What is its area in cm²?",
  ];
  card(s, { x: 0.6, y: 1.9, w: 12.1, h: 3.6, fill: TINT });
  qs.forEach((q, i) => {
    s.addText(q, { x: 1.0, y: 2.25 + i * 1.05, w: 11.3, h: 0.8, fontFace: FONT_HEAD, fontSize: 20, color: NAVY, valign: "middle" });
  });
  card(s, { x: 0.6, y: 5.75, w: 12.1, h: 0.85, fill: GOLD });
  s.addText("Pause now — write your answers before you press play again.", {
    x: 0.6, y: 5.75, w: 12.1, h: 0.85, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 15, color: NAVY,
  });
  footer(s);
  s.addNotes(
    "Time to try it yourself. Pause the video now and answer these three questions in your workbook: convert 6.3 " +
    "metres to centimetres; convert 45 thousand milligrams to grams; and find the area of a 2.5 square metre " +
    "garden bed in square centimetres. Take your time — press play again when you're ready to check your answers."
  );
}

// =====================================================================
// SLIDE 15 — ANSWERS REVEAL
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Check Yourself", title: "Answers", icon: "check.png", iconBg: GREEN });

  const ans = [
    ["6.3 m to cm", "6.3 × 100", "630 cm"],
    ["45 000 mg to g", "45 000 ÷ 1000", "45 g"],
    ["2.5 m² to cm²", "2.5 × 10 000", "25 000 cm²"],
  ];
  const ty = 1.95, rh = 1.55, tx = 0.6, tw = 12.1;
  ans.forEach((a, i) => {
    const ry = ty + i * (rh + 0.15);
    card(s, { x: tx, y: ry, w: tw, h: rh, fill: i % 2 === 0 ? TINT : TINT2 });
    iconCircle(s, { x: tx + 0.3, y: ry + rh / 2 - 0.36, d: 0.72, icon: "check.png", bg: GREEN });
    s.addText(a[0], { x: tx + 1.3, y: ry + 0.2, w: 4.2, h: rh - 0.4, valign: "middle", fontFace: FONT_HEAD, bold: true, fontSize: 16, color: NAVY });
    s.addText(a[1], { x: tx + 5.6, y: ry + 0.2, w: 3.4, h: rh - 0.4, valign: "middle", fontFace: FONT_BODY, fontSize: 14, color: MUTED });
    card(s, { x: tx + 9.15, y: ry + rh / 2 - 0.35, w: 2.6, h: 0.7, fill: DEEPBLUE });
    s.addText(a[2], { x: tx + 9.15, y: ry + rh / 2 - 0.35, w: 2.6, h: 0.7, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 15, color: WHITE });
  });
  footer(s);
  s.addNotes(
    "Let's check. 6.3 metres times 100 is 630 centimetres. 45 thousand milligrams divided by 1000 is 45 grams. " +
    "And 2.5 square metres times 10 thousand is 25 thousand square centimetres. If you got all three, excellent " +
    "work — you've got this. If not, rewind and revisit that ladder before we continue."
  );
}

// =====================================================================
// SLIDE 16 — QUIZ
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Formative Quiz", title: "Test Yourself — 5 Questions", icon: "question.png" });

  const qs = [
    "1.  How many millimetres are in 7.8 cm?",
    "2.  Convert 3200 g to kilograms.",
    "3.  A drink bottle holds 750 mL. How many litres is that?",
    "4.  A tile is 400 cm². What is its area in m²?",
    "5.  A shipping box has a volume of 0.03 m³. Convert this to cm³.",
  ];
  card(s, { x: 0.6, y: 1.85, w: 12.1, h: 5.0, fill: TINT });
  qs.forEach((q, i) => {
    s.addText(q, { x: 1.0, y: 2.1 + i * 0.9, w: 11.3, h: 0.7, fontFace: FONT_BODY, fontSize: 16, color: NAVY, valign: "middle" });
  });
  footer(s);
  s.addNotes(
    "Now for a short quiz to check your understanding — five questions, covering everything from today: " +
    "millimetres and centimetres, grams and kilograms, millilitres and litres, and square and cubic units. " +
    "Pause and write down your answers, then press play for the answer key."
  );
}

// =====================================================================
// SLIDE 17 — QUIZ ANSWER KEY
// =====================================================================
{
  const s = bgSlide(false);
  header(s, { kicker: "Formative Quiz", title: "Answer Key", icon: "check.png", iconBg: GREEN });

  const ans = [
    ["1", "7.8 cm → mm", "78 mm"],
    ["2", "3200 g → kg", "3.2 kg"],
    ["3", "750 mL → L", "0.75 L"],
    ["4", "400 cm² → m²", "0.04 m²"],
    ["5", "0.03 m³ → cm³", "30 000 cm³"],
  ];
  const tx = 0.6, ty = 1.85, tw = 12.1, rh = 0.88;
  ans.forEach((a, i) => {
    const ry = ty + i * rh;
    card(s, { x: tx, y: ry, w: tw, h: rh - 0.1, fill: i % 2 === 0 ? TINT : TINT2 });
    s.addShape(pres.ShapeType.ellipse, { x: tx + 0.25, y: ry + (rh - 0.1) / 2 - 0.27, w: 0.54, h: 0.54, fill: { color: DEEPBLUE }, line: { type: "none" } });
    s.addText(a[0], { x: tx + 0.25, y: ry + (rh - 0.1) / 2 - 0.27, w: 0.54, h: 0.54, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 15, color: WHITE });
    s.addText(a[1], { x: tx + 1.1, y: ry, w: 6.6, h: rh - 0.1, valign: "middle", fontFace: FONT_BODY, fontSize: 15, color: NAVY });
    card(s, { x: tx + 8.9, y: ry + (rh - 0.1) / 2 - 0.28, w: 2.9, h: 0.56, fill: GREEN });
    s.addText(a[2], { x: tx + 8.9, y: ry + (rh - 0.1) / 2 - 0.28, w: 2.9, h: 0.56, align: "center", valign: "middle", fontFace: FONT_BODY, bold: true, fontSize: 14, color: WHITE });
  });
  footer(s);
  s.addNotes(
    "Here are the answers. 7.8 centimetres is 78 millimetres. 3200 grams is 3.2 kilograms. 750 millilitres is " +
    "0.75 litres. 400 square centimetres is 0.04 square metres — remember, dividing by 10 thousand for area. " +
    "And 0.03 cubic metres is 30 thousand cubic centimetres — multiplying by one million. Mark your own quiz " +
    "and see how you went."
  );
}

// =====================================================================
// SLIDE 18 — WRAP UP / OUTRO
// =====================================================================
{
  const s = bgSlide(true);
  iconCircle(s, { x: PW / 2 - 0.5, y: 0.75, d: 1.0, icon: "trophy.png", bg: GOLD, pad: 0.24 });
  s.addText("Great Work!", { x: 0.8, y: 1.95, w: PW - 1.6, h: 0.8, align: "center", fontFace: FONT_HEAD, bold: true, fontSize: 34, color: WHITE });
  s.addText("You can now convert length, mass, capacity, area and volume units with confidence.", {
    x: 1.6, y: 2.8, w: PW - 3.2, h: 0.55, align: "center", fontFace: FONT_BODY, fontSize: 15.5, color: "CADCFC",
  });

  const items = [
    "Bigger unit → smaller unit: MULTIPLY.  Smaller → bigger: DIVIDE.",
    "Area factors are squared. Volume factors are cubed.",
    "1 cm³ = 1 mL — your bridge between volume and capacity.",
  ];
  card(s, { x: 1.5, y: 3.6, w: PW - 3.0, h: 1.85, fill: "2C3670" });
  items.forEach((t, i) => {
    s.addText("•  " + t, { x: 1.9, y: 3.8 + i * 0.55, w: PW - 3.8, h: 0.5, fontFace: FONT_BODY, fontSize: 14, color: WHITE, valign: "middle" });
  });

  s.addText("NEXT LESSON: Using these conversions to calculate area & volume of composite shapes (AC9M7M01 / AC9M7M02)", {
    x: 1.0, y: 5.75, w: PW - 2.0, h: 0.5, align: "center", fontFace: FONT_BODY, italic: true, fontSize: 13, color: GOLD,
  });
  s.addText("Year 7 Mathematics · Australian Curriculum v9 · Measurement", {
    x: 1.0, y: 6.5, w: PW - 2.0, h: 0.4, align: "center", fontFace: FONT_BODY, fontSize: 11, color: "9AA6D1",
  });
  footer(s, "YEAR 7 MEASUREMENT", true);
  s.addNotes(
    "And that's a wrap! You now have the whole toolkit: the multiply-or-divide rule for length, mass and " +
    "capacity, the squared factor for area, the cubed factor for volume, and that handy link between cubic " +
    "centimetres and millilitres. Keep your cheat sheet handy — next lesson we'll put these conversions to work " +
    "calculating the area and volume of real composite shapes. See you then!"
  );
}

pres.writeFile({ fileName: path.join(__dirname, "Year7_Measurement_Unit_Conversion.pptx") }).then(() => {
  console.log("done");
});

