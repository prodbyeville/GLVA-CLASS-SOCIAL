const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const fa = require("react-icons/fa6");
const { applyTheme } = require("/root/.claude/skills/synced/63b92198-e6e3-4bd9-9548-7881d96fa224_92d39eef-c0b2-4f43-8e53-65fccc022bbd/pptx/scripts/apply_theme.js");

const ASSETS = "/tmp/claude-0/s/436209272927/scratchpad/assets";
const MEDIA = "/tmp/claude-0/s/436209272927/scratchpad/deck/up/ppt/media";
const CAR = "/home/user/GLVA-CLASS-SOCIAL/exports/GLVA-Carousels";
const OUT = process.argv[2] || "GLVA_IMC_Campaign_Pitch_Team_6.pptx";

const HEX = { navy: "0B2A47", baltic: "17619F", sky: "01B9EE", ice: "B3E9F5", green: "A6DB0C", white: "FFFFFF", tint: "EEF6F9", navy2: "1C4466", gray: "51606E" };
const THEME = {
  name: "GLVA",
  headFontFace: "Arial",
  bodyFontFace: "Arial",
  colors: {
    dk1: HEX.navy, lt1: HEX.white, dk2: HEX.baltic, lt2: HEX.tint,
    accent1: HEX.green, accent2: HEX.sky, accent3: HEX.ice, accent4: HEX.gray, accent5: HEX.navy2, accent6: HEX.baltic,
    hlink: HEX.baltic, folHlink: HEX.baltic,
  },
};

// crop an image to exactly the target aspect (cover), return pptx data string
async function photo(path, w, h, pos = "centre") {
  const pxW = Math.round(w * 200), pxH = Math.round(h * 200);
  const buf = await sharp(path).resize(pxW, pxH, { fit: "cover", position: pos }).jpeg({ quality: 86 }).toBuffer();
  return "image/jpeg;base64," + buf.toString("base64");
}
async function icon(Comp, color = "#FFFFFF") {
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(Comp, { color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "GLVA IMC Campaign Pitch";
  pres.author = "Team 6";
  const C = pres.SchemeColor;
  const W = 13.333, M = 0.6;

  // ---------- layouts ----------
  const numStyle = (color) => ({ x: W - 1.2, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color, align: "right" });
  const kicker = (color, x = M) => ({ placeholder: { options: { name: "kicker", type: "body", x, y: 0.5, w: 9, h: 0.35, fontSize: 12, bold: true, color, charSpacing: 3, margin: 0, valign: "top" }, text: "" } });
  const title = (color, x = M, w = W - 2 * M) => ({ placeholder: { options: { name: "title", type: "title", x, y: 0.88, w, h: 1.0, fontSize: 32, bold: true, color, margin: 0, valign: "top", align: "left" }, text: "" } });
  pres.defineSlideMaster({ title: "LIGHT", background: { color: C.background1 }, objects: [kicker(C.text2), title(C.text1)], slideNumber: numStyle(C.accent4) });
  pres.defineSlideMaster({ title: "DARK", background: { color: C.text1 }, objects: [kicker(C.accent1), title(C.background1)], slideNumber: numStyle(C.accent3) });
  pres.defineSlideMaster({ title: "PHOTO", background: { color: C.text1 }, objects: [], slideNumber: numStyle(C.accent3) });
  pres.defineSlideMaster({ title: "SPLIT_RIGHT", background: { color: C.background1 }, objects: [kicker(C.text2, 6.45), title(C.text1, 6.45, 6.3)], slideNumber: numStyle(C.accent4) });

  const T = (slide, text, o) => slide.addText(text, { isTextBox: true, margin: 0, valign: "top", ...o });
  const label = (slide, text, o) => T(slide, text, { fontSize: 11, bold: true, charSpacing: 3, ...o });

  // ===== 1. HOOK =====
  pres.addSection({ title: "The Hook" });
  let s = pres.addSlide({ masterName: "PHOTO", sectionTitle: "The Hook" });
  s.addImage({ data: await photo(`${ASSETS}/p12-raiders-girl.jpg`, 5.6, 7.5), x: W - 5.6, y: 0, w: 5.6, h: 7.5, altText: "A young flag football player with her hands on her head", objectName: "Hook photo" });
  label(s, "TEAM 6  ·  MKTG 228", { x: M + 0.1, y: 0.6, w: 6, h: 0.3, color: C.accent1 });
  T(s, "“", { x: M, y: 1.25, w: 1.2, h: 1.2, fontSize: 110, bold: true, color: C.accent1, objectName: "Quote mark" });
  T(s, "When you’re picked last, you’ll probably think about it for the rest of your adult life.", { x: M + 0.1, y: 2.45, w: 6.6, h: 2.3, fontSize: 34, bold: true, color: C.background1, lineSpacingMultiple: 1.05 });
  T(s, "A youth league founder, from our interview", { x: M + 0.1, y: 4.85, w: 6.4, h: 0.4, fontSize: 15, italic: true, color: C.accent3 });
  T(s, "Every kid deserves a place on the team.", { x: M + 0.1, y: 6.15, w: 6.6, h: 0.5, fontSize: 22, bold: true, color: C.accent1 });
  s.addNotes("THE HOOK (about 1 min, slides 1-2). [Presenter 1]. No brand name or logo in the first 30 seconds. Open: \"Think back to the first team you ever tried out for. Do you remember who got picked last?\" Read the quote, pause. It's from our owner interview (Owner Q5); don't name the league yet.");

  // ===== 2. CULTURAL GAP =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Hook" });
  s.addText("THE CULTURAL GAP", { placeholder: "kicker" });
  s.addText("Sports are supposed to build confidence. Too often, they break it", { placeholder: "title" });
  const gap = [
    ["01", "THE PROMISE", "Sign them up and they’ll grow", "Every team promises confidence, teamwork and grit."],
    ["02", "THE REALITY", "Tryouts at age 5", "Disorganized schedules, yelling on the sidelines, forced fees."],
    ["03", "THE BIND", "Join and risk it, or sit out", "Sitting out means more screens and less connection. So families hesitate."],
  ];
  gap.forEach(([n, l, h, b], i) => {
    const x = M + i * 4.13;
    T(s, n, { x, y: 2.3, w: 1.5, h: 0.8, fontSize: 44, bold: true, color: C.text2, objectName: `Gap number ${n}` });
    label(s, l, { x, y: 3.15, w: 3.8, h: 0.3, color: C.accent4 });
    T(s, h, { x, y: 3.48, w: 3.9, h: 0.9, fontSize: 20, bold: true, color: C.text1 });
    T(s, b, { x, y: 4.42, w: 3.7, h: 0.9, fontSize: 15, color: C.accent4 });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.45, w: W - 2 * M, h: 1.25, rectRadius: 0.12, fill: { color: C.text1 }, line: { type: "none" }, objectName: "Desire panel" });
  label(s, "WHAT PARENTS REALLY WANT", { x: M + 0.45, y: 5.72, w: 4, h: 0.3, color: C.accent1 });
  T(s, "A place where their kid belongs without having to prove it.", { x: M + 0.45, y: 6.05, w: 11, h: 0.5, fontSize: 22, bold: true, color: C.background1 });
  s.addNotes("[Presenter 1]. Walk the three columns left to right, then land on the desire at the bottom. Evidence if asked: Owner Q1 (\"so disorganized,\" \"communication was terrible\"), Owner Q4 (\"people get really competitive, and they start yelling\"), Owner Q2 ($100 volunteer check), Owner Q7 (\"doom scrolling\"). Transition: \"That gap is exactly why Greater Lehigh Valley Athletics exists.\" (First brand mention, after 30 seconds.)");

  // ===== 3. WHERE GLVA FITS =====
  pres.addSection({ title: "Brand Story" });
  s = pres.addSlide({ masterName: "SPLIT_RIGHT", sectionTitle: "Brand Story" });
  s.addImage({ data: await photo(`${ASSETS}/p15-raiders-huddle-sky.jpg`, 5.85, 7.5), x: 0, y: 0, w: 5.85, h: 7.5, altText: "A youth flag football team huddled with their coach on a sunny field", objectName: "Fit photo" });
  s.addText("WHERE GLVA FITS", { placeholder: "kicker" });
  s.addText("That gap is why GLVA exists", { placeholder: "title" });
  T(s, "Greater Lehigh Valley Athletics is a community-driven flag football and cheer organization. The sport is how kids build confidence, belonging and accountability.", { x: 6.45, y: 1.6, w: 6.2, h: 1.1, fontSize: 16, color: C.accent4, lineSpacingMultiple: 1.1 });
  const rows = [[fa.FaPeopleGroup, "No tryouts. Every kid who signs up gets a team."], [fa.FaCalendarCheck, "Same field, same time, every week."], [fa.FaHandHoldingHeart, "No forced fees or required volunteer hours."]];
  for (let i = 0; i < rows.length; i++) {
    const y = 3.0 + i * 0.78;
    s.addShape(pres.shapes.OVAL, { x: 6.45, y, w: 0.56, h: 0.56, fill: { color: C.text2 }, line: { type: "none" }, objectName: `Fit icon circle ${i + 1}` });
    s.addImage({ data: await icon(rows[i][0]), x: 6.58, y: y + 0.13, w: 0.3, h: 0.3, altText: "", objectName: `Fit icon ${i + 1}` });
    T(s, rows[i][1], { x: 7.2, y: y + 0.12, w: 5.5, h: 0.4, fontSize: 17, bold: true, color: C.text1 });
  }
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.45, y: 5.55, w: 6.28, h: 1.15, rectRadius: 0.1, fill: { color: C.background2 }, line: { type: "none" }, objectName: "Owner quote card" });
  T(s, "“It’s really not the game. It’s the people.”", { x: 6.75, y: 5.75, w: 5.8, h: 0.45, fontSize: 20, bold: true, italic: true, color: C.text1 });
  T(s, "GLVA owner", { x: 6.75, y: 6.25, w: 4, h: 0.3, fontSize: 12, color: C.text2 });
  s.addNotes("BRAND STORY ARCHITECTURE starts here (about 2 min, slides 3-5). [Presenter 2]. About 20 seconds. \"That gap is where Greater Lehigh Valley Athletics comes in. It's a community-driven youth flag football and cheer organization, and the sport is how kids build confidence, belonging and accountability. No tryouts, same place and time every week, and no forced fees or volunteer hours. In the owner's words: it's really not the game, it's the people.\" Sources: Owner Q1, Owner Q2 follow-up, Owner Q4.");

  // ===== 4. CULTURAL CONTRADICTION =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "Brand Story" });
  s.addText("BRAND STORY ARCHITECTURE", { placeholder: "kicker" });
  s.addText("Where the promise of youth sports breaks down", { placeholder: "title" });
  const steps = [
    ["DESIRED STATE", "Confident, connected kids", "Owner: “every parent wants their child to thrive in life”"],
    ["CULTURAL PROMISE", "Youth sports build character", "NFL Flag’s “a lot of publicity” and all-star cheer gyms"],
    ["LIFE REALITY", "Disorganized, political, high pressure", "Owner: “communication was terrible”"],
    ["DISRUPTION", "What should build confidence can break it", "Mom: the word “football” made her hesitate"],
    ["RESOLUTION", "Belonging isn’t earned through talent", "Dad: his quiet daughter became “the loud one”"],
  ];
  const cw = 2.27, cg = 0.2;
  steps.forEach(([l, h, e], i) => {
    const x = M + i * (cw + cg), last = i === 4;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.15, w: cw, h: 3.95, rectRadius: 0.1, fill: { color: last ? C.text1 : C.background2 }, line: { type: "none" }, objectName: `Step card ${i + 1}` });
    s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 2.4, w: 0.5, h: 0.5, fill: { color: last ? C.accent1 : C.text2 }, line: { type: "none" }, objectName: `Step number circle ${i + 1}` });
    T(s, String(i + 1), { x: x + 0.25, y: 2.4, w: 0.5, h: 0.5, fontSize: 16, bold: true, align: "center", valign: "middle", color: last ? C.text1 : C.background1 });
    label(s, l, { x: x + 0.25, y: 3.1, w: cw - 0.4, h: 0.45, fontSize: 10, color: last ? C.accent1 : C.text2 });
    T(s, h, { x: x + 0.25, y: 3.62, w: cw - 0.45, h: 1.35, fontSize: 18, bold: true, color: last ? C.background1 : C.text1 });
    T(s, e, { x: x + 0.25, y: 5.0, w: cw - 0.45, h: 0.95, fontSize: 12, italic: true, color: last ? C.accent3 : C.accent4, valign: "bottom" });
  });
  T(s, "Every step comes from our interviews with the GLVA owner and three GLVA families.", { x: M, y: 6.4, w: 10, h: 0.35, fontSize: 13, color: C.accent4 });
  s.addNotes("[Presenter 2]. This is the Cultural Contradiction. Walk the five steps left to right and cite the evidence at the bottom of each card. Land on Resolution: belonging isn't earned through talent (Part 2), and the change parents see in their kid. Sources: Owner Q7, Owner Q1, Customer 2 (mom of two boys), Customer 1 (dad who coaches the girls' division).");

  // ===== 5. ARCHETYPE & PROBLEM DEPTH =====
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "Brand Story" });
  s.addText("ARCHETYPE & PROBLEM DEPTH", { placeholder: "kicker" });
  T(s, "Regular Guy/Gal", { x: M, y: 0.95, w: 5.9, h: 0.75, fontSize: 40, bold: true, color: C.background1 });
  T(s, "driven by Connection", { x: M, y: 1.72, w: 5.9, h: 0.5, fontSize: 24, italic: true, color: C.accent3 });
  T(s, "This archetype wants a place where they fit in. GLVA was built to be that place, so no one has to prove they belong.", { x: M, y: 2.55, w: 5.6, h: 1.1, fontSize: 16, color: C.background1, lineSpacingMultiple: 1.1 });
  T(s, "“We tried to take the politics out. No tryouts.”", { x: M, y: 3.85, w: 5.6, h: 0.45, fontSize: 18, bold: true, italic: true, color: C.accent1 });
  T(s, "GLVA owner", { x: M, y: 4.32, w: 4, h: 0.3, fontSize: 12, color: C.accent3 });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: M, y: 5.2, w: 5.6, h: 1.5, rectRadius: 0.1, fill: { color: C.accent5 }, line: { type: "none" }, objectName: "Value equation card" });
  label(s, "VALUE EQUATION", { x: M + 0.3, y: 5.42, w: 5, h: 0.3, color: C.accent1 });
  T(s, "We move GLVA from Tier 1–2 (schedules and logistics) to Tier 4 (confidence and belonging).", { x: M + 0.3, y: 5.78, w: 5.0, h: 0.8, fontSize: 15, color: C.background1 });
  const layers = [
    ["EXTERNAL", "Finding organized activities without the pressure or the scheduling chaos", C.accent5, C.accent3, C.background1],
    ["INTERNAL", "Worrying whether their kid is building confidence, independence and friends", C.text2, C.accent3, C.background1],
    ["PHILOSOPHICAL", "Every child deserves to belong, regardless of athletic ability", C.accent1, C.text1, C.text1],
  ];
  layers.forEach(([l, t, fill, lc, tc], i) => {
    const y = 1.0 + i * 1.95;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.9, y, w: 5.83, h: 1.75, rectRadius: 0.1, fill: { color: fill }, line: { type: "none" }, objectName: `Problem layer ${l}` });
    label(s, `${i + 1}  ${l}`, { x: 7.2, y: y + 0.28, w: 5, h: 0.3, color: lc });
    T(s, t, { x: 7.2, y: y + 0.65, w: 5.3, h: 0.9, fontSize: i === 2 ? 19 : 16, bold: i === 2, color: tc });
  });
  s.addNotes("[Presenter 2]. Defend the archetype: what families described was wanting to fit in and belong, not to be protected, which is why we chose Regular Guy/Gal over Caregiver (if asked). Owner quote from the interview. Then the three problem layers top to bottom; the philosophical one is what the whole campaign speaks to. Value Equation: today GLVA talks about schedules and logistics (Tier 1-2); the campaign repositions it at Tier 4, with Tier 3 support.");

  // ===== 6. THROUGH-LINE =====
  pres.addSection({ title: "The Campaign" });
  s = pres.addSlide({ masterName: "DARK", sectionTitle: "The Campaign" });
  s.addShape(pres.shapes.RECTANGLE, { x: 8.35, y: 0, w: W - 8.35, h: 7.5, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "Big idea panel" });
  s.addText("THE THROUGH-LINE", { placeholder: "kicker" });
  T(s, "Every piece of the campaign traces back to this", { x: M, y: 0.88, w: 7.3, h: 1.0, fontSize: 30, bold: true, color: C.background1 });
  const tl = [
    ["OUR CUSTOMER", "Parents who believe every child deserves to belong, regardless of athletic ability"],
    ["THE GAP", "Youth sports promise confidence but often create pressure and exclusion"],
    ["OUR POSITION", "A Regular Guy/Gal brand driven by Connection, competing at Tier 4"],
    ["THE TRANSFORMATION", "Kids gain confidence and independence. Parents know their family belongs."],
  ];
  tl.forEach(([l, t], i) => {
    const x = M + (i % 2) * 3.75, y = 2.35 + Math.floor(i / 2) * 2.2;
    label(s, l, { x, y, w: 3.4, h: 0.3, color: C.accent1 });
    T(s, t, { x, y: y + 0.4, w: 3.35, h: 1.4, fontSize: 17, color: C.background1, lineSpacingMultiple: 1.08 });
  });
  label(s, "BIG IDEA", { x: 8.85, y: 1.6, w: 3.8, h: 0.3, color: C.text1 });
  T(s, "Show up how you are. Let’s grow together.", { x: 8.85, y: 2.0, w: 3.9, h: 2.0, fontSize: 30, bold: true, color: C.text1 });
  label(s, "TAGLINE", { x: 8.85, y: 4.55, w: 3.8, h: 0.3, color: C.text1 });
  T(s, "No Flags Left Behind.", { x: 8.85, y: 4.95, w: 3.9, h: 1.3, fontSize: 30, bold: true, color: C.text2 });
  s.addNotes("THE CAMPAIGN (about 3 min, slides 6-10). [Presenter 3]. \"Everything in the campaign traces back to this.\" The four boxes are our through-line statement, broken into its four parts. Every execution that follows is one way of saying the big idea and lands on the tagline.");

  // ===== 7. PRINT =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Campaign" });
  s.addText("PRINT", { placeholder: "kicker" });
  s.addText("Two print ads: one for the kid, one for the parent", { placeholder: "title" });
  const adH = 4.85;
  s.addImage({ path: `${MEDIA}/image-7-1.jpg`, x: M, y: 1.95, w: adH * 1200 / 1600, h: adH, altText: "Print ad: Everyone belongs at GLVA, with photos labeled every player, every personality, every possibility", objectName: "Print ad 1" });
  s.addImage({ path: `${MEDIA}/image-7-2.jpg`, x: M + adH * 0.75 + 0.3, y: 1.95, w: adH * 1200 / 1553, h: adH, altText: "Print ad: Find your team, find your people, with photos of families and coaches", objectName: "Print ad 2" });
  const tx = M + adH * 0.75 + 0.3 + adH * 1200 / 1553 + 0.55, tw = W - M - tx;
  [["TO THE KID", "Everyone Belongs", "Every player, every personality and every possibility has a spot."], ["TO THE PARENT", "Find Your People", "The friendships and memories families make along the way."]].forEach(([l, h, b], i) => {
    const y = 2.2 + i * 2.25;
    label(s, l, { x: tx, y, w: tw, h: 0.3, color: C.text2 });
    T(s, h, { x: tx, y: y + 0.38, w: tw, h: 0.5, fontSize: 22, bold: true, color: C.text1 });
    T(s, b, { x: tx, y: y + 0.95, w: tw, h: 0.9, fontSize: 15, color: C.accent4 });
  });
  s.addNotes("[Presenter 3]. Same through-line, two audiences: the kid who belongs, and the family that finds a community. Optional one line for the video: \"Our 60-second spot tells the same story: a quiet kid who finds his team, and a family that finds its people.\" [TEAM: fix the \"FIND YOU TEAM\" typo on ad 2 before submitting; it's in the image itself.]");

  // ===== 8. CAROUSEL SERIES A =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Campaign" });
  s.addText("NEW MEDIA  ·  INSTAGRAM SERIES 1", { placeholder: "kicker" });
  s.addText("Show Up From Anywhere", { placeholder: "title" });
  const a3 = ["A3-01-cover", "A3-02", "A3-03", "A3-04", "A3-05-close"];
  const tw5 = 2.3, g5 = 0.13;
  a3.forEach((f, i) => s.addImage({ path: `${CAR}/A3-Different-Languages/${f}.png`, x: M + i * (tw5 + g5), y: 1.85, w: tw5, h: tw5 * 1.25, altText: `Instagram carousel slide ${i + 1} of 5, Different Languages`, objectName: `Carousel A slide ${i + 1}` }));
  [["THIS POST", "A girl on one of our teams spoke Spanish, so her teammates picked up a few words on the sideline to cheer her on."], ["WHY INSTAGRAM", "Parents already scroll and share there, and families find GLVA through other families. A carousel is easy to pass along."]].forEach(([l, b], i) => {
    const x = M + i * 6.2;
    label(s, l, { x, y: 5.0, w: 5.6, h: 0.3, color: C.text2 });
    T(s, b, { x, y: 5.38, w: 5.7, h: 1.1, fontSize: 15, color: C.text1, lineSpacingMultiple: 1.1 });
  });
  s.addNotes("[Presenter]. Our social series is three Instagram carousels per theme, each built on a real GLVA story (schools, towns, languages). Walk this one left to right: a player on the team spoke Spanish, so her teammates learned a few words just to cheer her on. Every carousel ends on No Flags Left Behind and a sign-up call to action (\"Be part of the team\"). Why Instagram: Customer 2 only tried GLVA because another parent recommended it, and carousels share the same way.");

  // ===== 9. CAROUSEL SERIES B =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Campaign" });
  s.addText("NEW MEDIA  ·  INSTAGRAM SERIES 2", { placeholder: "kicker" });
  s.addText("Everyone Has a Spot", { placeholder: "title" });
  const b2 = ["B2-01-cover", "B2-02", "B2-03", "B2-04-close"];
  const tw4 = 2.3, g4 = 0.13;
  b2.forEach((f, i) => s.addImage({ path: `${CAR}/B2-In-Cheer/${f}.png`, x: M + i * (tw4 + g4), y: 1.85, w: tw4, h: tw4 * 1.25, altText: `Instagram carousel slide ${i + 1} of 4, In Cheer`, objectName: `Carousel B slide ${i + 1}` }));
  const bx = M + 4 * (tw4 + g4) + 0.4, bw = W - M - bx;
  [["THE SERIES", "Belonging on the field, in cheer and on the sideline."], ["THIS POST", "Simple chants, routines made for kids, no all-star price tag."], ["WHY CHEER", "Our authenticity check found cheer can feel second to football."]].forEach(([l, b], i) => {
    const y = 1.9 + i * 1.3;
    label(s, l, { x: bx, y, w: bw, h: 0.3, fontSize: 10, color: C.text2 });
    T(s, b, { x: bx, y: y + 0.33, w: bw, h: 0.85, fontSize: 14, color: C.text1 });
  });
  s.addNotes("[Presenter]. The second series shows every place a family can belong: on the field, in cheer and on the sideline. This one is cheer: simple chants, routines made for kids, no all-star price tag (Customer 3, the 8U cheer coach). It also answers the biggest gap from our Part 3 authenticity worksheet: cheer can feel second to football. The close points families to \"Join GLVA Cheer.\"");

  // ===== 10. LANDING PAGE =====
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Campaign" });
  s.addText("LANDING PAGE", { placeholder: "kicker" });
  s.addText("It opens on the parent’s question, not the league", { placeholder: "title" });
  const lw = 7.6;
  s.addImage({ path: `${MEDIA}/image-10-1.jpg`, x: M, y: 2.05, w: lw, h: lw * 1110 / 2160, altText: "Landing page hero: What if your kid didn't have to earn a spot? with a Find your team button and a photo of girls high-fiving", objectName: "Landing page hero", shadow: { type: "outer", color: "0B2A47", opacity: 0.18, blur: 12, offset: 4, angle: 90 } });
  const lp = [["Leads with their question", "“What if your kid didn’t have to earn a spot?”"], ["The parent is the hero", "GLVA shows up as the guide, not the star."], ["One ask: Find your team", "Every button leads to Open Field Sunday, a free come-and-play day."]];
  const lx = M + lw + 0.5;
  lp.forEach(([h, b], i) => {
    const y = 2.05 + i * 1.4;
    s.addShape(pres.shapes.OVAL, { x: lx, y, w: 0.46, h: 0.46, fill: { color: C.text2 }, line: { type: "none" }, objectName: `Landing point ${i + 1}` });
    T(s, String(i + 1), { x: lx, y, w: 0.46, h: 0.46, fontSize: 14, bold: true, align: "center", valign: "middle", color: C.background1 });
    T(s, h, { x: lx + 0.65, y: y + 0.05, w: W - M - lx - 0.65, h: 0.4, fontSize: 17, bold: true, color: C.text1 });
    T(s, b, { x: lx + 0.65, y: y + 0.45, w: W - M - lx - 0.65, h: 0.8, fontSize: 14, color: C.accent4 });
  });
  s.addNotes("[Presenter]. The landing page opens on the question every hesitant parent has, not a description of the league. The parent is the hero and GLVA is the guide. There is one ask, Find your team, and it leads to Open Field Sunday: a free day where every kid gets a flag belt and a team on the spot, no tryouts.");

  // ===== 11. BRAND BOOK =====
  pres.addSection({ title: "The Brand Book" });
  s = pres.addSlide({ masterName: "LIGHT", sectionTitle: "The Brand Book" });
  s.addText("THE BRAND BOOK", { placeholder: "kicker" });
  s.addText("GLVA at a glance", { placeholder: "title" });
  const card = (x, y, w, h, fill, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: fill }, line: { type: "none" }, objectName: name });
  card(M, 1.75, 7.75, 1.65, C.text1, "Promise card");
  label(s, "BRAND PROMISE", { x: M + 0.35, y: 1.98, w: 5, h: 0.3, color: C.accent1 });
  T(s, "Every child can step onto the field and build real confidence and real relationships, without having to be a natural athlete.", { x: M + 0.35, y: 2.35, w: 7.1, h: 0.95, fontSize: 17, bold: true, color: C.background1 });
  card(M + 7.95, 1.75, W - 2 * M - 7.95, 1.65, C.accent1, "Tagline card");
  label(s, "TAGLINE", { x: M + 8.3, y: 1.98, w: 3.5, h: 0.3, color: C.text1 });
  T(s, "No Flags Left Behind.", { x: M + 8.3, y: 2.35, w: 3.9, h: 0.9, fontSize: 24, bold: true, color: C.text1 });
  const mid = [["ARCHETYPE & DESIRE", "Regular Guy/Gal, driven by Connection. A place where every kid fits in."], ["IF GLVA WERE A PERSON", "A fellow parent who gets a busy schedule, can’t stand sideline drama and cheers when a quiet kid finds their voice."], ["VOICE", "Warm, grounded, supportive and reassuring. Never flashy."]];
  const mw = (W - 2 * M - 0.4) / 3;
  mid.forEach(([l, t], i) => {
    const x = M + i * (mw + 0.2);
    card(x, 3.6, mw, 1.75, C.background2, `Identity card ${i + 1}`);
    label(s, l, { x: x + 0.3, y: 3.82, w: mw - 0.5, h: 0.3, color: C.text2 });
    T(s, t, { x: x + 0.3, y: 4.18, w: mw - 0.55, h: 1.1, fontSize: 14, color: C.text1 });
  });
  label(s, "PALETTE", { x: M, y: 5.6, w: 3, h: 0.3, color: C.text2 });
  const sw = [["Deep Navy", HEX.navy], ["Baltic Blue", HEX.baltic], ["Sky Blue", HEX.sky], ["Ice Blue", HEX.ice], ["Android Green", HEX.green]];
  const schemeFor = { [HEX.navy]: C.text1, [HEX.baltic]: C.text2, [HEX.sky]: C.accent2, [HEX.ice]: C.accent3, [HEX.green]: C.accent1 };
  sw.forEach(([n, h], i) => {
    const x = M + i * 1.5;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.95, w: 1.35, h: 0.5, rectRadius: 0.08, fill: { color: schemeFor[h] }, line: { type: "none" }, objectName: `Swatch ${n}` });
    T(s, n, { x, y: 6.52, w: 1.4, h: 0.3, fontSize: 10, color: C.accent4 });
  });
  label(s, "TYPE", { x: 8.55, y: 5.6, w: 3, h: 0.3, color: C.text2 });
  T(s, [{ text: "Funnel Display", options: { bold: true, fontSize: 18, color: C.text1 } }, { text: "   headlines", options: { fontSize: 12, color: C.accent4, breakLine: true } }, { text: "Chivo", options: { bold: true, fontSize: 18, color: C.text1 } }, { text: "   body copy", options: { fontSize: 12, color: C.accent4 } }], { x: 8.55, y: 5.95, w: 4.2, h: 0.9, paraSpaceAfter: 4 });
  s.addNotes("THE BRAND BOOK (about 2 min, slide 11). [Presenter 4]. The promise is our single-minded proposition from the Part 3 creative brief. The character and voice come from our tone and manner. Palette and type come from the GLVA brand toolkit. [TEAM: add one line of palette and typography rationale here once B4 is written.]");

  // ===== 12. CLOSE =====
  pres.addSection({ title: "Close" });
  s = pres.addSlide({ masterName: "PHOTO", sectionTitle: "Close" });
  s.addImage({ data: await photo(`${ASSETS}/p13-high-five.jpg`, W, 7.5, "centre"), x: 0, y: 0, w: W, h: 7.5, altText: "Young flag football players high-fiving on the field", objectName: "Close photo" });
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: W, h: 7.5, fill: { color: C.text1, transparency: 22 }, line: { type: "none" }, objectName: "Photo overlay" });
  label(s, "THE TRANSFORMATION", { x: M, y: 0.6, w: 6, h: 0.3, fontSize: 12, color: C.accent1 });
  T(s, "No flags left behind", { x: M, y: 0.95, w: 10, h: 0.9, fontSize: 44, bold: true, color: C.background1 });
  const ba = [["A quiet daughter on the sideline", "“The loud one” on the field"], ["A son who stayed by Mom at practice", "Joins in on his own, with friends from other schools"], ["Shy cheerleaders who barely spoke", "The loudest girls at the game"]];
  ba.forEach(([b, a], i) => {
    const y = 2.3 + i * 1.2;
    label(s, "BEFORE", { x: M, y: y + 0.02, w: 1.3, h: 0.3, fontSize: 10, color: C.accent3 });
    T(s, b, { x: M, y: y + 0.32, w: 4.6, h: 0.5, fontSize: 17, color: C.background1 });
    T(s, "→", { x: M + 4.8, y: y + 0.18, w: 0.6, h: 0.6, fontSize: 28, bold: true, color: C.accent1 });
    label(s, "AFTER", { x: M + 5.6, y: y + 0.02, w: 1.3, h: 0.3, fontSize: 10, color: C.accent1 });
    T(s, a, { x: M + 5.6, y: y + 0.32, w: 6.6, h: 0.8, fontSize: 19, bold: true, color: C.background1 });
  });
  T(s, "“We had a family crying at their kid’s last game because they were not able to play anymore.”", { x: M, y: 5.95, w: 10.5, h: 0.5, fontSize: 18, italic: true, color: C.accent3 });
  T(s, "GLVA owner", { x: M, y: 6.5, w: 4, h: 0.3, fontSize: 12, color: C.accent3 });
  s.addNotes("CLOSE (1-2 min). [Final presenter]. End on the feeling, not the tactics. All three changes are real, from our interviews (Customer 1, Customer 2, Customer 3). Read the owner's quote last, pause, then: \"No flags left behind.\" Then Q&A (2 min).");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
