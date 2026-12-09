// v3: adaptare după resursa „Siguranța digitală pentru fiecare copil” (siguronline.md)
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const fs = require("fs");
const React = require("react");
const RDS = require("react-dom/server");
const fa = require("react-icons/fa");
const art = require("./art");
const { applyTheme } = require(process.env.SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck3.pptx";
const PHOTOS = JSON.parse(fs.readFileSync(process.argv[3] || "photos.json", "utf8"));
const SPEC_OUT = process.argv[4] || "anim.json";

const THEME = {
  name: "Reper de incredere",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2933", lt1: "FFFFFF", dk2: "17324D", lt2: "EAF4F2",
    accent1: "2A9D8F", accent2: "E76F51", accent3: "E9C46A",
    accent4: "D62839", accent5: "43AA8B", accent6: "8A6FDF",
    hlink: "2A9D8F", folHlink: "8A6FDF",
  },
};
const HEX = THEME.colors;
const W = 13.333, H = 7.5;

async function svgPng(svg, width = 1400) {
  const buf = await sharp(Buffer.from(svg), { density: 220 }).resize({ width }).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
async function icon(name, color = "#FFFFFF") {
  const svg = RDS.renderToStaticMarkup(React.createElement(fa[name], { color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
// crop a photo to the box aspect, optional rounded corners (inches) ; focus: 0..1 vertical focus
async function photoData(key, w, h, radius = 0, focusY = 0.5, focusX = 0.5) {
  const p = PHOTOS[key];
  const img = sharp(p.path);
  const meta = await img.metadata();
  const target = w / h;
  let cw = meta.width, ch = Math.round(meta.width / target);
  if (ch > meta.height) { ch = meta.height; cw = Math.round(meta.height * target); }
  const left = Math.round((meta.width - cw) * focusX), top = Math.round((meta.height - ch) * focusY);
  const pxW = Math.min(1600, cw), pxH = Math.round(pxW / target);
  let buf = await sharp(p.path).extract({ left, top, width: cw, height: ch }).resize(pxW, pxH).toBuffer();
  if (radius > 0) {
    const r = Math.round((radius / w) * pxW);
    const mask = Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${pxW}" height="${pxH}"><rect width="${pxW}" height="${pxH}" rx="${r}" ry="${r}"/></svg>`);
    buf = await sharp(buf).composite([{ input: mask, blend: "dest-in" }]).png().toBuffer();
    return "image/png;base64," + buf.toString("base64");
  }
  buf = await sharp(buf).jpeg({ quality: 84 }).toBuffer();
  return "image/jpeg;base64," + buf.toString("base64");
}
const used = new Set();

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.title = "Siguranța digitală pentru fiecare copil";
  pres.author = "Facilitator";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  pres.defineSlideMaster({
    title: "TITLU_INTUNECAT",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.7, y: 2.0, w: 6.8, h: 2.1, fontSize: 46, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "sub", type: "body", x: 0.7, y: 4.3, w: 6.4, h: 1.4, fontSize: 19, color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "SECTIUNE",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.8, y: 4.2, w: 7.2, h: 1.2, fontSize: 40, bold: true, color: C.background1, valign: "top", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "sub", type: "body", x: 0.8, y: 5.45, w: 6.8, h: 1.1, fontSize: 19, color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTINUT",
    background: { color: C.background1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 0.35, w: 9.4, h: 0.9, fontSize: 34, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } },
      { text: { text: "Siguranța digitală pentru fiecare copil · Întâlnire cu părinții", options: { x: 0.6, y: 7.0, w: 7, h: 0.3, fontSize: 10, color: "6B7C8C", margin: 0 } } },
    ],
    slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "6B7C8C", align: "right" },
  });
  pres.defineSlideMaster({
    title: "FOTO_PLIN",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 0.3, w: 4.6, h: 1.5, fontSize: 34, bold: true, color: C.text2, valign: "top", margin: 0 }, text: "" } },
    ],
    slideNumber: { x: 12.3, y: 7.0, w: 0.5, h: 0.3, fontSize: 10, color: "FFFFFF", align: "right" },
  });

  // ---------- helpers ----------
  const shadow = () => ({ type: "outer", color: "17324D", opacity: 0.16, blur: 8, offset: 2, angle: 90 });
  let n = 0;
  const nm = (s) => `${s}-${++n}`;
  const spec = {};
  let slideNo = 0;
  const cur = () => (spec[slideNo] = spec[slideNo] || { transition: "fade" });
  const click = (shapes, effect = "fade") => (cur().clicks = cur().clicks || []).push({ shapes, effect });
  const auto = (shapes, effect = "fade", delay = 0) => (cur().auto = cur().auto || []).push({ shapes, effect, delay });
  const trigger = (t, shapes, effect = "fade") => (cur().triggers = cur().triggers || []).push({ trigger: t, shapes, effect });
  function add(master, section) {
    slideNo++;
    cur();
    return pres.addSlide({ masterName: master, sectionTitle: section });
  }
  function pill(slide, label, fill = C.accent2) {
    slide.addText(label, { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.27, x: 10.35, y: 0.5, w: 2.4, h: 0.55, fill: { color: fill }, line: { type: "none" }, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, objectName: nm("timp") });
  }
  function card(slide, x, y, w, h, fill = C.background2, opts = {}) {
    const name = opts.name || nm("card");
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: opts.r ?? 0.18, fill: { color: fill, transparency: opts.tr || 0 }, line: opts.line || { type: "none" }, shadow: opts.noShadow ? undefined : shadow(), objectName: name });
    return name;
  }
  // a single shape carrying text (animatable as one object)
  function box(slide, text, o) {
    const name = o.name || nm("box");
    slide.addText(text, {
      shape: o.shape || pres.shapes.ROUNDED_RECTANGLE, rectRadius: o.r ?? 0.15,
      x: o.x, y: o.y, w: o.w, h: o.h,
      fill: { color: o.fill || C.background2, transparency: o.tr || 0 }, line: o.line || { type: "none" },
      shadow: o.shadow ? shadow() : undefined, rotate: o.rotate,
      fontSize: o.fontSize || 16, color: o.color || C.text1, bold: o.bold, italic: o.italic, fontFace: o.fontFace,
      align: o.align || "left", valign: o.valign || "middle", margin: o.margin ?? [8, 14, 8, 14], paraSpaceAfter: o.psa,
      objectName: name,
    });
    return name;
  }
  async function bubbleIcon(slide, iname, x, y, d, fill = C.accent1, iconColor = "#FFFFFF", names) {
    const c = (names && names[0]) || nm("cerc"), ic = (names && names[1]) || nm("icon");
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: c });
    const p = d * 0.24;
    slide.addImage({ data: await icon(iname, iconColor), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: iname, objectName: ic });
    return [c, ic];
  }
  const T = (slide, text, o) => { const name = o.name || nm("text"); slide.addText(text, { isTextBox: true, margin: 0, color: C.text1, fontSize: 16, valign: "top", ...o, objectName: name }); return name; };
  async function photo(slide, key, x, y, w, h, alt, o = {}) {
    if (!PHOTOS[key]) return null;
    used.add(key);
    const name = o.name || nm("foto");
    slide.addImage({ data: await photoData(key, w, h, o.radius ?? 0.2, o.fy ?? 0.5, o.fx ?? 0.5), x, y, w, h, altText: alt, objectName: name });
    return name;
  }
  function caseTag(slide, label, x = 0.6, y = 1.35) {
    return box(slide, label, { x, y, w: 3.4, h: 0.42, fill: C.accent6, color: C.background1, fontSize: 13, bold: true, r: 0.21, align: "center", margin: 0 });
  }

  // =============== EVOCARE ===============
  const S1 = "Evocare";
  pres.addSection({ title: S1 });

  // 1. Titlu
  let s = add("TITLU_INTUNECAT", S1);
  await photo(s, "lighthouse", 7.6, 0, W - 7.6, H, "Fotografie: far luminând noaptea", { radius: 0, name: "foto-far" });
  T(s, "ÎNTÂLNIRE CU PĂRINȚII · 60 DE MINUTE", { x: 0.7, y: 1.3, w: 6.6, h: 0.4, fontSize: 14, bold: true, color: C.accent3, charSpacing: 2 });
  s.addText("Siguranța digitală pentru fiecare copil", { placeholder: "title" });
  s.addText("Cum îi ajutăm pe copii să recunoască riscurile online, să se protejeze și să ceară ajutor", { placeholder: "sub" });
  T(s, "Adaptare după resursa didactică „Siguranța digitală pentru fiecare copil” (siguronline.md, 2025)", { x: 0.7, y: 6.1, w: 6.6, h: 0.6, fontSize: 12, color: C.accent3, name: "sursa-titlu" });
  auto(["sursa-titlu"], "fade", 400);
  s.addNotes(`[Înainte de început]
Materiale: câte un cartonaș VERDE („sigur online”) și unul ROȘU („pericol online”) pentru fiecare părinte; post-it-uri; pixuri; 5 fișe cu studiile de caz (Laura, Andrei, Ionuț, Maria, Ana); fișa „Farul nostru” (3 cercuri: Familie, Școală, Comunitate); flipchart.
Firul roșu al întâlnirii vine din resursă: azi suntem „detectivi ai siguranței”. Atenție la mesaj: căutăm INDICII în situații, nu în telefonul copilului. Scopul nu este controlul, ci să știm ce semne să explicăm copiilor și cum să rămânem adultul la care vin când au o problemă.
Structura urmează resursa: Evocare → Realizarea sensului → Reflecție → Extensie.
Prezentarea are animații (avansați cu clic) și DECLANȘATOARE: pe unele slide-uri faceți clic direct pe obiectul indicat în notițe.`);

  // 2. Spărgătorul de gheață: verde / roșu
  s = add("CONTINUT", S1);
  s.addText("Cât de bine cunoaștem lumea lor online?", { placeholder: "title" });
  pill(s, "4 min · cartonașe");
  box(s, "VERDE = știu / da", { x: 0.6, y: 1.4, w: 2.9, h: 0.6, fill: C.accent5, color: C.background1, fontSize: 16, bold: true, align: "center", r: 0.3, name: "3d-leg-verde", margin: 0 });
  box(s, "ROȘU = nu știu / nu încă", { x: 3.7, y: 1.4, w: 3.4, h: 0.6, fill: C.accent4, color: C.background1, fontSize: 16, bold: true, align: "center", r: 0.3, name: "3d-leg-rosu", margin: 0 });
  const know = [
    ["FaMobileAlt", "Știu ce aplicație folosește cel mai des copilul meu."],
    ["FaGamepad", "Știu cu cine se joacă sau vorbește online."],
    ["FaUserSecret", "Știu ce ar face dacă i-ar scrie o persoană necunoscută."],
    ["FaComments", "Am vorbit în ultima lună despre ce face online."],
    ["FaHandsHelping", "Copilul meu știe că poate veni la mine dacă ceva online îl sperie."],
  ];
  for (let i = 0; i < know.length; i++) {
    const y = 2.25 + i * 0.78;
    await bubbleIcon(s, know[i][0], 0.6, y, 0.6, [C.accent1, C.accent2, C.accent6, C.accent1, C.accent5][i], "#FFFFFF", [`k-c${i}`, `k-i${i}`]);
    T(s, know[i][1], { x: 1.4, y, w: 7.0, h: 0.6, fontSize: 19, valign: "middle", color: C.text2, name: `k-t${i}` });
    click([`k-c${i}`, `k-i${i}`, `k-t${i}`], "wipe");
  }
  await photo(s, "s3", 8.75, 1.4, 4.0, 3.55, "Fotografie: un băiat concentrat asupra telefonului", { name: "foto-k" });
  box(s, "Fiecare cartonaș roșu este o invitație la discuție, nu un motiv de vinovăție.", { x: 8.75, y: 5.15, w: 4.0, h: 1.5, fill: C.text2, color: C.background1, fontSize: 18, bold: true, fontFace: "Cambria", name: "k-concluzie", margin: [12, 16, 12, 16] });
  click(["k-concluzie"], "zoom");
  s.addNotes(`[4 min] SPĂRGĂTOR DE GHEAȚĂ, pentru a face legătura cu viața reală a familiilor.
Instrucțiune: „Vă citesc câteva afirmații. Ridicați cartonașul VERDE dacă se potrivește, ROȘU dacă nu știți sau nu încă. Nu există răspunsuri greșite.”
Fiecare CLIC aduce o afirmație (5 clicuri). După fiecare, comentați scurt ce vedeți în sală: „Văd destul de mult roșu, e normal, copiii se schimbă repede.”
Insistați pe ultima afirmație: este cea mai importantă protecție. Un copil care știe că nu va fi certat vine mai devreme la adult.
Al 6-lea CLIC: mesajul de încheiere. Păstrați cartonașele: le folosim din nou la imagini.`);

  // 3. Misiunea și harta
  s = add("CONTINUT", S1);
  s.addText("Misiunea de azi: detectivi ai siguranței", { placeholder: "title" });
  pill(s, "1 min");
  const steps = [["FaSearch", "Evocare", "Ce înseamnă să fii în siguranță online?", "12 min", C.accent1], ["FaImages", "Realizarea sensului", "Indicii în imagini și afirmații", "18 min", C.accent2], ["FaUsers", "Reflecție", "Studii de caz în grupuri", "20 min", C.accent6], ["FaLightbulb", "Extensie", "Cine ne poate ajuta? Misiunea de acasă", "10 min", C.accent5]];
  for (let i = 0; i < 4; i++) {
    const x = 0.75 + i * 3.1;
    s.addShape(pres.shapes.OVAL, { x: x + 0.7, y: 1.55, w: 1.4, h: 1.4, fill: { color: steps[i][4] }, line: { type: "none" }, objectName: `3d-st${i}` });
    s.addImage({ data: await icon(steps[i][0]), x: x + 1.05, y: 1.9, w: 0.7, h: 0.7, altText: steps[i][1], objectName: `st-i${i}` });
    const t = box(s, [{ text: steps[i][1], options: { bold: true, fontSize: 18, color: C.text2, breakLine: true } }, { text: steps[i][2], options: { breakLine: true } }, { text: steps[i][3], options: { bold: true, color: steps[i][4] } }], { x, y: 3.15, w: 2.8, h: 1.55, fill: C.background1, fontSize: 14, align: "center", valign: "top", margin: [4, 6, 4, 6] });
    if (i < 3) s.addShape(pres.shapes.LINE, { x: x + 2.25, y: 2.25, w: 1.45, h: 0, line: { color: "B8C7D3", width: 2, dashType: "dash", endArrowType: "triangle" }, objectName: `st-l${i}` });
    auto([`3d-st${i}`, `st-i${i}`, t, ...(i < 3 ? [`st-l${i}`] : [])], "zoom", i ? 150 : 300);
  }
  box(s, [{ text: "Regula detectivului: ", options: { bold: true, color: C.accent3 } }, { text: "căutăm indicii în situații, nu în telefonul copilului. Nu vorbim despre cazuri reale cu nume; o situație personală o discutăm în privat, după întâlnire." }], { x: 0.75, y: 5.2, w: 11.85, h: 1.2, fill: C.text2, color: C.background1, fontSize: 17, name: "regula", margin: [10, 20, 10, 20] });
  click(["regula"], "up");
  s.addNotes(`[1 min] Prezentați traseul. Cercurile apar automat, cu efect 3D.
Spuneți: „Resursa după care lucrăm azi a fost creată pentru lecțiile cu elevii. Vom trece prin aceleași activități ca și copiii voștri, ca să puteți continua discuția acasă, în aceeași limbă.”
CLIC: regula detectivului. Subliniați: un detectiv bun observă situațiile și învață copilul să le observe singur. Nu spionăm și nu citim mesajele pe ascuns: asta distruge încrederea, care este cea mai bună protecție.`);

  // 4. Iceberg
  s = add("FOTO_PLIN", S1);
  await photo(s, "iceberg", 0, 0, W, H, "Imagine: un telefon care plutește ca un iceberg, cu o parte mare ascunsă sub apă", { radius: 0, fy: 0.75, name: "foto-iceberg" });
  s.addText("Ce se vede deasupra apei?", { placeholder: "title" });
  box(s, "2 min · reflecție", { x: 10.35, y: 0.5, w: 2.4, h: 0.55, fill: C.accent2, color: C.background1, fontSize: 14, bold: true, align: "center", r: 0.27, margin: 0 });
  box(s, [
    { text: "Deasupra apei", options: { bold: true, color: C.accent3, fontSize: 18, breakLine: true } },
    { text: "Ecranul și orele online", options: { bullet: true, breakLine: true } },
    { text: "Jocuri, poze, mesaje", options: { bullet: true, breakLine: true } },
    { text: "Ce postează copilul", options: { bullet: true } },
  ], { x: 0.5, y: 2.55, w: 4.0, h: 2.3, fill: C.text2, tr: 15, color: C.background1, fontSize: 16, valign: "top", psa: 6, name: "ice-sus", margin: [12, 16, 12, 16] });
  box(s, [
    { text: "Sub apă", options: { bold: true, color: C.accent3, fontSize: 18, breakLine: true } },
    { text: "Cu cine vorbește cu adevărat", options: { bullet: true, breakLine: true } },
    { text: "Ce informații a dat deja", options: { bullet: true, breakLine: true } },
    { text: "Ce emoții trăiește: frică, rușine", options: { bullet: true, breakLine: true } },
    { text: "Secretele cerute de alții", options: { bullet: true } },
  ], { x: 8.85, y: 2.55, w: 4.0, h: 2.6, fill: C.text2, tr: 15, color: C.background1, fontSize: 16, valign: "top", psa: 6, name: "ice-jos", margin: [12, 16, 12, 16] });
  box(s, "Copilul vede doar vârful. Rolul nostru: să-l învățăm să privească și sub apă.", { x: 2.4, y: 5.9, w: 8.5, h: 0.8, fill: C.background1, tr: 8, color: C.text2, fontSize: 19, bold: true, align: "center", fontFace: "Cambria", name: "ice-final" });
  click(["ice-sus"], "up");
  click(["ice-jos"], "up");
  click(["ice-final"], "zoom");
  s.addNotes(`[2 min] IMAGINE DE REFLECȚIE. Lăsați imaginea 10 secunde în tăcere. Întrebați: „Ce vedeți deasupra apei? Ce e ascuns dedesubt?”
CLIC 1: ce se vede. CLIC 2: ce rămâne ascuns: exact lucrurile la care resursa îi învață pe copii să fie atenți (cu cine vorbesc, ce informații dau, ce emoții trăiesc).
CLIC 3: mesajul de legătură.`);

  // 5. Brainstorming
  s = add("CONTINUT", S1);
  s.addText("Ce înseamnă să fii în siguranță pe internet?", { placeholder: "title" });
  pill(s, "5 min · brainstorming");
  T(s, "Primul indiciu: scrieți pe un post-it un cuvânt sau o idee. O lipim pe flipchart.", { x: 0.6, y: 1.35, w: 12, h: 0.5, fontSize: 18, color: C.text2 });
  const words = [["Ce informații împărtășesc", "FFE8A3", -2], ["Cu cine vorbesc", "D7F0EA", 2], ["Ce conținut accesez", "FBD9CF", -1], ["Ce distribui", "E3DDF7", 2], ["Parole și conturi", "D7F0EA", -2], ["Emoțiile mele", "FFE8A3", 1], ["Respect pentru alții", "FBD9CF", 2], ["Cui cer ajutor", "E3DDF7", -1]];
  const wn = [];
  for (let i = 0; i < words.length; i++) {
    const x = 0.6 + (i % 4) * 3.05, y = 2.05 + Math.floor(i / 4) * 1.35;
    wn.push(box(s, words[i][0], { x, y, w: 2.75, h: 1.1, fill: words[i][1], color: C.text2, fontSize: 17, bold: true, align: "center", rotate: words[i][2], shadow: true, r: 0.04, name: `post${i}` }));
  }
  click(wn.slice(0, 4), "zoom");
  click(wn.slice(4), "zoom");
  box(s, [{ text: "Din resursă: ", options: { bold: true, color: C.accent3 } }, { text: "„Să fii în siguranță online înseamnă să ai grijă ce informații împărtășești, cu cine vorbești și ce conținut accesezi sau distribui pe internet. Deoarece internetul nu are granițe, mesajele și imaginile pot ajunge la persoane necunoscute.”" }], { x: 0.6, y: 4.95, w: 12.1, h: 1.55, fill: C.text2, color: C.background1, fontSize: 17, italic: false, name: "definitie", margin: [12, 20, 12, 20] });
  click(["definitie"], "up");
  s.addNotes(`[5 min] EVOCARE · BRAINSTORMING (adaptat din resursă).
Spuneți: „Copiii voștri au primit la lecție aceeași întrebare: Ce înseamnă să fii în siguranță pe internet? Să vedem ce răspundem noi, adulții.”
Notați ideile pe flipchart și grupați-le. CLIC 1 și 2: apar ideile care apar de obicei (folosiți-le doar dacă grupul nu le-a spus).
CLIC 3: definiția din resursă. Subliniați cele trei verbe: ÎMPĂRTĂȘEȘTI, VORBEȘTI, ACCESEZI/DISTRIBUI. Le vom regăsi în toate situațiile de azi.`);

  // =============== REALIZAREA SENSULUI ===============
  const S2 = "Realizarea sensului";
  pres.addSection({ title: S2 });
  async function divider(sec, num, title, sub, photoKey, color, alt) {
    const d = add("SECTIUNE", sec);
    cur().transition = "push";
    if (photoKey && PHOTOS[photoKey]) await photo(d, photoKey, 7.9, 0.6, 4.85, 6.3, alt, { radius: 0.3 });
    d.addShape(pres.shapes.OVAL, { x: 0.8, y: 1.6, w: 1.9, h: 1.9, fill: { color }, line: { type: "none" }, objectName: "3d-numar" });
    T(d, num, { x: 0.8, y: 1.6, w: 1.9, h: 1.9, fontSize: 54, bold: true, color: C.background1, align: "center", valign: "middle", fontFace: "Cambria", name: "numar-text" });
    d.addText(title, { placeholder: "title" });
    d.addText(sub, { placeholder: "sub" });
    auto(["3d-numar", "numar-text"], "zoom", 200);
    return d;
  }
  s = await divider(S2, "01", "Indicii în imagini", "Ce vedem? Ce nu vedem? Ce ar trebui să observe copilul?", "s4", C.accent2, "Fotografie: o fată folosește telefonul noaptea, în pat");
  s.addNotes("Tranziție: „Ați adunat primul indiciu. Acum îl căutăm pe al doilea, în imagini.” Pregătiți cartonașele verde și roșu.");

  // 7. Șase imagini (Anexa 1) cu declanșatoare
  s = add("CONTINUT", S2);
  s.addText("Sigur online sau pericol online?", { placeholder: "title" });
  pill(s, "8 min · cartonașe");
  const pics = [
    ["s1", "Un copil comunică cu un prieten online", "Depinde: îl cunoaște și în viața reală? Ce își spun? Discuția e firească, dar copilul trebuie să știe că un „prieten” online poate fi altcineva."],
    ["s2", "Un copil primește mesaje de la un necunoscut", "PERICOL posibil: nu răspunde, nu deschide linkuri, nu dă date personale. Arată mesajul unui adult de încredere."],
    ["s3", "Un copil primește o cerere de prietenie într-un joc", "Atenție: profilurile pot fi false. Acceptă doar persoane cunoscute și nu continuă discuția în chat privat."],
    ["s4", "Un copil primește noaptea o imagine ciudată de la un necunoscut", "PERICOL: nu răspunde, nu distribuie, nu șterge dovezile. Spune imediat unui adult. Nu e vina lui."],
    ["s5", "Un coleg se amuză în comentarii la imaginea altui coleg", "PERICOL: poate fi hărțuire. Nu dăm like, nu distribuim; sprijinim colegul și anunțăm un adult."],
    ["s6", "Un copil face o postare cu locația sa", "Risc: locația arată unde este și unde locuiește. Dezactivăm localizarea și postăm după ce plecăm."],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.35 + Math.floor(i / 3) * 2.85;
    await photo(s, pics[i][0], x, y, 3.85, 1.75, `Fotografie: ${pics[i][1].toLowerCase()}`, { name: `img${i}`, fy: 0.35 });
    box(s, `${i + 1}`, { shape: pres.shapes.OVAL, x: x - 0.12, y: y - 0.12, w: 0.55, h: 0.55, fill: C.accent2, color: C.background1, fontSize: 16, bold: true, align: "center", margin: 0, name: `3d-nr${i}` });
    box(s, pics[i][1], { x, y: y + 1.8, w: 3.85, h: 0.85, fill: C.background2, color: C.text2, fontSize: 14, bold: true, align: "center", r: 0.1, name: `3d-cap${i}`, margin: [2, 8, 2, 8] });
    box(s, pics[i][2], { x, y: y + 0.0, w: 3.85, h: 1.75, fill: C.text2, tr: 6, color: C.background1, fontSize: 13, r: 0.2, name: `ind${i}`, margin: [6, 12, 6, 12] });
    trigger(`3d-cap${i}`, [`ind${i}`], "fade");
  }
  s.addNotes(`[8 min] EXERCIȚIU DE ANALIZĂ (Anexa 1 din resursă). Fotografiile sunt cele pe care le analizează și copiii la lecție.
Pentru fiecare imagine: citiți eticheta, părinții ridică VERDE (sigur online) sau ROȘU (pericol online). Cereți un argument.
DECLANȘATOR: faceți CLIC pe ETICHETA de sub fotografie (dreptunghiul cu text). Peste fotografie apare „indiciul”: ce ar trebui să observe copilul și ce să facă. Puteți alege ordinea liber.
Întrebări suplimentare din resursă: Ce vă place să faceți pe internet? Cum ne putem da seama că un prieten de pe internet este sincer? Ce putem face dacă primim o imagine care ne sperie? Ce facem dacă cineva ne cere să păstrăm secrete față de părinți?
Mesaj: multe situații nu sunt „bune” sau „rele” în sine. Contează cine e persoana, ce cere și cum se simte copilul.`);

  // 8. Întrebările-indiciu
  s = add("CONTINUT", S2);
  s.addText("Întrebări-indiciu pentru acasă", { placeholder: "title" });
  pill(s, "3 min");
  const qs = [
    ["FaUserCheck", "Cum îți dai seama că un prieten de pe internet este sincer?"],
    ["FaExclamationTriangle", "Ce faci dacă primești o imagine care te sperie sau te întristează?"],
    ["FaIdCard", "De ce e bine să nu oferim informații personale pe internet?"],
    ["FaLock", "Ce faci dacă cineva îți cere să păstrezi un secret față de părinți?"],
    ["FaCamera", "Ceri acordul cuiva înainte să-i postezi poza?"],
    ["FaCheckDouble", "Cum verifici dacă o informație de pe internet este adevărată?"],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.1, y = 1.45 + Math.floor(i / 2) * 1.25;
    const c = card(s, x, y, 5.9, 1.05, C.background2, { name: `q-card${i}` });
    const nn = await bubbleIcon(s, qs[i][0], x + 0.2, y + 0.2, 0.65, i === 3 ? C.accent4 : C.accent1);
    const t = T(s, qs[i][1], { x: x + 1.05, y: y + 0.08, w: 4.7, h: 0.9, fontSize: 16, valign: "middle", color: C.text2, bold: true });
    click([c, ...nn, t], "wipe");
  }
  box(s, [{ text: "Semnal roșu: ", options: { bold: true, color: C.accent3 } }, { text: "„Să rămână între noi” sau „Nu le spune părinților” este întotdeauna un motiv să ceri ajutor." }], { x: 0.6, y: 5.35, w: 12.0, h: 0.95, fill: C.text2, color: C.background1, fontSize: 18, name: "secret", margin: [8, 20, 8, 20] });
  click(["secret"], "zoom");
  s.addNotes(`[3 min] Întrebările vin din resursă (lecțiile pentru primar și gimnaziu). Copiii le discută la școală; părinții le pot relua acasă, la masă sau pe drum, nu ca un interogatoriu.
Fiecare CLIC aduce o întrebare (6). Cereți părinților să aleagă UNA pe care o vor pune copilului săptămâna aceasta.
CLIC 7: semnalul roșu. Explicați: cine cere secrete față de părinți încearcă să izoleze copilul. Copilul trebuie să știe că poate spune oricând, fără să fie certat.`);

  // 9. Adevărat sau fals (Anexa 3) cu declanșatoare
  s = add("CONTINUT", S2);
  s.addText("Adevărat sau fals?", { placeholder: "title" });
  pill(s, "5 min · votăm");
  const af = [
    ["Dacă primesc un mesaj de la o persoană necunoscută, îl pot deschide fără teamă.", false, "Mesajele și linkurile de la necunoscuți pot ascunde înșelătorii sau programe periculoase."],
    ["O imagine poate fi distribuită dacă ceri acordul persoanelor care apar în ea.", true, "Acordul e obligatoriu. Și cu acord, ne gândim: îi poate face rău mai târziu?"],
    ["Unii utilizatori se pot ascunde după profiluri false pentru a câștiga încredere.", true, "Vârsta, poza și numele pot fi inventate. Încrederea se câștigă în timp, offline."],
    ["Dacă o informație de pe internet pare veridică, nu trebuie verificată.", false, "Verificăm sursa, data și comparăm cu alte surse sigure."],
    ["Un prieten care ține la mine niciodată nu-mi va cere să fac lucruri ciudate.", false, "Și prietenii pot face presiune, iar un cont poate fi spart. Contează ce cere, nu cine."],
    ["Nimeni nu are dreptul să mă oblige să fac ceea ce nu-mi place.", true, "Corpul, imaginile și datele mele îmi aparțin. Pot spune NU și pot cere ajutor."],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.4 + Math.floor(i / 3) * 2.75;
    box(s, [{ text: `${i + 1}. `, options: { bold: true, color: C.accent2 } }, { text: af[i][0] }], { x, y, w: 3.85, h: 1.35, fill: C.background2, color: C.text2, fontSize: 15, bold: true, shadow: true, name: `3d-af${i}`, margin: [6, 12, 6, 12] });
    box(s, [{ text: af[i][1] ? "ADEVĂRAT · " : "FALS · ", options: { bold: true } }, { text: af[i][2] }], { x, y: y + 1.45, w: 3.85, h: 1.1, fill: af[i][1] ? C.accent5 : C.accent4, color: C.background1, fontSize: 13, name: `afr${i}`, margin: [4, 12, 4, 12] });
    trigger(`3d-af${i}`, [`afr${i}`], "zoom");
  }
  s.addNotes(`[5 min] EXERCIȚIU DE ANALIZĂ (Anexa 3 din resursă). Copiii primesc aceleași afirmații.
Citiți afirmația; părinții ridică VERDE pentru ADEVĂRAT și ROȘU pentru FALS.
DECLANȘATOR: faceți CLIC pe cartonașul cu afirmația pentru a afișa răspunsul și argumentul.
Răspunsuri: 1 FALS, 2 ADEVĂRAT, 3 ADEVĂRAT, 4 FALS, 5 FALS, 6 ADEVĂRAT.
Afirmația 5 surprinde adesea: discutați că presiunea vine des de la persoane cunoscute, iar un cont poate fi preluat de altcineva.
Idee pentru acasă: jucați acest „Adevărat sau fals?” cu copilul. Întrebați-l ce a răspuns la școală.`);

  // 10. Oprim, blocăm, anunțăm
  s = add("CONTINUT", S2);
  s.addText("Când ceva nu e în regulă: trei pași simpli", { placeholder: "title" });
  pill(s, "2 min");
  const pas = [["FaHandPaper", "OPRIM", "Oprim comunicarea dacă persoana ne supără, ne cere ceva ciudat sau insistă.", C.accent4], ["FaBan", "BLOCĂM", "Blocăm persoanele prea insistente sau agresive. Păstrăm mesajele, nu le ștergem.", C.accent2], ["FaBullhorn", "ANUNȚĂM", "Spunem unui adult de încredere: părinte, învățător, diriginte, psiholog.", C.accent5]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.5, w: 3.85, h: 3.2, rectRadius: 0.2, fill: { color: pas[i][3] }, line: { type: "none" }, shadow: shadow(), objectName: `3d-pas${i}` });
    s.addImage({ data: await icon(pas[i][0]), x: x + 1.5, y: 1.75, w: 0.85, h: 0.85, altText: pas[i][1], objectName: `pas-i${i}` });
    T(s, [{ text: pas[i][1], options: { bold: true, fontSize: 26, breakLine: true, fontFace: "Cambria" } }, { text: pas[i][2], options: { fontSize: 15 } }], { x: x + 0.25, y: 2.75, w: 3.35, h: 1.85, color: C.background1, align: "center", name: `pas-t${i}` });
    click([`3d-pas${i}`, `pas-i${i}`, `pas-t${i}`], "up");
  }
  box(s, [{ text: "Partea părintelui: ", options: { bold: true, color: C.accent2 } }, { text: "când copilul vine la noi, ascultăm calm, îi mulțumim că ne-a spus și nu îi luăm telefonul ca pedeapsă. Altfel, data viitoare va tăcea." }], { x: 0.6, y: 5.0, w: 12.1, h: 1.3, fill: C.background2, color: C.text2, fontSize: 18, name: "parinte", margin: [10, 20, 10, 20] });
  click(["parinte"], "fade");
  s.addNotes(`[2 min] Pașii sunt formulați în resursă, în intervenția cadrului didactic: „Oprim o comunicare online dacă persoana ne supără sau insistă să facem ceva ce nu ne place. Blocăm persoanele care devin prea insistente sau agresive. Anunțăm un adult de încredere.”
3 CLICURI, câte unul pentru fiecare pas. Am adăugat: păstrăm mesajele ca dovadă.
CLIC 4: partea părintelui. Este cheia întregii întâlniri: pașii copilului funcționează doar dacă al treilea, ANUNȚĂM, este sigur pentru el.`);

  // =============== REFLECȚIE ===============
  const S3 = "Reflecție: studii de caz";
  pres.addSection({ title: S3 });
  s = await divider(S3, "02", "Studii de caz", "Detectivii lucrează în echipă: găsim semnele și propunem pași de siguranță", "s5", C.accent6, "Fotografie: doi copii râd în fața unei tablete");
  s.addNotes("Tranziție: „Ați găsit indiciile. Acum aveți o misiune în echipă.” Împărțiți părinții în 5 grupuri și dați fiecărui grup o fișă cu un caz.");

  // 12. Instrucțiuni
  s = add("CONTINUT", S3);
  s.addText("Misiunea în echipă", { placeholder: "title" });
  pill(s, "10 min · în grupuri", C.accent6);
  const ins = [["FaSearch", "Identificați semnele care arată că situația este periculoasă."], ["FaShieldAlt", "Descrieți ce informații sau ce consecințe sunt în joc."], ["FaRoute", "Propuneți pași de siguranță pentru copil."], ["FaComments", "Bonus pentru părinți: cum ar începe discuția părintele? Scrieți prima frază."]];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.1;
    const nn = await bubbleIcon(s, ins[i][0], 0.6, y, 0.8, i === 3 ? C.accent2 : C.accent6);
    const t = T(s, ins[i][1], { x: 1.6, y, w: 6.0, h: 0.8, fontSize: 19, valign: "middle", color: C.text2, bold: i === 3 });
    click([...nn, t], "wipe");
  }
  const names5 = [["Laura", "premiul primit de la un necunoscut", C.accent1], ["Andrei", "imaginea jenantă a unui coleg", C.accent2], ["Ionuț", "prietenul din jocul online", C.accent6], ["Maria", "comentariile răutăcioase", C.accent5], ["Ana", "prietenul de pe internet care cere imagini", C.accent4]];
  for (let i = 0; i < 5; i++) {
    const b = box(s, [{ text: `Grupul ${i + 1}: ${names5[i][0]}`, options: { bold: true, breakLine: true } }, { text: names5[i][1], options: { fontSize: 13 } }], { x: 8.1, y: 1.45 + i * 1.0, w: 4.6, h: 0.85, fill: names5[i][2], color: C.background1, fontSize: 16, r: 0.12, name: `3d-grup${i}`, margin: [4, 14, 4, 14] });
    auto([b], "up", i ? 120 : 400);
  }
  s.addNotes(`[10 min lucru + raportare pe următoarele slide-uri] REFLECȚIE · LUCRU ÎN GRUP (Anexa 4 din resursă). Fiecare grup primește un caz și cele trei întrebări din fișa elevilor. Pentru părinți am adăugat o a patra: „Cum ar începe discuția părintele?”
Grupurile apar automat în dreapta. 4 CLICURI pentru sarcini.
Anunțați timpul: 7 minute de lucru, apoi fiecare grup are aproximativ 1–2 minute să prezinte. Pe slide-urile următoare puteți afișa răspunsurile cu butoanele (declanșatoare).
NOTA BENE: cazurile sunt fictive. Dacă un părinte povestește o situație reală și actuală, mulțumiți-i, nu continuați explorarea în grup și discutați în privat, conform procedurii de protecție.`);

  // 13–17. Cazurile
  const cazuri = [
    { nume: "Laura", key: "s1", fy: 0.3, col: C.accent1, text: "Laura primește un mesaj de la o persoană necunoscută, care pare prietenoasă și îi spune că a câștigat un premiu. Îi cere câteva detalii pentru a putea primi acest premiu.",
      b: ["Semne", "Ce nu dăm", "Pași"], r: ["Necunoscut · premiu „câștigat” fără să participe · grabă · cere date personale.", "Nume complet, adresă, școală, telefon, parole, coduri, datele cardului părinților.", "Nu răspunde, nu deschide linkuri, blochează, arată mesajul părintelui."],
      p: "„Ai făcut foarte bine că mi-ai arătat. Hai să vedem împreună de unde vine mesajul.”" },
    { nume: "Andrei", key: "s5", fy: 0.4, col: C.accent2, text: "Andrei observă o imagine de la un eveniment, distribuită de colegii săi. Cineva îl încurajează să o distribuie dacă vrea să rămână în gașcă. În imagine apare un coleg într-o situație jenantă.",
      b: ["Pericol", "Consecințe", "Pași"], r: ["Presiunea grupului · imaginea umilește un coleg · distribuirea fără acord.", "Colegul e rănit și expus. Andrei devine parte la hărțuire. Imaginea nu mai poate fi oprită.", "Nu distribuie · îl sprijină pe coleg · anunță un adult (diriginte, părinte)."],
      p: "„E greu să spui NU grupului. Sunt mândru că te-ai gândit la colegul tău.”" },
    { nume: "Ionuț", key: "s3", fy: 0.3, col: C.accent6, text: "Ionuț se joacă online alături de prieteni. Într-un chat privat a primit o cerere de prietenie de la un jucător. După câteva zile de comunicare, această persoană îi cere să expedieze imagini cu el.",
      b: ["Semne", "Ce e periculos", "Pași"], r: ["Mutarea în chat privat · prietenie rapidă · cerere de imagini personale.", "Imaginile, numele real, școala, locul unde stă: pot fi folosite pentru șantaj.", "Nu trimite nimic · oprește discuția · păstrează mesajele · spune unui adult · raportează contul."],
      p: "„Nu ești în necaz. Persoana aceea a greșit, nu tu. Rezolvăm împreună.”" },
    { nume: "Maria", key: "s6", fy: 0.3, col: C.accent5, text: "Maria postează o imagine de la o activitate. La câteva ore după postare descoperă că a adunat multe vizualizări. Totodată observă că majoritatea comentariilor sunt glume răutăcioase, la care sunt implicați și colegii de școală.",
      b: ["Ce o afectează", "Consecințe", "Pași"], r: ["Râsul colegilor · numărul mare de vizualizări · sentimentul că „toată lumea vede”.", "Rușine, tristețe, retragere, refuz de a merge la școală.", "Nu răspunde agresiv · salvează comentariile · le raportează · vorbește cu părintele și dirigintele."],
      p: "„Îmi pare rău că ai trăit asta. Nu ești singură; vorbim împreună cu școala.”" },
    { nume: "Ana", key: "s4", fy: 0.4, col: C.accent4, text: "Ana comunică cu o persoană pe care a cunoscut-o pe internet. După o perioadă în care au vorbit despre interese și preferințe, se pare că s-au împrietenit. De câteva zile, acest prieten îi cere să-i trimită imagini cu ea ca să o cunoască mai bine.",
      b: ["Semne", "De ce e periculos", "Pași"], r: ["Încredere construită treptat · lingușire · cereri de imagini · poate și de secret.", "Așa începe manipularea (grooming): imaginile pot duce la șantaj și abuz.", "Nu trimite · nu șterge discuția · spune unui adult · ROȘU: poliție și servicii specializate."],
      p: "„Mulțumesc că ai avut încredere să-mi spui. Nu e vina ta. Te protejăm.”" },
  ];
  for (let ci = 0; ci < cazuri.length; ci++) {
    const k = cazuri[ci];
    s = add("CONTINUT", S3);
    s.addText(`Cazul ${ci + 1}: ${k.nume}`, { placeholder: "title" });
    pill(s, "2 min · raportare", k.col);
    await photo(s, k.key, 0.6, 1.35, 4.6, 2.6, `Fotografie ilustrativă pentru cazul lui ${k.nume}`, { name: `foto-caz${ci}`, fy: k.fy });
    caseTag(s, "CAZ FICTIV · DIN RESURSĂ", 0.6, 4.15);
    box(s, k.text, { x: 0.6, y: 4.7, w: 4.6, h: 2.0, fill: C.background2, color: C.text1, fontSize: 14, valign: "top", margin: [10, 14, 10, 14] });
    for (let j = 0; j < 3; j++) {
      const y = 1.35 + j * 1.3;
      box(s, k.b[j], { x: 5.6, y, w: 2.15, h: 1.1, fill: k.col, color: C.background1, fontSize: 16, bold: true, align: "center", r: 0.15, name: `3d-b${j}`, margin: 2 });
      box(s, k.r[j], { x: 7.9, y, w: 4.85, h: 1.1, fill: C.background1, line: { color: k.col, width: 1.5 }, color: C.text2, fontSize: 14, name: `r${j}`, margin: [4, 12, 4, 12] });
      trigger(`3d-b${j}`, [`r${j}`], "wipe");
    }
    box(s, [{ text: "Prima frază a părintelui: ", options: { bold: true, color: C.accent3 } }, { text: k.p, options: { italic: true } }], { x: 5.6, y: 5.35, w: 7.15, h: 1.35, fill: C.text2, color: C.background1, fontSize: 17, name: "fraza", margin: [8, 18, 8, 18] });
    click(["fraza"], "up");
    s.addNotes(`[2 min] RAPORTAREA grupului ${ci + 1} (${k.nume}).
Grupul prezintă. Apoi completați cu butoanele: DECLANȘATOARE: CLIC pe butoanele colorate din stânga („${k.b.join("”, „")}”) pentru a afișa răspunsul de alături. Le puteți apăsa în orice ordine.
Răspunsuri: ${k.b.map((b, j) => `${b}: ${k.r[j]}`).join(" | ")}
CLIC (săgeată): prima frază a părintelui. Întrebați grupul ce frază au scris ei.${ci === 4 ? `
NOTA BENE (Ana): este o situație de risc grav. Copilul nu este vinovat. Nu se cere copilului să trimită sau să arate imaginile; nu se confruntă singur persoana. Se păstrează conversația și se cere ajutorul poliției și al serviciilor specializate.` : ""}`);
  }

  // =============== EXTENSIE ===============
  const S4 = "Extensie";
  pres.addSection({ title: S4 });
  s = await divider(S4, "03", "Cine ne poate ajuta?", "Fiecare copil are dreptul să fie în siguranță și protejat online", "lighthouse", C.accent5, "Fotografie: far luminând noaptea");
  s.addNotes("Tranziție: „Ultima misiune a detectivilor este una foarte importantă: să descoperim cine ne poate ajuta când întâlnim un pericol pe internet.” (formularea din resursă)");

  // 19. Farul persoanelor de încredere (Anexa 5)
  s = add("CONTINUT", S4);
  s.addText("Farul nostru: persoanele de încredere", { placeholder: "title" });
  pill(s, "5 min · individual", C.accent5);
  s.addImage({ data: await svgPng(art.lighthouse()), x: 0.4, y: 1.3, w: 4.2, h: 4.2, altText: "Ilustrație: un far care luminează", objectName: "far-svg" });
  s.addShape(pres.shapes.TRAPEZOID, { x: 3.0, y: 2.3, w: 1.6, h: 1.4, fill: { color: C.accent3, transparency: 60 }, line: { type: "none" }, rotate: 90, objectName: "raza" });
  const circ = [["FAMILIE", ["Mama, tata", "Bunici, frați mai mari", "Mătuși, unchi"], C.accent2, 5.0, 1.45], ["ȘCOALĂ", ["Învățătorul, dirigintele", "Psihologul școlar", "Un profesor apropiat"], C.accent1, 8.95, 1.45], ["COMUNITATE", ["Medicul de familie", "Antrenorul", "Poliția, 112, serviciile de sprijin"], C.accent6, 6.95, 4.1]];
  for (let i = 0; i < 3; i++) {
    const [t, items, col, x, y] = circ[i];
    s.addShape(pres.shapes.OVAL, { x, y, w: 3.6, h: 2.55, fill: { color: C.background1 }, line: { color: col, width: 3, dashType: "dash" }, objectName: `cerc${i}` });
    T(s, t, { x, y: y + 0.25, w: 3.6, h: 0.45, align: "center", fontSize: 18, bold: true, color: col, name: `cerc-t${i}`, charSpacing: 2 });
    const it = T(s, items.map((v, j) => ({ text: v, options: { breakLine: j < items.length - 1 } })), { x: x + 0.35, y: y + 0.8, w: 2.9, h: 1.4, align: "center", fontSize: 14, color: C.text2, paraSpaceAfter: 3, name: `cerc-i${i}` });
    click([`cerc${i}`, `cerc-t${i}`], "zoom");
    click([it], "fade");
  }
  box(s, "Întrebare pentru acasă: „La cine ai merge tu, dacă ceva online te-ar speria?”", { x: 0.6, y: 5.75, w: 6.0, h: 0.95, fill: C.text2, color: C.background1, fontSize: 16, bold: true, name: "far-intrebare", margin: [6, 16, 6, 16] });
  click(["far-intrebare"], "up");
  s.addNotes(`[5 min] EXERCIȚIU DE REFLECȚIE (Anexa 5 din resursă). Copiii completează la lecție un far cu trei cercuri: FAMILIE, ȘCOALĂ, COMUNITATE.
Dați părinților fișa „Farul nostru”. Fiecare scrie, pentru copilul lui, cel puțin o persoană în fiecare cerc.
6 CLICURI: fiecare cerc apare, apoi exemplele din el. CLIC 7: întrebarea pentru acasă.
Discuție: „A fost ușor să găsiți persoane în fiecare cerc? Știe copilul vostru că le poate cere ajutor? Le are numărul de telefon?”
Pe flipchart puteți desena un far comun al grupului, ca la clasă.
Mesaj din resursă: „Fiecare copil are dreptul să fie în siguranță și protejat în mediul online. Este important să știți că mereu există persoane care ne pot ajuta.”`);

  // 20. Explorare siguronline.md
  s = add("CONTINUT", S4);
  s.addText("Explorare ghidată: siguronline.md", { placeholder: "title" });
  pill(s, "2 min", C.accent5);
  box(s, [{ text: "siguronline.md", options: { bold: true, fontSize: 30, fontFace: "Cambria", color: C.background1, hyperlink: { url: "https://siguronline.md", tooltip: "Deschide siguronline.md" }, breakLine: true } }, { text: "Centrul de Siguranță Digitală", options: { fontSize: 17, color: C.accent3 } }], { x: 0.6, y: 1.45, w: 5.6, h: 1.8, fill: C.text2, color: C.background1, align: "center", name: "3d-site", margin: 10 });
  T(s, "Resursa o descrie „ca un ghid care ne arată pas cu pas cum să fim în siguranță online și ne ajută cu informații utile”.", { x: 0.6, y: 3.5, w: 5.6, h: 1.2, fontSize: 16, italic: true, color: C.text2 });
  const site = [["FaCompass", "Secțiunile principale", "Pentru copii, părinți și cadre didactice."], ["FaBook", "Resurse disponibile", "Ghiduri, fișe, scenarii didactice."], ["FaLifeRing", "Cum soliciți ajutor", "Unde semnalezi un conținut sau o situație periculoasă."]];
  for (let i = 0; i < 3; i++) {
    const y = 1.45 + i * 1.6;
    const c = card(s, 6.7, y, 6.05, 1.4, C.background2);
    const nn = await bubbleIcon(s, site[i][0], 6.95, y + 0.3, 0.8, C.accent5);
    const t = T(s, [{ text: site[i][1], options: { bold: true, fontSize: 18, color: C.text2, breakLine: true } }, { text: site[i][2], options: { fontSize: 15 } }], { x: 8.0, y: y + 0.2, w: 4.6, h: 1.0, valign: "middle" });
    click([c, ...nn, t], "wipe");
  }
  box(s, "Copiii au explorat la lecție aceeași platformă. Rugați-i să v-o arate!", { x: 0.6, y: 5.0, w: 5.6, h: 1.1, fill: C.background2, color: C.text2, fontSize: 16, bold: true, name: "arata", margin: [6, 14, 6, 14] });
  s.addNotes(`[2 min] EXPLORARE GHIDATĂ (din resursă: elevii accesează siguronline.md și observă secțiunile principale, resursele și modalitățile de a solicita ajutor).
Dacă aveți internet în sală: faceți CLIC pe numele site-ului (link) și arătați live 1–2 minute. Fără internet: parcurgeți cele 3 carduri (3 clicuri).
Verificați înainte de sesiune ce secțiuni are site-ul acum și unde se face semnalarea, ca să le puteți arăta exact.`);

  // 21. Misiunea de familie
  s = add("CONTINUT", S4);
  s.addText("Misiunea de familie", { placeholder: "title" });
  pill(s, "1 min", C.accent5);
  const mis = [["FaQuestionCircle", "Puneți o întrebare-indiciu", "Alegeți una dintre întrebările de azi și discutați-o liniștit, la masă sau pe drum."], ["FaCheckCircle", "Jucați „Adevărat sau fals?”", "Cereți-i copilului să vă explice el răspunsurile. Lăsați-l să fie expertul."], ["FaLightbulb", "Desenați farul familiei", "Scrieți împreună persoanele de încredere și numerele lor de telefon."], ["FaClipboardList", "Scrieți 3 reguli de siguranță", "Ca în fișa elevilor: reguli simple, pentru fiecare copil, valabile și pentru adulți."]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.45 + Math.floor(i / 2) * 2.45;
    const c = card(s, x, y, 5.95, 2.2, C.background2, { name: `3d-mis${i}` });
    const nn = await bubbleIcon(s, mis[i][0], x + 0.3, y + 0.35, 0.9, [C.accent1, C.accent2, C.accent3, C.accent6][i], i === 2 ? "#17324D" : "#FFFFFF");
    const t = T(s, [{ text: mis[i][1], options: { bold: true, fontSize: 19, color: C.text2, breakLine: true } }, { text: mis[i][2], options: { fontSize: 15 } }], { x: x + 1.45, y: y + 0.3, w: 4.3, h: 1.6 });
    click([c, ...nn, t], "zoom");
  }
  s.addNotes(`[1 min] Misiunea continuă activitățile din resursă acasă. 4 CLICURI.
Rugați părinții să aleagă cel puțin una și să o noteze pe spatele fișei „Farul nostru”.
La resursa școlară, lecția se încheie cu afișul „Siguranța digitală pentru fiecare copil” pe panoul clasei. Acasă, „afișul” poate fi farul familiei, lipit pe frigider.`);

  // 22. Oglinda
  s = add("CONTINUT", S4);
  s.addText("Oglinda părintelui", { placeholder: "title" });
  pill(s, "2 min · în liniște", C.accent6);
  s.addImage({ data: await svgPng(art.mirror(), 700), x: 0.9, y: 1.4, w: 3.5, h: 5.25, altText: "Ilustrație: o oglindă", objectName: "oglinda" });
  T(s, "Eu, ca părinte în lumea digitală a copilului meu…", { x: 5.0, y: 1.45, w: 7.7, h: 0.6, fontSize: 21, italic: true, bold: true, color: C.accent6, fontFace: "Cambria" });
  const mir = ["Un lucru pe care îl știu deja bine:", "Un indiciu pe care îl voi explica copilului meu:", "O întrebare pe care i-o voi pune săptămâna aceasta:", "Ceva ce voi face diferit când îmi spune o problemă:"];
  for (let i = 0; i < mir.length; i++) {
    const y = 2.3 + i * 1.08;
    box(s, `${i + 1}`, { shape: pres.shapes.OVAL, x: 5.0, y: y + 0.1, w: 0.6, h: 0.6, fill: C.accent6, color: C.background1, fontSize: 16, bold: true, align: "center", margin: 0, name: `m-n${i}` });
    box(s, mir[i], { x: 5.8, y, w: 6.9, h: 0.85, fill: C.background2, color: C.text2, fontSize: 17, name: `m-t${i}`, margin: [4, 14, 4, 14] });
    click([`m-n${i}`, `m-t${i}`], "fade");
  }
  s.addNotes(`[2 min] IMAGINE DE REFLECȚIE. Muzică încetă, dacă se poate. Fiecare răspunde în gând sau pe o foaie; nu se citește cu voce tare.
4 CLICURI, câte o întrebare. Lăsați 20–30 de secunde după fiecare.
La final, invitați 1–2 voluntari să spună doar întrebarea pe care o vor pune copilului.`);

  // 23. Final
  s = add("TITLU_INTUNECAT", S4);
  cur().transition = "push";
  await photo(s, "lighthouse", 7.6, 0, W - 7.6, H, "Fotografie: far luminând noaptea", { radius: 0, name: "foto-far2" });
  s.addText("Siguranța digitală pentru fiecare copil", { placeholder: "title" });
  s.addText("Copiii învață să observe indiciile, să spună NU și să ceară ajutor. Noi suntem farul spre care se pot întoarce oricând.", { placeholder: "sub" });
  box(s, [{ text: "Unde cerem ajutor", options: { bold: true, color: C.accent3, breakLine: true } },
    { text: "112: pericol imediat", options: { bullet: true, breakLine: true } },
    { text: "siguronline.md: informații și semnalare", options: { bullet: true, breakLine: true } },
    { text: "Școala: diriginte, psiholog școlar", options: { bullet: true, breakLine: true } },
    { text: "Linie de sprijin: ____________", options: { bullet: true } }],
    { x: 8.1, y: 4.3, w: 4.7, h: 2.5, fill: C.text2, tr: 12, color: C.background1, fontSize: 15, valign: "top", psa: 4, margin: [14, 18, 14, 18], name: "contacte" });
  T(s, "Mulțumim! Pentru o discuție individuală, ne găsiți după întâlnire.", { x: 0.7, y: 6.2, w: 6.8, h: 0.5, fontSize: 15, italic: true, color: C.accent3, name: "multumim" });
  auto(["contacte"], "up", 300);
  auto(["multumim"], "fade", 200);
  s.addNotes(`Mesajul final reia formula resursei: fiecare copil are dreptul să fie în siguranță și protejat online, iar mereu există persoane care îl pot ajuta.
Mulțumiți, reamintiți misiunea de familie și disponibilitatea pentru discuții individuale. Orice informație privind siguranța unui copil se gestionează conform procedurilor de protecție.
ÎNAINTE de sesiune: completați linia de sprijin și contactele actualizate din comunitatea voastră; verificați pe siguronline.md modalitatea actuală de semnalare.`);

  // 24. Surse
  s = add("CONTINUT", S4);
  s.addText("Surse", { placeholder: "title" });
  const credits = [{ text: "Conținut adaptat după: Resursa didactică „Siguranța digitală pentru fiecare copil”, Ministerul Educației și Cercetării al Republicii Moldova / Centrul de Siguranță Digitală, Chișinău, 2025. siguronline.md", options: { bullet: true, breakLine: true } },
    ...[...used].filter((k) => PHOTOS[k].credit).map((k) => ({ text: PHOTOS[k].credit, options: { bullet: true, breakLine: true } }))];
  delete credits[credits.length - 1].options.breakLine;
  T(s, credits, { x: 0.6, y: 1.5, w: 12.1, h: 5.2, fontSize: 14, color: "4A5A6A", paraSpaceAfter: 6 });
  s.addNotes("Atribuirea surselor. Acest slide nu se prezintă; poate fi ascuns.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  fs.writeFileSync(SPEC_OUT, JSON.stringify(spec, null, 1));
  console.log("wrote", OUT, "slides", slideNo);
})().catch((e) => { console.error(e); process.exit(1); });
