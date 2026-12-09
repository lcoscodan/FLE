// v2: real photos, animations, triggers, case studies, 3D bevel shapes
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const fs = require("fs");
const React = require("react");
const RDS = require("react-dom/server");
const fa = require("react-icons/fa");
const art = require("./art");
const { applyTheme } = require(process.env.SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck2.pptx";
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
  pres.title = "Siguranța online și viața digitală";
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
      { text: { text: "Împreună în adolescență · Siguranța online și viața digitală", options: { x: 0.6, y: 7.0, w: 7, h: 0.3, fontSize: 10, color: "6B7C8C", margin: 0 } } },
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

  // =============== Deschidere ===============
  const S1 = "Deschidere";
  pres.addSection({ title: S1 });

  // 1. Title
  let s = add("TITLU_INTUNECAT", S1);
  if (PHOTOS.lighthouse) {
    await photo(s, "lighthouse", 7.6, 0, W - 7.6, H, "Fotografie: far luminând noaptea", { radius: 0, name: "foto-far" });
  } else s.addImage({ data: await svgPng(art.lighthouse()), x: 7.9, y: 1.15, w: 5, h: 5, altText: "far", objectName: "foto-far" });
  T(s, "ÎMPREUNĂ ÎN ADOLESCENȚĂ · ÎNTÂLNIRE CU PĂRINȚII", { x: 0.7, y: 1.3, w: 6.6, h: 0.4, fontSize: 14, bold: true, color: C.accent3, charSpacing: 2 });
  s.addText("Siguranța online și viața digitală", { placeholder: "title" });
  s.addText("Cum rămânem un reper de încredere pentru adolescenții noștri, și online", { placeholder: "sub" });
  T(s, "60 de minute · interactiv", { x: 0.7, y: 6.0, w: 5, h: 0.4, fontSize: 14, color: C.accent3, bold: true, name: "durata" });
  auto(["durata"], "fade", 400);
  s.addNotes(`[Înainte de început] Pe mese: post-it-uri, pixuri, câte 3 cartonașe (verde, galben, roșu) pentru fiecare participant, frunze de hârtie pentru „Copacul ideilor”, fișa „Acordul digital al familiei noastre”. Pe flipchart: un copac desenat.
Metafora întâlnirii: FARUL. Farul nu conduce barca și nu o oprește din drum. Stă pe loc, luminează și arată unde sunt stâncile. Așa putem fi și noi pentru adolescenți în lumea online: un reper de încredere, nu un detectiv și nici un expert tehnic.
Spuneți: „Bine ați venit! Azi nu vom învăța aplicații, ci cum să rămânem aproape de copiii noștri și atunci când sunt online.”
Prezentarea are animații: avansați cu clic sau săgeată. Pe unele slide-uri există butoane (declanșatoare): faceți clic DIRECT pe obiect, indicat în notițe.`);

  // 2. Ridicați mâna dacă
  s = add("CONTINUT", S1);
  s.addText("Ridicați mâna dacă, la 15 ani…", { placeholder: "title" });
  pill(s, "3 min · spărgător de gheață");
  if (PHOTOS.retro) await photo(s, "retro", 0.6, 1.45, 4.4, 5.25, "Fotografie: obiect de altădată (telefon fix / casetă)", { name: "foto-retro" });
  const HX = PHOTOS.retro ? 0 : -4.2, HW = PHOTOS.retro ? 0 : 4.2;
  const hands = [
    ["FaPhoneAlt", "…ați vorbit ore întregi la telefonul fix"],
    ["FaUsers", "…vă întâlneați cu prietenii pe scara blocului"],
    ["FaMusic", "…ați ascultat o casetă până s-a rupt banda"],
    ["FaUserSecret", "…ați avut un secret pe care părinții nu l-au aflat"],
    ["FaUserFriends", "…ați făcut ceva doar ca să fiți acceptați în grup"],
  ];
  for (let i = 0; i < hands.length; i++) {
    const y = 1.45 + i * 0.86;
    const names = [`mana-c${i}`, `mana-i${i}`];
    await bubbleIcon(s, hands[i][0], 5.4 + HX, y + 0.06, 0.62, [C.accent1, C.accent1, C.accent2, C.accent6, C.accent4][i], "#FFFFFF", names);
    T(s, hands[i][1], { x: 6.2 + HX, y, w: 6.5 + HW, h: 0.75, fontSize: 19, valign: "middle", color: C.text2, name: `mana-t${i}` });
    click([`mana-c${i}`, `mana-i${i}`, `mana-t${i}`], "wipe");
  }
  box(s, "Adolescența nu s-a schimbat. S-a schimbat decorul.", { x: 5.4 + HX, y: 5.95, w: 7.3 + HW, h: 0.75, fill: C.text2, color: C.background1, fontSize: 19, bold: true, name: "mana-concluzie", fontFace: "Cambria" });
  click(["mana-concluzie"], "zoom");
  s.addNotes(`[3 min] SPĂRGĂTOR DE GHEAȚĂ, pentru a crea legătura cu grupul.
Instrucțiune: „Vă citesc câteva afirmații. Ridicați mâna dacă vi se potrivește. Nu e nevoie de explicații.”
Fiecare CLIC aduce o afirmație nouă (5 clicuri). După fiecare, priviți sala și comentați scurt cu căldură („Văd că suntem mulți!”).
La afirmațiile 4 și 5 faceți o pauză: „Ce simțeați atunci? Ce ar fi făcut părinții dacă ar fi aflat?”
Al 6-lea CLIC: mesajul „Adolescența nu s-a schimbat. S-a schimbat decorul.” Legătura: nevoile de prietenie, intimitate, apartenență și autonomie sunt aceleași; azi, o parte din ele se trăiesc online.`);

  // 3. Atunci și acum
  s = add("CONTINUT", S1);
  s.addText("Atunci și acum", { placeholder: "title" });
  pill(s, "2 min · în perechi");
  if (PHOTOS.retro2 && PHOTOS.teen) {
  await photo(s, "retro2", 0.6, 1.45, 5.2, 3.5, "Fotografie: casetă audio și căști, obiecte ale adolescenței de altădată", { name: "foto-atunci" });
  await photo(s, "teen", 6.15, 1.45, 6.55, 3.5, "Fotografie: tineri folosind telefoane mobile", { name: "foto-acum" });
  } else {
  s.addImage({ data: await svgPng(art.thenNow(), 1800), x: 2.95, y: 1.4, w: 7.44, h: 3.7, altText: "Ilustrație: scara blocului cu prieteni și o casetă, față în față cu un adolescent singur cu telefonul", objectName: "foto-atunci" });
  }
  if (PHOTOS.retro2 && PHOTOS.teen) {
  box(s, "ATUNCI", { x: 0.85, y: 1.7, w: 1.4, h: 0.42, fill: "9C7148", color: C.background1, fontSize: 13, bold: true, align: "center", r: 0.21, margin: 0 });
  box(s, "ACUM", { x: 6.4, y: 1.7, w: 1.4, h: 0.42, fill: C.accent1, color: C.background1, fontSize: 13, bold: true, align: "center", r: 0.21, margin: 0 });
  }
  T(s, [
    { text: "Întoarceți-vă spre colegul de alături: ", options: { bold: true, color: C.text2 } },
    { text: "unde vă retrăgeați la 15 ani pentru liniște, prieteni și relaxare? Care este „scara blocului” a copilului vostru astăzi?" },
  ], { x: 0.6, y: 5.2, w: 12.1, h: 0.8, fontSize: 18 });
  box(s, "Nevoia de spațiu personal, apartenență și autonomie a rămas aceeași. Azi învățăm cum o susținem, păstrând siguranța.", { x: 0.6, y: 6.05, w: 12.1, h: 0.7, fill: C.background2, color: C.accent2, italic: true, fontSize: 17, fontFace: "Cambria", name: "acum-concluzie" });
  click(["acum-concluzie"], "wipe");
  s.addNotes(`[2 min] Întrebarea de conectare din ghid, în perechi, câte 30 de secunde fiecare. Culegeți 2–3 răspunsuri în plen, într-o singură frază (scara blocului, o carte, muzica la căști, telefonul fix…).
CLIC: concluzia. Mesaj: mediul online nu este pentru adolescenți un spațiu separat în care doar intră și ies, ci parte firească a felului în care își construiesc prieteniile, își explorează identitatea și se relaxează.`);

  // 4. Iceberg (user image)
  s = add("FOTO_PLIN", S1);
  await photo(s, "iceberg", 0, 0, W, H, "Imagine: un telefon care plutește ca un iceberg, cu o parte mare ascunsă sub apă", { radius: 0, fy: 0.75, name: "foto-iceberg" });
  s.addText("Ce se vede deasupra apei?", { placeholder: "title" });
  box(s, "3 min · reflecție", { x: 10.35, y: 0.5, w: 2.4, h: 0.55, fill: C.accent2, color: C.background1, fontSize: 14, bold: true, align: "center", r: 0.27, margin: 0 });
  box(s, [
    { text: "Ce caută adolescentul acolo", options: { bold: true, color: C.accent3, fontSize: 18, breakLine: true } },
    { text: "Prieteni și apartenență", options: { bullet: true, breakLine: true } },
    { text: "Identitate: cine sunt eu?", options: { bullet: true, breakLine: true } },
    { text: "Relaxare, joc, muzică", options: { bullet: true, breakLine: true } },
    { text: "Învățare și informație", options: { bullet: true } },
  ], { x: 0.5, y: 2.55, w: 4.0, h: 2.6, fill: C.text2, tr: 15, color: C.background1, fontSize: 16, valign: "top", psa: 6, name: "ice-stanga", margin: [12, 16, 12, 16] });
  box(s, [
    { text: "Ce poate rămâne ascuns", options: { bold: true, color: C.accent3, fontSize: 18, breakLine: true } },
    { text: "Hărțuire și excludere", options: { bullet: true, breakLine: true } },
    { text: "Presiune, control, șantaj", options: { bullet: true, breakLine: true } },
    { text: "Persoane necunoscute", options: { bullet: true, breakLine: true } },
    { text: "Oboseală, anxietate, izolare", options: { bullet: true } },
  ], { x: 8.85, y: 2.55, w: 4.0, h: 2.6, fill: C.text2, tr: 15, color: C.background1, fontSize: 16, valign: "top", psa: 6, name: "ice-dreapta", margin: [12, 16, 12, 16] });
  box(s, "Azi coborâm împreună sub suprafață, fără panică și fără să închidem ochii.", { x: 2.4, y: 5.9, w: 8.5, h: 0.8, fill: C.background1, tr: 8, color: C.text2, fontSize: 19, bold: true, align: "center", fontFace: "Cambria", name: "ice-final" });
  click(["ice-stanga"], "up");
  click(["ice-dreapta"], "up");
  click(["ice-final"], "zoom");
  s.addNotes(`[3 min] IMAGINE DE REFLECȚIE. Lăsați imaginea pe ecran 10 secunde în tăcere. Întrebați: „Ce vedeți deasupra apei? Ce credeți că e dedesubt?”
Deasupra apei vedem doar ecranul și orele petrecute pe telefon. Sub apă este viața adolescentului.
CLIC 1: ce caută adolescentul online (prieteni, identitate, relaxare, învățare). Întrebați: „Ce ar pierde copilul vostru dacă i-am lua complet telefonul?”
CLIC 2: ce poate rămâne ascuns: riscurile pe care le vom discuta azi.
CLIC 3: mesajul de legătură cu sesiunea. Scopul nu este ca adulții să devină experți tehnici sau „detectivi”, ci să rămână un reper de încredere și un sprijin calm.`);

  // 5. Harta + acord
  s = add("CONTINUT", S1);
  s.addText("Harta întâlnirii noastre", { placeholder: "title" });
  pill(s, "1 min");
  const stops = [["FaHandshake", "Deschidere", "11 min", C.accent1], ["FaTrafficLight", "Riscuri și semne", "18 min", C.accent2], ["FaLifeRing", "Când apare un incident", "16 min", C.accent4], ["FaHome", "Reguli în familie", "7 min", C.accent5], ["FaSeedling", "Ce iau cu mine", "5 min", C.accent6]];
  s.addShape(pres.shapes.LINE, { x: 1.45, y: 2.2, w: 9.6, h: 0, line: { color: "C9D6DF", width: 3, dashType: "dash" }, objectName: "drum" });
  for (let i = 0; i < stops.length; i++) {
    const x = 0.85 + i * 2.4;
    const nn = await bubbleIcon(s, stops[i][0], x + 0.1, 1.5, 1.4, stops[i][3], "#FFFFFF", [`3d-statie${i}`, `statie-i${i}`]);
    const t1 = T(s, stops[i][1], { x: x - 0.4, y: 3.05, w: 2.4, h: 0.4, fontSize: 16, bold: true, align: "center", color: C.text2 });
    const t2 = T(s, stops[i][2], { x: x - 0.4, y: 3.45, w: 2.4, h: 0.35, fontSize: 14, align: "center", color: "5A6B7B" });
    auto([...nn, t1, t2], "fade", i === 0 ? 0 : 150);
  }
  card(s, 0.6, 4.25, 12.1, 2.45, C.background2);
  T(s, "Acordul nostru de azi", { x: 0.95, y: 4.45, w: 6, h: 0.45, fontSize: 20, bold: true, color: C.text2, fontFace: "Cambria" });
  const rules = [["FaComments", "Vorbim despre situații, nu despre persoane."], ["FaHandPaper", "Oricine poate spune „pas”."], ["FaHeart", "Nu căutăm vinovați, căutăm soluții."], ["FaUserShield", "Pentru o situație personală: o discuție în privat, după sesiune."]];
  for (let i = 0; i < 4; i++) {
    const x = 0.95 + (i % 2) * 5.9, y = 5.05 + Math.floor(i / 2) * 0.75;
    await bubbleIcon(s, rules[i][0], x, y, 0.55, C.text2);
    T(s, rules[i][1], { x: x + 0.75, y, w: 5.0, h: 0.55, fontSize: 16, valign: "middle" });
  }
  s.addNotes(`[1 min] Stațiile apar automat. Prezentați traseul și acordul de grup.
Atenție: nu promiteți confidențialitate absolută. Dacă cineva aduce o situație reală și actuală despre siguranța unui copil, mulțumiți-i, opriți explorarea publică și propuneți o discuție individuală, conform procedurii de protecție.`);

  // 6. Prima preocupare
  s = add("CONTINUT", S1);
  s.addText("Primul gând care vă vine în minte", { placeholder: "title" });
  pill(s, "2 min · post-it");
  T(s, "Care este preocuparea care vă vine prima în minte când vă gândiți la viața online a adolescentului vostru?", { x: 0.6, y: 1.45, w: 12.1, h: 0.8, fontSize: 20, color: C.text2 });
  const notes = [["Timpul online", "F9E79F"], ["Somnul", "BDE7DE"], ["Persoane necunoscute", "F8C9BB"], ["Date personale", "D8CEF6"], ["Comentarii jignitoare", "F9E79F"], ["Jocurile online", "BDE7DE"], ["Certuri pe telefon", "F8C9BB"], ["Preocuparea voastră?", "FFFFFF"]];
  for (let i = 0; i < notes.length; i++) {
    const x = 0.75 + (i % 4) * 3.05, y = 2.5 + Math.floor(i / 4) * 1.75, last = i === notes.length - 1;
    const b = box(s, notes[i][0], { shape: pres.shapes.RECTANGLE, x, y, w: 2.7, h: 1.45, fill: notes[i][1], line: last ? { color: "8A9BA8", width: 1.5, dashType: "dash" } : { type: "none" }, shadow: !last, rotate: [-2, 1.5, -1, 2][i % 4], fontSize: 18, bold: !last, italic: last, align: "center", color: last ? "5A6B7B" : C.text2 });
    auto([b], "zoom", i === 0 ? 300 : 120);
  }
  box(s, "Întrebarea nu este „dacă” e online, ci cum rămânem aproape, cum stabilim limite și cum reacționăm când apare un risc.", { x: 0.6, y: 6.05, w: 12.1, h: 0.75, fill: C.text2, color: C.background1, fontSize: 16, bold: true, name: "preoc-concluzie" });
  click(["preoc-concluzie"], "wipe");
  s.addNotes(`[2 min] Post-it-urile de pe ecran apar automat, ca exemple. Fiecare părinte scrie UN cuvânt pe un post-it și îl lipește pe flipchart.
Grupați-le pe teme, fără a atribui răspunsurile unor persoane. CLIC: concluzia. Viața digitală aduce atât oportunități, cât și întrebări.
Nota bene: nu transformați runda într-o discuție despre cazuri concrete. Dacă un participant începe să descrie o situație sensibilă, mulțumiți-i pentru încredere și propuneți continuarea individuală.`);

  // =============== Riscuri ===============
  const S2 = "Riscuri și semne de alarmă";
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
  s = await divider(S2, "01", "Riscuri și semne de alarmă", "Ce vedem, ce nu vedem și cum evaluăm calm o situație", "night", C.accent2, "Fotografie: adolescent cu telefonul în mână");
  s.addNotes("Tranziție: trecem de la preocupări la informație. Scopul: să recunoaștem semnele și să evaluăm echilibrat, fără să minimalizăm și fără să intrăm în panică.");

  // 8. Semne
  s = add("CONTINUT", S2);
  s.addText("Dincolo de orele petrecute online", { placeholder: "title" });
  pill(s, "3 min · brainstorming");
  if (PHOTOS.night) await photo(s, "night", 0.6, 1.45, 4.6, 5.3, "Fotografie: persoană care folosește telefonul", { name: "foto-semne", fx: 0.5 });
  else s.addImage({ data: await svgPng(art.phoneChat(), 800), x: 1.4, y: 1.45, w: 2.98, h: 5.3, altText: "Ilustrație: ecran de telefon cu mesaje", objectName: "foto-semne" });
  T(s, "După ce semne concrete vă dați seama că telefonul a început să strice echilibrul adolescentului?", { x: 5.6, y: 1.45, w: 7.1, h: 0.9, fontSize: 20, bold: true, color: C.text2 });
  const signs = [["FaBed", "Oboseala dimineața"], ["FaBolt", "Iritare când i se cere să lase telefonul"], ["FaUtensils", "Izolare în timpul mesei"], ["FaChartLine", "Rezultate școlare în scădere"], ["FaFutbol", "Renunță la sport și pasiuni"]];
  for (let i = 0; i < signs.length; i++) {
    const y = 2.55 + i * 0.62;
    const nn = await bubbleIcon(s, signs[i][0], 5.6, y, 0.5, "1F5F7A");
    const t = T(s, signs[i][1], { x: 6.25, y, w: 6.4, h: 0.5, fontSize: 16, valign: "middle" });
    click([...nn, t], "wipe");
  }
  box(s, [
    { text: "Un semn nu înseamnă automat dependență. ", options: { bold: true, color: C.text2 } },
    { text: "Ne întrebăm: persistă? cât îi afectează viața? ce alte dificultăți ar putea exista?" },
  ], { x: 5.6, y: 5.75, w: 7.1, h: 1.0, fill: C.background2, fontSize: 15, name: "semne-nota" });
  click(["semne-nota"], "fade");
  s.addNotes(`[3 min] Puneți întrebarea ÎNAINTE de a da clic. Culegeți 4–5 răspunsuri rapide pe flipchart.
Apoi, la fiecare CLIC apare un semn (5 clicuri): comparați cu ce a spus grupul („Ați spus deja asta!”).
CLIC 6: nota. Aceste schimbări nu înseamnă automat o problemă de dependență. Important este dacă persistă, cât de mult îi afectează viața și ce alte dificultăți ar putea exista.
Scopul părintelui: să cunoască mediul adolescentului, să manifeste interes și să stabilească limite potrivite vârstei: CĂLDURĂ + STRUCTURĂ.
Exemplu de regulă utilă: telefoanele se lasă deoparte la masă; o rutină de seară care protejează somnul, valabilă și pentru adulți.`);

  // 9. Riscuri
  s = add("CONTINUT", S2);
  s.addText("Principalele riscuri online", { placeholder: "title" });
  pill(s, "3 min");
  const risks = [
    ["FaCommentSlash", "Hărțuire online", "Jigniri, umilire, amenințări sau excludere repetate. Pot continua și după școală, în grupuri și pe platforme.", C.accent2],
    ["FaUserLock", "Încălcarea confidențialității", "Date personale, poze sau conversații distribuite fără acord. Afectează siguranța și reputația digitală.", C.accent1],
    ["FaUserSecret", "Manipulare și exploatare", "Cineva câștigă încrederea, cere informații sau imagini, folosește presiunea, promisiunile ori amenințările.", C.accent6],
    ["FaExclamationTriangle", "Șantaj cu imagini intime", "Amenințarea că o imagine va fi distribuită dacă adolescentul nu face ce i se cere. Necesită protecție și sprijin.", C.accent4],
    ["FaEyeSlash", "Conținut dăunător", "Conținut violent, umilitor, înșelător sau nepotrivit vârstei. Putem discuta ce a văzut și cum cere ajutor.", "1F5F7A"],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.5 + Math.floor(i / 3) * 2.7;
    if (i === 5) {
      const c = box(s, "", { x, y, w: 3.85, h: 2.45, fill: C.background1, line: { color: "8A9BA8", width: 1.5, dashType: "dash" }, r: 0.18 });
      const nn = await bubbleIcon(s, "FaQuestion", x + 0.3, y + 0.3, 0.75, "8A9BA8");
      const t1 = T(s, "Ce alt risc vă preocupă?", { x: x + 1.2, y: y + 0.3, w: 2.5, h: 0.75, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
      const t2 = T(s, "Notăm pe flipchart, fără exemple personale sau detalii identificabile.", { x: x + 0.3, y: y + 1.2, w: 3.3, h: 1.1, fontSize: 14, color: "5A6B7B", italic: true });
      click([c, ...nn, t1, t2], "zoom");
      continue;
    }
    const c = card(s, x, y, 3.85, 2.45, C.background2);
    const nn = await bubbleIcon(s, risks[i][0], x + 0.3, y + 0.3, 0.75, risks[i][3]);
    const t1 = T(s, risks[i][1], { x: x + 1.2, y: y + 0.3, w: 2.55, h: 0.75, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
    const t2 = T(s, risks[i][2], { x: x + 0.3, y: y + 1.15, w: 3.3, h: 1.2, fontSize: 14 });
    click([c, ...nn, t1, t2], "zoom");
  }
  s.addNotes(`[3 min] Fiecare CLIC aduce un risc (6 clicuri). Explicații scurte și exemple adecvate vârstei. Evitați descrierile explicite și NU solicitați cazuri personale.
Asigurați-vă că exemplele nu reproduc idei preconcepute despre fete și băieți și că responsabilitatea pentru hărțuire, șantaj sau distribuirea fără acord a imaginilor aparține persoanei care exercită comportamentul.`);

  // 10. Grijă sau control
  s = add("CONTINUT", S2);
  s.addText("Grijă sau control?", { placeholder: "title" });
  pill(s, "2 min");
  T(s, "Replici pe care un adolescent le poate primi într-o relație:", { x: 0.6, y: 1.45, w: 12, h: 0.5, fontSize: 18, color: C.text2 });
  const lines = ["„Dacă mă iubești, îmi dai parola.”", "„Unde ești? De ce nu răspunzi imediat?”", "„Trimite-mi o poză. E doar pentru mine.”", "„Nu mai vorbi cu el/ea. Îți verific mesajele.”"];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 2.15 + Math.floor(i / 2) * 1.45;
    const b = box(s, lines[i], { shape: pres.shapes.ROUNDED_RECTANGULAR_CALLOUT, x, y, w: 5.9, h: 1.1, fill: i % 2 ? "FBE3DC" : "FDF1D6", fontSize: 19, italic: true, color: C.text2, fontFace: "Cambria", margin: [18, 18, 6, 6] });
    click([b], "zoom");
  }
  const fl = await bubbleIcon(s, "FaFlag", 0.6, 5.35, 0.9, C.accent4);
  const ft = T(s, [
    { text: "Gelozia, controlul permanent, cererea de parole și presiunea de a trimite imagini intime pot indica o relație nesănătoasă.", options: { bold: true, color: C.text2, breakLine: true } },
    { text: "Nu devin acceptabile doar pentru că se petrec online sau sunt prezentate ca „dovezi de iubire”." },
  ], { x: 1.75, y: 5.25, w: 10.9, h: 1.3, fontSize: 17, valign: "middle" });
  click([...fl, ft], "fade");
  s.addNotes(`[2 min] Fiecare CLIC aduce o replică (4 clicuri). Citiți-le cu voce tare, cu tonul unui adolescent.
Întrebați: „Ce semnal de alarmă auziți? Cum i-ați spune copilului, fără să-l judecați, că aceasta nu este grijă?”
CLIC 5: mesajul-cheie. Grija înseamnă încredere și respect, nu control.`);

  // 11. Semafor
  s = add("CONTINUT", S2);
  s.addText("Semaforul digital", { placeholder: "title" });
  pill(s, "1 min");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.9, y: 1.5, w: 1.9, h: 5.1, rectRadius: 0.4, fill: { color: "22313F" }, line: { type: "none" }, shadow: shadow(), objectName: "3d-semafor" });
  const lights = [["VERDE · Obișnuit", "Face parte din viața normală a unui adolescent. Rămânem curioși și deschiși.", C.accent5], ["GALBEN · De urmărit", "Semn de dezechilibru. Cere o discuție calmă și ajustarea regulilor.", C.accent3], ["ROȘU · Risc grav", "Pericol real sau abuz. Protecție imediată, păstrarea informațiilor, ajutor specializat (școală, poliție, linii de sprijin).", C.accent4]];
  for (let i = 0; i < 3; i++) {
    const yy = 1.8 + (2 - i) * 1.6;
    s.addShape(pres.shapes.OVAL, { x: 1.3, y: yy, w: 1.1, h: 1.1, fill: { color: lights[i][2] }, line: { type: "none" }, objectName: `3d-lumina${i}` });
    const b = box(s, [{ text: lights[i][0], options: { bold: true, color: C.text2, fontSize: 17, breakLine: true } }, { text: lights[i][1] }], { x: 3.3, y: yy - 0.15, w: 5.6, h: 1.4, fill: C.background2, fontSize: 14, valign: "middle" });
    click([`3d-lumina${i}`, b], "wipe");
  }
  box(s, [
    { text: "Cum jucăm", options: { bold: true, color: C.accent3, fontSize: 20, fontFace: "Cambria", breakLine: true } },
    { text: "Citim o situație.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Ridicați cartonașul.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Faceți clic pe culoarea aleasă de majoritate.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Discutăm de ce.", options: { bullet: { type: "number" } } },
  ], { x: 9.3, y: 1.5, w: 3.45, h: 5.1, fill: C.text2, color: C.background1, fontSize: 15, valign: "top", psa: 8, margin: [18, 18, 18, 18] });
  s.addNotes(`[1 min] Părinții alunecă des între două extreme: fie minimalizează semnalele, fie reacționează alarmist. Semaforul ajută la o evaluare clară și echilibrată.
Fiecare CLIC aprinde o culoare (verde, galben, roșu). Lămpile au efect 3D.
Verificați că fiecare participant are cele trei cartonașe. Online: sondaj cu trei variante.`);

  // 12-15 Situații with triggers
  const sits = [
    ["Adolescentul discută online cu prietenii după lecții și participă la un joc online în timpul liber.", 0, "VERDE. Activitatea este parte a vieții sociale și recreative. Părintele poate rămâne interesat și poate discuta despre echilibrul activităților."],
    ["În ultimele două săptămâni, adolescentul stă mult mai târziu online, este obosit dimineața și renunță la activitățile care îi plăceau.", 1, "GALBEN. Schimbarea cere o conversație calmă și observarea impactului asupra somnului, școlii și stării generale. Stabilim împreună o rutină realistă."],
    ["Un grup de colegi publică în mod repetat comentarii jignitoare despre un adolescent și îl exclude din grupurile online.", 2, "ROȘU: necesită intervenție. Este hărțuire online. Părintele ascultă, păstrează informațiile relevante și discută anunțarea școlii și semnalarea pe platformă."],
    ["O persoană amenință adolescentul că va distribui o imagine intimă dacă acesta nu trimite alte imagini.", 2, "ROȘU. Este șantaj. Adolescentul e ascultat și protejat, fără învinovățire. Nu se redistribuie imaginea; se păstrează informațiile în siguranță și se cere ajutor competent."],
  ];
  const cols = [[C.accent5, "VERDE"], [C.accent3, "GALBEN"], [C.accent4, "ROȘU"]];
  for (let i = 0; i < 4; i++) {
    s = add("CONTINUT", S2);
    s.addText(`Situația ${i + 1} din 4`, { placeholder: "title" });
    pill(s, "2 min · votăm");
    box(s, sits[i][0], { x: 0.6, y: 1.5, w: 7.6, h: 2.7, fill: C.background2, fontSize: 23, color: C.text2, fontFace: "Cambria", shadow: true, margin: [18, 24, 18, 24] });
    T(s, "Faceți clic pe culoare:", { x: 8.65, y: 1.5, w: 4, h: 0.45, fontSize: 17, bold: true, color: C.text2 });
    for (let k = 0; k < 3; k++) {
      const x = 8.65 + k * 1.37;
      box(s, cols[k][1], { x, y: 2.05, w: 1.2, h: 1.6, fill: cols[k][0], color: k === 1 ? C.text2 : C.background1, fontSize: 13, bold: true, align: "center", valign: "bottom", r: 0.12, shadow: true, name: `3d-vot${k}`, margin: [0, 0, 8, 0] });
      const ok = k === sits[i][1];
      box(s, ok ? "Corect!" : "Nu chiar…", { x, y: 3.8, w: 1.2, h: 0.45, fill: ok ? C.accent5 : "C9D6DF", color: ok ? C.background1 : C.text2, fontSize: 12, bold: true, align: "center", r: 0.22, margin: 0, name: `fb${k}` });
      trigger(`3d-vot${k}`, ok ? [`fb${k}`, "raspuns"] : [`fb${k}`], ok ? "zoom" : "fade");
    }
    box(s, [{ text: "Concluzia: ", options: { bold: true, color: cols[sits[i][1]][0] } }, { text: sits[i][2] }], { x: 0.6, y: 4.6, w: 12.1, h: 1.35, fill: C.background1, line: { color: "C9D6DF", width: 1.5 }, fontSize: 17, name: "raspuns", margin: [10, 20, 10, 20] });
    for (let k = 0; k < 4; k++) s.addShape(pres.shapes.OVAL, { x: 0.6 + k * 0.4, y: 6.35, w: 0.22, h: 0.22, fill: { color: k === i ? C.accent2 : "D5DEE5" }, line: { type: "none" }, objectName: nm("progres") });
    s.addNotes(`[2 min] DECLANȘATOARE: citiți situația, participanții ridică simultan cartonașul. Cereți 1–2 argumente.
Apoi faceți CLIC DIRECT pe cartonașul de pe ecran ales de majoritate: dacă e corect, apare „Corect!” și concluzia; dacă nu, apare „Mai gândiți-vă” și continuați discuția. Nu folosiți săgeata pentru a dezvălui răspunsul: apăsați direct pe cartonaș.
Răspuns: ${sits[i][2]}${i === 3 ? `

După exercițiu: Cum a fost? Ce vi se pare dificil? Ce a devenit mai clar? Ce ați putea face chiar de astăzi?
Nota bene: clasificarea nu e un diagnostic și nu înlocuiește evaluarea specialiștilor. O singură amenințare, un șantaj sau o distribuire fără acord poate necesita intervenție. Dacă un participant indică un caz real și actual, opriți explorarea publică și urmați procedura de protecție.` : ""}`);
  }

  // 16. Ce am decis
  s = add("CONTINUT", S2);
  s.addText("Ce am decis împreună", { placeholder: "title" });
  pill(s, "1 min");
  const dec = [[C.accent5, "Joc și discuții cu prietenii", "Rămânem interesați, vorbim despre echilibru."], [C.accent3, "Nopți lungi online, oboseală, renunță la pasiuni", "Conversație calmă, observăm impactul, stabilim împreună o rutină."], [C.accent4, "Comentarii jignitoare repetate, excludere", "Ascultăm, păstrăm informațiile, anunțăm școala, semnalăm pe platformă."], [C.accent4, "Amenințare cu distribuirea unei imagini intime", "Protejăm fără învinovățire, nu redistribuim imaginea, cerem ajutor competent."]];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.0;
    s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.12, w: 0.6, h: 0.6, fill: { color: dec[i][0] }, line: { type: "none" }, objectName: `3d-dec${i}` });
    const t1 = T(s, dec[i][1], { x: 1.45, y, w: 4.6, h: 0.85, fontSize: 16, bold: true, color: C.text2, valign: "middle" });
    const a = nm("sageata");
    s.addImage({ data: await icon("FaArrowRight", "#" + HEX.accent1), x: 6.15, y: y + 0.27, w: 0.3, h: 0.3, altText: "săgeată", objectName: a });
    const t2 = T(s, dec[i][2], { x: 6.7, y, w: 6.0, h: 0.85, fontSize: 16, valign: "middle" });
    auto([`3d-dec${i}`, t1, a, t2], "wipe", i ? 150 : 0);
  }
  box(s, [{ text: "Nu orice utilizare intensă a tehnologiei înseamnă pericol și nu orice incident e o simplă neînțelegere. ", options: { bold: true, color: C.text2 } }, { text: "Observăm contextul, impactul și semnele de risc." }], { x: 0.6, y: 5.65, w: 12.1, h: 1.05, fill: C.background2, fontSize: 16 });
  s.addNotes(`[1 min] Recapitulare; rândurile apar automat. Această pagină poate fi tipărită ca fișă de reper pentru părinți.`);

  // =============== Incident ===============
  const S3 = "Când apare un incident";
  pres.addSection({ title: S3 });
  s = await divider(S3, "02", "Când apare un incident", "Prima noastră reacție decide dacă vom afla și data viitoare", "parent", C.accent4, "Fotografie: un părinte și un adolescent stând de vorbă");
  s.addNotes("Tranziție: de la analiza riscurilor la modul concret în care reacționăm când adolescentul ne spune că s-a produs o situație dificilă. Prima reacție contează: îl va face fie să mai ceară sprijin, fie să ascundă ce trăiește.");

  // 18. Studiu de caz 1
  s = add("CONTINUT", S3);
  s.addText("Studiu de caz 1: Andrei, 14 ani", { placeholder: "title" });
  pill(s, "1 min");
  if (PHOTOS.case1) await photo(s, "case1", 0.6, 1.45, 5.0, 5.25, "Fotografie: adolescent îngândurat cu telefonul", { name: "foto-caz1" });
  else s.addImage({ data: await svgPng(art.phoneChat(), 800), x: 1.6, y: 1.4, w: 2.98, h: 5.3, altText: "Ilustrație: telefon cu un grup de chat plin de mesaje marcate cu roșu", objectName: "foto-caz1" });
  caseTag(s, "CAZ FICTIV · DIN GHIDUL SESIUNII", 6.1, 1.5);
  box(s, "„Mamă, un coleg a făcut un grup online în care se scriu tot felul de comentarii urâte despre mine. Am văzut mesajele… Mi-e frică să mă duc mâine la școală.”", { x: 6.1, y: 2.15, w: 6.6, h: 2.6, fill: C.background2, fontSize: 22, italic: true, color: C.text2, fontFace: "Cambria", shadow: true, margin: [16, 22, 16, 22] });
  const vi = await bubbleIcon(s, "FaTheaterMasks", 6.1, 5.15, 0.9, C.accent2);
  const vt = T(s, [{ text: "Doi voluntari, două reacții. ", options: { bold: true, color: C.text2 } }, { text: "Unul citește reacția A, celălalt reacția B. Restul grupului ascultă „cu urechile lui Andrei”." }], { x: 7.2, y: 5.05, w: 5.5, h: 1.1, fontSize: 16, valign: "middle" });
  click([...vi, vt], "fade");
  s.addNotes(`[1 min] Prezentați cazul (fictiv, construit pe baza studiului de caz din ghid). Citiți replica lui Andrei cu voce joasă, ezitant.
CLIC: instrucțiunea pentru jocul de rol. Cereți doi voluntari și dați-le reacțiile A și B (fișa 2).`);

  // 19. A/B with triggers
  s = add("CONTINUT", S3);
  s.addText("Două reacții, două mesaje", { placeholder: "title" });
  pill(s, "4 min · joc de rol");
  const ab = [
    ["A", "„De ce ai intrat în grupul acesta? Ți-am spus să nu stai atât pe telefon. Dă-mi telefonul, îți șterg contul și nu mai ai voie să folosești internetul.”", "FBE3DC", C.accent4, "Andrei aude: „E vina ta. Data viitoare nu-mi mai spune nimic.”"],
    ["B", "„Îmi pare rău că treci prin asta. Mulțumesc că mi-ai spus. Vreau să înțeleg ce se întâmplă și să vedem cum te putem proteja. Ne uităm împreună la ce informații avem și discutăm cu școala despre pașii potriviți.”", "DDF1EC", C.accent1, "Andrei aude: „Sunt în siguranță. Nu sunt singur. Rezolvăm împreună.”"],
  ];
  for (let i = 0; i < 2; i++) {
    const x = 0.6 + i * 6.2;
    box(s, "", { x, y: 1.5, w: 5.9, h: 3.4, fill: ab[i][2], r: 0.2 });
    box(s, ab[i][0], { shape: pres.shapes.OVAL, x: x + 0.3, y: 1.75, w: 0.8, h: 0.8, fill: ab[i][3], color: C.background1, fontSize: 26, bold: true, align: "center", fontFace: "Cambria", margin: 0, name: `3d-litera${i}` });
    T(s, `Reacția ${ab[i][0]}`, { x: x + 1.3, y: 1.75, w: 4, h: 0.8, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
    T(s, ab[i][1], { x: x + 0.3, y: 2.7, w: 5.3, h: 2.1, fontSize: 16, italic: true, fontFace: "Cambria" });
    box(s, ab[i][4], { x, y: 5.05, w: 5.9, h: 0.75, fill: ab[i][3], color: C.background1, fontSize: 15, bold: true, name: `aude${i}` });
    trigger(`3d-litera${i}`, [`aude${i}`], "wipe");
  }
  box(s, "Dacă certăm, învinuim sau amenințăm, adolescentul va ascunde următorul incident.", { x: 0.6, y: 6.0, w: 12.1, h: 0.75, fill: C.text2, color: C.background1, fontSize: 18, bold: true, name: "ab-final" });
  click(["ab-final"], "zoom");
  s.addNotes(`[4 min] Voluntarii citesc reacția A, apoi B.
DECLANȘATOARE: după fiecare reacție întrebați „Ce aude Andrei?”, apoi faceți CLIC pe cercul cu litera A sau B pentru a dezvălui răspunsul.
Întrebări de reflecție:
• Ce vi s-a părut curios în acest exercițiu?
• Care reacție îl încurajează să ceară ajutor și de ce?
• Cum poate părintele să păstreze o limită clară fără să umilească sau să pedepsească adolescentul?
CLIC (săgeată): mesajul final.
Informații de reper: părintele ascultă, ia în serios situația, implică adolescentul în găsirea soluției și își asumă responsabilitatea pentru protecție. Măsurile sunt orientate spre protecție, nu spre pedeapsă.`);

  // 20. Primele minute
  s = add("CONTINUT", S3);
  s.addText("Primele minute contează", { placeholder: "title" });
  pill(s, "3 min");
  const steps = [["FaAssistiveListeningSystems", "Ascult calm", "Îl las să povestească atât cât se simte pregătit."], ["FaHandHoldingHeart", "Mulțumesc", "A făcut un pas important cerând ajutor."], ["FaBan", "Fără reproșuri", "Fără rușinare, amenințări sau „de ce ai…”."], ["FaShieldAlt", "Verific siguranța", "E amenințat acum? Există presiune, întâlnire, risc fizic?"], ["FaHandsHelping", "Căutăm ajutor împreună", "Iar când e nevoie, implicăm specialiștii."]];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.48;
    const nn = await bubbleIcon(s, steps[i][0], x + 0.7, 1.45, 0.9, [C.accent1, C.accent1, C.accent2, C.accent4, C.text2][i], "#FFFFFF", [`3d-pas${i}`, `pas-i${i}`]);
    const grp = [...nn];
    if (i < 4) { const ch = nm("chev"); s.addImage({ data: await icon("FaChevronRight", "#C9D6DF"), x: x + 2.05, y: 1.72, w: 0.35, h: 0.35, altText: "pas următor", objectName: ch }); grp.push(ch); }
    grp.push(T(s, steps[i][1], { x, y: 2.45, w: 2.3, h: 0.4, fontSize: 16, bold: true, align: "center", color: C.text2 }));
    grp.push(T(s, steps[i][2], { x, y: 2.85, w: 2.3, h: 0.9, fontSize: 14, align: "center", color: "4A5A6A" }));
    click(grp, "wipe");
  }
  T(s, "Formulări care deschid:", { x: 0.6, y: 3.95, w: 6, h: 0.4, fontSize: 17, bold: true, color: C.text2 });
  const phr = ["„Îți mulțumesc că mi-ai spus.”", "„Nu ești singur/ă. Vom căuta împreună o soluție.”", "„Ce te-ar ajuta să te simți în siguranță chiar acum?”", "„Nu trebuie să rezolvi singur/ă situația.”"];
  const pnames = [];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 4.0, y = 4.45 + Math.floor(i / 2) * 1.15;
    pnames.push(box(s, phr[i], { shape: pres.shapes.ROUNDED_RECTANGULAR_CALLOUT, x, y, w: 3.8, h: 0.9, fill: "DDF1EC", fontSize: 15, italic: true, color: C.text2, fontFace: "Cambria" }));
  }
  click(pnames, "zoom");
  box(s, [{ text: "Și noi simțim frică, furie, rușine.", options: { bold: true, color: C.accent3, breakLine: true } }, { text: "E în regulă să spunem: „Am nevoie de câteva clipe să mă liniștesc. Revin și sunt aici pentru tine.”", options: { color: C.background1 } }], { x: 8.75, y: 3.95, w: 3.95, h: 2.65, fill: C.text2, fontSize: 15, valign: "top", psa: 6, margin: [16, 18, 16, 18], name: "emotii" });
  click(["emotii"], "fade");
  s.addNotes(`[3 min] CLIC 1–5: pașii apar pe rând. CLIC 6: formulările. CLIC 7: emoțiile părintelui.
Nu e necesar ca părintele să găsească imediat toate răspunsurile. Primul pas: să asculte, să se asigure că adolescentul e în siguranță și să-i transmită că va primi sprijin.
Activitate rapidă: fiecare alege formularea cu care se simte confortabil și o spune cu voce tare colegului de alături.`);

  // 21. Studiu de caz 2: Ioana (triggers)
  s = add("CONTINUT", S3);
  s.addText("Studiu de caz 2: Ioana, 16 ani", { placeholder: "title" });
  pill(s, "4 min · în grupuri");
  caseTag(s, "CAZ FICTIV · PENTRU DISCUȚIE");
  box(s, "Ioana are de două luni o relație cu un băiat cunoscut online. El îi cere mereu parola și se supără când nu răspunde imediat. A convins-o să-i trimită o fotografie intimă. Acum amenință că o publică dacă Ioana nu trimite și altele. Seara, plângând, Ioana îi spune totul mamei.", { x: 0.6, y: 1.95, w: 6.3, h: PHOTOS.case2 ? 3.35 : 4.8, fill: C.background2, fontSize: PHOTOS.case2 ? 17 : 19, color: C.text1, shadow: true, valign: "top", margin: [20, 20, 16, 16] });
  await photo(s, "case2", 0.6, 5.5, 6.3, 1.25, "Fotografie: mâini care țin un telefon", { name: "foto-caz2", fy: 0.5 });
  const qs = [["Ce culoare pe semafor?", "q1"], ["Ce face mama acum?", "q2"], ["Ce NU face mama?", "q3"]];
  for (let k = 0; k < 3; k++) box(s, qs[k][0], { x: 7.3 + k * 1.83, y: 1.4, w: 1.73, h: 0.95, fill: [C.accent4, C.accent1, C.text2][k], color: C.background1, fontSize: 14, bold: true, align: "center", r: 0.15, shadow: true, name: `3d-${qs[k][1]}`, margin: [4, 6, 4, 6] });
  box(s, "ROȘU: șantaj și relație de control", { x: 7.3, y: 2.55, w: 5.4, h: 0.6, fill: "FBE3DC", color: C.accent4, fontSize: 16, bold: true, name: "r1" });
  box(s, [
    { text: "Ascultă calm, fără învinovățire: „Nu e vina ta.”", options: { bullet: true, breakLine: true } },
    { text: "Verifică siguranța imediată (112 la pericol imediat).", options: { bullet: true, breakLine: true } },
    { text: "Păstrează informațiile: contul, data, platforma, mesajele de amenințare.", options: { bullet: true, breakLine: true } },
    { text: "Cere sprijinul poliției și al serviciilor competente.", options: { bullet: true } },
  ], { x: 7.3, y: 3.25, w: 5.4, h: 1.95, fill: "DDF1EC", fontSize: 14, valign: "top", psa: 3, name: "r2" });
  box(s, [
    { text: "Nu cere să vadă, să descarce sau să retransmită imaginea.", options: { bullet: true, breakLine: true } },
    { text: "Nu confruntă singură agresorul.", options: { bullet: true, breakLine: true } },
    { text: "Nu pedepsește: nu îi ia telefonul, nu o rușinează.", options: { bullet: true } },
  ], { x: 7.3, y: 5.3, w: 5.4, h: 1.45, fill: "E5E9EE", fontSize: 14, valign: "top", psa: 3, name: "r3" });
  trigger("3d-q1", ["r1"], "zoom");
  trigger("3d-q2", ["r2"], "wipe");
  trigger("3d-q3", ["r3"], "wipe");
  s.addNotes(`[4 min] STUDIU DE CAZ (fictiv). Citiți cazul. Grupuri de 3–4 părinți discută 2 minute cele trei întrebări de pe butoane.
DECLANȘATOARE: după ce un grup răspunde, faceți CLIC pe butonul întrebării pentru a dezvălui răspunsul de reper:
• „Ce culoare pe semafor?” → ROȘU
• „Ce face mama acum?” → pașii de protecție
• „Ce NU face mama?” → greșelile de evitat
Legătura cu ghidul: gelozia, controlul, cererea de parole și presiunea de a trimite imagini intime pot indica o relație nesănătoasă. Responsabilitatea aparține celui care șantajează, nu Ioanei.
Important: în situațiile care implică imagini intime ale minorilor, nu descărcați, nu copiați, nu retransmiteți imaginile; cereți îndrumare de la autorități.
Nota bene: nu cereți participanților exemple reale. Dacă apare o dezvăluire de risc, ascultați calm, nu promiteți confidențialitate absolută, nu investigați, aplicați procedura de protecție.`);

  // 22. Plasa de siguranță
  s = add("CONTINUT", S3);
  s.addText("Pașii următori: plasa de siguranță", { placeholder: "title" });
  pill(s, "2 min");
  const net = [["FaPhoneAlt", "Pericol imediat? Sunați la 112.", C.accent4], ["FaAssistiveListeningSystems", "Ascultați fără să investigați: fără întrebări repetate sau sugestive.", C.accent1], ["FaSave", "Păstrați informațiile: numele contului, data, platforma, mesajele de amenințare.", C.accent1], ["FaFlag", "Semnalați și blocați contul pe platformă, când e sigur și potrivit.", C.accent1], ["FaSchool", "Sunt implicați elevi? Anunțați școala: are responsabilități și în hărțuirea online.", C.text2], ["FaUserShield", "Șantaj, amenințare, abuz: solicitați sprijinul poliției și al serviciilor competente.", C.text2]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.2;
    const c = card(s, x, y, 5.95, 1.0, C.background2, { noShadow: true });
    const nn = await bubbleIcon(s, net[i][0], x + 0.2, y + 0.17, 0.66, net[i][2]);
    const t = T(s, net[i][1], { x: x + 1.05, y, w: 4.75, h: 1.0, fontSize: 15, valign: "middle" });
    click([c, ...nn, t], "fade");
  }
  const imp = box(s, [{ text: "Important: imagini intime ale minorilor: ", options: { bold: true, color: C.accent4 } }, { text: "nu descărcați, nu copiați, nu retransmiteți, nu distribuiți. Cereți îndrumare de la autorități. Părintele nu investighează singur și nu confruntă presupusul agresor." }], { x: 0.6, y: 5.25, w: 12.1, h: 1.45, fill: "FBE3DC", line: { color: HEX.accent4, width: 1.5 }, fontSize: 16, margin: [90, 20, 8, 8] });
  const ii = await bubbleIcon(s, "FaExclamation", 0.9, 5.55, 0.85, C.accent4);
  click([imp, ...ii], "zoom");
  s.addNotes(`[2 min] Fiecare CLIC aduce un pas (6), apoi caseta „Important”. Pașii sunt orientativi; NU înlocuiesc procedurile instituționale sau evaluarea specialiștilor. Informați persoana responsabilă de protecție și urmați procedura aplicabilă.
Înainte de sesiune: verificați regulile în vigoare privind hărțuirea între elevi și datele actualizate ale serviciilor competente.`);

  // 23. Mit sau realitate (triggers)
  s = add("CONTINUT", S3);
  s.addText("Mit sau realitate?", { placeholder: "title" });
  pill(s, "2 min · votăm");
  const myths = [["„Fetele trebuie să fie mai atente la ce fotografii trimit.”", "Nimeni nu are dreptul să distribuie o imagine fără acord. Vina e a celui care o face."], ["„Băieții trebuie să se descurce singuri dacă sunt hărțuiți.”", "A cere ajutor e un semn de curaj, pentru oricine."], ["„Dacă este gelos/geloasă și cere parolele, înseamnă că îi pasă.”", "Grija înseamnă încredere și respect, nu control."]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    box(s, myths[i][0], { x, y: 1.5, w: 3.85, h: 2.2, fill: C.background2, fontSize: 18, italic: true, color: C.text2, fontFace: "Cambria", shadow: true, name: `mit-card${i}`, margin: [14, 18, 14, 18] });
    box(s, "Clic: mit sau realitate?", { x: x + 0.45, y: 3.85, w: 2.95, h: 0.5, fill: C.accent2, color: C.background1, fontSize: 14, bold: true, align: "center", r: 0.25, margin: 0, name: `3d-mitbtn${i}` });
    box(s, [{ text: "MIT. Reformulăm: ", options: { bold: true, color: C.accent4 } }, { text: myths[i][1] }], { x, y: 4.5, w: 3.85, h: 1.4, fill: "DDF1EC", fontSize: 15, name: `mit-rasp${i}` });
    trigger(`3d-mitbtn${i}`, [`mit-rasp${i}`], "zoom");
  }
  box(s, "Fetele și băieții au același drept la siguranță, intimitate și respect. Responsabilitatea aparține persoanei care hărțuiește, presează sau distribuie.", { x: 0.6, y: 6.05, w: 12.1, h: 0.75, fill: C.text2, color: C.background1, fontSize: 15, bold: true, name: "mit-final" });
  click(["mit-final"], "fade");
  s.addNotes(`[2 min] Citiți fiecare afirmație. Părinții votează cu degetul mare: sus = realitate, jos = mit.
DECLANȘATOARE: faceți CLIC pe butonul portocaliu de sub afirmație pentru a dezvălui „MIT” și reformularea.
Întrebări: Ce presupuneri despre fete și băieți se află în spatele acestor afirmații? Cum reformulăm mesajul ca să susțină respectul și responsabilitatea comună?
CLIC (săgeată): mesajul final. Ambii părinți au responsabilitatea de a discuta cu adolescenții despre limite, respect și cererea de ajutor.`);

  // =============== Reguli ===============
  const S4 = "Reguli în familie";
  pres.addSection({ title: S4 });
  s = await divider(S4, "03", "Reguli digitale în familie", "Puține, clare, discutate împreună și respectate de toți", "family", C.accent5, "Fotografie: familie la masă");
  s.addNotes("Regulile privind tehnologia sunt mai ușor de respectat când sunt clare, au un motiv înțeles de toți, sunt discutate cu adolescenții și țin cont de nevoile lor. Nu e nevoie de multe reguli sau de control permanent.");

  // 25. Studiu de caz 3: familia
  s = add("CONTINUT", S4);
  s.addText("Studiu de caz 3: cina familiei Rusu", { placeholder: "title" });
  pill(s, "2 min", C.accent5);
  if (PHOTOS.family) await photo(s, "family", 0.6, 1.45, 5.2, 3.0, "Fotografie: familie la masă", { name: "foto-caz3" });
  else s.addImage({ data: await svgPng(art.dinner(), 1400), x: 0.6, y: 1.45, w: 5.2, h: 3.0, altText: "Ilustrație: familie la masă, fiecare cu telefonul în mână", objectName: "foto-caz3" });
  caseTag(s, "CAZ FICTIV · SITUAȚIE DE ZI CU ZI", 0.6, 4.65);
  T(s, "Matei (14 ani) stă cu telefonul la masă, tata răspunde la e-mailuri, mama verifică rețelele. Cina se termină des cu certuri. Seara, Matei se joacă până după miezul nopții.", { x: 0.6, y: 5.2, w: 5.2, h: 1.6, fontSize: 16 });
  box(s, [{ text: "FORMULARE GENERALĂ", options: { bold: true, color: C.accent4, fontSize: 12, breakLine: true } }, { text: "„Nu mai sta atât pe telefon!”", options: { italic: true, fontFace: "Cambria", fontSize: 22, color: C.text2 } }], { x: 6.3, y: 1.45, w: 6.4, h: 1.35, fill: "FBE3DC", name: "reg-gen", shadow: true });
  box(s, [{ text: "REGULI CONCRETE", options: { bold: true, color: C.accent1, fontSize: 12, breakLine: true } },
    { text: "„La cină, telefoanele tuturor stau în coșul de pe hol.”", options: { italic: true, fontFace: "Cambria", fontSize: 18, color: C.text2, breakLine: true } },
    { text: "„De la 22:00, telefoanele se încarcă în bucătărie, inclusiv ale părinților.”", options: { italic: true, fontFace: "Cambria", fontSize: 18, color: C.text2 } }], { x: 6.3, y: 2.95, w: 6.4, h: 2.0, fill: "DDF1EC", valign: "top", psa: 4, name: "reg-conc", shadow: true, margin: [12, 16, 12, 16] });
  const crit = [["FaBullseye", "Clară"], ["FaLightbulb", "Explicată"], ["FaUsers", "Comună"], ["FaSync", "Flexibilă"]];
  const critNames = [];
  for (let i = 0; i < 4; i++) {
    const x = 6.3 + i * 1.62;
    critNames.push(...(await bubbleIcon(s, crit[i][0], x + 0.38, 5.15, 0.7, C.accent5)));
    critNames.push(T(s, crit[i][1], { x, y: 5.9, w: 1.5, h: 0.4, fontSize: 15, bold: true, align: "center", color: C.text2 }));
  }
  click(["reg-gen"], "fade");
  click(["reg-conc"], "wipe");
  click(critNames, "zoom");
  s.addNotes(`[2 min] STUDIU DE CAZ (fictiv). Citiți situația familiei. Întrebați: „Ce ați schimba voi aici? Ce ar spune Matei?”
CLIC 1: regula generală, care nu funcționează. CLIC 2: reguli concrete, valabile pentru TOȚI. CLIC 3: criteriile unei reguli bune:
• Clară: spune ce comportament se așteaptă.
• Explicată: adolescentul înțelege de ce e necesară.
• Comună: părintele dă exemplu prin propriul comportament.
• Flexibilă: se ajustează pe măsură ce adolescentul crește și își asumă responsabilități.
Nu există o regulă identică pentru toate familiile: trebuie să fie potrivită vârstei, programului și posibilităților familiei, pozitivă, specifică și realistă.`);

  // 26. Atelier perechi
  s = add("CONTINUT", S4);
  s.addText("Atelier în perechi: regula noastră", { placeholder: "title" });
  pill(s, "4 min · perechi", C.accent5);
  T(s, "1. Alegeți o situație (sau una din familia voastră):", { x: 0.6, y: 1.45, w: 6, h: 0.5, fontSize: 17, bold: true, color: C.text2 });
  const fam = [["FaUtensils", "Telefonul la masă"], ["FaMoon", "Online până târziu, obosit dimineața"], ["FaMobileAlt", "Toți pe telefoane când suntem împreună"], ["FaBolt", "Certuri când îi cerem să lase telefonul"], ["FaPuzzlePiece", "Telefonul întrerupe activitățile de familie"]];
  for (let i = 0; i < 5; i++) {
    const y = 2.05 + i * 0.85;
    const b = box(s, fam[i][1], { x: 0.6, y, w: 5.6, h: 0.7, fill: C.background2, fontSize: 15, margin: [60, 10, 4, 4] });
    const ic = nm("icon");
    s.addImage({ data: await icon(fam[i][0], "#" + HEX.accent5), x: 0.8, y: y + 0.17, w: 0.36, h: 0.36, altText: fam[i][1], objectName: ic });
    auto([b, ic], "wipe", i ? 120 : 200);
  }
  T(s, "2. Discutați împreună:", { x: 6.75, y: 1.45, w: 6, h: 0.5, fontSize: 17, bold: true, color: C.text2 });
  const q = ["Ce anume ar trebui să se schimbe?", "Ce regulă concretă ar putea ajuta?", "Cum implicăm adolescentul?", "Ce face părintele ca să o respecte și el?"];
  for (let i = 0; i < 4; i++) {
    const y = 2.05 + i * 0.95;
    box(s, String.fromCharCode(65 + i), { shape: pres.shapes.OVAL, x: 6.75, y: y + 0.05, w: 0.65, h: 0.65, fill: C.accent5, color: C.background1, fontSize: 18, bold: true, align: "center", margin: 0, name: `3d-intr${i}` });
    T(s, q[i], { x: 7.6, y, w: 5.1, h: 0.75, fontSize: 16, valign: "middle" });
  }
  box(s, "3. Scrieți regula pe o foaie: 2–3 perechi o citesc în plen.", { x: 6.75, y: 5.95, w: 5.95, h: 0.75, fill: C.text2, color: C.background1, fontSize: 15, bold: true, name: "atelier-3" });
  click(["atelier-3"], "fade");
  s.addNotes(`[4 min] 3 min în perechi + 1 min plen. Situațiile apar automat. Fiecare participant poate alege o situație de pe ecran sau una asemănătoare din familie; nu e necesar să o împărtășească.
Încurajați reguli concrete, nu interdicții generale. Notați pe flipchart câteva exemple și verificați: sunt clare, realiste, aplicabile și adolescentului, și adulților?
Nota bene: nu prezentați un model unic de reguli. Nu confundați regulile obișnuite cu măsurile necesare în situații de hărțuire, amenințare, șantaj sau abuz: acolo adultul intervine și cere sprijin specializat.`);

  // 27. Acord digital
  s = add("CONTINUT", S4);
  s.addText("Practica de acasă: acordul nostru digital", { placeholder: "title" });
  pill(s, "1 min", C.accent5);
  T(s, "Săptămâna aceasta:", { x: 0.6, y: 1.5, w: 4.6, h: 0.45, fontSize: 18, bold: true, color: C.text2 });
  const home = [["Alegeți O situație din familie.", "FaHandPointer"], ["Discutați-o calm cu adolescentul.", "FaComments"], ["Stabiliți împreună O regulă.", "FaHandshake"], ["Notați în Jurnalul părintelui cum a mers.", "FaBook"]];
  for (let i = 0; i < 4; i++) {
    const y = 2.1 + i * 1.05;
    const nn = await bubbleIcon(s, home[i][1], 0.6, y, 0.75, C.accent5, "#FFFFFF", [`3d-acasa${i}`, `acasa-i${i}`]);
    const t = T(s, home[i][0], { x: 1.55, y, w: 3.7, h: 0.75, fontSize: 16, valign: "middle" });
    auto([...nn, t], "fade", i ? 150 : 0);
  }
  const fields = ["Telefoanele stau deoparte când: ____________________", "Seara, dispozitivele se odihnesc de la ora: ________", "Dacă ceva online ne sperie sau ne rănește, noi: ________", "Părinții se angajează să: ________________________", "Revedem acordul pe data de: ______________"];
  box(s, [{ text: "Acordul digital al familiei noastre", options: { bold: true, fontSize: 21, fontFace: "Cambria", color: C.text2, breakLine: true } }, ...fields.map((f) => ({ text: f, options: { breakLine: true } })), { text: "Semnăturile noastre: ______________   ______________", options: { italic: true, color: "6B7C8C", fontSize: 14 } }],
    { shape: pres.shapes.RECTANGLE, x: 5.75, y: 1.4, w: 6.95, h: 5.35, fill: "FFFDF6", line: { color: "D9CBA3", width: 1 }, shadow: true, rotate: 1, fontSize: 15, valign: "top", psa: 14, margin: [18, 22, 18, 22], name: "fisa-acord" });
  click(["fisa-acord"], "zoom");
  s.addNotes(`[1 min] Pașii apar automat; CLIC: fișa „Acordul digital al familiei noastre” (distribuiți-o tipărită).
Acordul se discută și se stabilește împreună cu adolescentul: el participă la alegerea regulilor, iar părintele păstrează limitele care țin de siguranță. Un acord include responsabilități pentru toți, inclusiv pentru părinți.`);

  // =============== Încheiere ===============
  const S5 = "Încheiere";
  pres.addSection({ title: S5 });

  // 28. Oglinda
  s = add("CONTINUT", S5);
  s.addText("Oglinda părintelui", { placeholder: "title" });
  pill(s, "2 min · în liniște", C.accent6);
  if (PHOTOS.mirror) await photo(s, "mirror", 0.6, 1.45, 4.2, 5.3, "Fotografie: oglindă", { name: "foto-oglinda" });
  else s.addImage({ data: await svgPng(art.mirror(), 900), x: 0.9, y: 1.4, w: 3.47, h: 5.2, altText: "oglindă", objectName: "foto-oglinda" });
  T(s, "Eu, ca părinte în lumea digitală…", { x: 5.2, y: 1.45, w: 7.5, h: 0.6, fontSize: 22, bold: true, italic: true, color: C.accent6, fontFace: "Cambria" });
  const mq = ["Ce fac foarte bine?", "Ce fac doar din obișnuință sau din teamă?", "Ce aș putea face diferit, începând de mâine?", "Ce vede adolescentul meu când mă privește cu telefonul în mână?", "Ce aș vrea să spună despre mine peste 10 ani?"];
  for (let i = 0; i < 5; i++) {
    const y = 2.3 + i * 0.85;
    box(s, String(i + 1), { shape: pres.shapes.OVAL, x: 5.2, y: y + 0.05, w: 0.6, h: 0.6, fill: C.accent6, color: C.background1, fontSize: 18, bold: true, align: "center", margin: 0, name: `3d-oglinda${i}` });
    const t = T(s, mq[i], { x: 6.0, y, w: 6.7, h: 0.7, fontSize: 18, valign: "middle", color: C.text2 });
    click([`3d-oglinda${i}`, t], "fade");
  }
  s.addNotes(`[2 min] IMAGINE DE REFLECȚIE, inspirată din „Oglinda profesorului”. Reflecție individuală, în liniște, cu muzică discretă.
Fiecare CLIC aduce o întrebare; lăsați 15–20 de secunde între ele. Participanții notează răspunsurile doar pentru ei, în Jurnalul părintelui; nu se colectează și nu se citesc.
Legătura: adolescenții învață mai mult din ce facem decât din ce le spunem. Regulile digitale încep cu exemplul nostru.`);

  // 29. Copacul ideilor
  s = add("CONTINUT", S5);
  s.addText("Copacul ideilor noastre", { placeholder: "title" });
  pill(s, "2 min · frunze", C.accent5);
  if (PHOTOS.tree) await photo(s, "tree", 0.6, 1.45, 5.6, 5.3, "Fotografie: un copac singuratic", { name: "foto-copac" });
  else s.addImage({ data: await svgPng(art.tree(), 1400), x: 0.7, y: 1.3, w: 5.25, h: 5.4, altText: "copac", objectName: "foto-copac" });
  T(s, "Ce iau cu mine din întâlnirea de azi?", { x: 6.7, y: 1.6, w: 6.0, h: 1.1, fontSize: 26, bold: true, color: C.text2, fontFace: "Cambria" });
  const tsteps = [["FaPen", "Scrieți o singură idee pe o frunză de hârtie."], ["FaLeaf", "Lipiți frunza pe copacul de pe flipchart."], ["FaMicrophone", "Cine dorește, citește ideea cu voce tare."]];
  for (let i = 0; i < 3; i++) {
    const y = 3.0 + i * 1.0;
    const nn = await bubbleIcon(s, tsteps[i][0], 6.7, y, 0.75, C.accent5, "#FFFFFF", [`3d-copac${i}`, `copac-i${i}`]);
    const t = T(s, tsteps[i][1], { x: 7.65, y, w: 5.05, h: 0.75, fontSize: 17, valign: "middle" });
    auto([...nn, t], "fade", i ? 200 : 300);
  }
  T(s, "Copacul rămâne în sală: ideile voastre cresc împreună.", { x: 6.7, y: 6.1, w: 6.0, h: 0.5, fontSize: 15, italic: true, color: C.accent2 });
  s.addNotes(`[2 min] IMAGINE DE REFLECȚIE, inspirată din copacul „Profesorul bun / Profesorul excelent”. Pregătiți pe flipchart un copac desenat și frunze de hârtie decupate.
Invitați participanții să formuleze voluntar o idee pe care o iau cu ei din sesiune și să o lipească pe copac.`);

  // 30. Final
  s = add("TITLU_INTUNECAT", S5);
  cur().transition = "push";
  if (PHOTOS.lighthouse) await photo(s, "lighthouse", 7.6, 0, W - 7.6, H, "Fotografie: far luminând noaptea", { radius: 0, name: "foto-far2" });
  s.addText("Aproape, și online", { placeholder: "title" });
  s.addText("Rolul nostru: să rămânem aproape, să ascultăm fără să învinuim, să stabilim reguli clare împreună cu adolescentul și să intervenim când siguranța e în pericol.", { placeholder: "sub" });
  box(s, [{ text: "Unde cerem ajutor", options: { bold: true, color: C.accent3, breakLine: true } },
    { text: "112: pericol imediat", options: { bullet: true, breakLine: true } },
    { text: "Școala: diriginte, consilier școlar", options: { bullet: true, breakLine: true } },
    { text: "Poliția și serviciile competente", options: { bullet: true, breakLine: true } },
    { text: "Linie de sprijin: ____________", options: { bullet: true } }],
    { x: 8.1, y: 4.3, w: 4.7, h: 2.5, fill: C.text2, tr: 12, color: C.background1, fontSize: 15, valign: "top", psa: 4, margin: [14, 18, 14, 18], name: "contacte" });
  T(s, "Mulțumim! Pentru o discuție individuală, ne găsiți după sesiune.", { x: 0.7, y: 6.2, w: 6.8, h: 0.5, fontSize: 15, italic: true, color: C.accent3, name: "multumim" });
  auto(["contacte"], "up", 300);
  auto(["multumim"], "fade", 200);
  s.addNotes(`Mesajul central: viața online face parte din viața adolescenților. Încrederea și protecția se construiesc prin dialog, consecvență și responsabilitate împărțită.
Reluați metafora farului: farul nu controlează barca, dar îi arată drumul și e mereu acolo.
Mulțumiți și anunțați tema următoarei întâlniri. Reamintiți că pot solicita o discuție individuală. Orice informație privind siguranța unui copil se gestionează conform procedurilor de protecție.
ÎNAINTE de sesiune: completați linia de sprijin și datele de contact actualizate din comunitatea voastră.`);

  // 31. Credits
  s = add("CONTINUT", S5);
  s.addText("Surse imagini", { placeholder: "title" });
  const credits = [...used].filter((k) => PHOTOS[k].credit).map((k) => ({ text: PHOTOS[k].credit, options: { bullet: true, breakLine: true } }));
  if (credits.length) delete credits[credits.length - 1].options.breakLine;
  T(s, credits.length ? credits : "—", { x: 0.6, y: 1.5, w: 12.1, h: 5.2, fontSize: 12, color: "4A5A6A", paraSpaceAfter: 4 });
  s.addNotes("Atribuirea fotografiilor (licențe libere Wikimedia Commons). Acest slide nu se prezintă; poate fi ascuns.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  fs.writeFileSync(SPEC_OUT, JSON.stringify(spec, null, 1));
  console.log("wrote", OUT, "slides", slideNo);
})().catch((e) => { console.error(e); process.exit(1); });
