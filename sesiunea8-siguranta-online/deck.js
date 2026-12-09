const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const RDS = require("react-dom/server");
const fa = require("react-icons/fa");
const art = require("./art");
const { applyTheme } = require(process.env.SKILL + "/scripts/apply_theme.js");

const OUT = process.argv[2] || "deck.pptx";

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

async function svgPng(svg, width = 1400) {
  const buf = await sharp(Buffer.from(svg), { density: 220 }).resize({ width }).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}
async function icon(name, color = "#FFFFFF") {
  const svg = RDS.renderToStaticMarkup(React.createElement(fa[name], { color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.title = "Siguranța online și viața digitală";
  pres.author = "Facilitator";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  // ---------- Layouts ----------
  pres.defineSlideMaster({
    title: "TITLU_INTUNECAT",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.7, y: 2.0, w: 6.6, h: 2.1, fontSize: 44, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "sub", type: "body", x: 0.7, y: 4.35, w: 6.4, h: 1.4, fontSize: 18, color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "SECTIUNE",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 2.9, y: 2.55, w: 9.6, h: 1.3, fontSize: 40, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "sub", type: "body", x: 2.9, y: 3.95, w: 9.4, h: 1.0, fontSize: 20, color: C.background2, valign: "top", margin: 0 }, text: "" } },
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

  // ---------- helpers ----------
  const shadow = () => ({ type: "outer", color: "17324D", opacity: 0.14, blur: 8, offset: 2, angle: 90 });
  let n = 0;
  const nm = (s) => `${s}-${++n}`;
  function pill(slide, label, fill = C.accent2) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 10.35, y: 0.5, w: 2.4, h: 0.55, rectRadius: 0.27, fill: { color: fill }, line: { type: "none" }, objectName: nm("timp") });
    slide.addText(label, { x: 10.35, y: 0.5, w: 2.4, h: 0.55, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: nm("timp-text") });
  }
  function card(slide, x, y, w, h, fill = C.background2, opts = {}) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: opts.r ?? 0.18, fill: { color: fill }, line: opts.line || { type: "none" }, shadow: opts.noShadow ? undefined : shadow(), objectName: nm("card") });
  }
  async function bubbleIcon(slide, name, x, y, d, fill = C.accent1, iconColor = "#FFFFFF") {
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: nm("cerc") });
    const p = d * 0.24;
    slide.addImage({ data: await icon(name, iconColor), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: name, objectName: nm("icon") });
  }
  const T = (slide, text, o) => slide.addText(text, { isTextBox: true, margin: 0, color: C.text1, fontSize: 16, valign: "top", objectName: nm("text"), ...o });

  // pre-render art
  const IMG = {
    light: await svgPng(art.lighthouse()),
    thenNow: await svgPng(art.thenNow(), 1800),
    ice: await svgPng(art.iceberg()),
    mirror: await svgPng(art.mirror(), 900),
    tree: await svgPng(art.tree(), 1400),
    phone: await svgPng(art.phoneChat(), 800),
  };

  // =============== SECTION: Deschidere ===============
  const S1 = "Deschidere";
  pres.addSection({ title: S1 });

  // 1. Title
  let s = pres.addSlide({ masterName: "TITLU_INTUNECAT", sectionTitle: S1 });
  T(s, "ÎMPREUNĂ ÎN ADOLESCENȚĂ · ÎNTÂLNIRE CU PĂRINȚII", { x: 0.7, y: 1.3, w: 6.6, h: 0.4, fontSize: 14, bold: true, color: C.accent3, charSpacing: 2 });
  s.addText("Siguranța online și viața digitală", { placeholder: "title" });
  s.addText("Cum rămânem un reper de încredere pentru adolescenții noștri, și online", { placeholder: "sub" });
  T(s, "60 de minute · interactiv", { x: 0.7, y: 5.9, w: 5, h: 0.4, fontSize: 14, color: C.accent3, bold: true });
  s.addImage({ data: IMG.light, x: 7.9, y: 1.15, w: 5.0, h: 5.0, altText: "Ilustrație: un far care luminează marea noaptea, lângă o bărcuță", objectName: "far" });
  s.addNotes(`[0 min] Primiți părinții cu muzică discretă. Pe mese: post-it-uri, pixuri, câte 3 cartonașe colorate (verde, galben, roșu) pentru fiecare participant, frunze de hârtie pentru „Copacul ideilor”, fișa „Acordul digital al familiei noastre”.
Metafora întâlnirii: FARUL. Farul nu conduce barca și nu o oprește din drum. Stă pe loc, luminează și arată unde sunt stâncile. Așa putem fi și noi pentru adolescenți în lumea online: un reper de încredere, nu un detectiv și nici un expert tehnic.`);

  // 2. Agenda + acord
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S1 });
  s.addText("Harta întâlnirii noastre", { placeholder: "title" });
  pill(s, "2 min");
  const stops = [
    ["FaHandshake", "Deschidere", "11 min", C.accent1],
    ["FaTrafficLight", "Riscuri și semne", "22 min", C.accent2],
    ["FaLifeRing", "Când apare un incident", "15 min", C.accent4],
    ["FaHome", "Reguli în familie", "8 min", C.accent5],
    ["FaSeedling", "Ce iau cu mine", "4 min", C.accent6],
  ];
  s.addShape(pres.shapes.LINE, { x: 1.45, y: 2.2, w: 9.6, h: 0, line: { color: "C9D6DF", width: 3, dashType: "dash" }, objectName: "drum" });
  for (let i = 0; i < stops.length; i++) {
    const x = 0.85 + i * 2.4;
    await bubbleIcon(s, stops[i][0], x + 0.1, 1.5, 1.4, stops[i][3]);
    T(s, stops[i][1], { x: x - 0.4, y: 3.05, w: 2.4, h: 0.4, fontSize: 16, bold: true, align: "center", color: C.text2 });
    T(s, stops[i][2], { x: x - 0.4, y: 3.45, w: 2.4, h: 0.35, fontSize: 14, align: "center", color: "5A6B7B" });
  }
  card(s, 0.6, 4.25, 12.1, 2.45, C.background2);
  T(s, "Acordul nostru de azi", { x: 0.95, y: 4.45, w: 6, h: 0.45, fontSize: 20, bold: true, color: C.text2, fontFace: "Cambria" });
  const rules = [
    ["FaComments", "Vorbim despre situații, nu despre persoane."],
    ["FaHandPaper", "Oricine poate spune „pas”."],
    ["FaHeart", "Nu căutăm vinovați, căutăm soluții."],
    ["FaUserShield", "Pentru o situație personală: o discuție în privat, după sesiune."],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.95 + (i % 2) * 5.9, y = 5.05 + Math.floor(i / 2) * 0.75;
    await bubbleIcon(s, rules[i][0], x, y, 0.55, C.text2);
    T(s, rules[i][1], { x: x + 0.75, y, w: 5.0, h: 0.55, fontSize: 16, valign: "middle" });
  }
  s.addNotes(`[2 min] Prezentați pe scurt traseul. Subliniați: nu vom deveni experți tehnici sau „detectivi”, ci vom descoperi cum rămânem un sprijin calm pentru copiii noștri.
Stabiliți acordul de grup. Atenție: nu promiteți confidențialitate absolută. Dacă cineva aduce o situație reală și actuală despre siguranța unui copil, mulțumiți-i, opriți explorarea publică și propuneți o discuție individuală, conform procedurii de protecție.`);

  // 3. Check-in
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S1 });
  s.addText("Unde vă retrăgeați la 15 ani?", { placeholder: "title" });
  pill(s, "5 min · în cerc");
  s.addImage({ data: IMG.thenNow, x: 0.6, y: 1.5, w: 6.9, h: 3.68, altText: "Ilustrație: scara blocului, căști și o casetă (atunci) și un telefon cu mesaje și muzică (acum)", objectName: "atunci-acum" });
  T(s, "ATUNCI", { x: 0.6, y: 5.3, w: 3.2, h: 0.35, fontSize: 14, bold: true, color: "9C7148", align: "center", charSpacing: 2 });
  T(s, "ACUM", { x: 4.3, y: 5.3, w: 3.2, h: 0.35, fontSize: 14, bold: true, color: C.accent1, align: "center", charSpacing: 2 });
  card(s, 8.0, 1.5, 4.75, 2.3, C.background2);
  T(s, [
    { text: "Într-o singură frază:", options: { bold: true, color: C.text2, breakLine: true } },
    { text: "unde găseați liniște, prieteni și relaxare? Scara blocului, o carte, muzica la căști, telefonul fix…" },
  ], { x: 8.3, y: 1.7, w: 4.2, h: 1.9, fontSize: 17 });
  card(s, 8.0, 4.05, 4.75, 1.6, C.background2);
  T(s, [
    { text: "Și pentru adolescentul vostru,", options: { bold: true, color: C.text2, breakLine: true } },
    { text: "care este echivalentul acestui loc astăzi?" },
  ], { x: 8.3, y: 4.25, w: 4.2, h: 1.3, fontSize: 17 });
  T(s, "Formele s-au schimbat. Nevoia de spațiu personal, apartenență și autonomie a rămas aceeași.", { x: 0.6, y: 5.95, w: 12.1, h: 0.7, fontSize: 18, italic: true, color: C.accent2, fontFace: "Cambria" });
  s.addNotes(`[5 min] Întrebarea de conectare. Fiecare răspunde într-o singură frază (cine nu dorește spune „pas”).
După câteva răspunsuri, faceți legătura: mediul online nu este pentru adolescenți un spațiu separat în care doar intră și ies, ci parte firească a felului în care își construiesc prieteniile, își explorează identitatea și se relaxează. Nevoia profundă a rămas aceeași; azi vom explora cum o susținem păstrând siguranța adolescentului.`);

  // 4. Prima preocupare
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S1 });
  s.addText("Primul gând care vă vine în minte", { placeholder: "title" });
  pill(s, "4 min · post-it");
  T(s, "Care este preocuparea care vă vine prima în minte când vă gândiți la viața online a adolescentului vostru?", { x: 0.6, y: 1.45, w: 12.1, h: 0.8, fontSize: 20, color: C.text2 });
  const notes = [["Timpul online", "F9E79F"], ["Somnul", "BDE7DE"], ["Persoane necunoscute", "F8C9BB"], ["Date personale", "D8CEF6"], ["Comentarii jignitoare", "F9E79F"], ["Jocurile online", "BDE7DE"], ["Certuri pe telefon", "F8C9BB"], ["Preocuparea voastră?", "FFFFFF"]];
  for (let i = 0; i < notes.length; i++) {
    const x = 0.75 + (i % 4) * 3.05, y = 2.5 + Math.floor(i / 4) * 1.75;
    const last = i === notes.length - 1;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.7, h: 1.45, fill: { color: notes[i][1] }, line: last ? { color: "8A9BA8", width: 1.5, dashType: "dash" } : { type: "none" }, shadow: last ? undefined : shadow(), rotate: [-2, 1.5, -1, 2][i % 4], objectName: nm("postit") });
    T(s, notes[i][0], { x: x + 0.15, y, w: 2.4, h: 1.45, fontSize: 18, bold: !last, italic: last, align: "center", valign: "middle", color: last ? "5A6B7B" : C.text2, rotate: [-2, 1.5, -1, 2][i % 4] });
  }
  card(s, 0.6, 6.05, 12.1, 0.75, C.text2, { noShadow: true });
  T(s, "Întrebarea nu este „dacă” e online, ci cum rămânem aproape, cum stabilim limite și cum reacționăm când apare un risc.", { x: 0.9, y: 6.05, w: 11.6, h: 0.75, fontSize: 16, color: C.background1, valign: "middle", bold: true });
  s.addNotes(`[4 min] Fiecare scrie UN cuvânt sau o expresie pe un post-it și îl lipește pe flipchart. Exemplele de pe ecran sunt doar ajutor, dacă grupul are nevoie.
Grupați post-it-urile pe teme, fără a atribui răspunsurile unor persoane. Observați diversitatea preocupărilor și formulați concluzia: viața digitală aduce atât oportunități, cât și întrebări. Întrebarea este cum rămânem aproape, cum stabilim limite potrivite și cum reacționăm când apare un risc.
Nota bene: nu transformați runda într-o discuție despre cazuri concrete.`);

  // =============== SECTION: Riscuri ===============
  const S2 = "Riscuri și semne de alarmă";
  pres.addSection({ title: S2 });
  async function divider(sec, num, title, sub, iconName, color) {
    const d = pres.addSlide({ masterName: "SECTIUNE", sectionTitle: sec });
    d.addShape(pres.shapes.OVAL, { x: 0.8, y: 2.55, w: 1.7, h: 1.7, fill: { color }, line: { type: "none" }, objectName: nm("nr") });
    T(d, num, { x: 0.8, y: 2.55, w: 1.7, h: 1.7, fontSize: 48, bold: true, color: C.background1, align: "center", valign: "middle", fontFace: "Cambria" });
    d.addText(title, { placeholder: "title" });
    d.addText(sub, { placeholder: "sub" });
    d.addShape(pres.shapes.OVAL, { x: 11.05, y: 5.2, w: 1.5, h: 1.5, fill: { color: C.background1, transparency: 88 }, line: { type: "none" }, objectName: nm("cerc") });
    d.addImage({ data: await icon(iconName, "#" + HEX.lt2), x: 11.4, y: 5.55, w: 0.8, h: 0.8, altText: iconName, objectName: nm("icon") });
    return d;
  }
  s = await divider(S2, "01", "Riscuri și semne de alarmă", "Ce vedem, ce nu vedem și cum evaluăm calm o situație", "FaSearch", C.accent2);
  s.addNotes("Tranziție: trecem de la preocupări la informație. Scopul: să recunoaștem semnele și să evaluăm echilibrat, fără să minimalizăm și fără să intrăm în panică.");

  // 6. Iceberg
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
  s.addText("Dincolo de orele petrecute online", { placeholder: "title" });
  pill(s, "5 min · brainstorming");
  s.addImage({ data: IMG.ice, x: 0.6, y: 1.45, w: 4.6, h: 4.6, altText: "Ilustrație: un iceberg cu un vârf mic deasupra apei și o parte mare sub apă", objectName: "iceberg" });
  T(s, "După ce semne concrete vă dați seama că telefonul a început să strice echilibrul adolescentului?", { x: 5.6, y: 1.45, w: 7.1, h: 0.9, fontSize: 20, bold: true, color: C.text2 });
  T(s, "CE VEDEM UȘOR", { x: 5.6, y: 2.5, w: 3, h: 0.3, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2 });
  T(s, "Numărul de ore petrecute pe ecran", { x: 5.6, y: 2.8, w: 7, h: 0.4, fontSize: 17 });
  T(s, "CE CONTEAZĂ CU ADEVĂRAT", { x: 5.6, y: 3.4, w: 4, h: 0.3, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2 });
  const signs = [["FaBed", "Oboseala dimineața"], ["FaBolt", "Iritare când i se cere să lase telefonul"], ["FaUtensils", "Izolare în timpul mesei"], ["FaChartLine", "Rezultate școlare în scădere"], ["FaFutbol", "Interes scăzut pentru sport și pasiuni"]];
  for (let i = 0; i < signs.length; i++) {
    const x = 5.6 + (i % 2) * 3.6, y = 3.8 + Math.floor(i / 2) * 0.62;
    await bubbleIcon(s, signs[i][0], x, y, 0.48, "1F5F7A");
    T(s, signs[i][1], { x: x + 0.6, y, w: 2.95, h: 0.48, fontSize: 14, valign: "middle" });
  }
  card(s, 5.6, 5.75, 7.1, 1.0, C.background2, { noShadow: true });
  T(s, [
    { text: "Un semn nu înseamnă automat dependență. ", options: { bold: true, color: C.text2 } },
    { text: "Ne întrebăm: persistă? cât îi afectează viața? ce alte dificultăți ar putea exista?" },
  ], { x: 5.85, y: 5.75, w: 6.7, h: 1.0, fontSize: 15, valign: "middle" });
  s.addNotes(`[5 min] Puneți întrebarea ÎNAINTE de a comenta lista. Culegeți 4–5 răspunsuri rapide și notați-le pe flipchart, apoi comparați cu ecranul.
Mesaj: aceste schimbări nu înseamnă automat o problemă de dependență. Important este să observăm dacă persistă, cât de mult îi afectează viața și ce alte dificultăți ar putea exista.
Scopul părintelui: să cunoască suficient de bine mediul adolescentului, să manifeste interes și să stabilească limite potrivite vârstei. Asta înseamnă CĂLDURĂ + STRUCTURĂ: disponibilitate de dialog, alături de reguli explicate și respectate de fiecare dată.
Exemplu de regulă utilă: telefoanele se lasă deoparte în timpul mesei; o rutină de seară care protejează somnul, valabilă și pentru adulți.`);

  // 7. Riscuri
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
  s.addText("Principalele riscuri online", { placeholder: "title" });
  pill(s, "4 min");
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
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.85, h: 2.45, rectRadius: 0.18, fill: { color: C.background1 }, line: { color: "8A9BA8", width: 1.5, dashType: "dash" }, objectName: "card-gol" });
      await bubbleIcon(s, "FaQuestion", x + 0.3, y + 0.3, 0.75, "8A9BA8");
      T(s, "Ce alt risc vă preocupă?", { x: x + 1.2, y: y + 0.3, w: 2.5, h: 0.75, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
      T(s, "Notăm pe flipchart, fără exemple personale sau detalii identificabile.", { x: x + 0.3, y: y + 1.2, w: 3.3, h: 1.1, fontSize: 14, color: "5A6B7B", italic: true });
      continue;
    }
    card(s, x, y, 3.85, 2.45, C.background2);
    await bubbleIcon(s, risks[i][0], x + 0.3, y + 0.3, 0.75, risks[i][3]);
    T(s, risks[i][1], { x: x + 1.2, y: y + 0.3, w: 2.55, h: 0.75, fontSize: 17, bold: true, color: C.text2, valign: "middle" });
    T(s, risks[i][2], { x: x + 0.3, y: y + 1.15, w: 3.3, h: 1.2, fontSize: 14 });
  }
  s.addNotes(`[4 min] Prezentați pe rând riscurile, cu explicații scurte și exemple adecvate vârstei. Evitați descrierile explicite și NU solicitați participanților să relateze cazuri personale.
Asigurați-vă că exemplele nu reproduc idei preconcepute despre fete și băieți și că responsabilitatea pentru hărțuire, șantaj sau distribuirea fără acord a imaginilor aparține persoanei care exercită comportamentul.`);

  // 8. Iubire sau control
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
  s.addText("Grijă sau control?", { placeholder: "title" });
  pill(s, "2 min");
  T(s, "Replici pe care un adolescent le poate primi într-o relație:", { x: 0.6, y: 1.45, w: 12, h: 0.5, fontSize: 18, color: C.text2 });
  const lines = ["„Dacă mă iubești, îmi dai parola.”", "„Unde ești? De ce nu răspunzi imediat?”", "„Trimite-mi o poză. E doar pentru mine.”", "„Nu mai vorbi cu el/ea. Îți verific mesajele.”"];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 2.15 + Math.floor(i / 2) * 1.45;
    s.addShape(pres.shapes.ROUNDED_RECTANGULAR_CALLOUT, { x, y, w: 5.9, h: 1.1, fill: { color: i % 2 ? "FBE3DC" : "FDF1D6" }, line: { type: "none" }, objectName: nm("replica") });
    T(s, lines[i], { x: x + 0.3, y, w: 5.3, h: 1.1, fontSize: 19, italic: true, valign: "middle", color: C.text2, fontFace: "Cambria" });
  }
  await bubbleIcon(s, "FaFlag", 0.6, 5.35, 0.9, C.accent4);
  T(s, [
    { text: "Gelozia, controlul permanent, cererea de parole și presiunea de a trimite imagini intime pot indica o relație nesănătoasă.", options: { bold: true, color: C.text2, breakLine: true } },
    { text: "Nu devin acceptabile doar pentru că se petrec online sau sunt prezentate ca „dovezi de iubire”." },
  ], { x: 1.75, y: 5.25, w: 10.9, h: 1.3, fontSize: 17, valign: "middle" });
  s.addNotes(`[2 min] Citiți replicile cu voce tare. Întrebați: „Ce semnal de alarmă auziți aici? Cum i-ați spune adolescentului, fără să-l judecați, că aceasta nu este grijă?”
Mesaj-cheie: grija înseamnă încredere și respect, nu control. Aceste comportamente nu devin acceptabile doar pentru că se petrec online sau sunt prezentate ca dovezi de iubire.`);

  // 9. Semaforul digital
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
  s.addText("Semaforul digital", { placeholder: "title" });
  pill(s, "2 min");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.9, y: 1.5, w: 1.9, h: 5.1, rectRadius: 0.4, fill: { color: "22313F" }, line: { type: "none" }, shadow: shadow(), objectName: "semafor" });
  const lights = [["VERDE · Obișnuit", "Face parte din viața normală a unui adolescent. Rămânem curioși și deschiși.", C.accent5], ["GALBEN · De urmărit", "Semn de dezechilibru. Cere o discuție calmă și ajustarea regulilor.", C.accent3], ["ROȘU · Risc grav", "Pericol real sau abuz. Protecție imediată, păstrarea informațiilor relevante, ajutor specializat (școală, poliție, linii de sprijin).", C.accent4]];
  for (let i = 0; i < 3; i++) {
    const yy = 1.8 + (2 - i) * 1.6;
    s.addShape(pres.shapes.OVAL, { x: 1.3, y: yy, w: 1.1, h: 1.1, fill: { color: lights[i][2] }, line: { type: "none" }, objectName: nm("lumina") });
    card(s, 3.3, yy - 0.15, 5.6, 1.4, C.background2, { noShadow: true });
    T(s, lights[i][0], { x: 3.55, y: yy - 0.05, w: 5.2, h: 0.4, fontSize: 17, bold: true, color: C.text2 });
    T(s, lights[i][1], { x: 3.55, y: yy + 0.35, w: 5.2, h: 0.85, fontSize: 14 });
  }
  card(s, 9.3, 1.5, 3.45, 5.1, C.text2, { noShadow: true });
  T(s, "Cum jucăm", { x: 9.6, y: 1.75, w: 3, h: 0.45, fontSize: 20, bold: true, color: C.accent3, fontFace: "Cambria" });
  T(s, [
    { text: "Citim o situație.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Ridicați cartonașul cu culoarea potrivită.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "1–2 voluntari spun de ce.", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Formulăm împreună concluzia.", options: { bullet: { type: "number" } } },
  ], { x: 9.6, y: 2.35, w: 2.95, h: 2.4, fontSize: 15, color: C.background1, paraSpaceAfter: 8 });
  T(s, "Evităm două extreme: să ignorăm semnalele sau să reacționăm alarmist.", { x: 9.6, y: 4.95, w: 2.95, h: 1.4, fontSize: 14, italic: true, color: C.background2 });
  s.addNotes(`[2 min] Explicați că, în raport cu mediul online, părinții alunecă frecvent între două extreme: fie minimalizează semnalele până când situația devine dificilă, fie reacționează alarmist la manifestări specifice vârstei. Semaforul digital este o modalitate practică de a exersa o evaluare mai clară și echilibrată.
Verificați că fiecare participant are cele trei cartonașe. Online: sondaj cu trei variante sau răspuns în chat: „obișnuit”, „de urmărit”, „risc grav”.`);

  // 10-13 Situații
  const sits = [
    ["Adolescentul discută online cu prietenii după lecții și participă la un joc online în timpul liber.", "Răspuns: VERDE. Activitatea este parte a vieții sociale și recreative. Părintele poate rămâne interesat și poate discuta despre echilibrul activităților."],
    ["În ultimele două săptămâni, adolescentul stă mult mai târziu online, este obosit dimineața și renunță la activitățile care îi plăceau.", "Răspuns: GALBEN. Schimbarea justifică o conversație calmă și observarea impactului asupra somnului, școlii și stării generale. Părintele explorează ce se întâmplă și stabilește împreună cu adolescentul o rutină realistă."],
    ["Un grup de colegi publică în mod repetat comentarii jignitoare despre un adolescent și îl exclude din grupurile online.", "Răspuns: ROȘU / necesită intervenție. Este o situație de hărțuire online. Părintele ascultă, păstrează informațiile relevante și discută anunțarea școlii și semnalarea problemei pe platformă."],
    ["O persoană amenință adolescentul că va distribui o imagine intimă dacă acesta nu trimite alte imagini.", "Răspuns: ROȘU. Este șantaj. Adolescentul trebuie ascultat și protejat, fără învinovățire. Nu se redistribuie imaginea; se păstrează informațiile relevante în condiții sigure și se solicită ajutor competent. Părintele nu trebuie să îi ceară adolescentului să retransmită sau să arate imaginea; îl ascultă, îl protejează și cere îndrumarea autorităților competente."],
  ];
  for (let i = 0; i < 4; i++) {
    s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
    s.addText(`Situația ${i + 1}`, { placeholder: "title" });
    pill(s, "2 min · votăm");
    card(s, 0.6, 1.5, 8.2, 3.6, C.background2);
    s.addImage({ data: await icon("FaQuoteLeft", "#" + HEX.accent1), x: 0.95, y: 1.8, w: 0.6, h: 0.6, altText: "ghilimele", objectName: nm("icon") });
    T(s, sits[i][0], { x: 0.95, y: 2.55, w: 7.5, h: 2.3, fontSize: 24, color: C.text2, fontFace: "Cambria" });
    T(s, "Ce culoare ridicați?", { x: 9.3, y: 1.5, w: 3.5, h: 0.5, fontSize: 18, bold: true, color: C.text2 });
    const cols = [[C.accent5, "VERDE"], [C.accent3, "GALBEN"], [C.accent4, "ROȘU"]];
    for (let k = 0; k < 3; k++) {
      const x = 9.3 + k * 1.17;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.15, w: 1.0, h: 1.45, rectRadius: 0.1, fill: { color: cols[k][0] }, line: { type: "none" }, shadow: shadow(), rotate: [-6, 0, 6][k], objectName: nm("cartonas") });
      T(s, cols[k][1], { x: x - 0.1, y: 3.75, w: 1.2, h: 0.35, fontSize: 12, bold: true, align: "center", color: "5A6B7B" });
    }
    card(s, 9.3, 4.3, 3.45, 0.8, C.text2, { noShadow: true });
    T(s, "De ce această culoare?", { x: 9.3, y: 4.3, w: 3.45, h: 0.8, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
    T(s, "Discutăm 1–2 argumente, apoi formulăm concluzia împreună.", { x: 0.6, y: 5.5, w: 12.1, h: 0.5, fontSize: 16, italic: true, color: "5A6B7B" });
    for (let k = 0; k < 4; k++) {
      s.addShape(pres.shapes.OVAL, { x: 0.6 + k * 0.4, y: 6.25, w: 0.22, h: 0.22, fill: { color: k === i ? C.accent2 : "D5DEE5" }, line: { type: "none" }, objectName: nm("progres") });
    }
    s.addNotes(`[2 min] Citiți situația. Participanții ridică simultan cartonașul. Cereți 1–2 argumente, apoi formulați concluzia.
${sits[i][1]}${i === 3 ? `

Întrebări de reflecție după exercițiu: Cum a fost acest exercițiu pentru voi? Ce vi se pare dificil? Ce a devenit mai clar? Ce ați putea pune în practică chiar de astăzi?
Nota bene: nu transformați clasificarea într-un diagnostic și nu prezentați categoriile ca substitut pentru evaluarea specialiștilor. O singură amenințare, un șantaj sau o distribuire fără acord poate necesita intervenție. Dacă un participant indică un caz real și actual, opriți explorarea publică și urmați procedura de protecție.` : ""}`);
  }

  // 14. Ce am decis
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S2 });
  s.addText("Ce am decis împreună", { placeholder: "title" });
  pill(s, "1 min");
  const dec = [
    [C.accent5, "Joc și discuții cu prietenii", "Rămânem interesați, vorbim despre echilibru."],
    [C.accent3, "Nopți lungi online, oboseală, renunță la pasiuni", "Conversație calmă, observăm impactul, stabilim împreună o rutină realistă."],
    [C.accent4, "Comentarii jignitoare repetate, excludere", "Ascultăm, păstrăm informațiile, anunțăm școala, semnalăm pe platformă."],
    [C.accent4, "Amenințare cu distribuirea unei imagini intime", "Protejăm fără învinovățire, nu redistribuim imaginea, cerem ajutor competent."],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.0;
    s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.12, w: 0.6, h: 0.6, fill: { color: dec[i][0] }, line: { type: "none" }, objectName: nm("culoare") });
    T(s, dec[i][1], { x: 1.45, y, w: 4.6, h: 0.85, fontSize: 16, bold: true, color: C.text2, valign: "middle" });
    s.addImage({ data: await icon("FaArrowRight", "#" + HEX.accent1), x: 6.15, y: y + 0.27, w: 0.3, h: 0.3, altText: "săgeată", objectName: nm("icon") });
    T(s, dec[i][2], { x: 6.7, y, w: 6.0, h: 0.85, fontSize: 16, valign: "middle" });
  }
  card(s, 0.6, 5.65, 12.1, 1.05, C.background2, { noShadow: true });
  T(s, [
    { text: "Nu orice utilizare intensă a tehnologiei înseamnă pericol și nu orice incident e o simplă neînțelegere. ", options: { bold: true, color: C.text2 } },
    { text: "Observăm contextul, impactul și semnele de risc. Dialogul ne ajută să aflăm ce se întâmplă." },
  ], { x: 0.9, y: 5.65, w: 11.6, h: 1.05, fontSize: 16, valign: "middle" });
  s.addNotes(`[1 min] Recapitulare vizuală. Pentru participanți, această pagină poate fi tipărită ca fișă de reper.`);

  // =============== SECTION: Incident ===============
  const S3 = "Când apare un incident";
  pres.addSection({ title: S3 });
  s = await divider(S3, "02", "Când apare un incident", "Prima noastră reacție decide dacă vom afla și data viitoare", "FaLifeRing", C.accent4);
  s.addNotes("Tranziție de la analiza riscurilor la modul concret în care reacționăm atunci când adolescentul ne spune că s-a produs o situație dificilă sau neplăcută. Prima reacție contează mult: îl va face fie să mai ceară sprijin, fie să ascundă ce trăiește.");

  // 16. Scenariu
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S3 });
  s.addText("Un adolescent vă spune…", { placeholder: "title" });
  pill(s, "1 min");
  s.addImage({ data: IMG.phone, x: 0.9, y: 1.4, w: 2.98, h: 5.3, altText: "Ilustrație: telefon cu un grup de chat plin de mesaje marcate cu roșu", objectName: "telefon" });
  card(s, 4.6, 1.6, 8.1, 3.0, C.background2);
  T(s, "„Un coleg a creat un grup online în care se publică comentarii jignitoare despre mine. Am văzut mesajele și mi-e teamă că o să continue și la școală.”", { x: 4.95, y: 1.85, w: 7.4, h: 2.5, fontSize: 24, italic: true, color: C.text2, fontFace: "Cambria", valign: "middle" });
  await bubbleIcon(s, "FaTheaterMasks", 4.6, 5.0, 0.9, C.accent2);
  T(s, [
    { text: "Doi voluntari, două reacții.", options: { bold: true, color: C.text2, breakLine: true } },
    { text: "Unul citește reacția A, celălalt reacția B. Restul grupului ascultă ca și cum ar fi adolescentul." },
  ], { x: 5.75, y: 4.95, w: 6.95, h: 1.1, fontSize: 17, valign: "middle" });
  s.addNotes(`[1 min] Prezentați studiul de caz. Cereți doi voluntari. Invitați restul grupului să asculte „cu urechile adolescentului”: ce simt când aud fiecare reacție?`);

  // 17. A vs B
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S3 });
  s.addText("Două reacții, două mesaje", { placeholder: "title" });
  pill(s, "5 min · joc de rol");
  const ab = [
    ["A", "„De ce ai intrat în grupul acesta? Ți-am spus să nu stai atât pe telefon. Dă-mi telefonul, îți șterg contul și nu mai ai voie să folosești internetul.”", "FBE3DC", C.accent4],
    ["B", "„Îmi pare rău că treci prin asta. Mulțumesc că mi-ai spus. Vreau să înțeleg ce se întâmplă și să vedem cum te putem proteja. Putem să ne uităm împreună la ce informații avem și să discutăm cu școala despre pașii potriviți.”", "DDF1EC", C.accent1],
  ];
  for (let i = 0; i < 2; i++) {
    const x = 0.6 + i * 6.2;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.5, w: 5.9, h: 3.45, rectRadius: 0.2, fill: { color: ab[i][2] }, line: { type: "none" }, objectName: nm("reactie") });
    s.addShape(pres.shapes.OVAL, { x: x + 0.3, y: 1.75, w: 0.75, h: 0.75, fill: { color: ab[i][3] }, line: { type: "none" }, objectName: nm("litera") });
    T(s, ab[i][0], { x: x + 0.3, y: 1.75, w: 0.75, h: 0.75, fontSize: 26, bold: true, color: C.background1, align: "center", valign: "middle", fontFace: "Cambria" });
    T(s, `Reacția ${ab[i][0]}`, { x: x + 1.25, y: 1.75, w: 4, h: 0.75, fontSize: 18, bold: true, color: C.text2, valign: "middle" });
    T(s, ab[i][1], { x: x + 0.3, y: 2.65, w: 5.3, h: 2.2, fontSize: 16, italic: true, color: C.text1, fontFace: "Cambria" });
    T(s, "Ce aude adolescentul? ______________________", { x: x + 0.05, y: 5.1, w: 5.8, h: 0.4, fontSize: 15, bold: true, color: ab[i][3] });
  }
  card(s, 0.6, 5.75, 12.1, 0.95, C.text2, { noShadow: true });
  T(s, "Dacă certăm, învinuim sau amenințăm, adolescentul va ascunde următorul incident.", { x: 0.9, y: 5.75, w: 11.6, h: 0.95, fontSize: 18, bold: true, color: C.background1, valign: "middle" });
  s.addNotes(`[5 min] Voluntarii citesc reacția A, apoi B. Întrebări de reflecție:
• Ce vi s-a părut curios în acest exercițiu?
• Ce mesaj transmite fiecare reacție adolescentului? (A: „Tu ești vinovat, nu-mi mai spune nimic.” B: „Ești în siguranță cu mine, rezolvăm împreună.”)
• Care dintre aceste reacții îl încurajează să ceară ajutor și de ce?
• Cum poate părintele să păstreze o limită clară fără să umilească sau să pedepsească adolescentul?
• Ce puteți prelua din discuția noastră?
Informații de reper: părintele ascultă, ia în serios situația, implică adolescentul în găsirea soluției și își asumă responsabilitatea pentru protecție. Limitele de siguranță rămân ferme, iar măsurile sunt orientate spre protecție, nu spre pedepsirea adolescentului.`);

  // 18. Primele minute
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S3 });
  s.addText("Primele minute contează", { placeholder: "title" });
  pill(s, "3 min");
  const steps = [["FaAssistiveListeningSystems", "Ascult calm", "Îl las să povestească atât cât se simte pregătit."], ["FaHandHoldingHeart", "Mulțumesc", "A făcut un pas important cerând ajutor."], ["FaBan", "Fără reproșuri", "Fără rușinare, amenințări sau „de ce ai…”."], ["FaShieldAlt", "Verific siguranța", "E amenințat acum? Există presiune, întâlnire, risc fizic?"], ["FaHandsHelping", "Căutăm ajutor împreună", "Iar când e nevoie, implicăm specialiștii."]];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.48;
    await bubbleIcon(s, steps[i][0], x + 0.7, 1.45, 0.9, [C.accent1, C.accent1, C.accent2, C.accent4, C.text2][i]);
    if (i < 4) s.addImage({ data: await icon("FaChevronRight", "#C9D6DF"), x: x + 2.05, y: 1.72, w: 0.35, h: 0.35, altText: "pas următor", objectName: nm("icon") });
    T(s, steps[i][1], { x, y: 2.45, w: 2.3, h: 0.4, fontSize: 16, bold: true, align: "center", color: C.text2 });
    T(s, steps[i][2], { x, y: 2.85, w: 2.3, h: 0.9, fontSize: 14, align: "center", color: "4A5A6A" });
  }
  T(s, "Formulări care deschid:", { x: 0.6, y: 3.95, w: 6, h: 0.4, fontSize: 17, bold: true, color: C.text2 });
  const phr = ["„Îți mulțumesc că mi-ai spus.”", "„Nu ești singur/ă. Vom căuta împreună o soluție.”", "„Ce te-ar ajuta să te simți în siguranță chiar acum?”", "„Nu trebuie să rezolvi singur/ă situația.”"];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 4.0, y = 4.45 + Math.floor(i / 2) * 1.15;
    card(s, x, y, 3.8, 0.95, "DDF1EC", { noShadow: true });
    T(s, phr[i], { x: x + 0.2, y, w: 3.4, h: 0.95, fontSize: 15, italic: true, color: C.text2, valign: "middle", fontFace: "Cambria" });
  }
  card(s, 8.75, 3.95, 3.95, 2.65, C.text2, { noShadow: true });
  T(s, [
    { text: "Și noi simțim frică, furie, rușine.", options: { bold: true, color: C.accent3, breakLine: true } },
    { text: "E în regulă să spunem: „Am nevoie de câteva clipe să mă liniștesc. Revin și sunt aici pentru tine.”", options: { color: C.background1 } },
  ], { x: 9.05, y: 4.15, w: 3.4, h: 2.3, fontSize: 15, paraSpaceAfter: 6 });
  s.addNotes(`[3 min] Nu este necesar ca părintele să găsească imediat toate răspunsurile sau să rezolve singur situația. Primul pas: să îl asculte pe adolescent, să se asigure că este în siguranță și să îi transmită că va primi sprijin.
Explicați că părintele poate avea emoții puternice (teamă, furie, rușine) și că este important să își regleze reacția înainte de a continua conversația.
Activitate rapidă: invitați părinții să aleagă formularea cu care se simt cel mai confortabil și să o spună cu voce tare colegului de alături.`);

  // 19. Pașii următori
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S3 });
  s.addText("Pașii următori: plasa de siguranță", { placeholder: "title" });
  pill(s, "3 min");
  const net = [
    ["FaPhoneAlt", "Pericol imediat? Sunați la 112.", C.accent4],
    ["FaAssistiveListeningSystems", "Ascultați fără să investigați: fără întrebări repetate sau sugestive.", C.accent1],
    ["FaSave", "Păstrați informațiile: numele contului, data, platforma, mesajele de amenințare.", C.accent1],
    ["FaFlag", "Semnalați și blocați contul pe platformă, când e sigur și potrivit.", C.accent1],
    ["FaSchool", "Sunt implicați elevi? Anunțați școala: are responsabilități și în hărțuirea online.", C.text2],
    ["FaUserShield", "Șantaj, amenințare, abuz: solicitați sprijinul poliției și al serviciilor competente.", C.text2],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.2;
    card(s, x, y, 5.95, 1.0, C.background2, { noShadow: true });
    await bubbleIcon(s, net[i][0], x + 0.2, y + 0.17, 0.66, net[i][2]);
    T(s, net[i][1], { x: x + 1.05, y, w: 4.75, h: 1.0, fontSize: 15, valign: "middle" });
  }
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.25, w: 12.1, h: 1.45, rectRadius: 0.18, fill: { color: "FBE3DC" }, line: { color: HEX.accent4, width: 1.5 }, objectName: "important" });
  await bubbleIcon(s, "FaExclamation", 0.9, 5.55, 0.85, C.accent4);
  T(s, [
    { text: "Important: imagini intime ale minorilor — ", options: { bold: true, color: C.accent4 } },
    { text: "nu descărcați, nu copiați, nu retransmiteți și nu distribuiți imaginile. Cereți îndrumare de la autorități. Părintele nu investighează singur și nu confruntă presupusul agresor.", options: { color: C.text1 } },
  ], { x: 2.0, y: 5.3, w: 10.45, h: 1.35, fontSize: 16, valign: "middle" });
  s.addNotes(`[3 min] Pașii sunt orientativi. Ei NU înlocuiesc procedurile instituționale sau evaluarea specialiștilor.
Informați persoana responsabilă de protecție și urmați procedura aplicabilă.
Înainte de sesiune: verificați regulile în vigoare privind prevenirea și oprirea hărțuirii între elevi, responsabilitățile școlii și datele actualizate ale serviciilor competente din comunitatea voastră.`);

  // 20. Mit sau realitate
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S3 });
  s.addText("Mit sau realitate?", { placeholder: "title" });
  pill(s, "3 min · votăm");
  const myths = [
    ["„Fetele trebuie să fie mai atente la ce fotografii trimit.”", "Nimeni nu are dreptul să distribuie o imagine fără acord. Vina e a celui care o face."],
    ["„Băieții trebuie să se descurce singuri dacă sunt hărțuiți.”", "A cere ajutor e un semn de curaj, pentru oricine."],
    ["„Dacă este gelos/geloasă și cere parolele, înseamnă că îi pasă.”", "Grija înseamnă încredere și respect, nu control."],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 1.5, 3.85, 4.0, C.background2);
    await bubbleIcon(s, "FaQuestion", x + 0.3, 1.75, 0.65, C.accent2);
    T(s, myths[i][0], { x: x + 0.3, y: 2.55, w: 3.25, h: 1.5, fontSize: 18, italic: true, color: C.text2, fontFace: "Cambria" });
    T(s, "Reformulăm:", { x: x + 0.3, y: 4.1, w: 3.25, h: 0.3, fontSize: 13, bold: true, color: C.accent1 });
    T(s, myths[i][1], { x: x + 0.3, y: 4.4, w: 3.25, h: 1.0, fontSize: 15 });
  }
  T(s, "Fetele și băieții au același drept la siguranță, intimitate și respect. Responsabilitatea pentru hărțuire, presiune sau distribuirea fără acord a imaginilor aparține persoanei care o face.", { x: 0.6, y: 5.8, w: 12.1, h: 0.9, fontSize: 16, bold: true, color: C.text2 });
  s.addNotes(`[3 min] Citiți fiecare afirmație ÎNAINTE de a dezvălui reformularea (puteți acoperi partea de jos sau să cereți părinților să nu citească înainte). Votați cu degetul mare: sus = realitate, jos = mit.
Întrebări: Ce presupuneri despre fete și băieți se află în spatele acestor afirmații? Cum putem reformula mesajul astfel încât să susțină respectul și responsabilitatea comună?
Informații de reper: ambii părinți au responsabilitatea de a discuta cu adolescenții despre limite, respect și solicitarea ajutorului.
Nota bene: nu cereți participanților să prezinte imagini, conversații sau detalii identificabile.`);

  // =============== SECTION: Reguli ===============
  const S4 = "Reguli în familie";
  pres.addSection({ title: S4 });
  s = await divider(S4, "03", "Reguli digitale în familie", "Puține, clare, discutate împreună și respectate de toți", "FaHome", C.accent5);
  s.addNotes("Regulile privind tehnologia sunt mai ușor de respectat atunci când sunt clare, au un motiv înțeles de toți membrii familiei, sunt discutate cu adolescenții și țin cont de nevoile acestora. Nu e nevoie de multe reguli sau de control permanent.");

  // 22. General vs concret
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S4 });
  s.addText("Din „nu” general, în regulă concretă", { placeholder: "title" });
  pill(s, "2 min");
  card(s, 0.6, 1.5, 5.6, 2.3, "FBE3DC");
  T(s, "FORMULARE GENERALĂ", { x: 0.95, y: 1.7, w: 4, h: 0.3, fontSize: 12, bold: true, color: C.accent4, charSpacing: 2 });
  T(s, "„Nu mai sta atât pe telefon!”", { x: 0.95, y: 2.1, w: 5, h: 1.4, fontSize: 26, italic: true, color: C.text2, fontFace: "Cambria", valign: "middle" });
  s.addImage({ data: await icon("FaArrowRight", "#" + HEX.accent2), x: 6.4, y: 2.35, w: 0.6, h: 0.6, altText: "devine", objectName: "sageata" });
  card(s, 7.15, 1.5, 5.55, 2.3, "DDF1EC");
  T(s, "FORMULARE CONCRETĂ", { x: 7.5, y: 1.7, w: 4, h: 0.3, fontSize: 12, bold: true, color: C.accent1, charSpacing: 2 });
  T(s, "„În timpul cinei, telefoanele tuturor membrilor familiei rămân deoparte.”", { x: 7.5, y: 2.1, w: 5, h: 1.4, fontSize: 22, italic: true, color: C.text2, fontFace: "Cambria", valign: "middle" });
  const crit = [["FaBullseye", "Clară", "Spune ce comportament se așteaptă."], ["FaLightbulb", "Explicată", "Adolescentul înțelege de ce e necesară."], ["FaUsers", "Comună", "Părintele dă exemplu prin propriul comportament."], ["FaSync", "Flexibilă", "Se ajustează pe măsură ce adolescentul crește."]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.08;
    await bubbleIcon(s, crit[i][0], x, 4.3, 0.8, C.accent5);
    T(s, crit[i][1], { x: x + 0.95, y: 4.3, w: 2.0, h: 0.4, fontSize: 18, bold: true, color: C.text2 });
    T(s, crit[i][2], { x: x + 0.95, y: 4.72, w: 2.0, h: 1.0, fontSize: 14, color: "4A5A6A" });
  }
  T(s, "Nu există o regulă identică pentru toate familiile: ea trebuie să fie potrivită vârstei, programului și posibilităților familiei — pozitivă, specifică și realistă.", { x: 0.6, y: 6.0, w: 12.1, h: 0.75, fontSize: 16, italic: true, color: C.accent2 });
  s.addNotes(`[2 min] Subliniați că nu este necesar ca părinții să stabilească multe reguli sau să controleze permanent activitatea online. Este mai util să înceapă cu situațiile cotidiene care creează dificultăți în familie și să discute împreună ce ar putea schimba.`);

  // 23. Atelier în perechi
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S4 });
  s.addText("Atelier în perechi: regula noastră", { placeholder: "title" });
  pill(s, "5 min · perechi", C.accent5);
  T(s, "1. Alegeți o situație (sau una asemănătoare din familia voastră):", { x: 0.6, y: 1.45, w: 6, h: 0.5, fontSize: 17, bold: true, color: C.text2 });
  const fam = [["FaUtensils", "Telefonul la masă"], ["FaMoon", "Online până târziu, obosit dimineața"], ["FaMobileAlt", "Toți pe telefoane când suntem împreună"], ["FaBolt", "Certuri când îi cerem să lase telefonul"], ["FaPuzzlePiece", "Telefonul întrerupe activitățile de familie"]];
  for (let i = 0; i < 5; i++) {
    const y = 2.05 + i * 0.85;
    card(s, 0.6, y, 5.6, 0.7, C.background2, { noShadow: true });
    s.addImage({ data: await icon(fam[i][0], "#" + HEX.accent5), x: 0.8, y: y + 0.17, w: 0.36, h: 0.36, altText: fam[i][1], objectName: nm("icon") });
    T(s, fam[i][1], { x: 1.35, y, w: 4.7, h: 0.7, fontSize: 15, valign: "middle" });
  }
  T(s, "2. Discutați împreună:", { x: 6.75, y: 1.45, w: 6, h: 0.5, fontSize: 17, bold: true, color: C.text2 });
  const q = ["Ce anume ar trebui să se schimbe?", "Ce regulă concretă ar putea ajuta familia?", "Cum implicăm adolescentul în stabilirea ei?", "Ce face părintele ca să o respecte și el?"];
  for (let i = 0; i < 4; i++) {
    const y = 2.05 + i * 0.95;
    s.addShape(pres.shapes.OVAL, { x: 6.75, y: y + 0.05, w: 0.65, h: 0.65, fill: { color: C.accent5 }, line: { type: "none" }, objectName: nm("nr") });
    T(s, String.fromCharCode(65 + i), { x: 6.75, y: y + 0.05, w: 0.65, h: 0.65, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle" });
    T(s, q[i], { x: 7.6, y, w: 5.1, h: 0.75, fontSize: 16, valign: "middle" });
  }
  card(s, 6.75, 5.95, 5.95, 0.75, C.text2, { noShadow: true });
  T(s, "3. Scrieți regula pe o foaie: 2–3 perechi o citesc în plen.", { x: 7.0, y: 5.95, w: 5.6, h: 0.75, fontSize: 15, bold: true, color: C.background1, valign: "middle" });
  s.addNotes(`[5 min] 1 min reflecție individuală + 3 min în perechi + 1 min plen.
Fiecare participant poate alege o situație de pe ecran sau se poate gândi la o situație asemănătoare din propria familie. Nu este necesar să o împărtășească în plen.
Încurajați reguli concrete, nu interdicții generale. Notați pe flipchart câteva exemple și discutați pe scurt dacă sunt clare, realiste și aplicabile atât de adolescent, cât și de adulți.
Nota bene: nu prezentați un model unic de reguli. Nu confundați regulile privind utilizarea obișnuită a dispozitivelor cu măsurile necesare în situații de hărțuire, amenințare, șantaj sau abuz: acolo adultul are responsabilitatea de a interveni și de a solicita sprijin specializat.`);

  // 24. Acord digital – practică acasă
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S4 });
  s.addText("Practica de acasă: acordul nostru digital", { placeholder: "title" });
  pill(s, "1 min", C.accent5);
  T(s, "Săptămâna aceasta:", { x: 0.6, y: 1.5, w: 4.6, h: 0.45, fontSize: 18, bold: true, color: C.text2 });
  const home = [["Alegeți O situație din familie.", "FaHandPointer"], ["Discutați-o calm cu adolescentul.", "FaComments"], ["Stabiliți împreună O regulă.", "FaHandshake"], ["Notați în Jurnalul părintelui cum a mers.", "FaBook"]];
  for (let i = 0; i < 4; i++) {
    const y = 2.1 + i * 1.05;
    await bubbleIcon(s, home[i][1], 0.6, y, 0.75, C.accent5);
    T(s, home[i][0], { x: 1.55, y, w: 3.7, h: 0.75, fontSize: 16, valign: "middle" });
  }
  s.addShape(pres.shapes.RECTANGLE, { x: 5.75, y: 1.4, w: 6.95, h: 5.35, fill: { color: "FFFDF6" }, line: { color: "D9CBA3", width: 1 }, shadow: shadow(), rotate: 1, objectName: "fisa-acord" });
  T(s, "Acordul digital al familiei noastre", { x: 6.1, y: 1.6, w: 6.3, h: 0.5, fontSize: 21, bold: true, color: C.text2, fontFace: "Cambria", rotate: 1 });
  const fields = ["Telefoanele stau deoparte când: ____________________", "Seara, dispozitivele se odihnesc de la ora: ________", "Dacă ceva online ne sperie sau ne rănește, noi: ________", "Părinții se angajează să: ________________________", "Revedem acordul pe data de: ______________"];
  T(s, fields.map((f, i) => ({ text: f, options: { breakLine: i < fields.length - 1 } })), { x: 6.15, y: 2.3, w: 6.3, h: 3.4, fontSize: 15, paraSpaceAfter: 14, rotate: 1 });
  T(s, "Semnăturile noastre: ______________   ______________", { x: 6.15, y: 5.95, w: 6.3, h: 0.4, fontSize: 14, italic: true, color: "6B7C8C", rotate: 1 });
  s.addNotes(`[1 min] Practica acasă este descrisă în Jurnalul părintelui. Distribuiți fișa „Acordul digital al familiei noastre”. Acordul se discută și se stabilește împreună cu adolescentul: el participă la alegerea regulilor, iar părintele păstrează limitele care țin de siguranță. Un acord include responsabilități pentru toți, inclusiv pentru părinți.`);

  // =============== SECTION: Încheiere ===============
  const S5 = "Încheiere";
  pres.addSection({ title: S5 });

  // 25. Oglinda părintelui
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S5 });
  s.addText("Oglinda părintelui", { placeholder: "title" });
  pill(s, "2 min · în liniște", C.accent6);
  s.addImage({ data: IMG.mirror, x: 0.9, y: 1.4, w: 3.47, h: 5.2, altText: "Ilustrație: o oglindă arcuită în care se vede silueta unui părinte cu telefonul în mână", objectName: "oglinda" });
  T(s, "Eu, ca părinte în lumea digitală…", { x: 5.0, y: 1.45, w: 7.7, h: 0.6, fontSize: 22, bold: true, italic: true, color: C.accent6, fontFace: "Cambria" });
  const mq = ["Ce fac foarte bine?", "Ce fac doar din obișnuință sau din teamă?", "Ce aș putea face diferit, începând de mâine?", "Ce vede adolescentul meu când mă privește cu telefonul în mână?", "Ce aș vrea să spună despre mine peste 10 ani?"];
  for (let i = 0; i < 5; i++) {
    const y = 2.3 + i * 0.85;
    s.addShape(pres.shapes.OVAL, { x: 5.0, y: y + 0.05, w: 0.6, h: 0.6, fill: { color: C.accent6 }, line: { type: "none" }, objectName: nm("nr") });
    T(s, String(i + 1), { x: 5.0, y: y + 0.05, w: 0.6, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle" });
    T(s, mq[i], { x: 5.8, y, w: 6.9, h: 0.7, fontSize: 18, valign: "middle", color: C.text2 });
  }
  s.addNotes(`[2 min] Reflecție individuală, în liniște, cu muzică discretă. Participanții își notează răspunsurile doar pentru ei, în Jurnalul părintelui. Nu se colectează și nu se citesc.
Legătura cu sesiunea: adolescenții învață mai mult din ce facem decât din ce le spunem. Regulile digitale încep cu exemplul nostru.`);

  // 26. Copacul ideilor
  s = pres.addSlide({ masterName: "CONTINUT", sectionTitle: S5 });
  s.addText("Copacul ideilor noastre", { placeholder: "title" });
  pill(s, "2 min · frunze", C.accent5);
  s.addImage({ data: IMG.tree, x: 0.7, y: 1.3, w: 5.25, h: 5.4, altText: "Ilustrație: un copac cu frunze verzi și frunze albe goale pe care se pot scrie idei", objectName: "copac" });
  T(s, "Ce iau cu mine din întâlnirea de azi?", { x: 6.6, y: 1.6, w: 6.1, h: 1.1, fontSize: 26, bold: true, color: C.text2, fontFace: "Cambria" });
  const tsteps = [["FaPen", "Scrieți o singură idee pe o frunză de hârtie."], ["FaLeaf", "Lipiți frunza pe copacul de pe flipchart."], ["FaMicrophone", "Cine dorește, citește ideea cu voce tare."]];
  for (let i = 0; i < 3; i++) {
    const y = 3.0 + i * 1.0;
    await bubbleIcon(s, tsteps[i][0], 6.6, y, 0.75, C.accent5);
    T(s, tsteps[i][1], { x: 7.55, y, w: 5.15, h: 0.75, fontSize: 17, valign: "middle" });
  }
  T(s, "Copacul rămâne în sală: ideile voastre cresc împreună.", { x: 6.6, y: 6.1, w: 6.1, h: 0.5, fontSize: 15, italic: true, color: C.accent2 });
  s.addNotes(`[2 min] Reflecție finală și mesajul central. Invitați participanții să formuleze voluntar o idee pe care o iau cu ei din sesiune. Pregătiți dinainte pe flipchart un copac desenat (sau tipăriți ilustrația) și frunze decupate.`);

  // 27. Final
  s = pres.addSlide({ masterName: "TITLU_INTUNECAT", sectionTitle: S5 });
  s.addText("Aproape, și online", { placeholder: "title" });
  s.addText("Rolul nostru este să rămânem aproape, să ascultăm fără să învinuim, să stabilim reguli clare împreună cu adolescentul și să intervenim atunci când siguranța este în pericol.", { placeholder: "sub" });
  s.addImage({ data: IMG.light, x: 8.6, y: 0.6, w: 3.6, h: 3.6, altText: "Ilustrație: far luminând noaptea", objectName: "far-final" });
  card(s, 7.9, 4.5, 5.0, 2.45, "234A6E", { noShadow: true });
  T(s, "Unde cerem ajutor", { x: 8.2, y: 4.65, w: 4.5, h: 0.4, fontSize: 16, bold: true, color: C.accent3 });
  T(s, [
    { text: "112 — pericol imediat", options: { bullet: true, breakLine: true } },
    { text: "Școala: diriginte, consilier școlar", options: { bullet: true, breakLine: true } },
    { text: "Poliția și serviciile competente", options: { bullet: true, breakLine: true } },
    { text: "Linie de sprijin: ____________", options: { bullet: true } },
  ], { x: 8.2, y: 5.1, w: 4.5, h: 1.7, fontSize: 15, color: C.background1, paraSpaceAfter: 4 });
  T(s, "Mulțumim! Pentru o discuție individuală, ne găsiți după sesiune.", { x: 0.7, y: 6.2, w: 6.8, h: 0.5, fontSize: 15, italic: true, color: C.accent3 });
  s.addNotes(`Mesajul central: Viața online face parte din viața adolescenților. Încrederea și protecția se construiesc prin dialog, consecvență și responsabilitate împărțită.
Mulțumiți participanților pentru implicare și anunțați tema următoarei întâlniri. Reamintiți că pot solicita o discuție individuală după sesiune dacă au o preocupare personală. Orice informație privind siguranța unui copil se gestionează conform procedurilor de protecție și îndrumare către ajutor ale programului.
ÎNAINTE de sesiune: completați linia de sprijin și datele de contact actualizate ale serviciilor din comunitatea voastră.`);

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
