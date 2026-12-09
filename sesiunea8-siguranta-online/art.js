// Original SVG illustrations for the deck
const S = (vb, body, defs = "") =>
  `<svg xmlns="http://www.w3.org/2000/svg" viewBox="${vb}"><defs>${defs}</defs>${body}</svg>`;

function rng(seed) {
  let s = seed;
  return () => ((s = (s * 16807) % 2147483647) / 2147483647);
}

// Lighthouse – "a trusted landmark"
exports.lighthouse = () => {
  const half = (y) => 45 - (420 - y) * (15 / 220);
  const band = (y1, y2) =>
    `<polygon points="${300 - half(y2)},${y2} ${300 + half(y2)},${y2} ${300 + half(y1)},${y1} ${300 - half(y1)},${y1}" fill="#E76F51"/>`;
  const r = rng(7);
  let stars = "";
  for (let i = 0; i < 26; i++) {
    const x = 40 + r() * 520, y = 30 + r() * 220;
    stars += `<circle cx="${x}" cy="${y}" r="${1.5 + r() * 2.5}" fill="#F6E7B0" opacity="${0.5 + r() * 0.5}"/>`;
  }
  return S("0 0 600 600", `
  <g clip-path="url(#c)">
    <rect width="600" height="600" fill="#21486B"/>
    ${stars}
    <circle cx="470" cy="110" r="34" fill="#F6E7B0"/><circle cx="485" cy="100" r="30" fill="#21486B"/>
    <polygon points="300,180 620,90 620,270" fill="#F9D66B" opacity="0.28"/>
    <polygon points="300,180 -20,100 -20,250" fill="#F9D66B" opacity="0.22"/>
    <rect y="430" width="600" height="170" fill="#2A9D8F"/>
    <path d="M0 455 Q40 440 80 455 T160 455 T240 455 T320 455 T400 455 T480 455 T560 455 T640 455 V600 H0Z" fill="#3DB5A5"/>
    <path d="M0 505 Q50 490 100 505 T200 505 T300 505 T400 505 T500 505 T600 505 V600 H0Z" fill="#238A7E"/>
    <path d="M190 440 Q230 395 300 400 Q380 395 420 445 Z" fill="#12283D"/>
    <polygon points="255,420 345,420 330,200 270,200" fill="#FFFFFF"/>
    ${band(300, 340)}${band(230, 260)}
    <rect x="288" y="385" width="24" height="35" rx="12" fill="#17324D"/>
    <rect x="292" y="320" width="16" height="16" rx="3" fill="#17324D"/>
    <rect x="258" y="196" width="84" height="9" rx="2" fill="#17324D"/>
    <rect x="268" y="158" width="64" height="40" rx="4" fill="#F9D66B"/>
    <rect x="282" y="160" width="6" height="36" fill="#E9B949"/><rect x="312" y="160" width="6" height="36" fill="#E9B949"/>
    <polygon points="258,160 342,160 300,120" fill="#E76F51"/>
    <circle cx="300" cy="117" r="6" fill="#E76F51"/>
    <path d="M440 488 L520 488 L505 506 L455 506 Z" fill="#F4F1EA"/>
    <line x1="480" y1="488" x2="480" y2="440" stroke="#F4F1EA" stroke-width="3"/>
    <polygon points="483,442 483,484 512,484" fill="#E9C46A"/>
    <circle cx="465" cy="480" r="6" fill="#E76F51"/><circle cx="495" cy="478" r="8" fill="#17324D"/>
  </g>`, `<clipPath id="c"><circle cx="300" cy="300" r="295"/></clipPath>`);
};

// Then / now – where teens retreat
exports.thenNow = () => S("0 0 900 480", `
  <rect x="0" y="0" width="420" height="480" rx="28" fill="#F6E8D2"/>
  <path d="M30 450 h70 v-50 h70 v-50 h70 v-50 h70 v-50 h70 v250 z" fill="#C79A68"/>
  <path d="M30 450 h70 v-50 h70 v-50 h70 v-50 h70 v-50 h70" fill="none" stroke="#9C7148" stroke-width="6" stroke-linejoin="round"/>
  <line x1="330" y1="250" x2="330" y2="150" stroke="#7A5634" stroke-width="6"/>
  <line x1="190" y1="350" x2="330" y2="160" stroke="#7A5634" stroke-width="6"/>
  <path d="M60 190 A75 75 0 0 1 210 190" fill="none" stroke="#3C2F2F" stroke-width="14" stroke-linecap="round"/>
  <rect x="44" y="180" width="34" height="60" rx="12" fill="#E76F51"/>
  <rect x="192" y="180" width="34" height="60" rx="12" fill="#E76F51"/>
  <rect x="240" y="60" width="150" height="95" rx="10" fill="#5B4636"/>
  <rect x="256" y="72" width="118" height="30" rx="4" fill="#F2C26B"/>
  <circle cx="285" cy="125" r="15" fill="#F6E8D2"/><circle cx="345" cy="125" r="15" fill="#F6E8D2"/>
  <circle cx="285" cy="125" r="6" fill="#5B4636"/><circle cx="345" cy="125" r="6" fill="#5B4636"/>
  <rect x="80" y="40" width="110" height="80" rx="6" fill="#2A9D8F"/>
  <rect x="88" y="48" width="94" height="64" rx="3" fill="#E9F5F2"/>
  <line x1="135" y1="50" x2="135" y2="110" stroke="#2A9D8F" stroke-width="3"/>
  <path d="M425 240 L470 240" stroke="#E76F51" stroke-width="8" stroke-dasharray="10 8" stroke-linecap="round"/>
  <polygon points="468,226 492,240 468,254" fill="#E76F51"/>
  <rect x="480" y="0" width="420" height="480" rx="28" fill="#DDF1EC"/>
  <rect x="600" y="50" width="180" height="380" rx="28" fill="#17324D"/>
  <rect x="613" y="82" width="154" height="316" rx="12" fill="#FFFFFF"/>
  <rect x="672" y="62" width="36" height="7" rx="3.5" fill="#3A5A7A"/>
  <rect x="625" y="100" width="100" height="36" rx="14" fill="#E3ECEF"/>
  <rect x="660" y="150" width="96" height="36" rx="14" fill="#2A9D8F"/>
  <rect x="625" y="200" width="80" height="36" rx="14" fill="#E3ECEF"/>
  <rect x="650" y="250" width="106" height="52" rx="14" fill="#2A9D8F"/>
  <rect x="625" y="316" width="110" height="36" rx="14" fill="#E3ECEF"/>
  <circle cx="645" cy="118" r="7" fill="#E9C46A"/><circle cx="645" cy="218" r="7" fill="#E76F51"/>
  <path d="M530 120 q0 -26 24 -26 q24 0 24 26 q0 22 -24 40 q-24 -18 -24 -40z" transform="rotate(-12 554 130)" fill="#E76F51"/>
  <path d="M830 300 v-70 l40 -10 v70" fill="none" stroke="#17324D" stroke-width="7" stroke-linejoin="round"/>
  <ellipse cx="820" cy="302" rx="14" ry="10" fill="#17324D"/><ellipse cx="860" cy="292" rx="14" ry="10" fill="#17324D"/>
  <circle cx="540" cy="360" r="26" fill="#E9C46A"/>
  <polygon points="533,348 533,372 553,360" fill="#17324D"/>
`);

// Iceberg – what we see vs what matters
exports.iceberg = () => {
  let bubbles = "";
  const r = rng(11);
  for (let i = 0; i < 14; i++)
    bubbles += `<circle cx="${40 + r() * 520}" cy="${270 + r() * 300}" r="${2 + r() * 5}" fill="#BFE3EC" opacity="0.5"/>`;
  return S("0 0 600 600", `
  <g clip-path="url(#c)">
    <rect width="600" height="600" fill="#EAF4F2"/>
    <circle cx="500" cy="80" r="40" fill="#E9C46A"/>
    <rect y="230" width="600" height="370" fill="#1F5F7A"/>
    <rect y="420" width="600" height="180" fill="#174A61"/>
    <polygon points="190,233 380,233 480,330 505,450 420,565 300,590 165,525 105,400 150,300" fill="#8FC3D6"/>
    <polygon points="250,233 380,233 470,330 400,300 330,360 280,300" fill="#A9D3E2"/>
    <polygon points="215,232 255,168 300,122 342,172 372,232" fill="#FFFFFF"/>
    <polygon points="300,122 342,172 372,232 320,232 310,180" fill="#DCEDF3"/>
    <path d="M0 230 Q30 222 60 230 T120 230 T180 230 T240 230 T300 230 T360 230 T420 230 T480 230 T540 230 T600 230" fill="none" stroke="#FFFFFF" stroke-width="4" opacity="0.7"/>
    ${bubbles}
  </g>`, `<clipPath id="c"><rect width="600" height="600" rx="36"/></clipPath>`);
};

// Arched mirror with a parent's silhouette holding a glowing phone
exports.mirror = () => S("0 0 400 600", `
  <path d="M30 590 L30 200 A170 170 0 0 1 370 200 L370 590 Z" fill="#7A4A26"/>
  <path d="M42 580 L42 202 A158 158 0 0 1 358 202 L358 580 Z" fill="#9A6236"/>
  <path d="M64 560 L64 206 A136 136 0 0 1 336 206 L336 560 Z" fill="url(#g)"/>
  <circle cx="200" cy="300" r="50" fill="#5F7F98" opacity="0.45"/>
  <path d="M100 560 Q108 400 200 380 Q292 400 300 560 Z" fill="#5F7F98" opacity="0.45"/>
  <rect x="222" y="430" width="36" height="62" rx="7" fill="#F9D66B"/>
  <rect x="227" y="437" width="26" height="46" rx="3" fill="#FFF4C7"/>
  <polygon points="90,250 140,170 170,170 110,300" fill="#FFFFFF" opacity="0.35"/>
  <polygon points="250,520 300,420 318,420 270,540" fill="#FFFFFF" opacity="0.3"/>
`, `<linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#E4F0F8"/><stop offset="1" stop-color="#9FC3DC"/></linearGradient>`);

// Tree of ideas – blank leaves to write on
exports.tree = () => {
  const r = rng(3);
  let leaves = "";
  const greens = ["#3E8E41", "#5FA85A", "#2F6F3A", "#76B852"];
  for (let i = 0; i < 230; i++) {
    const a = r() * Math.PI * 2, d = Math.sqrt(r());
    const x = 350 + Math.cos(a) * d * 300, y = 270 + Math.sin(a) * d * 230;
    leaves += `<path d="M-22 0 Q0 -14 22 0 Q0 14 -22 0Z" fill="${greens[i % 4]}" transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) rotate(${(r() * 360).toFixed(0)})"/>`;
  }
  const spots = [[205, 150], [350, 110], [495, 150], [150, 265], [285, 230], [420, 230], [555, 265], [215, 365], [350, 335], [490, 365]];
  const blanks = spots.map(([x, y], i) =>
    `<path d="M-68 0 Q0 -46 68 0 Q0 46 -68 0Z" fill="#FFFDF6" stroke="#C9A646" stroke-width="4" transform="translate(${x} ${y}) rotate(${i % 2 ? -8 : 8})"/>`).join("");
  return S("0 0 700 720", `
  <ellipse cx="350" cy="685" rx="270" ry="28" fill="#C9E2B8"/>
  <path d="M312 690 Q332 560 322 430 L384 430 Q372 560 398 690 Z" fill="#8B5A33"/>
  <g stroke="#8B5A33" stroke-linecap="round" fill="none">
    <path d="M340 470 Q290 400 220 330" stroke-width="20"/>
    <path d="M362 460 Q420 390 490 320" stroke-width="20"/>
    <path d="M352 440 L352 240" stroke-width="18"/>
    <path d="M260 370 L180 360" stroke-width="10"/><path d="M450 360 L540 350" stroke-width="10"/>
  </g>
  ${leaves}${blanks}`);
};

// Phone with a hurtful group chat
exports.phoneChat = () => S("0 0 360 640", `
  <rect x="10" y="10" width="340" height="620" rx="46" fill="#17324D"/>
  <rect x="28" y="60" width="304" height="530" rx="18" fill="#F7FAFC"/>
  <rect x="150" y="30" width="60" height="10" rx="5" fill="#3A5A7A"/>
  <rect x="28" y="60" width="304" height="64" rx="18" fill="#2A9D8F"/>
  <rect x="28" y="100" width="304" height="24" fill="#2A9D8F"/>
  <circle cx="68" cy="92" r="18" fill="#E9F5F2"/><circle cx="62" cy="88" r="5" fill="#2A9D8F"/><circle cx="74" cy="88" r="5" fill="#2A9D8F"/>
  <rect x="98" y="80" width="120" height="12" rx="6" fill="#E9F5F2"/><rect x="98" y="98" width="70" height="8" rx="4" fill="#BFE6DF"/>
  <circle cx="300" cy="92" r="14" fill="#E63946"/><rect x="296" y="82" width="8" height="13" rx="3" fill="#FFF"/><circle cx="300" cy="100" r="3" fill="#FFF"/>
  ${[[150, 180], [230, 150], [310, 200], [390, 130], [470, 190]].map(([y, w], i) => `
    <circle cx="58" cy="${y + 18}" r="16" fill="${["#E76F51", "#8A6FDF", "#E9C46A", "#E76F51", "#8A6FDF"][i]}"/>
    <rect x="84" y="${y}" width="${w}" height="56" rx="16" fill="#E3ECEF"/>
    <rect x="98" y="${y + 14}" width="${w - 30}" height="9" rx="4.5" fill="#9AAFBD"/>
    <rect x="98" y="${y + 31}" width="${(w - 30) * 0.6}" height="9" rx="4.5" fill="#9AAFBD"/>
    <circle cx="${84 + w + 16}" cy="${y + 28}" r="12" fill="#E63946" opacity="${i % 2 ? 0.9 : 0.6}"/>`).join("")}
  <rect x="28" y="548" width="304" height="42" rx="0" fill="#E9EFF2"/>
  <rect x="44" y="556" width="230" height="26" rx="13" fill="#FFFFFF"/>
  <circle cx="304" cy="569" r="14" fill="#2A9D8F"/>
`);

// Top-down family dinner table where everyone is on a phone
exports.dinner = () => {
  const seat = (x, y, rot, shirt) => `
    <g transform="translate(${x} ${y}) rotate(${rot})">
      <ellipse cx="0" cy="0" rx="70" ry="44" fill="${shirt}"/>
      <circle cx="0" cy="-8" r="30" fill="#5B4636"/>
      <rect x="-16" y="-92" width="32" height="54" rx="7" fill="#17324D"/>
      <rect x="-11" y="-86" width="22" height="40" rx="3" fill="#8FD3E8"/>
      <path d="M-36 -20 Q-30 -70 -14 -70" stroke="${shirt}" stroke-width="16" fill="none" stroke-linecap="round"/>
      <path d="M36 -20 Q30 -70 14 -70" stroke="${shirt}" stroke-width="16" fill="none" stroke-linecap="round"/>
    </g>`;
  const plate = (x, y) => `<circle cx="${x}" cy="${y}" r="42" fill="#FFFFFF" stroke="#E1D6C6" stroke-width="4"/><circle cx="${x}" cy="${y}" r="24" fill="#F4A261"/><circle cx="${x + 8}" cy="${y - 6}" r="9" fill="#43AA8B"/>`;
  return S("0 0 900 520", `
  <rect width="900" height="520" rx="30" fill="#F3E9DA"/>
  <rect x="190" y="120" width="520" height="280" rx="40" fill="#B9835A"/>
  <rect x="205" y="135" width="490" height="250" rx="32" fill="#C99567"/>
  ${plate(320, 200)}${plate(580, 200)}${plate(450, 320)}
  <ellipse cx="450" cy="200" rx="40" ry="26" fill="#E9C46A"/>
  <rect x="380" y="230" width="140" height="10" rx="5" fill="#E76F51" opacity="0.6"/>
  ${seat(320, 72, 180, "#2A9D8F")}${seat(580, 72, 180, "#E76F51")}${seat(450, 455, 0, "#8A6FDF")}
  <g fill="#8FD3E8" opacity="0.5"><circle cx="320" cy="135" r="30"/><circle cx="580" cy="135" r="30"/><circle cx="450" cy="380" r="30"/></g>
`);
};
