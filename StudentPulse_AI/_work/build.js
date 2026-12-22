// Builds StudentPulse AI MSE-2 deck (same slide sequence as the MSE-2 template).
// Animation steps are encoded in objectName: a<step><f|u|z|w>_<label>; animate.py turns them into PowerPoint animations.
const pptxgen = require('pptxgenjs');
const React = require('react');
const ReactDOMServer = require('react-dom/server');
const sharp = require('sharp');
const fa = require('react-icons/fa');
const si = require('react-icons/si');
const path = require('path');

const A = (f) => path.join(__dirname, 'assets', f);
const OUT = process.argv[2] || path.join(__dirname, 'deck_raw.pptx');

// ---------- palette (same tokens as the dashboard, dark theme) ----------
const K = {
  bg: '0A0F1F', surf: '121A2F', raised: '1A2440', border: '2E3A63', text: 'F8FAFC', muted: 'A5B4CC',
  ind: '6366F1', lind: '818CF8', vio: 'A855F7', cy: '22D3EE', ok: '4ADE80', warn: 'FBBF24', bad: 'F87171',
};
const H = 'Segoe UI Black', B = 'Segoe UI', SB = 'Segoe UI Semibold';
const THEME = {
  name: 'StudentPulse AI', headFontFace: H, bodyFontFace: B,
  colors: { dk1: '0A0F1F', lt1: 'F8FAFC', dk2: '121A2F', lt2: 'A5B4CC', accent1: '6366F1', accent2: 'A855F7', accent3: '22D3EE', accent4: '4ADE80', accent5: 'FBBF24', accent6: 'F87171', hlink: '22D3EE', folHlink: 'A855F7' },
};

// ---------- icons ----------
const iconCache = {};
async function icon(name, color = K.cy, lib = fa) {
  const key = name + color;
  if (iconCache[key]) return iconCache[key];
  const svg = ReactDOMServer.renderToStaticMarkup(React.createElement(lib[name], { color: '#' + color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return (iconCache[key] = 'image/png;base64,' + buf.toString('base64'));
}

// ---------- helpers ----------
const shadow = (c = '000000', o = 0.45, blur = 10, off = 3) => ({ type: 'outer', color: c, opacity: o, blur, offset: off, angle: 90 });
const nm = (a, label) => (a ? `a${a}_${label}` : label);
let pres, S; // current presentation / slide

function T(text, x, y, w, h, o = {}) {
  const { a, label = 'text', ...rest } = o;
  S.addText(text, { x, y, w, h, fontFace: B, fontSize: 10.5, color: K.text, margin: 0, valign: 'top', isTextBox: true, objectName: nm(a, label), ...rest });
}
function card(x, y, w, h, o = {}) {
  const { a, glow = false, fill = K.surf, line = glow ? K.ind : K.border, r = 0.12, trans = 6, dash, label = 'card', lw = glow ? 1.5 : 1 } = o;
  S.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h, rectRadius: r, fill: { color: fill, transparency: trans }, line: { color: line, width: lw, dashType: dash },
    shadow: glow ? shadow(K.ind, 0.55, 14, 0) : shadow(), objectName: nm(a, label),
  });
}
async function chip(x, y, d, ic, o = {}) { // icon in a circle
  const { a, solid = false, color = solid ? 'FFFFFF' : K.cy, ring = K.ind, lib = fa, label = 'chip' } = o;
  S.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: solid ? K.ind : K.raised }, line: { color: ring, width: 1.25 }, shadow: shadow(solid ? K.ind : '000000', 0.5, 8, solid ? 0 : 2), objectName: nm(a, label) });
  const p = d * 0.26;
  S.addImage({ data: await icon(ic, color, lib), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: nm(a, label + '_i') });
}
async function pill(text, x, y, w, h = 0.32, o = {}) {
  const { a, ic, fill = K.ind, color = 'FFFFFF', size = 10.5, label = 'pill', align = 'center' } = o;
  S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: h / 2, fill: { color: fill }, line: { color: fill, width: 0.75 }, shadow: shadow(fill === K.ind ? K.ind : '000000', 0.45, 8, 0), objectName: nm(a, label) });
  let tx = x + 0.12;
  if (ic) { S.addImage({ data: await icon(ic, color), x: x + 0.12, y: y + h * 0.2, w: h * 0.6, h: h * 0.6, objectName: nm(a, label + '_i') }); tx += h * 0.6 + 0.06; }
  T(text, tx, y, x + w - tx - 0.1, h, { a, label: label + '_t', fontFace: SB, bold: true, fontSize: size, color, align: ic ? 'left' : align, valign: 'middle' });
}
function arrow(x1, y1, x2, y2, o = {}) {
  const { a, color = K.lind, width = 1.5, both = false, label = 'arrow', dash } = o;
  const flipH = x2 < x1, flipV = y2 < y1;
  S.addShape(pres.shapes.LINE, {
    x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH, flipV,
    line: { color, width, endArrowType: 'triangle', beginArrowType: both ? 'triangle' : undefined, dashType: dash }, objectName: nm(a, label),
  });
}
function line(x1, y1, x2, y2, o = {}) {
  const { a, color = K.lind, width = 1.5, label = 'line', dash } = o;
  S.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1), flipH: x2 < x1, flipV: y2 < y1, line: { color, width, dashType: dash }, objectName: nm(a, label) });
}
function img(file, x, y, w, h, o = {}) {
  const { a, label = 'img', ...rest } = o;
  S.addImage({ path: A(file), x, y, w, h, objectName: nm(a, label), ...rest });
}
function title(white, hi, sub, o = {}) {
  const runs = [{ text: white, options: {} }];
  if (hi) runs.push({ text: hi, options: { color: K.cy } });
  S.addText(runs, { placeholder: 'title', objectName: 'a1f_title' });
  if (sub) S.addText(sub, { placeholder: 'sub', objectName: 'a1f_sub' });
}
const ar = (f, w) => w * ({ hero: 852 / 826, thinking: 940 / 714, present: 945 / 897, mentor: 805 / 513, celebrate: 927 / 715, grad: 800 / 519, orb: 769 / 1052, rocket: 781 / 566 })[f];

async function main() {
  pres = new pptxgen();
  pres.layout = 'LAYOUT_16x9';
  pres.theme = { headFontFace: H, bodyFontFace: B };
  pres.title = 'StudentPulse AI - MSE-2 Project Presentation';
  pres.author = 'Team StudentPulse AI, KIET';
  const C = K; // hex palette (dark deck)

  const logo = await icon('FaBolt', 'FFFFFF');
  pres.defineSlideMaster({
    title: 'TITLE', background: { path: A('bg_title.jpg') },
  });
  pres.defineSlideMaster({
    title: 'CONTENT', background: { path: A('bg_content.jpg') },
    objects: [
      { rect: { x: 0.4, y: 0.16, w: 0.3, h: 0.3, fill: { color: C.ind }, line: { color: C.ind } } },
      { image: { data: logo, x: 0.45, y: 0.21, w: 0.2, h: 0.2 } },
      { text: { text: 'StudentPulse AI', options: { color: C.text, x: 0.78, y: 0.14, w: 1.6, h: 0.34, fontFace: H, fontSize: 13, italic: true, margin: 0, valign: 'middle' } } },
      { line: { x: 2.38, y: 0.2, w: 0, h: 0.22, line: { color: C.border, width: 1 } } },
      { text: { text: 'AI Student Success & Career Readiness', options: { x: 2.48, y: 0.14, w: 3.2, h: 0.34, fontFace: B, fontSize: 9, color: C.muted, margin: 0, valign: 'middle' } } },
      { text: { text: 'MSE-2 Project Presentation', options: { x: 5.9, y: 0.12, w: 3.2, h: 0.2, fontFace: SB, bold: true, fontSize: 9, color: C.text, align: 'right', margin: 0 } } },
      { text: { text: 'AI Fundamentals & Python Programming', options: { x: 5.9, y: 0.3, w: 3.2, h: 0.18, fontFace: B, fontSize: 8, color: C.muted, align: 'right', margin: 0 } } },
      { rect: { x: 9.2, y: 0.15, w: 0.4, h: 0.3, fill: { color: C.ind }, line: { color: C.ind } } },
      { placeholder: { options: { name: 'title', type: 'title', x: 0.4, y: 0.56, w: 9.2, h: 0.5, fontFace: H, fontSize: 25, italic: true, color: C.text, margin: 0, valign: 'middle', align: 'left' }, text: '' } },
      { placeholder: { options: { name: 'sub', type: 'body', x: 0.4, y: 1.04, w: 9.2, h: 0.28, fontFace: B, fontSize: 11, color: C.muted, margin: 0, valign: 'top', align: 'left' }, text: '' } },
    ],
    slideNumber: { x: 9.2, y: 0.15, w: 0.4, h: 0.3, fontFace: H, fontSize: 11, color: 'FFFFFF', align: 'center', valign: 'middle', margin: 0 },
  });
  const content = (sec) => (S = pres.addSlide({ masterName: 'CONTENT', sectionTitle: sec }));

  // ================= 1. TITLE =================
  pres.addSection({ title: 'Introduction' });
  S = pres.addSlide({ masterName: 'TITLE', sectionTitle: 'Introduction' });
  T('KIET', 0.4, 0.2, 0.7, 0.32, { fontFace: H, fontSize: 16, a: 1, label: 'kiet' });
  line(1.12, 0.22, 1.12, 0.5, { color: C.border, a: 1 });
  T('MSE-2 Project Presentation', 1.24, 0.18, 3.2, 0.2, { fontFace: SB, bold: true, fontSize: 10.5, a: 1, label: 'mse' });
  T('AI Fundamentals & Python Programming', 1.24, 0.38, 3.2, 0.18, { fontSize: 9, color: C.muted, a: 1, label: 'course' });
  S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.4, y: 0.9, w: 0.72, h: 0.72, rectRadius: 0.16, fill: { color: C.ind }, line: { color: C.vio, width: 1.5 }, shadow: shadow(C.ind, 0.7, 18, 0), objectName: 'a2z_logo' });
  S.addImage({ data: await icon('FaBolt', 'FFFFFF'), x: 0.55, y: 1.05, w: 0.42, h: 0.42, objectName: 'a2z_logo_i' });
  T([{ text: 'Student', options: { color: C.text } }, { text: 'Pulse', options: { color: C.cy } }, { text: ' AI', options: { color: C.text } }], 1.25, 0.84, 4.0, 0.8, { fontFace: H, fontSize: 31, italic: true, valign: 'middle', a: 2, label: 'name' });
  await pill('AI-Powered Student Success & Career Readiness Platform', 1.27, 1.68, 3.95, 0.32, { a: 2, label: 'tag', size: 9.5 });
  T('Analyses academic performance, skills, projects and certifications to find skill gaps, score career readiness and give every student a personal plan to get placement-ready.', 0.4, 2.15, 4.7, 0.78, { fontSize: 12.5, color: 'D5DCEA', a: 3, label: 'desc', paraSpaceAfter: 0 });
  const feats = [['FaTachometerAlt', 'Readiness\nScore'], ['FaSearch', 'Skill Gap\nAnalysis'], ['FaRoute', 'Personal\nRoadmap'], ['FaRobot', 'AI Career\nMentor']];
  for (let i = 0; i < 4; i++) {
    const x = 0.45 + i * 1.18;
    await chip(x + 0.25, 3.0, 0.5, feats[i][0], { a: 4 + i, label: 'feat' + i });
    T(feats[i][1], x - 0.05, 3.55, 1.1, 0.42, { fontSize: 10, fontFace: SB, align: 'center', a: 4 + i, label: 'featt' + i });
  }
  // dashboard + 3D character
  card(5.3, 0.86, 4.35, 2.2, { glow: true, a: 3, label: 'dashframe', fill: C.surf, trans: 0, r: 0.08 });
  img('ui_dashboard_dark.png', 5.36, 0.92, 4.23, 2.06, { a: 3, label: 'dash', rounding: false });
  img('3d_hero.png', 4.8, 1.68, 2.35, ar('hero', 2.35), { a: 8, label: 'hero' });
  // bottom info bar
  card(0.4, 4.22, 9.2, 1.13, { a: 9, label: 'infobar', trans: 10 });
  await chip(0.55, 4.42, 0.42, 'FaUsers', { a: 9, label: 'teamic' });
  await pill('Team Members', 1.1, 4.32, 1.3, 0.26, { a: 9, label: 'teampill', size: 9.5 });
  const team = [['Ishika Mittal (TL)', '2628mca0124@kiet.edu'], ['Nikhil Sharma', '2628mca0065@kiet.edu'], ['Jigyasa Sharma', '2628mca0321@kiet.edu'], ['Kashish Tyagi', '2628mca0262@kiet.edu'], ['Nandini Vashistha', '2628mca0084@kiet.edu']];
  team.forEach(([n, e], i) => {
    const col = i < 3 ? 0 : 1, row = i < 3 ? i : i - 3;
    T([{ text: n, options: { bold: true, fontFace: SB } }, { text: '  ' + e, options: { color: C.muted, fontSize: 9 } }], 1.1 + col * 2.75, 4.64 + row * 0.22, 2.7, 0.2, { fontSize: 10, a: 9, label: 'tm' + i });
  });
  line(6.6, 4.38, 6.6, 5.2, { color: C.border, a: 9 });
    await pill('Course', 6.78, 4.32, 0.8, 0.26, { a: 10, label: 'coursepill', size: 9.5 });
  T('AI Fundamentals &\nPython Programming', 6.78, 4.66, 1.55, 0.5, { fontSize: 10, a: 10, label: 'coursetxt' });
  await pill('Assessment', 8.45, 4.32, 1.05, 0.26, { a: 10, label: 'asspill', size: 9.5 });
  T('Mid-Semester\nExamination 2\n(MSE-2)', 8.45, 4.66, 1.1, 0.62, { fontSize: 10, a: 10, label: 'asstxt' });
  S.addNotes('Introduce the team and the project: StudentPulse AI, an AI-powered student success and career readiness platform.');

  // ================= 2. PROBLEM =================
  content('Introduction');
  title('Problem ', 'Identification', 'Students prepare for placements without knowing where they stand or what to fix first.');
  S.addShape(pres.shapes.OVAL, { x: 0.45, y: 1.75, w: 2.9, h: 2.9, fill: { color: C.ind, transparency: 82 }, line: { color: C.ind, width: 1, transparency: 50 }, objectName: 'a2z_halo' });
  img('3d_thinking.png', 0.55, 1.42, ar('thinking', 3.75) > 0 ? 3.75 / (940 / 714) : 2.8, 3.75, { a: 2, label: 'thinking' });
  const probs = [
    ['FaQuestionCircle', 'No clear readiness picture', 'Students find out they are not placement-ready only when company drives begin.', 'Students'],
    ['FaLayerGroup', 'Scattered student data', 'Marks, skills, projects and certificates sit in separate portals, files and resumes.', 'Students · TPO'],
    ['FaBullhorn', 'Generic career advice', 'Tips like "learn DSA" are not tied to a target role or to what the student already knows.', 'Students'],
    ['FaExclamationTriangle', 'At-risk students spotted late', 'Faculty and placement officers track hundreds of students in spreadsheets.', 'Faculty · TPO'],
    ['FaRoute', 'No personal learning plan', 'No week-by-week plan that fits the student\'s goal and the hours they have.', 'Students'],
  ];
  for (let i = 0; i < 5; i++) {
    const y = 1.42 + i * 0.79, [ic, t, d, tag] = probs[i];
    card(3.55, y, 6.05, 0.68, { a: 3 + i, label: 'p' + i });
    await chip(3.68, y + 0.11, 0.46, ic, { a: 3 + i, label: 'pc' + i });
    T(t, 4.28, y + 0.08, 3.9, 0.24, { fontFace: SB, bold: true, fontSize: 12, a: 3 + i, label: 'pt' + i });
    T(d, 4.28, y + 0.33, 4.05, 0.32, { fontSize: 10, color: C.muted, a: 3 + i, label: 'pd' + i });
    await pill(tag, 8.4, y + 0.2, 1.1, 0.26, { a: 3 + i, label: 'ptag' + i, fill: C.raised, color: C.lind, size: 9 });
  }
  S.addNotes('Five problems students and colleges face today. The common thread: no clear, personal, data-driven view of placement readiness.');

  // ================= 3. PROPOSED SOLUTION =================
  content('Introduction');
  title('Proposed ', 'Solution');
  T('An AI platform that turns a student\'s academic and skill data into one readiness score, a ranked list of skill gaps and a weekly plan to close them.', 0.4, 1.06, 4.3, 0.75, { fontSize: 12, color: 'D5DCEA', a: 1, label: 'lead' });
  const flow = ['Profile', 'Score', 'Skill gaps', 'Weekly plan'];
  const fws = [0.82, 0.75, 0.98, 1.12]; let fx = 0.4;
  for (let i = 0; i < 4; i++) {
    await pill(flow[i], fx, 1.9, fws[i], 0.28, { a: 2, label: 'fl' + i, fill: i === 3 ? C.ind : C.raised, color: i === 3 ? 'FFFFFF' : C.cy, size: 9.5 });
    if (i < 3) arrow(fx + fws[i] + 0.02, 2.04, fx + fws[i] + 0.16, 2.04, { a: 2, label: 'fa' + i, width: 1.25 });
    fx += fws[i] + 0.18;
  }
  img('3d_present.png', 0.3, 2.3, 3.0, 3.0 * 945 / 897, { a: 3, label: 'present' });
  // hub
  S.addShape(pres.shapes.OVAL, { x: 3.45, y: 2.55, w: 1.45, h: 1.45, fill: { color: C.surf }, line: { color: C.cy, width: 2 }, shadow: shadow(C.cy, 0.6, 18, 0), objectName: 'a4z_hub' });
  S.addImage({ data: await icon('FaBolt', C.cy), x: 3.98, y: 2.72, w: 0.38, h: 0.38, objectName: 'a4z_hub_i' });
  T([{ text: 'Student', options: { color: C.text } }, { text: 'Pulse', options: { color: C.cy } }, { text: ' AI', options: { color: C.text } }], 3.45, 3.15, 1.45, 0.3, { fontFace: H, italic: true, fontSize: 11.5, align: 'center', a: 4, label: 'hubt' });
  T('Career coach', 3.45, 3.43, 1.45, 0.22, { fontSize: 9.5, color: C.muted, align: 'center', a: 4, label: 'hubs' });
  const sol = [
    ['FaLightbulb', 'Novelty', 'A role-based Career Readiness Score with AI explanations, plus an AI mentor that adds tasks straight to your plan.'],
    ['FaCogs', 'Feasibility', 'Built with open-source frameworks (Next.js, FastAPI, PostgreSQL) and the Claude API on low-cost cloud tiers.'],
    ['FaGlobeAsia', 'Impact', 'Students close skill gaps faster; colleges raise batch readiness and reach at-risk students early.'],
  ];
  for (let i = 0; i < 3; i++) {
    const y = 1.45 + i * 1.3, [ic, t, d] = sol[i];
    line(4.9, 3.28, 5.15, y + 0.55, { a: 5 + i, label: 'con' + i, color: C.cy, width: 1.25 });
    card(5.15, y, 4.45, 1.1, { glow: true, a: 5 + i, label: 's' + i, r: 0.5 });
    await chip(5.3, y + 0.25, 0.6, ic, { a: 5 + i, label: 'sc' + i });
    line(6.05, y + 0.2, 6.05, y + 0.9, { color: C.border, a: 5 + i, label: 'sdiv' + i });
    T(t, 6.2, y + 0.1, 3.2, 0.32, { fontFace: H, italic: true, fontSize: 15, color: C.cy, a: 5 + i, label: 'st' + i });
    T(d, 6.2, y + 0.44, 3.25, 0.6, { fontSize: 10, color: 'D5DCEA', a: 5 + i, label: 'sd' + i });
  }
  S.addNotes('Explain the core loop: profile, score, skill gaps, weekly plan. Then novelty, feasibility and impact.');

  // ================= 4. CHALLENGES -> SOLUTIONS =================
  content('Introduction');
  title('Turning Challenges into ', 'Practical Solutions');
  await pill('Student Challenge', 0.4, 1.38, 2.5, 0.36, { ic: 'FaExclamationTriangle', a: 2, label: 'h1', fill: C.raised, color: C.text });
  await pill('StudentPulse AI Response', 3.3, 1.38, 2.65, 0.36, { ic: 'FaCheckCircle', a: 2, label: 'h2' });
  const rows = [
    ['FaQuestionCircle', 'No readiness picture', 'FaTachometerAlt', 'Career Readiness Score (0-100)'],
    ['FaLayerGroup', 'Scattered student data', 'FaFileUpload', 'Smart Profile Builder'],
    ['FaBullhorn', 'Generic career advice', 'FaBullseye', 'Role-based Skill Gap Analysis'],
    ['FaRoute', 'No learning plan', 'FaTasks', 'Personalised Weekly Roadmap'],
    ['FaExclamationTriangle', 'At-risk students found late', 'FaBell', 'Mentor & TPO early alerts'],
  ];
  for (let i = 0; i < 5; i++) {
    const y = 1.88 + i * 0.55, r = rows[i];
    card(0.4, y, 2.5, 0.44, { a: 3 + i, label: 'c' + i, r: 0.22 });
    S.addImage({ data: await icon(r[0], C.bad), x: 0.55, y: y + 0.1, w: 0.24, h: 0.24, objectName: `a${3 + i}_ci${i}` });
    T(r[1], 0.9, y, 1.95, 0.44, { fontSize: 10.5, fontFace: SB, valign: 'middle', a: 3 + i, label: 'ct' + i });
    arrow(2.96, y + 0.22, 3.24, y + 0.22, { a: 3 + i, label: 'ca' + i, color: C.cy, width: 2 });
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 3.3, y, w: 2.65, h: 0.44, rectRadius: 0.22, fill: { color: C.ind, transparency: 72 }, line: { color: C.lind, width: 1 }, objectName: `a${3 + i}_r${i}` });
    S.addImage({ data: await icon(r[2], 'FFFFFF'), x: 3.45, y: y + 0.1, w: 0.24, h: 0.24, objectName: `a${3 + i}_ri${i}` });
    T(r[3], 3.8, y, 2.1, 0.44, { fontSize: 10.5, fontFace: SB, valign: 'middle', a: 3 + i, label: 'rt' + i });
  }
  card(6.2, 1.38, 1.65, 3.2, { glow: true, a: 8, label: 'ben' });
  T('Key Benefits', 6.2, 1.48, 1.65, 0.3, { fontFace: H, italic: true, fontSize: 12, color: C.cy, align: 'center', a: 8, label: 'bent' });
  const bens = [['FaEye', 'Clear view of\nwhere you stand'], ['FaUserCheck', 'Personalised\nguidance'], ['FaChartLine', 'Measurable\nprogress']];
  for (let i = 0; i < 3; i++) {
    await chip(6.78, 1.88 + i * 0.9, 0.48, bens[i][0], { a: 8, label: 'bc' + i, solid: true });
    T(bens[i][1], 6.25, 2.38 + i * 0.9, 1.55, 0.36, { fontSize: 9.5, align: 'center', fontFace: SB, a: 8, label: 'bt' + i });
  }
  img('3d_grad.png', 7.95, 1.42, 3.15 * 519 / 800, 3.15, { a: 9, label: 'grad' });
  card(0.4, 4.78, 9.2, 0.5, { a: 10, label: 'tu', r: 0.25 });
  S.addImage({ data: await icon('FaUsers', C.cy), x: 0.6, y: 4.88, w: 0.3, h: 0.3, objectName: 'a10_tui' });
  T([{ text: 'Target Users:  ', options: { bold: true, color: C.cy, fontFace: SB } }, { text: 'Students | Mentors | Placement Officers | Admins' }], 1.0, 4.78, 4.9, 0.5, { fontSize: 10, valign: 'middle', a: 10, label: 'tut' });
  await pill('StudentPulse AI = A Career Coach for Every Student', 5.95, 4.84, 3.55, 0.38, { a: 11, label: 'eq', size: 9.5 });
  S.addNotes('Map each challenge to the platform feature that solves it, and the benefit students get.');

  // ================= 5. REQUIREMENTS & JOURNEY =================
  pres.addSection({ title: 'Product' });
  content('Product');
  title('Product Requirements & ', 'User Journey');
  card(0.4, 1.4, 3.0, 2.08, { a: 2, label: 'fr' });
  await chip(0.52, 1.5, 0.36, 'FaClipboardList', { a: 2, label: 'frc', solid: true });
  T('Functional Requirements', 0.98, 1.5, 2.3, 0.36, { fontFace: SB, bold: true, fontSize: 11.5, valign: 'middle', a: 2, label: 'frt' });
  const frs = ['Profile import from resume & GitHub', 'Readiness score with 6 sub-scores', 'Role-based skill gap analysis', 'Personalised weekly roadmap', 'AI career mentor chat', 'Mentor & placement officer dashboards'];
  for (let i = 0; i < frs.length; i++) {
    S.addImage({ data: await icon('FaCheckCircle', C.ok), x: 0.55, y: 1.98 + i * 0.245, w: 0.15, h: 0.15, objectName: 'a2_frk' + i });
    T(frs[i], 0.78, 1.94 + i * 0.245, 2.6, 0.22, { fontSize: 10, a: 2, label: 'fri' + i });
  }
  card(0.4, 3.58, 3.0, 1.72, { a: 3, label: 'us' });
  await chip(0.52, 3.68, 0.36, 'FaUserGraduate', { a: 3, label: 'usc', solid: true });
  T('Key User Story', 0.98, 3.68, 2.3, 0.36, { fontFace: SB, bold: true, fontSize: 11.5, valign: 'middle', a: 3, label: 'ust' });
  S.addImage({ data: await icon('FaQuoteLeft', C.lind), x: 0.55, y: 4.15, w: 0.22, h: 0.22, objectName: 'a3_usq' });
  T('As a final-year student, I want to see my skill gaps for a Data Analyst role, so that I can prepare in time for placement drives.', 0.85, 4.12, 2.45, 1.1, { fontSize: 10.5, italic: true, color: 'D5DCEA', a: 3, label: 'usd' });
  card(3.6, 1.4, 6.0, 2.08, { a: 4, label: 'uj' });
  await pill('User Journey: From Profile to Placement-Ready', 4.85, 1.3, 3.5, 0.3, { ic: 'FaRoute', a: 4, label: 'ujp', size: 9.5 });
  const steps = [['FaUserPlus', 'Build Profile', 'Resume, marks\nand skills'], ['FaBullseye', 'Choose Role', 'e.g. Data\nAnalyst, SDE'], ['FaTachometerAlt', 'Get Score', 'Score + gaps\nexplained by AI'], ['FaTasks', 'Follow Plan', 'Courses and\npractice tasks'], ['FaChartLine', 'Track Progress', 'Score rises as\ntasks finish']];
  for (let i = 0; i < 5; i++) {
    const x = 3.75 + i * 1.17;
    card(x, 1.78, 1.0, 1.58, { a: 5 + i, label: 'js' + i, fill: C.raised, trans: 0 });
    S.addShape(pres.shapes.OVAL, { x: x + 0.38, y: 1.66, w: 0.24, h: 0.24, fill: { color: C.cy }, line: { color: C.cy }, objectName: `a${5 + i}_jn${i}` });
    T(String(i + 1), x + 0.38, 1.66, 0.24, 0.24, { fontFace: H, fontSize: 9.5, color: C.bg, align: 'center', valign: 'middle', a: 5 + i, label: 'jnt' + i });
    S.addImage({ data: await icon(steps[i][0], C.lind), x: x + 0.3, y: 2.0, w: 0.4, h: 0.4, objectName: `a${5 + i}_ji${i}` });
    T(steps[i][1], x, 2.47, 1.0, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, align: 'center', a: 5 + i, label: 'jt' + i });
    T(steps[i][2], x + 0.03, 2.74, 0.94, 0.55, { fontSize: 9, color: C.muted, align: 'center', a: 5 + i, label: 'jd' + i });
    if (i < 4) arrow(x + 1.02, 2.57, x + 1.15, 2.57, { a: 5 + i, label: 'jar' + i, color: C.cy, width: 1.5 });
  }
  card(3.6, 3.58, 2.9, 1.72, { a: 10, label: 'nfr' });
  await chip(3.72, 3.68, 0.36, 'FaShieldAlt', { a: 10, label: 'nfrc', solid: true });
  T('Non-Functional Requirements', 4.16, 3.68, 2.3, 0.36, { fontFace: SB, bold: true, fontSize: 11, valign: 'middle', a: 10, label: 'nfrt' });
  const nfr = [['FaLock', 'Secure: role-based access'], ['FaExpandArrowsAlt', 'Scalable: many colleges'], ['FaBolt', 'Fast: pages under 2 s'], ['FaUniversalAccess', 'Accessible: WCAG AA'], ['FaMobileAlt', 'Responsive: phone to desktop']];
  for (let i = 0; i < 5; i++) {
    S.addImage({ data: await icon(nfr[i][0], C.cy), x: 3.78, y: 4.16 + i * 0.22, w: 0.15, h: 0.15, objectName: 'a10_nfi' + i });
    T(nfr[i][1], 4.02, 4.12 + i * 0.22, 2.4, 0.21, { fontSize: 10, a: 10, label: 'nf' + i });
  }
  card(6.7, 3.58, 2.9, 1.72, { a: 11, label: 'ac' });
  await chip(6.82, 3.68, 0.36, 'FaClipboardCheck', { a: 11, label: 'acc', solid: true });
  T('Acceptance Criteria', 7.26, 3.68, 2.3, 0.36, { fontFace: SB, bold: true, fontSize: 11, valign: 'middle', a: 11, label: 'act' });
  const acs = ['Resume becomes a profile in under 30 s', 'Score shows 6 sub-scores with reasons', 'Weekly plan fits the hours available', 'Mentor answers use the student\'s data'];
  for (let i = 0; i < 4; i++) {
    S.addImage({ data: await icon('FaCheckCircle', C.ok), x: 6.85, y: 4.17 + i * 0.27, w: 0.15, h: 0.15, objectName: 'a11_aci' + i });
    T(acs[i], 7.08, 4.13 + i * 0.27, 2.45, 0.24, { fontSize: 10, a: 11, label: 'ac' + i });
  }
  S.addNotes('Requirements, the key user story, the five-step journey, and how we will know the MVP works.');

  // ================= 6. USER FLOW (extra) =================
  content('Product');
  title('End-to-End ', 'User Flow', 'How a student moves through StudentPulse AI, and where mentors and placement officers step in.');
  const node = async (x, y, t, d, kind, a, lbl) => {
    const col = kind === 'ai' ? C.cy : kind === 'staff' ? C.vio : C.ind;
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 1.6, h: 0.72, rectRadius: 0.1, fill: { color: C.surf, transparency: 4 }, line: { color: col, width: 1.5 }, shadow: shadow(col, 0.45, 10, 0), objectName: `a${a}_${lbl}` });
    T(t, x + 0.08, y + 0.06, 1.44, 0.26, { fontFace: SB, bold: true, fontSize: 10.5, align: 'center', a, label: lbl + 't' });
    T(d, x + 0.06, y + 0.32, 1.48, 0.36, { fontSize: 9, color: C.muted, align: 'center', a, label: lbl + 'd' });
  };
  const X = [0.4, 2.3, 4.2, 6.1, 8.0], R1 = 1.48, R2 = 2.86, R3 = 4.08;
  await node(X[0], R1, 'Landing Page', 'Get Started / For Colleges', 'st', 2, 'n1');
  await node(X[1], R1, 'Sign up / Login', 'Google or email + college code', 'st', 3, 'n2');
  await node(X[2], R1, 'Onboarding Wizard', '5 steps: resume, marks, skills, goal', 'st', 4, 'n3');
  await node(X[3], R1, 'AI Profile Analysis', 'Parse resume, compute score', 'ai', 5, 'n4');
  await node(X[4], R1, 'Student Dashboard', 'Score, gaps, plan, insights', 'st', 6, 'n5');
  for (let i = 0; i < 4; i++) arrow(X[i] + 1.6, R1 + 0.36, X[i + 1], R1 + 0.36, { a: 3 + i, label: 'fa' + i, color: C.lind });
  // bus from dashboard down to branches
  line(X[4] + 0.8, R1 + 0.72, X[4] + 0.8, 2.6, { a: 7, label: 'bus0' });
  line(X[1] + 0.8, 2.6, X[4] + 0.8, 2.6, { a: 7, label: 'bus1' });
  for (const i of [1, 2, 3]) arrow(X[i] + 0.8, 2.6, X[i] + 0.8, R2, { a: 7, label: 'busa' + i });
  arrow(X[4] + 0.8, 2.6, X[4] + 0.8, R2, { a: 7, label: 'busa4' });
  await node(X[1], R2, 'AI Career Mentor', 'Chat with tools: add to plan', 'ai', 8, 'n6');
  await node(X[2], R2, 'Skill Gap Analysis', 'Radar + ranked gap table', 'st', 8, 'n7');
  await node(X[3], R2, 'Weekly Roadmap', 'Timeline, Kanban, calendar', 'st', 8, 'n8');
  await node(X[4], R2, 'Readiness Report', '6 sub-scores, PDF download', 'st', 8, 'n9');
  await node(X[2], R3, 'Verify Skill', '5-question AI quiz', 'ai', 9, 'n10');
  await node(X[3], R3, 'Complete Tasks', 'Mark done, streaks, badges', 'st', 9, 'n11');
  await node(X[4], R3, 'Score Recalculated', 'Trend updates on dashboard', 'ai', 10, 'n12');
  arrow(X[2] + 0.8, R2 + 0.72, X[2] + 0.8, R3, { a: 9, label: 'd1' });
  arrow(X[3] + 0.8, R2 + 0.72, X[3] + 0.8, R3, { a: 9, label: 'd2' });
  arrow(X[3] + 1.6, R3 + 0.36, X[4], R3 + 0.36, { a: 10, label: 'd3' });
  // loop back to dashboard
  line(X[4] + 1.6, R3 + 0.36, 9.82, R3 + 0.36, { a: 11, label: 'lp1', color: C.cy, dash: 'dash' });
  line(9.82, R3 + 0.36, 9.82, R1 + 0.36, { a: 11, label: 'lp2', color: C.cy, dash: 'dash' });
  arrow(9.82, R1 + 0.36, X[4] + 1.6, R1 + 0.36, { a: 11, label: 'lp3', color: C.cy, dash: 'dash' });
  // staff lanes
  line(X[1] + 0.8, R1 + 0.72, X[1] + 0.8, 2.36, { a: 12, label: 'sl0', color: C.vio });
  line(0.24, 2.36, X[1] + 0.8, 2.36, { a: 12, label: 'sl1', color: C.vio });
  line(0.24, 2.36, 0.24, R3 + 0.36, { a: 12, label: 'sl2', color: C.vio });
  arrow(0.24, R2 + 0.36, X[0], R2 + 0.36, { a: 12, label: 'sl3', color: C.vio });
  arrow(0.24, R3 + 0.36, X[0], R3 + 0.36, { a: 12, label: 'sl4', color: C.vio });
  await node(X[0], R2, 'Mentor / Faculty', 'At-risk list, notes, nudges', 'staff', 12, 'n13');
  await node(X[0], R3, 'Placement Officer', 'Batch analytics, drive shortlist', 'staff', 12, 'n14');
  T('staff roles', 0.9, 2.4, 1.1, 0.2, { fontSize: 9, color: C.vio, a: 12, label: 'slt' });
  // legend
  const leg = [[C.ind, 'Student step'], [C.cy, 'AI step'], [C.vio, 'Staff role']];
  for (let i = 0; i < 3; i++) {
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 2.3 + i * 1.6, y: 5.03, w: 0.3, h: 0.18, rectRadius: 0.05, fill: { color: C.surf }, line: { color: leg[i][0], width: 1.5 }, objectName: 'a13_lg' + i });
    T(leg[i][1], 2.68 + i * 1.6, 5.0, 1.2, 0.24, { fontSize: 10, color: C.muted, valign: 'middle', a: 13, label: 'lgt' + i });
  }
  S.addNotes('Walk the main student path left to right, the four dashboard branches, the loop that recalculates the score, and the staff roles on the left.');

  // ================= 7. SOLUTION ARCHITECTURE =================
  pres.addSection({ title: 'Architecture' });
  content('Architecture');
  title('Solution ', 'Architecture', 'Overall system design of StudentPulse AI and its key components.');
  card(0.4, 1.45, 1.9, 3.0, { a: 2, label: 'users' });
  await pill('Users', 0.75, 1.55, 1.2, 0.32, { ic: 'FaUsers', a: 2, label: 'up' });
  const us = [['FaUserGraduate', 'Students'], ['FaChalkboardTeacher', 'Mentors /\nFaculty'], ['FaBriefcase', 'Placement\nOfficers'], ['FaUserShield', 'College\nAdmins']];
  for (let i = 0; i < 4; i++) {
    await chip(0.55, 2.02 + i * 0.6, 0.42, us[i][0], { a: 2, label: 'uc' + i });
    T(us[i][1], 1.05, 2.02 + i * 0.6, 1.2, 0.42, { fontSize: 10, valign: 'middle', a: 2, label: 'ut' + i });
  }
  arrow(2.32, 2.95, 2.55, 2.95, { a: 3, label: 'ua', color: C.cy, width: 2 });
  card(2.58, 1.45, 4.9, 3.0, { a: 3, label: 'sys', dash: 'dash', line: C.lind, fill: C.bg, trans: 40 });
  await pill('StudentPulse AI: System Architecture', 3.4, 1.32, 3.25, 0.3, { a: 3, label: 'sysp', size: 9.5 });
  const comp = async (x, y, ic, t, d, a, lbl, col = C.ind) => {
    card(x, y, 1.42, 1.0, { a, label: lbl, glow: true, line: col });
    S.addImage({ data: await icon(ic, col === C.ind ? C.lind : col), x: x + 0.53, y: y + 0.1, w: 0.36, h: 0.36, objectName: `a${a}_${lbl}i` });
    T(t, x + 0.04, y + 0.5, 1.34, 0.22, { fontFace: SB, bold: true, fontSize: 10, align: 'center', a, label: lbl + 't' });
    T(d, x + 0.04, y + 0.72, 1.34, 0.24, { fontSize: 9, color: C.muted, align: 'center', a, label: lbl + 'd' });
  };
  await comp(2.75, 1.85, 'FaLaptopCode', 'Web App', 'Next.js + 3D UI', 4, 'web');
  await comp(4.3, 1.85, 'FaServer', 'Backend API', 'FastAPI (Python)', 5, 'api');
  await comp(5.88, 1.85, 'FaBrain', 'AI Engine', 'Claude + RAG', 6, 'ai', C.cy);
  arrow(4.18, 2.35, 4.3, 2.35, { a: 5, label: 'w2a', both: true, color: C.cy });
  arrow(5.73, 2.35, 5.88, 2.35, { a: 6, label: 'a2ai', both: true, color: C.cy });
  line(5.01, 2.85, 5.01, 3.1, { a: 7, label: 'down0', color: C.lind });
  line(3.45, 3.1, 6.6, 3.1, { a: 7, label: 'down1', color: C.lind });
  for (const [i, x] of [[0, 3.45], [1, 5.01], [2, 6.6]]) arrow(x, 3.1, x, 3.3, { a: 7, label: 'dn' + i, color: C.lind });
  const store = async (x, ic, t, d, a, lbl, col) => {
    card(x, 3.3, 1.42, 1.0, { a, label: lbl, line: col, glow: true });
    S.addImage({ data: await icon(ic, col), x: x + 0.12, y: 3.42, w: 0.3, h: 0.3, objectName: `a${a}_${lbl}i` });
    T(t, x + 0.48, 3.4, 0.92, 0.34, { fontFace: SB, bold: true, fontSize: 10, valign: 'middle', a, label: lbl + 't' });
    T(d, x + 0.1, 3.78, 1.25, 0.46, { fontSize: 9, color: C.muted, a, label: lbl + 'd' });
  };
  await store(2.75, 'FaDatabase', 'Database', 'PostgreSQL + pgvector (data + AI vectors)', 8, 'db', C.lind);
  await store(4.3, 'FaFileAlt', 'File Storage', 'Resumes, marksheets, certificates', 8, 'fs', C.lind);
  await store(5.88, 'FaSyncAlt', 'Workers', 'Redis queue + Celery for AI jobs', 8, 'wk', C.vio);
  arrow(7.5, 2.95, 7.73, 2.95, { a: 9, label: 'oa', color: C.cy, width: 2 });
  card(7.75, 1.45, 1.85, 3.0, { a: 9, label: 'out' });
  await pill('Output', 8.1, 1.55, 1.15, 0.32, { ic: 'FaChartBar', a: 9, label: 'op' });
  const outs = ['Readiness Score & report', 'Ranked skill gaps', 'Weekly roadmap', 'AI mentor answers', 'Batch analytics'];
  for (let i = 0; i < 5; i++) {
    S.addImage({ data: await icon('FaCheckCircle', C.ok), x: 7.9, y: 2.07 + i * 0.46, w: 0.17, h: 0.17, objectName: 'a9_oi' + i });
    T(outs[i], 8.13, 2.0 + i * 0.46, 1.42, 0.38, { fontSize: 10, a: 9, label: 'ot' + i });
  }
  card(0.4, 4.62, 9.2, 0.68, { a: 10, label: 'kc', r: 0.3 });
  await pill('Key Components', 0.55, 4.78, 1.5, 0.36, { a: 10, label: 'kcp' });
  const kcs = [['FaLaptopCode', 'Web App', '(Interaction)'], ['FaServer', 'Backend', '(Business logic)'], ['FaBrain', 'AI Engine', '(Insights & plans)'], ['FaDatabase', 'Database', '(Data & vectors)'], ['FaSyncAlt', 'Workers', '(Background jobs)']];
  for (let i = 0; i < 5; i++) {
    const x = 2.25 + i * 1.47;
    S.addImage({ data: await icon(kcs[i][0], C.cy), x, y: 4.82, w: 0.28, h: 0.28, objectName: 'a11_ki' + i });
    T([{ text: kcs[i][1] + '\n', options: { bold: true, fontFace: SB } }, { text: kcs[i][2], options: { color: C.muted, fontSize: 9 } }], x + 0.34, 4.7, 1.12, 0.52, { fontSize: 10, valign: 'middle', a: 11, label: 'kt' + i });
  }
  S.addNotes('Users reach the web app; the FastAPI backend coordinates the AI engine, database, file storage and background workers, and returns the outputs on the right.');

  // ================= 8. TECHNICAL ARCHITECTURE =================
  content('Architecture');
  title('Technical ', 'Architecture', 'Layered technology design for a reliable, explainable and scalable platform.');
  card(0.4, 1.42, 5.95, 3.0, { a: 2, label: 'ta' });
  await pill('Technical Architecture', 2.2, 1.32, 2.35, 0.3, { ic: 'FaCogs', a: 2, label: 'tap', size: 9.5 });
  const layers = [
    ['Presentation', 'FaLaptopCode', 'Next.js web app · Tailwind + shadcn/ui · React Three Fiber (3D) · light & dark themes', [['SiNextdotjs', si], ['SiTailwindcss', si], ['SiThreedotjs', si]]],
    ['Application', 'FaServer', 'FastAPI REST + streaming chat · Scoring engine · LLM gateway', [['SiFastapi', si], ['SiPython', si]]],
    ['AI', 'FaBrain', 'Claude Opus 5.5 (reports, plans, mentor) · Claude Haiku 5.5 (parsing) · Voyage embeddings + RAG', [['SiClaude', si], ['SiAnthropic', si]]],
    ['Data', 'FaDatabase', 'PostgreSQL + pgvector · Supabase Auth & Storage · Redis + Celery workers', [['SiPostgresql', si], ['SiSupabase', si], ['SiRedis', si]]],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.8 + i * 0.64, [ln, ic, d, logos] = layers[i];
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.55, y, w: 1.15, h: 0.52, rectRadius: 0.08, fill: { color: C.raised }, line: { color: C.border, width: 1 }, objectName: `a${3 + i}_ll${i}` });
    T(ln + '\nLayer', 0.55, y, 1.15, 0.52, { fontFace: SB, bold: true, fontSize: 9.5, align: 'center', valign: 'middle', a: 3 + i, label: 'llt' + i });
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.82, y, w: 4.38, h: 0.52, rectRadius: 0.08, fill: { color: C.surf }, line: { color: i === 2 ? C.cy : C.ind, width: 1.25 }, shadow: shadow(i === 2 ? C.cy : C.ind, 0.35, 8, 0), objectName: `a${3 + i}_lb${i}` });
    S.addImage({ data: await icon(ic, i === 2 ? C.cy : C.lind), x: 1.93, y: y + 0.13, w: 0.26, h: 0.26, objectName: `a${3 + i}_lbi${i}` });
    T(d, 2.28, y + 0.03, 2.95, 0.46, { fontSize: 9.5, valign: 'middle', a: 3 + i, label: 'lbt' + i });
    for (let j = 0; j < logos.length; j++) S.addImage({ data: await icon(logos[j][0], 'E2E8F0', logos[j][1]), x: 5.28 + j * 0.3, y: y + 0.14, w: 0.24, h: 0.24, objectName: `a${3 + i}_lg${i}${j}` });
    if (i < 3) arrow(1.125, y + 0.52, 1.125, y + 0.64, { a: 3 + i, label: 'lar' + i, both: true, color: C.cy, width: 1 });
  }
  await pill('Architecture Highlights', 7.05, 1.32, 2.1, 0.3, { ic: 'FaStar', a: 7, label: 'hp', size: 9.5 });
  const hl = [['FaBalanceScale', 'Explainable', 'Scores come from a fixed formula; AI only explains them'], ['FaShieldAlt', 'Secure', 'JWT login, row-level security, DPDP Act consent'], ['FaExpandArrowsAlt', 'Scalable', 'Async API, background workers, cloud hosting'], ['FaPuzzlePiece', 'Modular', 'LLM gateway can switch AI models per task']];
  for (let i = 0; i < 4; i++) {
    const y = 1.72 + i * 0.68;
    card(6.55, y, 3.05, 0.6, { a: 7 + i, label: 'h' + i });
    await chip(6.65, y + 0.1, 0.4, hl[i][0], { a: 7 + i, label: 'hc' + i });
    T(hl[i][1], 7.15, y + 0.04, 2.35, 0.22, { fontFace: SB, bold: true, fontSize: 10.5, color: C.cy, a: 7 + i, label: 'ht' + i });
    T(hl[i][2], 7.15, y + 0.26, 2.4, 0.32, { fontSize: 9, color: 'D5DCEA', a: 7 + i, label: 'hd' + i });
  }
  card(0.4, 4.58, 9.2, 0.72, { glow: true, a: 11, label: 'fx', r: 0.3 });
  T([{ text: 'Readiness Score', options: { color: C.cy } }, { text: '\n= Σ (weight × sub-score)' }], 0.6, 4.58, 3.1, 0.72, { fontFace: H, italic: true, fontSize: 12, valign: 'middle', a: 11, label: 'fxt' });
  const wts = [['Technical', '35%'], ['Projects', '20%'], ['Academics', '15%'], ['Certifications', '10%'], ['Soft skills', '10%'], ['Profile', '10%']];
  for (let i = 0; i < 6; i++) {
    const x = 3.75 + i * 0.97;
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 4.72, w: 0.9, h: 0.44, rectRadius: 0.1, fill: { color: C.raised }, line: { color: C.border }, objectName: `a12_w${i}` });
    T([{ text: wts[i][1] + '\n', options: { fontFace: H, fontSize: 11, color: C.cy } }, { text: wts[i][0], options: { fontSize: 9, color: C.muted } }], x, 4.72, 0.9, 0.44, { align: 'center', valign: 'middle', a: 12, label: 'wt' + i });
  }
  S.addNotes('Four layers. Key design rule: numbers come from code, words come from the AI, so scores stay consistent and explainable.');

  // ================= 9. OPEN-SOURCE FRAMEWORKS =================
  content('Architecture');
  title('Open-Source ', 'Frameworks', 'Industry-proven, open and extensible technologies used to build StudentPulse AI.');
  const fw = [
    ['Frontend', 'FaLaptopCode', 'SiNextdotjs', 'Next.js + React', 'Fast, server-rendered web app with simple routing'],
    ['UI & 3D', 'FaPalette', 'SiThreedotjs', 'Tailwind + three.js', 'Design system, light/dark themes and 3D scenes'],
    ['Backend', 'FaCode', 'SiFastapi', 'FastAPI', 'High-speed Python REST APIs with auto docs'],
    ['Database', 'FaDatabase', 'SiPostgresql', 'PostgreSQL', 'Student data and AI vectors (pgvector) in one place'],
    ['Jobs', 'FaSyncAlt', 'SiRedis', 'Redis + Celery', 'Resume parsing and reports run in background'],
    ['DevOps', 'FaCogs', 'SiGithub', 'GitHub + Docker', 'Version control, CI/CD and portable deploys'],
  ];
  for (let i = 0; i < 6; i++) {
    const x = 0.4 + i * 1.545, [cat, ci, lg, n, d] = fw[i];
    card(x, 1.5, 1.42, 2.85, { glow: true, a: 2 + i, label: 'fw' + i });
    await pill(cat, x + 0.16, 1.38, 1.1, 0.28, { ic: ci, a: 2 + i, label: 'fwp' + i, size: 9.5 });
    S.addShape(pres.shapes.OVAL, { x: x + 0.36, y: 1.86, w: 0.7, h: 0.7, fill: { color: C.raised }, line: { color: C.border }, objectName: `a${2 + i}_fwo${i}` });
    S.addImage({ data: await icon(lg, 'FFFFFF', si), x: x + 0.51, y: 2.01, w: 0.4, h: 0.4, objectName: `a${2 + i}_fwl${i}` });
    T(n, x + 0.04, 2.66, 1.34, 0.42, { fontFace: H, italic: true, fontSize: 10.5, align: 'center', valign: 'middle', a: 2 + i, label: 'fwn' + i });
    line(x + 0.3, 3.13, x + 1.12, 3.13, { color: C.border, a: 2 + i, label: 'fwd' + i });
    T(d, x + 0.1, 3.22, 1.22, 0.7, { fontSize: 9.5, color: 'D5DCEA', align: 'center', a: 2 + i, label: 'fwt' + i });
    await pill(['TypeScript', 'CSS + WebGL', 'Python', 'SQL', 'Python', 'CI/CD'][i], x + 0.21, 3.95, 1.0, 0.26, { a: 2 + i, label: 'fwl' + i, fill: C.raised, color: C.cy, size: 9 });
  }
  card(0.4, 4.55, 9.2, 0.72, { a: 8, label: 'why', r: 0.3 });
  await pill('Why Open-Source?', 0.55, 4.73, 1.65, 0.36, { a: 8, label: 'whyp' });
  const why = [['FaRupeeSign', 'Cost-effective'], ['FaUsers', 'Community support'], ['FaPuzzlePiece', 'Flexible & extensible'], ['FaShieldAlt', 'Reliable & proven']];
  for (let i = 0; i < 4; i++) {
    const x = 2.4 + i * 1.8;
    S.addImage({ data: await icon(why[i][0], C.cy), x, y: 4.78, w: 0.26, h: 0.26, objectName: `a${9 + i}_wi${i}` });
    T(why[i][1], x + 0.33, 4.66, 1.42, 0.5, { fontFace: SB, fontSize: 10, valign: 'middle', a: 9 + i, label: 'wt' + i });
  }
  S.addNotes('Six open-source building blocks. AI models come through the Claude API, covered on the next slide.');

  // ================= 10. THIRD-PARTY API & AI =================
  content('Architecture');
  title('Third-Party API & ', 'AI Integration', 'Extending StudentPulse AI with external AI and data services.');
  card(0.4, 1.45, 3.55, 2.95, { a: 2, label: 'apis' });
  await pill('Integrated APIs', 0.95, 1.33, 1.9, 0.3, { ic: 'FaPuzzlePiece', a: 2, label: 'apip', size: 9.5 });
  const apis = [
    ['SiClaude', si, 'Claude API (Anthropic)', 'Opus 5.5: reports, plans, mentor\nHaiku 5.5: resume & marksheet parsing'],
    ['FaBrain', fa, 'Voyage AI Embeddings', 'Skill matching and RAG search\nover learning resources'],
    ['SiGithub', si, 'GitHub REST API', 'Imports repos and languages\nas project evidence'],
    ['SiGoogle', si, 'Google Sign-In (OAuth)', 'Secure one-click login\nwith verified email'],
  ];
  for (let i = 0; i < 4; i++) {
    const y = 1.78 + i * 0.64;
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.55, y, w: 3.25, h: 0.56, rectRadius: 0.08, fill: { color: C.raised }, line: { color: i === 0 ? C.cy : C.border, width: 1 }, objectName: `a${3 + i}_ap${i}` });
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.62, y: y + 0.07, w: 0.42, h: 0.42, rectRadius: 0.08, fill: { color: i === 0 ? C.ind : C.surf }, line: { color: C.border }, objectName: `a${3 + i}_apb${i}` });
    S.addImage({ data: await icon(apis[i][0], 'FFFFFF', apis[i][1]), x: 0.7, y: y + 0.15, w: 0.26, h: 0.26, objectName: `a${3 + i}_api${i}` });
    T(apis[i][2], 1.13, y + 0.03, 2.6, 0.2, { fontFace: SB, bold: true, fontSize: 10, a: 3 + i, label: 'apt' + i });
    T(apis[i][3], 1.13, y + 0.23, 2.65, 0.32, { fontSize: 8.5, color: C.muted, a: 3 + i, label: 'apd' + i });
  }
  arrow(3.98, 2.9, 4.25, 2.9, { a: 7, label: 'aa1', color: C.cy, width: 2 });
  S.addShape(pres.shapes.OVAL, { x: 4.3, y: 1.55, w: 1.95, h: 1.95, fill: { color: C.ind, transparency: 80 }, line: { color: C.ind, transparency: 60 }, objectName: 'a7z_halo' });
  img('3d_mentor.png', 4.78, 1.38, 2.05 * 513 / 805, 2.05, { a: 7, label: 'mentor' });
  card(4.3, 3.5, 1.95, 0.9, { glow: true, a: 8, label: 'rep', line: C.cy });
  T('AI Readiness Report', 4.3, 3.55, 1.95, 0.24, { fontFace: SB, bold: true, fontSize: 10, color: C.cy, align: 'center', a: 8, label: 'rept' });
  for (const [i, t] of ['Score explained', 'Gaps ranked', 'Plan generated'].entries()) {
    S.addImage({ data: await icon('FaCheckCircle', C.ok), x: 4.6, y: 3.85 + i * 0.17, w: 0.12, h: 0.12, objectName: 'a8_rk' + i });
    T(t, 4.78, 3.81 + i * 0.17, 1.4, 0.18, { fontSize: 9, a: 8, label: 'ri' + i });
  }
  arrow(6.28, 2.9, 6.55, 2.9, { a: 9, label: 'aa2', color: C.cy, width: 2 });
  card(6.6, 1.45, 3.0, 2.95, { a: 9, label: 'outc' });
  await pill('Outcome', 7.45, 1.33, 1.3, 0.3, { ic: 'FaStar', a: 9, label: 'outp', size: 9.5 });
  const oc = [['FaComments', 'Scores explained in plain English'], ['FaRoute', 'Smarter, personalised weekly plans'], ['FaCheckCircle', 'Verified project evidence from GitHub'], ['FaLock', 'Safe login and private student data']];
  for (let i = 0; i < 4; i++) {
    const y = 1.78 + i * 0.64;
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.75, y, w: 2.7, h: 0.56, rectRadius: 0.08, fill: { color: C.raised }, line: { color: C.border }, objectName: `a${10 + i}_oc${i}` });
    await chip(6.82, y + 0.08, 0.4, oc[i][0], { a: 10 + i, label: 'occ' + i, solid: true });
    T(oc[i][1], 7.3, y, 2.1, 0.56, { fontSize: 10, valign: 'middle', a: 10 + i, label: 'oct' + i });
  }
  card(0.4, 4.58, 9.2, 0.72, { a: 14, label: 'flow', r: 0.3 });
  await pill('Key Integration Flow', 0.55, 4.76, 1.8, 0.36, { a: 14, label: 'flp' });
  const fl = [['FaUserGraduate', 'Profile data'], ['FaFileAlt', 'Parse & embed'], ['FaTachometerAlt', 'Scoring engine'], ['FaBrain', 'Claude explains & plans'], ['FaLaptopCode', 'Dashboard']];
  for (let i = 0; i < 5; i++) {
    const x = 2.55 + i * 1.42;
    S.addImage({ data: await icon(fl[i][0], C.cy), x, y: 4.8, w: 0.28, h: 0.28, objectName: `a${15 + i}_fli${i}` });
    T(fl[i][1], x + 0.33, 4.6, 0.85, 0.68, { fontSize: 9.5, fontFace: SB, valign: 'middle', a: 15 + i, label: 'flt' + i });
    if (i < 4) arrow(x + 1.17, 4.94, x + 1.36, 4.94, { a: 15 + i, label: 'fla' + i, color: C.lind });
  }
  S.addNotes('Claude handles judgement tasks (reports, plans, mentor) and Haiku handles high-volume parsing; Voyage embeddings power search; GitHub and Google provide evidence and login.');

  // ================= 11. DESIGN SYSTEM & PALETTE (extra) =================
  pres.addSection({ title: 'Design & Prototype' });
  content('Design & Prototype');
  title('Design System & ', 'Colour Palette', 'The deck uses the same 3D style and high-contrast colours as the StudentPulse AI dashboard.');
  const sw = async (x, y, col, nme, a, lbl, col2) => {
    S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 0.62, h: 0.48, rectRadius: 0.08, fill: { color: col }, line: { color: '3B4A7A', width: 1 }, shadow: shadow(), objectName: `a${a}_${lbl}` });
    if (col2) S.addShape(pres.shapes.RIGHT_TRIANGLE, { x: x + 0.02, y: y + 0.02, w: 0.58, h: 0.44, fill: { color: col2 }, line: { color: col2, width: 0 }, flipH: true, objectName: `a${a}_${lbl}g` });
    T([{ text: nme + '\n', options: { fontFace: SB, bold: true, fontSize: 9 } }, { text: '#' + col, options: { color: C.muted, fontSize: 8.5 } }], x - 0.05, y + 0.5, 0.72, 0.34, { align: 'center', a, label: lbl + 't' });
  };
  const dk = [['0A0F1F', 'Background'], ['121A2F', 'Surface'], ['818CF8', 'Primary'], ['6366F1', 'Gradient', 'A855F7'], ['22D3EE', 'AI accent'], ['F8FAFC', 'Text']];
  const lt = [['F7F8FC', 'Background'], ['FFFFFF', 'Surface'], ['4F46E5', 'Primary'], ['4F46E5', 'Gradient', '7C3AED'], ['0891B2', 'AI accent'], ['0B1020', 'Text']];
  card(0.4, 1.42, 4.75, 1.12, { a: 2, label: 'dkc' });
  S.addImage({ data: await icon('FaMoon', C.cy), x: 0.52, y: 1.5, w: 0.18, h: 0.18, objectName: 'a2_dki' });
  T('Dark theme', 0.76, 1.47, 1.5, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, a: 2, label: 'dkt' });
  for (let i = 0; i < 6; i++) await sw(0.55 + i * 0.76, 1.74, dk[i][0], dk[i][1], 2, 'dk' + i, dk[i][2]);
  card(0.4, 2.64, 4.75, 1.12, { a: 3, label: 'ltc' });
  S.addImage({ data: await icon('FaSun', C.warn), x: 0.52, y: 2.72, w: 0.18, h: 0.18, objectName: 'a3_lti' });
  T('Light theme', 0.76, 2.69, 1.5, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, a: 3, label: 'ltt' });
  for (let i = 0; i < 6; i++) await sw(0.55 + i * 0.76, 2.96, lt[i][0], lt[i][1], 3, 'lt' + i, lt[i][2]);
  card(0.4, 3.86, 2.3, 1.44, { a: 4, label: 'stc' });
  T('Score bands', 0.55, 3.92, 2.0, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, a: 4, label: 'stt' });
  const bands = [[C.ok, '70-100', 'Placement-ready'], [C.warn, '40-69', 'Getting there'], [C.bad, '0-39', 'Needs focus']];
  for (let i = 0; i < 3; i++) {
    S.addShape(pres.shapes.OVAL, { x: 0.58, y: 4.27 + i * 0.32, w: 0.2, h: 0.2, fill: { color: bands[i][0] }, line: { color: bands[i][0] }, objectName: 'a4_bd' + i });
    T([{ text: bands[i][1] + '  ', options: { bold: true, fontFace: SB } }, { text: bands[i][2], options: { color: C.muted } }], 0.88, 4.23 + i * 0.32, 1.8, 0.28, { fontSize: 10, valign: 'middle', a: 4, label: 'bdt' + i });
  }
  card(2.85, 3.86, 2.3, 1.44, { a: 5, label: 'tyc' });
  T('Type & 3D style', 3.0, 3.92, 2.0, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, a: 5, label: 'tyt' });
  T([{ text: 'Aa ', options: { fontFace: H, fontSize: 16, color: C.cy, italic: true } }, { text: 'Segoe UI Black for headings', options: { fontSize: 9.5 } }], 3.0, 4.18, 2.1, 0.32, { valign: 'middle', a: 5, label: 'ty1' });
  T('Inter / Space Grotesk in the app\n3D characters, glass cards, glowing score orb, 16 px corners', 3.0, 4.52, 2.1, 0.75, { fontSize: 9, color: 'D5DCEA', a: 5, label: 'ty2' });
  card(5.35, 1.42, 4.25, 2.15, { glow: true, a: 6, label: 'ddf', trans: 0, r: 0.06 });
  img('ui_dashboard_dark.png', 5.4, 1.47, 4.15, 4.15 * 700 / 1440, { a: 6, label: 'dd' });
  await pill('Dark', 5.5, 1.6, 0.6, 0.24, { a: 6, label: 'ddp', size: 9 });
  card(6.25, 3.32, 3.35, 1.7, { a: 7, label: 'dlf', fill: 'FFFFFF', trans: 0, line: 'DDE2EE', r: 0.06 });
  img('ui_dashboard_light.png', 6.29, 3.36, 3.27, 3.27 * 700 / 1440, { a: 7, label: 'dl' });
  await pill('Light', 6.38, 3.47, 0.62, 0.24, { a: 7, label: 'dlp', size: 9, fill: '4F46E5' });
  img('3d_orb.png', 5.3, 3.8, 1.0, 1.0 * 769 / 1052, { a: 8, label: 'orb' });
  T('3D score orb', 5.25, 4.55, 1.1, 0.22, { fontSize: 9, color: C.muted, align: 'center', a: 8, label: 'orbt' });
  T('All text meets WCAG AA contrast (4.5:1) in both themes.', 6.25, 5.07, 3.35, 0.22, { fontSize: 9, color: C.muted, align: 'right', a: 8, label: 'wcag' });
  S.addNotes('Same tokens as the app: deep navy with indigo-violet glow and a cyan AI accent in dark mode, darker versions of the same hues in light mode.');

  // ================= 12. PROTOTYPE / DASHBOARD =================
  content('Design & Prototype');
  title('Prototype UI & ', 'Dashboard Preview', 'High-fidelity screens designed for the MVP, in the dashboard\'s dark theme.');
  card(0.4, 1.4, 5.65, 2.85, { glow: true, a: 2, label: 'bigf', trans: 0, r: 0.05 });
  img('ui_dashboard_dark.png', 0.45, 1.45, 5.55, 5.55 * 700 / 1440, { a: 2, label: 'big' });
  await pill('5  Student Dashboard', 0.55, 4.0, 1.75, 0.3, { a: 2, label: 'bigp', size: 9.5 });
  const minis = [['ui_landing.png', '1  Landing Page'], ['ui_onboarding.png', '2  Resume Upload'], ['ui_skillgap.png', '3  Skill Gap Analysis'], ['ui_mentor.png', '4  AI Career Mentor']];
  for (let i = 0; i < 4; i++) {
    const x = 6.25 + (i % 2) * 1.7, y = 1.4 + Math.floor(i / 2) * 1.45, w = 1.6, h = 1.0;
    card(x - 0.03, y - 0.03, w + 0.06, h + 0.06, { a: 3 + i, label: 'mf' + i, trans: 0, r: 0.05 });
    img(minis[i][0], x, y, w, h, { a: 3 + i, label: 'm' + i });
    T(minis[i][1], x - 0.05, y + h + 0.07, w + 0.1, 0.26, { fontSize: 9, fontFace: SB, align: 'center', a: 3 + i, label: 'mt' + i });
  }
  card(0.4, 4.45, 9.2, 0.85, { a: 7, label: 'ph', r: 0.3 });
  await pill('Prototype Highlights', 0.55, 4.7, 1.75, 0.36, { a: 7, label: 'php' });
  const ph = [['FaTachometerAlt', 'Readiness score at a glance'], ['FaSearch', 'Skill gaps with "Add to plan"'], ['FaTasks', 'Weekly plan with progress'], ['FaRobot', 'AI insights & mentor chat']];
  for (let i = 0; i < 4; i++) {
    const x = 2.5 + i * 1.78;
    await chip(x, 4.66, 0.44, ph[i][0], { a: 8 + i, label: 'phc' + i });
    T(ph[i][1], x + 0.52, 4.56, 1.22, 0.64, { fontSize: 9.5, fontFace: SB, valign: 'middle', a: 8 + i, label: 'pht' + i });
  }
  S.addNotes('These are design screens for the MVP (not yet a working build): landing page, onboarding, skill gap analysis, AI mentor and the main student dashboard.');

  // ================= 13. LIMITATIONS & ESE ROADMAP =================
  pres.addSection({ title: 'Wrap-up' });
  content('Wrap-up');
  title('Limitations & ', 'ESE Roadmap', 'Current scope, key constraints and planned enhancements for the End-Semester Examination (ESE).');
  card(0.4, 1.45, 4.1, 3.1, { a: 2, label: 'lim' });
  await pill('Limitations (MSE-2)', 1.3, 1.33, 2.3, 0.3, { ic: 'FaExclamationTriangle', a: 2, label: 'limp', size: 9.5 });
  const lims = [['FaBalanceScale', 'Fixed scoring weights', 'Not yet trained on real placement outcomes'], ['FaUserCheck', 'Self-declared skills', 'Partly unverified until skill quizzes are live'], ['FaLaptopCode', 'Design-stage prototype', 'UI and architecture ready; full build in progress'], ['FaLanguage', 'English only', 'Hindi and regional languages planned'], ['FaRupeeSign', 'AI usage cost', 'Needs daily limits, caching and batch jobs']];
  for (let i = 0; i < 5; i++) {
    const y = 1.78 + i * 0.54;
    S.addImage({ data: await icon(lims[i][0], C.warn), x: 0.58, y: y + 0.1, w: 0.28, h: 0.28, objectName: `a${3 + i}_li${i}` });
    T(lims[i][1], 1.0, y, 3.4, 0.24, { fontFace: SB, bold: true, fontSize: 10.5, a: 3 + i, label: 'lt' + i });
    T(lims[i][2], 1.0, y + 0.23, 3.4, 0.22, { fontSize: 9.5, color: C.muted, a: 3 + i, label: 'ld' + i });
    if (i < 4) line(0.58, y + 0.5, 4.35, y + 0.5, { color: C.border, width: 0.75, a: 3 + i, label: 'lsep' + i });
  }
  card(4.7, 1.45, 4.9, 3.1, { a: 8, label: 'road', glow: true });
  await pill('ESE Roadmap (Next Phase)', 5.95, 1.33, 2.45, 0.3, { ic: 'FaRocket', a: 8, label: 'roadp', size: 9.5 });
  // rising path
  const ms = [[5.05, 3.45], [6.2, 3.0], [7.35, 2.55], [8.5, 2.1]];
  line(4.85, 3.85, ms[0][0] + 0.2, ms[0][1] + 0.2, { a: 9, label: 'path0', color: C.cy, width: 3 });
  for (let i = 0; i < 3; i++) line(ms[i][0] + 0.2, ms[i][1] + 0.2, ms[i + 1][0] + 0.2, ms[i + 1][1] + 0.2, { a: 9, label: 'path' + (i + 1), color: C.cy, width: 3 });
  img('3d_rocket.png', 8.98, 1.55, 0.55, 0.55 * 781 / 566, { a: 14, label: 'rocket' });
  const rm = [['FaFileAlt', 'Resume Analyzer', 'ATS score and AI\nbullet rewrites'], ['FaMicrophone', 'Mock Interviews', 'AI voice + text,\nrubric scoring'], ['FaChartBar', 'TPO Analytics', 'Heatmaps and\ndrive shortlister'], ['FaBrain', 'ML Risk Model', 'Trained model +\nHindi support']];
  for (let i = 0; i < 4; i++) {
    const [x, y] = ms[i];
    await chip(x, y, 0.42, rm[i][0], { a: 10 + i, label: 'rmc' + i, solid: true });
    T(rm[i][1], x - 0.4, y + 0.47, 1.22, 0.24, { fontFace: SB, bold: true, fontSize: 9.5, align: 'center', a: 10 + i, label: 'rmt' + i });
    T(rm[i][2], x - 0.4, y + 0.69, 1.22, 0.4, { fontSize: 8.5, color: C.muted, align: 'center', a: 10 + i, label: 'rmd' + i });
  }
  card(0.4, 4.7, 9.2, 0.6, { a: 15, label: 'kt', r: 0.3 });
  await pill('Key Takeaway', 0.55, 4.82, 1.6, 0.36, { ic: 'FaBullseye', a: 15, label: 'ktp' });
  T([{ text: 'A complete design and architecture in MSE-2, with a focused plan to ship a working, AI-powered ' }, { text: 'StudentPulse AI', options: { bold: true, color: C.cy } }, { text: ' by ESE.' }], 2.3, 4.7, 7.2, 0.6, { fontSize: 10.5, valign: 'middle', a: 15, label: 'ktt' });
  S.addNotes('Be honest about current limits, then show the four milestones planned for the ESE phase.');

  // ================= 14. CONCLUSION =================
  content('Wrap-up');
  title('Conclusion', null, 'StudentPulse AI gives every student a clear, data-driven path to placement readiness.');
  const cc = [['FaUserCheck', 'Personalised', 'Role-based score, gaps and weekly plan'], ['FaBalanceScale', 'Explainable', 'Transparent formula; AI explains the why'], ['FaChartLine', 'Impactful', 'Students improve faster; colleges act early']];
  for (let i = 0; i < 3; i++) {
    const y = 1.45 + i * 0.95;
    card(0.4, y, 3.55, 0.82, { a: 2 + i, label: 'cc' + i, glow: i === 0 });
    await chip(0.55, y + 0.15, 0.52, cc[i][0], { a: 2 + i, label: 'ccc' + i, solid: true });
    T(cc[i][1], 1.2, y + 0.1, 2.6, 0.3, { fontFace: H, italic: true, fontSize: 13, color: C.cy, a: 2 + i, label: 'cct' + i });
    T(cc[i][2], 1.2, y + 0.42, 2.7, 0.3, { fontSize: 10, color: 'D5DCEA', a: 2 + i, label: 'ccd' + i });
  }
  S.addShape(pres.shapes.OVAL, { x: 4.15, y: 1.6, w: 2.1, h: 2.1, fill: { color: C.vio, transparency: 82 }, line: { color: C.vio, transparency: 60 }, objectName: 'a5z_halo' });
  img('3d_celebrate.png', 4.15, 1.3, 2.9 * 715 / 927, 2.9, { a: 5, label: 'celebrate' });
  card(6.5, 1.45, 3.1, 2.72, { a: 6, label: 'ktk' });
  await pill('Key Takeaways', 7.3, 1.33, 1.6, 0.3, { ic: 'FaBullseye', a: 6, label: 'ktkp', size: 9.5 });
  const kts = ['Solves a real placement-readiness problem', 'Uses AI where it adds value: parsing, explaining, planning', 'Clear architecture on open-source tools', 'Dashboard design ready in 3D, light and dark'];
  for (let i = 0; i < 4; i++) {
    S.addImage({ data: await icon('FaCheckCircle', C.ok), x: 6.65, y: 1.83 + i * 0.57, w: 0.18, h: 0.18, objectName: `a${7 + i}_kk${i}` });
    T(kts[i], 6.92, 1.78 + i * 0.57, 2.6, 0.5, { fontSize: 10.5, a: 7 + i, label: 'kkt' + i });
  }
  S.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 2.7, y: 4.32, w: 4.6, h: 0.62, rectRadius: 0.31, fill: { color: C.ind }, line: { color: C.vio, width: 2 }, shadow: shadow(C.ind, 0.7, 20, 0), objectName: 'a11z_ty' });
  T('Thank You!', 2.7, 4.32, 4.6, 0.62, { fontFace: H, italic: true, fontSize: 28, align: 'center', valign: 'middle', a: 11, label: 'tyt' });
  T('Questions & Feedback Are Welcome', 2.7, 5.0, 4.6, 0.3, { fontFace: SB, fontSize: 13, color: C.muted, align: 'center', a: 12, label: 'q' });
  S.addNotes('Summarise the three strengths, thank the panel and open for questions.');

  await pres.writeFile({ fileName: OUT });
  const { applyTheme } = require(process.env.PPTX_SKILL + '/scripts/apply_theme.js');
  await applyTheme(OUT, THEME);
  console.log('wrote', OUT);
}
main().catch((e) => { console.error(e); process.exit(1); });
