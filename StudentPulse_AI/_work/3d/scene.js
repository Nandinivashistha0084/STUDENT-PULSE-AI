import * as THREE from 'three';
import { RoundedBoxGeometry } from 'three/addons/geometries/RoundedBoxGeometry.js';
import { RoomEnvironment } from 'three/addons/environments/RoomEnvironment.js';

const params = new URLSearchParams(location.search);
const which = params.get('c') || 'hero';
const SIZE = 1100;

const renderer = new THREE.WebGLRenderer({ antialias: true, alpha: true, preserveDrawingBuffer: true });
renderer.setPixelRatio(1);
renderer.setSize(SIZE, SIZE);
renderer.setClearColor(0x000000, 0);
renderer.outputColorSpace = THREE.SRGBColorSpace;
renderer.toneMapping = THREE.ACESFilmicToneMapping;
renderer.toneMappingExposure = 0.95;
renderer.shadowMap.enabled = true;
renderer.shadowMap.type = THREE.PCFSoftShadowMap;
document.body.appendChild(renderer.domElement);

const scene = new THREE.Scene();
const pmrem = new THREE.PMREMGenerator(renderer);
scene.environment = pmrem.fromScene(new RoomEnvironment(), 0.04).texture;

// Lights: warm key, cool fill, indigo + cyan rim lights for the dashboard glow
scene.add(new THREE.HemisphereLight(0xdfe6ff, 0x1a2440, 0.6));
const key = new THREE.DirectionalLight(0xffffff, 2.2);
key.position.set(3, 6, 6); key.castShadow = true;
key.shadow.mapSize.set(2048, 2048); key.shadow.radius = 6;
Object.assign(key.shadow.camera, { left: -4, right: 4, top: 5, bottom: -2 });
scene.add(key);
const rimA = new THREE.DirectionalLight(0x8b5cf6, 2.6); rimA.position.set(-5, 4, -4); scene.add(rimA);
const rimB = new THREE.DirectionalLight(0x22d3ee, 1.8); rimB.position.set(5, 2, -5); scene.add(rimB);

// ---------- materials ----------
const mat = (color, o = {}) => new THREE.MeshStandardMaterial({ color, roughness: 0.55, metalness: 0.0, ...o });
const SKIN = { light: 0xf3c9a5, mid: 0xe0aa7e, deep: 0xb97f56 };
const C = { indigo: 0x6366f1, violet: 0x8b5cf6, cyan: 0x22d3ee, navy: 0x1e293b, teal: 0x0e7490, white: 0xf8fafc, hair: 0x2a1a12, grey: 0x9aa3b2, gold: 0xfbbf24 };

const capsule = (r, len, m) => { const g = new THREE.Mesh(new THREE.CapsuleGeometry(r, len, 12, 24), m); g.castShadow = true; return g; };
const sphere = (r, m, ws = 48) => { const g = new THREE.Mesh(new THREE.SphereGeometry(r, ws, ws), m); g.castShadow = true; return g; };

// ---------- character ----------
function makeArm(side, o) {
  // side: +1 = character's left (screen right), -1 = character's right
  const shoulder = new THREE.Group();
  shoulder.position.set(0.5 * side, 1.78, 0);
  const upper = capsule(0.13, 0.42, o.top); upper.position.y = -0.3; shoulder.add(upper);
  const elbow = new THREE.Group(); elbow.position.y = -0.58; shoulder.add(elbow);
  const lower = capsule(0.12, 0.38, o.top); lower.position.y = -0.26; elbow.add(lower);
  const hand = sphere(0.135, o.skinM); hand.position.y = -0.56; hand.scale.set(1, 1.1, 0.9); elbow.add(hand);
  const cuff = new THREE.Mesh(new THREE.TorusGeometry(0.115, 0.035, 12, 32), o.accentM);
  cuff.rotation.x = Math.PI / 2; cuff.position.y = -0.45; elbow.add(cuff);
  shoulder.userData = { elbow, hand };
  return shoulder;
}

function makeCharacter(o) {
  const g = new THREE.Group();
  o.skinM = mat(o.skin, { roughness: 0.6 });
  o.top = mat(o.topColor, { roughness: 0.75 });
  o.accentM = mat(o.accent ?? C.white, { roughness: 0.5 });
  const pants = mat(o.pants ?? C.navy, { roughness: 0.8 });
  const shoeM = mat(C.white, { roughness: 0.35 });
  const hairM = mat(o.hairColor ?? C.hair, { roughness: 0.45 });
  const dark = mat(0x111827, { roughness: 0.2 });

  // legs + shoes
  for (const s of [-1, 1]) {
    const leg = capsule(0.17, 0.62, pants); leg.position.set(0.2 * s, 0.62, 0); g.add(leg);
    const shoe = sphere(0.2, shoeM); shoe.scale.set(1, 0.62, 1.5); shoe.position.set(0.21 * s, 0.14, 0.09); g.add(shoe);
    const sole = sphere(0.2, mat(o.accent ?? C.indigo)); sole.scale.set(1.02, 0.25, 1.52); sole.position.set(0.21 * s, 0.07, 0.09); g.add(sole);
  }
  // torso (hoodie / blazer)
  const torso = capsule(0.48, 0.5, o.top); torso.position.y = 1.42; torso.scale.set(1, 1, 0.78); g.add(torso);
  const belly = sphere(0.36, mat(o.topColor, { roughness: 0.75 })); belly.position.set(0, 1.25, 0.16); belly.scale.set(1.1, 0.8, 0.6); g.add(belly);
  // collar / hood ring
  const collar = new THREE.Mesh(new THREE.TorusGeometry(0.3, 0.09, 16, 48), o.accentM);
  collar.rotation.x = Math.PI / 2; collar.position.y = 1.86; g.add(collar);
  if (o.badge) { // logo badge on chest
    const b = new THREE.Mesh(new THREE.CylinderGeometry(0.11, 0.11, 0.04, 40), mat(C.cyan, { emissive: C.cyan, emissiveIntensity: 0.6 }));
    b.rotation.x = Math.PI / 2; b.position.set(-0.2, 1.58, 0.37); g.add(b);
  }
  if (o.tie) {
    const shirt = sphere(0.2, mat(C.white)); shirt.scale.set(0.8, 1.2, 0.4); shirt.position.set(0, 1.62, 0.3); g.add(shirt);
    const tie = sphere(0.07, mat(C.indigo)); tie.scale.set(0.8, 2.6, 0.5); tie.position.set(0, 1.55, 0.38); g.add(tie);
  }
  // neck + head
  const neck = capsule(0.13, 0.12, o.skinM); neck.position.y = 1.95; g.add(neck);
  const head = new THREE.Group(); head.position.y = 2.5; g.add(head);
  const skull = sphere(0.62, o.skinM, 64); skull.scale.set(1, 0.96, 0.95); head.add(skull);
  for (const s of [-1, 1]) {
    const ear = sphere(0.13, o.skinM); ear.position.set(0.6 * s, -0.02, 0); ear.scale.set(0.6, 1, 0.8); head.add(ear);
    const eye = sphere(0.085, dark); eye.position.set(0.22 * s, 0.02, 0.55); eye.scale.set(1, 1.25, 0.6); head.add(eye);
    const hl = sphere(0.026, mat(0xffffff, { emissive: 0xffffff, emissiveIntensity: 0.8 })); hl.position.set(0.22 * s + 0.03, 0.06, 0.6); head.add(hl);
    const cheek = sphere(0.09, mat(0xf49b9b, { roughness: 0.9, transparent: true, opacity: 0.55 })); cheek.position.set(0.36 * s, -0.17, 0.47); cheek.scale.set(1, 0.6, 0.4); head.add(cheek);
    const brow = capsule(0.022, 0.13, hairM); brow.rotation.z = Math.PI / 2 + (o.browTilt ?? 0) * s; brow.position.set(0.22 * s, 0.2 + (o.browLift ?? 0) * (s > 0 ? 1 : 0.4), 0.55); head.add(brow);
  }
  // mouth
  const mouthType = o.mouth ?? 'smile';
  if (mouthType === 'smile' || mouthType === 'big') {
    const m = new THREE.Mesh(new THREE.TorusGeometry(mouthType === 'big' ? 0.15 : 0.12, 0.028, 12, 32, Math.PI), mat(0x7a2e2e));
    m.rotation.z = Math.PI; m.position.set(0, -0.2, 0.56); m.rotation.x = -0.25; head.add(m);
    if (mouthType === 'big') { const t = sphere(0.1, mat(0x9b3434)); t.scale.set(1.3, 0.55, 0.3); t.position.set(0, -0.27, 0.54); head.add(t); }
  } else if (mouthType === 'hmm') {
    const m = capsule(0.022, 0.09, mat(0x7a2e2e)); m.rotation.z = Math.PI / 2 - 0.25; m.position.set(0.06, -0.24, 0.56); head.add(m);
  }
  if (o.glasses) {
    const gm = mat(0x111827, { metalness: 0.6, roughness: 0.3 });
    for (const s of [-1, 1]) { const r = new THREE.Mesh(new THREE.TorusGeometry(0.14, 0.02, 12, 40), gm); r.position.set(0.22 * s, 0.03, 0.6); head.add(r); }
    const br = capsule(0.015, 0.1, gm); br.rotation.z = Math.PI / 2; br.position.set(0, 0.05, 0.63); head.add(br);
  }
  // hair
  const cap = new THREE.Mesh(new THREE.SphereGeometry(0.66, 64, 32, 0, Math.PI * 2, 0, Math.PI * 0.52), hairM);
  cap.castShadow = true; cap.rotation.x = -0.32; cap.position.set(0, 0.04, -0.02); cap.scale.set(1, 1, 0.98); head.add(cap);
  const fringe = sphere(0.3, hairM); fringe.scale.set(1.5, 0.5, 0.7); fringe.position.set(o.long ? -0.12 : 0.15, 0.42, 0.36); fringe.rotation.z = o.long ? 0.35 : -0.3; head.add(fringe);
  if (o.long) {
    const back = capsule(0.52, 0.7, hairM); back.position.set(0, -0.35, -0.22); back.scale.set(1.05, 1, 0.6); head.add(back);
    for (const s of [-1, 1]) { const side = capsule(0.16, 0.6, hairM); side.position.set(0.55 * s, -0.4, 0.05); side.rotation.z = 0.08 * s; head.add(side); }
  }
  if (o.bun) { const bun = sphere(0.24, hairM); bun.position.set(0, 0.62, -0.32); head.add(bun); }
  if (o.grad) { // graduation cap
    const capM = mat(0x111827, { roughness: 0.5 });
    const base = new THREE.Mesh(new THREE.CylinderGeometry(0.5, 0.52, 0.22, 48), capM); base.position.y = 0.52; head.add(base);
    const board = new THREE.Mesh(new RoundedBoxGeometry(1.35, 0.06, 1.35, 4, 0.02), capM); board.position.y = 0.66; board.rotation.y = Math.PI / 4; board.rotation.x = -0.12; head.add(board);
    const btn = sphere(0.05, mat(C.gold, { metalness: 0.6, roughness: 0.3 })); btn.position.y = 0.71; head.add(btn);
    const tassel = capsule(0.025, 0.42, mat(C.gold, { metalness: 0.5 })); tassel.position.set(0.55, 0.45, 0.25); head.add(tassel);
  }
  head.rotation.set(o.headX ?? 0, o.headY ?? 0, o.headZ ?? 0);

  // arms
  const L = makeArm(1, o), R = makeArm(-1, o);
  g.add(L, R);
  const pose = o.pose;
  L.rotation.set(pose.L[0], pose.L[1] ?? 0, pose.L[2]); L.userData.elbow.rotation.set(pose.Le ?? 0, 0, pose.LeZ ?? 0);
  R.rotation.set(pose.R[0], pose.R[1] ?? 0, pose.R[2]); R.userData.elbow.rotation.set(pose.Re ?? 0, 0, pose.ReZ ?? 0);
  g.userData = { L, R, head };
  return g;
}

// ---------- props ----------
function laptop() {
  const p = new THREE.Group();
  const shell = mat(0xcbd5e1, { metalness: 0.7, roughness: 0.25 });
  const base = new THREE.Mesh(new RoundedBoxGeometry(1.3, 0.06, 0.85, 4, 0.025), shell); base.castShadow = true; p.add(base);
  const lid = new THREE.Group(); lid.position.set(0, 0.03, -0.42); p.add(lid);
  const lidM = new THREE.Mesh(new RoundedBoxGeometry(1.3, 0.85, 0.05, 4, 0.025), shell); lidM.position.set(0, 0.42, 0); lid.add(lidM);
  const scr = new THREE.Mesh(new THREE.PlaneGeometry(1.16, 0.72), screenMat()); scr.position.set(0, 0.42, 0.03); lid.add(scr);
  lid.rotation.x = -0.25;
  return p;
}
function screenMat() {
  // a tiny dashboard drawn on a canvas, used as the screen
  const cv = document.createElement('canvas'); cv.width = 512; cv.height = 320; const x = cv.getContext('2d');
  const gr = x.createLinearGradient(0, 0, 512, 320); gr.addColorStop(0, '#0A0F1F'); gr.addColorStop(1, '#1A2440');
  x.fillStyle = gr; x.fillRect(0, 0, 512, 320);
  x.fillStyle = '#121A2F'; x.fillRect(0, 0, 90, 320);
  for (let i = 0; i < 6; i++) { x.fillStyle = i === 0 ? '#6366F1' : '#26314F'; x.fillRect(14, 30 + i * 34, 62, 14); }
  x.lineWidth = 16; x.strokeStyle = '#26314F'; x.beginPath(); x.arc(185, 120, 52, 0, Math.PI * 2); x.stroke();
  const ag = x.createLinearGradient(130, 60, 240, 180); ag.addColorStop(0, '#6366F1'); ag.addColorStop(1, '#22D3EE');
  x.strokeStyle = ag; x.lineCap = 'round'; x.beginPath(); x.arc(185, 120, 52, -Math.PI / 2, -Math.PI / 2 + Math.PI * 2 * 0.62); x.stroke();
  x.fillStyle = '#F8FAFC'; x.font = 'bold 34px Segoe UI'; x.textAlign = 'center'; x.fillText('62', 185, 132);
  const bars = [74, 58, 52, 40, 66, 78];
  bars.forEach((v, i) => { x.fillStyle = '#26314F'; x.fillRect(270, 50 + i * 26, 210, 10); x.fillStyle = i % 2 ? '#22D3EE' : '#818CF8'; x.fillRect(270, 50 + i * 26, 210 * v / 100, 10); });
  x.strokeStyle = '#22D3EE'; x.lineWidth = 5; x.beginPath();
  [41, 45, 50, 54, 56, 62].forEach((v, i) => { const px = 120 + i * 70, py = 300 - (v - 35) * 2.6; i ? x.lineTo(px, py) : x.moveTo(px, py); }); x.stroke();
  const t = new THREE.CanvasTexture(cv); t.colorSpace = THREE.SRGBColorSpace;
  return new THREE.MeshBasicMaterial({ map: t, toneMapped: false });
}
function phone() {
  const p = new THREE.Group();
  const body = new THREE.Mesh(new RoundedBoxGeometry(0.42, 0.82, 0.05, 6, 0.06), mat(0x111827, { metalness: 0.5, roughness: 0.3 })); body.castShadow = true; p.add(body);
  const s = new THREE.Mesh(new THREE.PlaneGeometry(0.36, 0.74), screenMat()); s.position.z = 0.03; p.add(s);
  return p;
}
function trophy() {
  const t = new THREE.Group(); const gold = mat(C.gold, { metalness: 0.9, roughness: 0.22 });
  const pts = []; for (let i = 0; i <= 20; i++) { const a = i / 20; pts.push(new THREE.Vector2(0.05 + 0.33 * Math.sin(a * Math.PI * 0.5) ** 0.8, a * 0.6)); }
  const cup = new THREE.Mesh(new THREE.LatheGeometry(pts, 48), gold); cup.position.y = 0.45; cup.castShadow = true; t.add(cup);
  for (const s of [-1, 1]) { const h = new THREE.Mesh(new THREE.TorusGeometry(0.15, 0.035, 12, 32), gold); h.position.set(0.36 * s, 0.82, 0); t.add(h); }
  const stem = new THREE.Mesh(new THREE.CylinderGeometry(0.05, 0.09, 0.3, 24), gold); stem.position.y = 0.3; t.add(stem);
  const base = new THREE.Mesh(new RoundedBoxGeometry(0.5, 0.18, 0.5, 4, 0.04), mat(C.indigo, { roughness: 0.35 })); base.position.y = 0.09; base.castShadow = true; t.add(base);
  const star = sphere(0.07, mat(0xffffff, { emissive: C.cyan, emissiveIntensity: 1 })); star.position.set(0, 0.75, 0.3); t.add(star);
  return t;
}
function orb(r, color, ei = 1.2) { return sphere(r, new THREE.MeshPhysicalMaterial({ color, emissive: color, emissiveIntensity: ei, roughness: 0.15, clearcoat: 1 })); }
function glassOrb(r, color) { return sphere(r, new THREE.MeshPhysicalMaterial({ color, roughness: 0.05, metalness: 0, transmission: 0.6, thickness: 0.5, clearcoat: 1, emissive: color, emissiveIntensity: 0.25 })); }
function qmark(color = '#22D3EE') {
  const cv = document.createElement('canvas'); cv.width = cv.height = 256; const x = cv.getContext('2d');
  x.font = '900 220px Segoe UI'; x.textAlign = 'center'; x.textBaseline = 'middle';
  x.shadowColor = color; x.shadowBlur = 24; x.fillStyle = color; x.fillText('?', 128, 140);
  const t = new THREE.CanvasTexture(cv); t.colorSpace = THREE.SRGBColorSpace;
  return new THREE.Sprite(new THREE.SpriteMaterial({ map: t, toneMapped: false }));
}
function contactShadow(w = 2.2) {
  const cv = document.createElement('canvas'); cv.width = cv.height = 256; const x = cv.getContext('2d');
  const gr = x.createRadialGradient(128, 128, 0, 128, 128, 128); gr.addColorStop(0, 'rgba(5,8,20,0.55)'); gr.addColorStop(1, 'rgba(5,8,20,0)');
  x.fillStyle = gr; x.fillRect(0, 0, 256, 256);
  const m = new THREE.Mesh(new THREE.PlaneGeometry(w, w * 0.55), new THREE.MeshBasicMaterial({ map: new THREE.CanvasTexture(cv), transparent: true, depthWrite: false }));
  m.rotation.x = -Math.PI / 2; m.position.y = 0.005; return m;
}
function ring(pct) {
  const g = new THREE.Group();
  const track = new THREE.Mesh(new THREE.TorusGeometry(1, 0.13, 32, 128), mat(0x26314f, { roughness: 0.4, metalness: 0.3 })); g.add(track);
  const arc = new THREE.Mesh(new THREE.TorusGeometry(1, 0.16, 32, 128, Math.PI * 2 * pct),
    new THREE.MeshPhysicalMaterial({ color: C.indigo, emissive: C.violet, emissiveIntensity: 0.9, roughness: 0.2, clearcoat: 1 }));
  arc.rotation.z = Math.PI / 2 - Math.PI * 2 * pct; arc.rotation.z = Math.PI / 2; arc.scale.x = -1; g.add(arc);
  const cap = sphere(0.19, new THREE.MeshPhysicalMaterial({ color: C.cyan, emissive: C.cyan, emissiveIntensity: 1.2 }));
  const a = Math.PI / 2 - Math.PI * 2 * pct; cap.position.set(Math.cos(a), Math.sin(a), 0); g.add(cap);
  const core = glassOrb(0.68, C.violet); g.add(core);
  return g;
}

// ---------- scenes ----------
const cam = new THREE.PerspectiveCamera(28, 1, 0.1, 100);
const root = new THREE.Group(); scene.add(root);
const shadowCatcher = new THREE.Mesh(new THREE.PlaneGeometry(20, 20), new THREE.ShadowMaterial({ opacity: 0.28 }));
shadowCatcher.rotation.x = -Math.PI / 2; shadowCatcher.receiveShadow = true;

function stage(ch, { camPos = [2.4, 2.3, 9.2], look = [0, 1.75, 0], rotY = -0.25 } = {}) {
  ch.rotation.y = rotY; root.add(ch); root.add(contactShadow()); root.add(shadowCatcher);
  cam.position.set(...camPos); cam.lookAt(...look);
}

const P = {
  idle: { L: [0, 0, 0.18], R: [0, 0, -0.18] },
};

if (which === 'hero') { // girl holding a laptop, floating orbs
  const ch = makeCharacter({ skin: SKIN.mid, topColor: C.indigo, accent: C.cyan, long: true, badge: true, mouth: 'smile',
    pose: { L: [-0.85, 0, 0.22], Le: -0.95, R: [-0.85, 0, -0.22], Re: -0.95 }, headX: 0.06, headZ: 0.06 });
  const lp = laptop(); lp.position.set(0, 1.3, 0.98); lp.rotation.x = 0.12; ch.add(lp);
  stage(ch, { rotY: -0.38 });
  const o1 = glassOrb(0.28, C.cyan); o1.position.set(1.45, 3.05, 0.2); root.add(o1);
  const o2 = orb(0.14, C.violet); o2.position.set(-1.35, 2.85, 0.4); root.add(o2);
  const o3 = orb(0.09, C.cyan); o3.position.set(1.15, 1.6, 0.9); root.add(o3);
  const o4 = glassOrb(0.2, C.indigo); o4.position.set(-1.25, 1.35, 0.6); root.add(o4);
}
if (which === 'thinking') { // confused boy, hand on chin, question marks
  const ch = makeCharacter({ skin: SKIN.light, topColor: 0x7c3aed, accent: C.white, mouth: 'hmm', browTilt: 0.25, browLift: 0.05,
    pose: { L: [0, 0, 0.18], R: [-1.05, 0.3, 0.55], Re: -2.35 }, headZ: 0.14, headX: -0.05, headY: 0.15 });
  stage(ch, { rotY: -0.15 });
  const q1 = qmark('#22D3EE'); q1.position.set(1.15, 3.35, 0); q1.scale.set(0.9, 0.9, 1); root.add(q1);
  const q2 = qmark('#A5B4FC'); q2.position.set(-1.15, 3.15, 0); q2.scale.set(0.6, 0.6, 1); root.add(q2);
  const q3 = qmark('#C084FC'); q3.position.set(1.55, 2.45, 0); q3.scale.set(0.45, 0.45, 1); root.add(q3);
}
if (which === 'present') { // girl pointing up-right, phone in other hand
  const ch = makeCharacter({ skin: SKIN.light, topColor: 0x0891b2, accent: C.white, bun: true, mouth: 'big',
    pose: { L: [-0.2, 0, 2.1], Le: 0, R: [-0.95, 0, -0.25], Re: -1.05 }, headY: 0.2, headZ: -0.06 });
  const ph = phone(); ph.position.set(0.0, -0.66, 0.12); ph.rotation.set(-0.2, 0, 0); ch.userData.R.userData.elbow.add(ph);
  stage(ch, { rotY: -0.3 });
  const s1 = orb(0.12, C.cyan); s1.position.set(1.7, 3.6, 0); root.add(s1);
  const s2 = orb(0.07, C.violet); s2.position.set(1.95, 3.15, 0.2); root.add(s2);
}
if (which === 'mentor') { // mentor with glasses and tablet
  const ch = makeCharacter({ skin: SKIN.deep, topColor: 0x334155, accent: C.indigo, tie: true, glasses: true, hairColor: 0x52525b, mouth: 'smile',
    pose: { L: [-0.9, 0, 0.3], Le: -1.2, R: [-0.25, 0, -0.2], Re: -0.3 } });
  const tab = new THREE.Group();
  const body = new THREE.Mesh(new RoundedBoxGeometry(0.8, 0.6, 0.04, 4, 0.04), mat(0x111827, { metalness: 0.5 })); tab.add(body);
  const s = new THREE.Mesh(new THREE.PlaneGeometry(0.72, 0.52), screenMat()); s.position.z = 0.025; tab.add(s);
  tab.position.set(-0.05, -0.62, 0.2); tab.rotation.set(-0.5, 0.0, 0.0); ch.userData.L.userData.elbow.add(tab);
  stage(ch, { rotY: -0.45 });
}
if (which === 'celebrate') { // boy arms up with trophy
  const ch = makeCharacter({ skin: SKIN.mid, topColor: C.indigo, accent: C.cyan, mouth: 'big', badge: true, browLift: 0.04,
    pose: { L: [0, 0, 2.55], Le: 0.0, LeZ: -0.35, R: [0, 0, -2.55], Re: 0.0, ReZ: 0.35 }, headX: -0.1 });
  stage(ch, { rotY: -0.2, camPos: [2.4, 2.5, 10.2], look: [0, 1.95, 0] });
  const tr = trophy(); tr.position.set(1.15, 0, 0.5); tr.scale.setScalar(1.15); root.add(tr);
  const cols = [C.cyan, C.violet, C.gold, C.indigo, 0xf472b6];
  for (let i = 0; i < 22; i++) {
    const c = new THREE.Mesh(new RoundedBoxGeometry(0.12, 0.05, 0.03, 2, 0.01), mat(cols[i % 5], { emissive: cols[i % 5], emissiveIntensity: 0.35 }));
    const a = i * 2.39, r = 1.1 + (i % 4) * 0.35; c.position.set(Math.cos(a) * r, 3.0 + Math.sin(a * 1.7) * 0.9, Math.sin(a) * 0.5);
    c.rotation.set(a, a * 0.7, a * 1.3); root.add(c);
  }
}
if (which === 'grad') { // graduate girl waving
  const ch = makeCharacter({ skin: SKIN.mid, topColor: 0x4f46e5, accent: C.gold, long: true, grad: true, mouth: 'big',
    pose: { L: [0, 0, 2.3], Le: 0, LeZ: 0.55, R: [-0.15, 0, -0.2], Re: -0.25 }, headZ: -0.06 });
  stage(ch, { rotY: -0.25, camPos: [2.4, 2.45, 9.8], look: [0, 1.9, 0] });
  const scroll = new THREE.Mesh(new THREE.CylinderGeometry(0.08, 0.08, 0.6, 24), mat(0xfef3c7)); scroll.rotation.z = 1.2;
  scroll.position.set(0.05, -0.62, 0.15); ch.userData.R.userData.elbow.add(scroll);
}
if (which === 'orb') { // 3D readiness score ring
  const r = ring(0.62); r.rotation.set(-0.35, 0.35, 0); root.add(r);
  for (const [x, y, s, c] of [[1.5, 1.0, 0.13, C.cyan], [-1.45, -0.9, 0.1, C.violet], [1.35, -1.1, 0.07, C.indigo]]) { const o = orb(s, c); o.position.set(x, y, 0.3); root.add(o); }
  cam.position.set(0, 0, 7.2); cam.lookAt(0, 0, 0);
}
if (which === 'rocket') {
  const g = new THREE.Group();
  const body = new THREE.Mesh(new THREE.CapsuleGeometry(0.42, 1.1, 16, 48), mat(0xf1f5f9, { roughness: 0.3, metalness: 0.2 })); g.add(body);
  const nose = new THREE.Mesh(new THREE.ConeGeometry(0.42, 0.6, 48), mat(C.indigo, { roughness: 0.3 })); nose.position.y = 1.0; g.add(nose);
  const win = sphere(0.17, new THREE.MeshPhysicalMaterial({ color: C.cyan, emissive: C.cyan, emissiveIntensity: 0.7, clearcoat: 1 })); win.position.set(0, 0.25, 0.36); win.scale.z = 0.5; g.add(win);
  for (let i = 0; i < 3; i++) { const f = new THREE.Mesh(new RoundedBoxGeometry(0.08, 0.55, 0.45, 2, 0.03), mat(C.violet)); const a = i * Math.PI * 2 / 3; f.position.set(Math.sin(a) * 0.42, -0.55, Math.cos(a) * 0.42); f.rotation.y = a; g.add(f); }
  const flame = new THREE.Mesh(new THREE.ConeGeometry(0.28, 0.7, 32), new THREE.MeshBasicMaterial({ color: 0xfbbf24 })); flame.rotation.x = Math.PI; flame.position.y = -1.2; g.add(flame);
  const flame2 = new THREE.Mesh(new THREE.ConeGeometry(0.16, 0.5, 32), new THREE.MeshBasicMaterial({ color: 0xffffff })); flame2.rotation.x = Math.PI; flame2.position.y = -1.08; g.add(flame2);
  g.rotation.z = -0.6; g.rotation.y = 0.4; root.add(g);
  cam.position.set(0, 0, 7); cam.lookAt(0, 0, 0);
}

renderer.render(scene, cam);
window.__done = true;
