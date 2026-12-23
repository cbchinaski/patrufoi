/**
 * Formele predefinite din PowerPoint (`a:prstGeom`), transcrise în formulele ECMA-376.
 * Forma unei intrări: ajustările implicite, ghizii („nume formulă” despărțiți prin „;”), căile și
 * dreptunghiul textului. O cale poate începe cu steaguri: nf (fără umplere), ns (fără contur),
 * lt/ll/dk/dl (mai deschis / mai închis).
 * Aproximate (nu transcrise): săgețile circulare, swooshArrow, gear6/9, panglicile eliptice și
 * stânga-dreapta, cloud.
 */
import type { SlideGeomDef, SlidePathFill } from '@shared/types';

type Spec = [av: string, gd: string, paths: string[], text?: string];

const FLAGS: Record<string, SlidePathFill> = { lt: 'lighten', ll: 'lightenLess', dk: 'darken', dl: 'darkenLess' };

const ELLIPSE = 'M l vc A wd2 hd2 cd2 21600000 Z';
const RECT = 'M l t L r t L r b L l b Z';
const poly = (points: string) => `M ${points.split(',').map((p) => p.trim()).join(' L ')} Z`;
const INSCRIBED = 'idx cos wd2 2700000; idy sin hd2 2700000; il +- hc 0 idx; ir +- hc idx 0; it +- vc 0 idy; ib +- vc idy 0';

/** Stelele cu n colțuri: razele exterioare și interioare alternează. */
function star(points: number, adj: number, hf = 100000, vf = 100000): Spec {
  const step = 21600000 / points;
  const guides = [`a pin 0 adj 50000`, `swd2 */ wd2 ${hf} 100000`, `shd2 */ hd2 ${vf} 100000`, `svc */ vc ${vf} 100000`, `iwd2 */ swd2 a 50000`, `ihd2 */ shd2 a 50000`];
  const cmds: string[] = [];
  for (let i = 0; i < points * 2; i++) {
    const inner = i % 2 === 1;
    const ang = Math.round(16200000 + (step * i) / 2);
    guides.push(`dx${i} cos ${inner ? 'iwd2' : 'swd2'} ${ang}`, `dy${i} sin ${inner ? 'ihd2' : 'shd2'} ${ang}`, `x${i} +- hc dx${i} 0`, `y${i} +- svc dy${i} 0`);
    cmds.push(`x${i} y${i}`);
  }
  guides.push('il +- hc 0 iwd2', 'ir +- hc iwd2 0', 'it +- svc 0 ihd2', 'ib +- svc ihd2 0');
  return [`adj=${adj}`, guides.join(';'), [`M ${cmds.join(' L ')} Z`], 'il it ir ib'];
}

/** Poligoanele regulate din PowerPoint, cu vârful sus. */
function regular(points: [number, number][]): Spec {
  return ['', '', [poly(points.map(([x, y]) => `x${x} y${y}`).join(','))]];
}

/** Coordonate fracționare (din 21600) pentru formele fără ajustări. */
function fixed(list: string, extra: string[] = [], text = ''): Spec {
  const paths = list.split('|').map((part) => {
    const flags = part.match(/^\s*((?:nf |ns |lt |ll |dk |dl )*)/)![1];
    const points = part.slice(part.indexOf(flags) + flags.length).split(',').map((p) => p.trim().split(/\s+/).map(Number));
    const d = points.map(([x, y], i) => `${i === 0 ? 'M' : 'L'} x${x} y${y}`).join(' ');
    return `${flags}${d} Z`;
  });
  const names = new Set<string>();
  const guides: string[] = [];
  for (const m of `${paths.join(' ')} ${extra.join(' ')} ${text}`.matchAll(/\b([xy])(\d+)\b/g)) {
    if (names.has(m[0])) continue;
    names.add(m[0]);
    guides.push(`${m[0]} */ ${m[1] === 'x' ? 'w' : 'h'} ${m[2]} 21600`);
  }
  return ['', guides.join(';'), [...paths, ...extra], text || undefined];
}

/** Dreptunghiuri cu colțuri rotunjite sau tăiate pe fiecare colț în parte. */
function corners(av: string, map: [string, string, string, string], cut: boolean): Spec {
  const [tl, tr, br, bl] = map;
  const names = [tl, tr, br, bl];
  const guides = names.map((n, i) => `c${i} */ ss ${n === '0' ? '0' : `${n}c`} 100000`);
  const adj = [...new Set(names.filter((n) => n !== '0'))].map((n) => `${n}c pin 0 ${n} 50000`);
  guides.unshift(...adj);
  guides.push('xr +- r 0 c1', 'yr +- b 0 c2', 'il */ c0 29289 100000', 'it */ c0 29289 100000', 'ir +- r 0 il', 'ib +- b 0 it');
  const corner = (i: number, ang: string, x: string, y: string) => (cut ? `L ${x} ${y}` : `A c${i} c${i} ${ang} cd4`);
  const path = [
    'M l c0', corner(0, 'cd2', 'c0', 't'), 'L xr t', corner(1, '3cd4', 'r', 'c1'), 'L r yr', corner(2, '0', 'x2e', 'b'), 'L c3 b', corner(3, 'cd4', 'l', 'y3e'), 'Z',
  ].join(' ');
  guides.push('x2e +- r 0 c2', 'y3e +- b 0 c3');
  return [av, guides.join(';'), [path], 'il it ir ib'];
}
/** Săgeată dreaptă spre una din cele patru direcții, cu aceleași ajustări ca în PowerPoint. */
function arrow(dir: 'right' | 'left' | 'up' | 'down'): Spec {
  const across = dir === 'right' || dir === 'left';
  const length = across ? 'w' : 'h';
  const guides = [
    'maxAdj2 */ ' + length + ' 100000 ss', 'a1 pin 0 adj1 100000', 'a2 pin 0 adj2 maxAdj2', 'dh */ ss a2 100000',
    `d1 */ ${across ? 'h' : 'w'} a1 200000`,
    'y1 +- vc 0 d1', 'y2 +- vc d1 0', 'x1 +- hc 0 d1', 'x2 +- hc d1 0',
  ];
  let path: string;
  let text: string;
  if (dir === 'right') {
    guides.push('tip +- r 0 dh', 'dx */ y1 dh hd2', 'te +- tip dx 0');
    path = poly('l y1, tip y1, tip t, r vc, tip b, tip y2, l y2');
    text = 'l y1 te y2';
  } else if (dir === 'left') {
    guides.push('tip val dh', 'dx */ y1 dh hd2', 'te +- tip 0 dx');
    path = poly('l vc, tip t, tip y1, r y1, r y2, tip y2, tip b');
    text = 'te y1 r y2';
  } else if (dir === 'down') {
    guides.push('tip +- b 0 dh', 'dy */ x1 dh wd2', 'te +- tip dy 0');
    path = poly('l tip, x1 tip, x1 t, x2 t, x2 tip, r tip, hc b');
    text = 'x1 t x2 te';
  } else {
    guides.push('tip val dh', 'dy */ x1 dh wd2', 'te +- tip 0 dy');
    path = poly('l tip, hc t, r tip, x2 tip, x2 b, x1 b, x1 tip');
    text = 'x1 te x2 b';
  }
  return ['adj1=50000 adj2=50000', guides.join(';'), [path], text];
}

/** Săgeți cu două capete. */
function doubleArrow(across: boolean): Spec {
  const guides = [
    'a1 pin 0 adj1 100000', `maxAdj2 */ ${across ? 'w' : 'h'} 50000 ss`, 'a2 pin 0 adj2 maxAdj2', 'dh */ ss a2 100000',
    `d1 */ ${across ? 'h' : 'w'} a1 200000`, 'y1 +- vc 0 d1', 'y2 +- vc d1 0', 'x1 +- hc 0 d1', 'x2 +- hc d1 0',
    'x3 val dh', 'x4 +- r 0 dh', 'y3 val dh', 'y4 +- b 0 dh',
  ];
  return across
    ? ['adj1=50000 adj2=50000', [...guides, 'dx */ y1 dh hd2', 'il +- x3 0 dx', 'ir +- x4 dx 0'].join(';'), [poly('l vc, x3 t, x3 y1, x4 y1, x4 t, r vc, x4 b, x4 y2, x3 y2, x3 b')], 'il y1 ir y2']
    : ['adj1=50000 adj2=50000', [...guides, 'dy */ x1 dh wd2', 'it +- y3 0 dy', 'ib +- y4 dy 0'].join(';'), [poly('l y3, hc t, r y3, x2 y3, x2 y4, r y4, hc b, l y4, x1 y4, x1 y3')], 'x1 it x2 ib'];
}

/** Acolade și paranteze. */
function bracket(left: boolean): Spec {
  const [x0, x1] = left ? ['r', 'l'] : ['l', 'r'];
  return [
    'adj=8333',
    'maxAdj */ 50000 h ss; a pin 0 adj maxAdj; y1 */ ss a 100000; y2 +- b 0 y1; dx cos w 2700000; dy sin y1 2700000; il +- ' + (left ? 'r 0 dx' : 'l 0 0') + '; ir +- ' + (left ? 'r 0 0' : 'l dx 0') + '; it +- y1 0 dy; ib +- b dy y1',
    [
      left
        ? `ns M ${x0} b A w y1 cd4 cd4 L ${x1} y1 A w y1 cd2 cd4 Z`
        : `ns M ${x0} t A w y1 3cd4 cd4 L ${x1} y2 A w y1 0 cd4 Z`,
      left ? `nf M ${x0} b A w y1 cd4 cd4 L ${x1} y1 A w y1 cd2 cd4` : `nf M ${x0} t A w y1 3cd4 cd4 L ${x1} y2 A w y1 0 cd4`,
    ],
    'il it ir ib',
  ];
}

function brace(left: boolean): Spec {
  const gd =
    'a2 pin 0 adj2 100000; q1 +- 100000 0 a2; q2 min q1 a2; q3 */ q2 1 2; maxAdj1 */ q3 h ss; a1 pin 0 adj1 maxAdj1; y1 */ ss a1 100000; y3 */ h a2 100000; y4 +- y3 y1 0; y2 +- y3 0 y1; yb +- b 0 y1';
  const path = left
    ? 'M r b A wd2 y1 cd4 cd4 L hc y4 A wd2 y1 0 -5400000 A wd2 y1 cd4 -5400000 L hc y1 A wd2 y1 cd2 cd4'
    : 'M l t A wd2 y1 3cd4 cd4 L hc y2 A wd2 y1 cd2 -5400000 A wd2 y1 3cd4 -5400000 L hc yb A wd2 y1 0 cd4';
  return ['adj1=8333 adj2=50000', gd, [`ns ${path} Z`, `nf ${path}`], left ? 'hc y1 r yb' : 'l y1 hc yb'];
}

/** Legendele cu dreptunghi și linie frântă: punctele din ajustări, în 100000-imi (y, x). */
function callout(points: number, accent: boolean, border: boolean, av: string): Spec {
  const gd: string[] = [];
  const line: string[] = [];
  for (let i = 0; i < points; i++) {
    gd.push(`py${i} */ h adj${i * 2 + 1} 100000`, `px${i} */ w adj${i * 2 + 2} 100000`);
    line.push(`${i === 0 ? 'M' : 'L'} px${i} py${i}`);
  }
  const paths = [`${border ? '' : 'ns '}${RECT}`];
  if (accent) paths.push('nf M px0 t L px0 b');
  paths.push(`nf ${line.join(' ')}`);
  return [av, gd.join(';'), paths];
}

/** Butoanele de acțiune: dreptunghi și o pictogramă. */
function button(icon: string | string[], extra = ''): Spec {
  return [
    '',
    `dx2 */ ss 3 8; g9 +- vc 0 dx2; g10 +- vc dx2 0; g11 +- hc 0 dx2; g12 +- hc dx2 0; q1 */ dx2 1 2; q3 */ dx2 3 2; xq +- g11 q1 0; xr +- g11 q3 0; yq +- g9 q1 0; yr +- g9 q3 0;${extra}`,
    [RECT, ...[icon].flat().filter(Boolean).map((part) => (/^(dl|lt|ll) /.test(part) ? part.replace(/^ll /, 'lt ') : `dk ${part}`))],
  ];
}

const FLOW_TERM = 'M x3475 t L x18125 t A x3475 y10800 3cd4 cd2 L x3475 b A x3475 y10800 cd4 cd2 Z';

const P: Record<string, Spec> = {
  rect: ['', '', [RECT]],
  line: ['', '', ['nf M l t L r b']],
  lineInv: ['', '', ['nf M l b L r t']],
  straightConnector1: ['', '', ['nf M l t L r b']],
  bentConnector2: ['', '', ['nf M l t L r t L r b']],
  bentConnector3: ['adj1=50000', 'x1 */ w adj1 100000', ['nf M l t L x1 t L x1 b L r b']],
  bentConnector4: ['adj1=50000 adj2=50000', 'x1 */ w adj1 100000; y2 */ h adj2 100000', ['nf M l t L x1 t L x1 y2 L r y2 L r b']],
  bentConnector5: ['adj1=50000 adj2=50000 adj3=50000', 'x1 */ w adj1 100000; y2 */ h adj2 100000; x3 */ w adj3 100000', ['nf M l t L x1 t L x1 y2 L x3 y2 L x3 b L r b']],
  curvedConnector2: ['', '', ['nf M l t C wd2 t r hd2 r b']],
  curvedConnector3: ['adj1=50000', 'x2 */ w adj1 100000; x1 +/ l x2 2; x3 +/ r x2 2; y3 */ h 3 4', ['nf M l t C x1 t x2 hd4 x2 vc C x2 y3 x3 b r b']],
  curvedConnector4: [
    'adj1=50000 adj2=50000',
    'x2 */ w adj1 100000; x1 +/ l x2 2; x3 +/ r x2 2; x4 +/ x2 x3 2; x5 +/ x3 r 2; y4 */ h adj2 100000; y1 +/ t y4 2; y2 +/ t y1 2; y3 +/ y1 y4 2; y5 +/ b y4 2',
    ['nf M l t C x1 t x2 y2 x2 y1 C x2 y3 x4 y4 x3 y4 C x5 y4 r y5 r b'],
  ],
  curvedConnector5: [
    'adj1=50000 adj2=50000 adj3=50000',
    'x3 */ w adj1 100000; x6 */ w adj3 100000; x1 +/ x3 x6 2; x2 +/ l x3 2; x4 +/ x3 x1 2; x5 +/ x6 x1 2; x7 +/ x6 r 2; y4 */ h adj2 100000; y1 +/ t y4 2; y2 +/ t y1 2; y3 +/ y1 y4 2; y5 +/ b y4 2; y6 +/ y5 y4 2; y7 +/ y5 b 2',
    ['nf M l t C x2 t x3 y2 x3 y1 C x3 y3 x4 y4 x1 y4 C x5 y4 x6 y6 x6 y5 C x6 y7 x7 b r b'],
  ],
  ellipse: ['', INSCRIBED, [ELLIPSE], 'il it ir ib'],
  roundRect: [
    'adj=16667',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1; il */ x1 29289 100000; ir +- r 0 il; ib +- b 0 il',
    ['M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z'],
    'il il ir ib',
  ],
  round1Rect: corners('adj=16667', ['0', 'adj', '0', '0'], false),
  round2SameRect: corners('adj1=16667 adj2=0', ['adj1', 'adj1', 'adj2', 'adj2'], false),
  round2DiagRect: corners('adj1=16667 adj2=0', ['adj1', 'adj2', 'adj1', 'adj2'], false),
  snip1Rect: corners('adj=16667', ['0', 'adj', '0', '0'], true),
  snip2SameRect: corners('adj1=16667 adj2=0', ['adj1', 'adj1', 'adj2', 'adj2'], true),
  snip2DiagRect: corners('adj1=0 adj2=16667', ['adj1', 'adj2', 'adj1', 'adj2'], true),
  snipRoundRect: [
    'adj1=16667 adj2=16667',
    'a1 pin 0 adj1 50000; a2 pin 0 adj2 50000; x1 */ ss a1 100000; dx2 */ ss a2 100000; x2 +- r 0 dx2',
    ['M x1 t L x2 t L r dx2 L r b L l b L l x1 A x1 x1 cd2 cd4 Z'],
  ],
  plaque: [
    'adj=16667',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1; il */ x1 70711 100000; ir +- r 0 il; ib +- b 0 il',
    ['M l x1 A x1 x1 cd4 -5400000 L x2 t A x1 x1 cd2 -5400000 L r y2 A x1 x1 3cd4 -5400000 L x1 b A x1 x1 0 -5400000 Z'],
    'il il ir ib',
  ],
  triangle: ['adj=50000', 'a pin 0 adj 100000; x1 */ w a 200000; x2 */ w a 100000; x3 +- x1 wd2 0', [poly('l b, x2 t, r b')], 'x1 vc x3 b'],
  rtTriangle: ['', 'il */ w 1 12; it */ h 7 12; ir */ w 7 12; ib */ h 11 12', [poly('l b, l t, r b')], 'il it ir ib'],
  diamond: ['', 'ir */ w 3 4; ib */ h 3 4', [poly('l vc, hc t, r vc, hc b')], 'wd4 hd4 ir ib'],
  parallelogram: [
    'adj=25000',
    'maxAdj */ 100000 w ss; a pin 0 adj maxAdj; x2 */ ss a 100000; x5 +- r 0 x2; q +- 5 0 0; il */ wd2 a maxAdj; q1 */ 5 a maxAdj; q2 +/ 1 q1 12; il */ q2 w 1; it */ q2 h 1; ir +- r 0 il; ib +- b 0 it',
    [poly('l b, x2 t, r t, x5 b')],
    'il it ir ib',
  ],
  trapezoid: [
    'adj=25000',
    'maxAdj */ 50000 w ss; a pin 0 adj maxAdj; x2 */ ss a 100000; x3 +- r 0 x2; il */ wd3 a maxAdj; it */ hd3 a maxAdj; ir +- r 0 il',
    [poly('l b, x2 t, x3 t, r b')],
    'il it ir b',
  ],
  nonIsoscelesTrapezoid: ['adj1=25000 adj2=25000', 'x2 */ ss adj1 100000; dx */ ss adj2 100000; x3 +- r 0 dx', [poly('l b, x2 t, x3 t, r b')]],
  pentagon: fixed('10800 0, 21600 8260, 17472 21600, 4128 21600, 0 8260', [], 'x4128 y4128 x17472 y21600'),
  hexagon: [
    'adj=25000',
    'maxAdj */ 50000 w ss; a pin 0 adj maxAdj; shd2 */ hd2 115470 100000; x1 */ ss a 100000; x2 +- r 0 x1; dy1 sin shd2 3600000; y1 +- vc 0 dy1; y2 +- vc dy1 0; q1 */ maxAdj -1 2; q2 +- a q1 0; q3 ?: q2 4 2; q4 ?: q2 3 2; q5 ?: q2 q1 0; q6 +/ a q5 q1; q7 */ q6 q4 -1; q8 +- q3 q7 0; il */ w q8 24; it */ h q8 24; ir +- r 0 il; ib +- b 0 it',
    [poly('l vc, x1 y1, x2 y1, r vc, x2 y2, x1 y2')],
    'il it ir ib',
  ],
  heptagon: fixed('10800 0, 19494 4228, 21600 13894, 15582 21600, 6018 21600, 0 13894, 2106 4228', [], 'x2106 y4228 x19494 y17370'),
  octagon: [
    'adj=29289',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1; il */ x1 1 2; ir +- r 0 il; ib +- b 0 il',
    [poly('l x1, x1 t, x2 t, r x1, r y2, x2 b, x1 b, l y2')],
    'il il ir ib',
  ],
  decagon: fixed('0 10800, 2061 4210, 7463 0, 14137 0, 19539 4210, 21600 10800, 19539 17390, 14137 21600, 7463 21600, 2061 17390', [], 'x2061 y4210 x19539 y17390'),
  dodecagon: fixed('0 7926, 2894 2910, 7926 0, 13674 0, 18706 2910, 21600 7926, 21600 13674, 18706 18690, 13674 21600, 7926 21600, 2894 18690, 0 13674', [], 'x2894 y2910 x18706 y18690'),
  star4: star(4, 12500),
  star5: star(5, 19098, 105146, 110557),
  star6: star(6, 28868, 115470),
  star7: star(7, 34601, 102572, 105210),
  star8: star(8, 37500),
  star10: star(10, 42533, 105146),
  star12: star(12, 37500),
  star16: star(16, 37500),
  star24: star(24, 37500),
  star32: star(32, 37500),
  plus: [
    'adj=25000',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1; d +- w 0 h; il ?: d l x1; ir ?: d r x2; it ?: d x1 t; ib ?: d y2 b',
    [poly('l x1, x1 x1, x1 t, x2 t, x2 x1, r x1, r y2, x2 y2, x2 b, x1 b, x1 y2, l y2')],
    'il it ir ib',
  ],
  teardrop: [
    'adj=100000',
    'a pin 0 adj 200000; r2 sqrt 2 0 0; tw */ r2 wd2 1; th */ r2 hd2 1; sw */ tw a 100000; sh */ th a 100000; dx1 cos sw 2700000; dy1 sin sh 2700000; x1 +- hc dx1 0; y1 +- vc 0 dy1; x2 +/ hc x1 2; y2 +/ vc y1 2',
    ['M l vc A wd2 hd2 cd2 cd4 Q x2 t x1 y1 Q r y2 r vc A wd2 hd2 0 cd4 A wd2 hd2 cd4 cd4 Z'],
  ],
  homePlate: ['adj=50000', 'maxAdj */ 100000 w ss; a pin 0 adj maxAdj; dx1 */ ss a 100000; x1 +- r 0 dx1; ir +/ x1 r 2', [poly('l t, x1 t, r vc, x1 b, l b')], 'l t ir b'],
  chevron: [
    'adj=50000',
    'maxAdj */ 100000 w ss; a pin 0 adj maxAdj; x1 */ ss a 100000; x2 +- r 0 x1; dx +- x2 0 x1; il ?: dx x1 l; ir ?: dx x2 r',
    [poly('l t, x2 t, r vc, x2 b, l b, x1 vc')],
    'il t ir b',
  ],
  pieWedge: ['', '', ['M l b A w h cd2 cd4 L r b Z']],
  pie: [
    'adj1=0 adj2=16200000',
    'stAng pin 0 adj1 21599999; enAng pin 0 adj2 21599999; sw1 +- enAng 0 stAng; sw2 +- sw1 21600000 0; swAng ?: sw1 sw1 sw2; wt sin wd2 stAng; ht cos hd2 stAng; dx cat2 wd2 ht wt; dy sat2 hd2 ht wt; x1 +- hc dx 0; y1 +- vc dy 0; ' + INSCRIBED,
    ['M x1 y1 A wd2 hd2 stAng swAng L hc vc Z'],
    'il it ir ib',
  ],
  chord: [
    'adj1=2700000 adj2=16200000',
    'stAng pin 0 adj1 21599999; enAng pin 0 adj2 21599999; sw1 +- enAng 0 stAng; sw2 +- sw1 21600000 0; swAng ?: sw1 sw1 sw2; wt sin wd2 stAng; ht cos hd2 stAng; dx cat2 wd2 ht wt; dy sat2 hd2 ht wt; x1 +- hc dx 0; y1 +- vc dy 0; ' + INSCRIBED,
    ['M x1 y1 A wd2 hd2 stAng swAng Z'],
    'il it ir ib',
  ],
  arc: [
    'adj1=16200000 adj2=0',
    'stAng pin 0 adj1 21599999; enAng pin 0 adj2 21599999; sw1 +- enAng 0 stAng; sw2 +- sw1 21600000 0; swAng ?: sw1 sw1 sw2; wt sin wd2 stAng; ht cos hd2 stAng; dx cat2 wd2 ht wt; dy sat2 hd2 ht wt; x1 +- hc dx 0; y1 +- vc dy 0',
    ['ns M x1 y1 A wd2 hd2 stAng swAng L hc vc Z', 'nf M x1 y1 A wd2 hd2 stAng swAng'],
  ],
  blockArc: [
    'adj1=10800000 adj2=0 adj3=25000',
    'stAng pin 0 adj1 21599999; istAng pin 0 adj2 21599999; a3 pin 0 adj3 50000; sw11 +- istAng 0 stAng; sw12 +- sw11 21600000 0; swAng ?: sw11 sw11 sw12; iswAng +- 0 0 swAng; wt1 sin wd2 stAng; ht1 cos hd2 stAng; dx1 cat2 wd2 ht1 wt1; dy1 sat2 hd2 ht1 wt1; x1 +- hc dx1 0; y1 +- vc dy1 0; dr */ ss a3 100000; iwd2 +- wd2 0 dr; ihd2 +- hd2 0 dr; wt2 sin iwd2 istAng; ht2 cos ihd2 istAng; dx2 cat2 iwd2 ht2 wt2; dy2 sat2 ihd2 ht2 wt2; x2 +- hc dx2 0; y2 +- vc dy2 0',
    ['M x1 y1 A wd2 hd2 stAng swAng L x2 y2 A iwd2 ihd2 istAng iswAng Z'],
  ],
  donut: [
    'adj=25000',
    'a pin 0 adj 50000; dr */ ss a 100000; iwd2 +- wd2 0 dr; ihd2 +- hd2 0 dr; ' + INSCRIBED,
    [`${ELLIPSE} M dr vc A iwd2 ihd2 cd2 -21600000 Z`],
    'il it ir ib',
  ],
  noSmoking: [
    'adj=18750',
    'a pin 0 adj 50000; dr */ ss a 100000; iwd2 +- wd2 0 dr; ihd2 +- hd2 0 dr; ang at2 w h; ct cos ihd2 ang; st sin iwd2 ang; m mod ct st 0; n */ iwd2 ihd2 m; drd2 */ dr 1 2; dang at2 n drd2; dang2 */ dang 2 1; swAng +- -10800000 dang2 0; t3 at2 w h; stAng1 +- t3 0 dang; stAng2 +- stAng1 0 cd2; ct1 cos ihd2 stAng1; st1 sin iwd2 stAng1; m1 mod ct1 st1 0; n1 */ iwd2 ihd2 m1; dx1 cos n1 stAng1; dy1 sin n1 stAng1; x1 +- hc dx1 0; y1 +- vc dy1 0; x2 +- hc 0 dx1; y2 +- vc 0 dy1; ' + INSCRIBED,
    [`${ELLIPSE} M x1 y1 A iwd2 ihd2 stAng1 swAng Z M x2 y2 A iwd2 ihd2 stAng2 swAng Z`],
    'il it ir ib',
  ],
  rightArrow: arrow('right'),
  leftArrow: arrow('left'),
  upArrow: arrow('up'),
  downArrow: arrow('down'),
  leftRightArrow: doubleArrow(true),
  upDownArrow: doubleArrow(false),
  notchedRightArrow: [
    'adj1=50000 adj2=50000',
    'maxAdj2 */ 100000 w ss; a1 pin 0 adj1 100000; a2 pin 0 adj2 maxAdj2; dx2 */ ss a2 100000; x2 +- r 0 dx2; dy1 */ h a1 200000; y1 +- vc 0 dy1; y2 +- vc dy1 0; x1 */ dy1 dx2 hd2; x3 +- r 0 x1',
    [poly('l y1, x2 y1, x2 t, r vc, x2 b, x2 y2, l y2, x1 vc')],
    'x1 y1 x3 y2',
  ],
  stripedRightArrow: [
    'adj1=50000 adj2=50000',
    'maxAdj2 */ 84375 w ss; a1 pin 0 adj1 100000; a2 pin 0 adj2 maxAdj2; x4 */ ss 5 32; dx5 */ ss a2 100000; x5 +- r 0 dx5; dy1 */ h a1 200000; y1 +- vc 0 dy1; y2 +- vc dy1 0; s1 */ ss 1 32; s2 */ ss 1 16; s3 */ ss 1 8; dx6 */ dy1 dx5 hd2; x6 +- r 0 dx6',
    [`M l y1 L s1 y1 L s1 y2 L l y2 Z M s2 y1 L s3 y1 L s3 y2 L s2 y2 Z ${poly('x4 y1, x5 y1, x5 t, r vc, x5 b, x5 y2, x4 y2')}`],
    'x4 y1 x6 y2',
  ],
  quadArrow: [
    'adj1=22500 adj2=22500 adj3=22500',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; q1 +- 100000 0 maxAdj1; maxAdj3 */ q1 1 2; a3 pin 0 adj3 maxAdj3; x1 */ ss a3 100000; dx2 */ ss a2 100000; x2 +- hc 0 dx2; x5 +- hc dx2 0; dx3 */ ss a1 200000; x3 +- hc 0 dx3; x4 +- hc dx3 0; x6 +- r 0 x1; y2 +- vc 0 dx2; y5 +- vc dx2 0; y3 +- vc 0 dx3; y4 +- vc dx3 0; y6 +- b 0 x1; il */ dx3 x1 dx2; ir +- r 0 il',
    [poly('l vc, x1 y2, x1 y3, x3 y3, x3 x1, x2 x1, hc t, x5 x1, x4 x1, x4 y3, x6 y3, x6 y2, r vc, x6 y5, x6 y4, x4 y4, x4 y6, x5 y6, hc b, x2 y6, x3 y6, x3 y4, x1 y4, x1 y5')],
    'il y3 ir y4',
  ],
  leftRightUpArrow: [
    'adj1=25000 adj2=25000 adj3=25000',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; q1 +- 100000 0 maxAdj1; maxAdj3 */ q1 1 2; a3 pin 0 adj3 maxAdj3; x1 */ ss a3 100000; dx2 */ ss a2 100000; x2 +- hc 0 dx2; x5 +- hc dx2 0; dx3 */ ss a1 200000; x3 +- hc 0 dx3; x4 +- hc dx3 0; x6 +- r 0 x1; dy2 */ ss a2 50000; y2 +- b 0 dy2; y4 +- b 0 dx2; y3 +- y4 0 dx3; y5 +- y4 dx3 0; il */ dx3 x1 dx2; ir +- r 0 il',
    [poly('l y4, x1 y2, x1 y3, x3 y3, x3 x1, x2 x1, hc t, x5 x1, x4 x1, x4 y3, x6 y3, x6 y2, r y4, x6 b, x6 y5, x1 y5, x1 b')],
    'il y3 ir y5',
  ],
  leftUpArrow: [
    'adj1=25000 adj2=25000 adj3=25000',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; maxAdj3 +- 100000 0 maxAdj1; a3 pin 0 adj3 maxAdj3; x1 */ ss a3 100000; dx2 */ ss a2 50000; x2 +- r 0 dx2; y2 +- b 0 dx2; dx4 */ ss a2 100000; x4 +- r 0 dx4; y4 +- b 0 dx4; dx3 */ ss a1 200000; x3 +- x4 0 dx3; x5 +- x4 dx3 0; y3 +- y4 0 dx3; y5 +- y4 dx3 0; il */ dx3 x1 dx4',
    [poly('l y4, x1 y2, x1 y3, x3 y3, x3 x1, x2 x1, x4 t, r x1, x5 x1, x5 y5, x1 y5, x1 b')],
    'il y3 x5 y5',
  ],
  bentUpArrow: [
    'adj1=25000 adj2=25000 adj3=25000',
    'a1 pin 0 adj1 50000; a2 pin 0 adj2 50000; a3 pin 0 adj3 50000; y1 */ ss a3 100000; dx1 */ ss a2 50000; x1 +- r 0 dx1; dx3 */ ss a2 100000; x3 +- r 0 dx3; dx2 */ ss a1 200000; x2 +- x3 0 dx2; x4 +- x3 dx2 0; dy2 */ ss a1 100000; y2 +- b 0 dy2',
    [poly('l y2, x2 y2, x2 y1, x1 y1, x3 t, r y1, x4 y1, x4 b, l b')],
    'l y2 x4 b',
  ],
  bentArrow: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=43750',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; a3 pin 0 adj3 50000; th */ ss a1 100000; aw2 */ ss a2 100000; th2 */ th 1 2; dh2 +- aw2 0 th2; ah */ ss a3 100000; bw +- r 0 ah; bh +- b 0 dh2; bs min bw bh; maxAdj4 */ 100000 bs ss; a4 pin 0 adj4 maxAdj4; bd */ ss a4 100000; bd3 +- bd 0 th; bd2 max bd3 0; x3 +- th bd2 0; x4 +- r 0 ah; y3 +- dh2 th 0; y4 +- y3 dh2 0; y5 +- dh2 bd 0; y6 +- y3 bd2 0',
    ['M l b L l y5 A bd bd cd2 cd4 L x4 dh2 L x4 t L r aw2 L x4 y4 L x4 y3 L x3 y3 A bd2 bd2 3cd4 -5400000 L th b Z'],
  ],
  uturnArrow: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=43750 adj5=75000',
    'a2 pin 0 adj2 25000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; q2 */ a1 ss h; q3 +- 100000 0 q2; maxAdj3 */ q3 h ss; a3 pin 0 adj3 maxAdj3; q1 +- a3 a1 0; minAdj5 */ q1 ss h; a5 pin minAdj5 adj5 100000; th */ ss a1 100000; aw2 */ ss a2 100000; th2 */ th 1 2; dh2 +- aw2 0 th2; y5 */ h a5 100000; ah */ ss a3 100000; y4 +- y5 0 ah; x9 +- r 0 dh2; bw */ x9 1 2; bs min bw y4; maxAdj4 */ 100000 bs ss; a4 pin 0 adj4 maxAdj4; bd */ ss a4 100000; bd3 +- bd 0 th; bd2 max bd3 0; x3 +- th bd2 0; x8 +- r 0 aw2; x6 +- x8 0 aw2; x7 +- x6 dh2 0; x4 +- x9 0 bd; x5 +- x7 0 bd2',
    ['M l b L l bd A bd bd cd2 cd4 L x4 t A bd bd 3cd4 cd4 L x9 y4 L r y4 L x8 y5 L x6 y4 L x7 y4 L x7 x3 A bd2 bd2 0 -5400000 L x3 th A bd2 bd2 3cd4 -5400000 L th b Z'],
  ],
  leftArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=64977',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; a3 pin 0 adj3 100000; q2 */ a3 ss w; maxAdj4 +- 100000 0 q2; a4 pin 0 adj4 maxAdj4; dy1 */ ss a2 100000; dy2 */ ss a1 200000; y1 +- vc 0 dy1; y2 +- vc 0 dy2; y3 +- vc dy2 0; y4 +- vc dy1 0; x1 */ ss a3 100000; dx2 */ w a4 100000; x2 +- r 0 dx2; x3 +/ x2 r 2',
    [poly('l vc, x1 y1, x1 y2, x2 y2, x2 t, r t, r b, x2 b, x2 y3, x1 y3, x1 y4')],
    'x2 t r b',
  ],
  rightArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=64977',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; a3 pin 0 adj3 100000; q2 */ a3 ss w; maxAdj4 +- 100000 0 q2; a4 pin 0 adj4 maxAdj4; dy1 */ ss a2 100000; dy2 */ ss a1 200000; y1 +- vc 0 dy1; y2 +- vc 0 dy2; y3 +- vc dy2 0; y4 +- vc dy1 0; dx3 */ ss a3 100000; x3 +- r 0 dx3; x2 */ w a4 100000',
    [poly('l t, x2 t, x2 y2, x3 y2, x3 y1, r vc, x3 y4, x3 y3, x2 y3, x2 b, l b')],
    'l t x2 b',
  ],
  upArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=64977',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; a3 pin 0 adj3 100000; q2 */ a3 ss h; maxAdj4 +- 100000 0 q2; a4 pin 0 adj4 maxAdj4; dx1 */ ss a2 100000; dx2 */ ss a1 200000; x1 +- hc 0 dx1; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- hc dx1 0; y1 */ ss a3 100000; dy2 */ h a4 100000; y2 +- b 0 dy2',
    [poly('l y2, x2 y2, x2 y1, x1 y1, hc t, x4 y1, x3 y1, x3 y2, r y2, r b, l b')],
    'l y2 r b',
  ],
  downArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=64977',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; a3 pin 0 adj3 100000; q2 */ a3 ss h; maxAdj4 +- 100000 0 q2; a4 pin 0 adj4 maxAdj4; dx1 */ ss a2 100000; dx2 */ ss a1 200000; x1 +- hc 0 dx1; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- hc dx1 0; dy3 */ ss a3 100000; y3 +- b 0 dy3; y2 */ h a4 100000',
    [poly('l t, r t, r y2, x3 y2, x3 y3, x4 y3, hc b, x1 y3, x2 y3, x2 y2, l y2')],
    'l t r y2',
  ],
  leftRightArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=48123',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; x1 */ ss adj3 100000; dy1 */ ss a2 100000; dy2 */ ss a1 200000; y1 +- vc 0 dy1; y2 +- vc 0 dy2; y3 +- vc dy2 0; y4 +- vc dy1 0; dx2 */ w adj4 200000; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- r 0 x1',
    [poly('l vc, x1 y1, x1 y2, x2 y2, x2 t, x3 t, x3 y2, x4 y2, x4 y1, r vc, x4 y4, x4 y3, x3 y3, x3 b, x2 b, x2 y3, x1 y3, x1 y4')],
    'x2 t x3 b',
  ],
  upDownArrowCallout: [
    'adj1=25000 adj2=25000 adj3=25000 adj4=48123',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; y1 */ ss adj3 100000; dx1 */ ss a2 100000; dx2 */ ss a1 200000; x1 +- hc 0 dx1; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- hc dx1 0; dy */ h adj4 200000; y2 +- vc 0 dy; y3 +- vc dy 0; y4 +- b 0 y1',
    [poly('l y2, x2 y2, x2 y1, x1 y1, hc t, x4 y1, x3 y1, x3 y2, r y2, r y3, x3 y3, x3 y4, x4 y4, hc b, x1 y4, x2 y4, x2 y3, l y3')],
    'l y2 r y3',
  ],
  quadArrowCallout: [
    'adj1=18515 adj2=18515 adj3=18515 adj4=48123',
    'a2 pin 0 adj2 50000; maxAdj1 */ a2 2 1; a1 pin 0 adj1 maxAdj1; ah */ ss adj3 100000; dx2 */ ss a2 100000; dx3 */ ss a1 200000; x2 +- hc 0 dx2; x3 +- hc 0 dx3; x4 +- hc dx3 0; x5 +- hc dx2 0; x8 +- r 0 ah; dx */ w adj4 200000; x6 +- hc 0 dx; x7 +- hc dx 0; dy */ h adj4 200000; y1 +- vc 0 dy; y4 +- vc dy 0; y2 +- vc 0 dx2; y3 +- vc 0 dx3; y5 +- vc dx3 0; y6 +- vc dx2 0; y8 +- b 0 ah',
    [poly('l vc, ah y2, ah y3, x6 y3, x6 y1, x3 y1, x3 ah, x2 ah, hc t, x5 ah, x4 ah, x4 y1, x7 y1, x7 y3, x8 y3, x8 y2, r vc, x8 y6, x8 y5, x7 y5, x7 y4, x4 y4, x4 y8, x5 y8, hc b, x2 y8, x3 y8, x3 y4, x6 y4, x6 y5, ah y5, ah y6')],
    'x6 y1 x7 y4',
  ],
  curvedRightArrow: [
    'adj1=25000 adj2=50000 adj3=25000',
    'maxAdj2 */ 50000 h ss; a2 pin 0 adj2 maxAdj2; a1 pin 0 adj1 a2; th */ ss a1 100000; aw */ ss a2 100000; q1 +/ th aw 4; hR +- hd2 0 q1; q7 */ hR 2 1; q8 */ q7 q7 1; q9 */ th th 1; q10 +- q8 0 q9; q11 sqrt q10; idx */ q11 w q7; maxAdj3 */ 100000 idx ss; a3 pin 0 adj3 maxAdj3; ah */ ss a3 100000; y3 +- hR th 0; q2 */ w w 1; q3 */ ah ah 1; q4 +- q2 0 q3; q5 sqrt q4; dy */ q5 hR w; y5 +- hR dy 0; y7 +- y3 dy 0; q6 +- aw 0 th; dh */ q6 1 2; y4 +- y5 0 dh; y8 +- y7 dh 0; aw2 */ aw 1 2; y6 +- b 0 aw2; swAng at2 ah dy; mswAng +- 0 0 swAng; x1 +- r 0 ah; stAng +- cd2 0 swAng',
    [
      'ns M l hR A w hR cd2 mswAng L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR stAng swAng Z',
      'ns dl M r th A w hR 3cd4 -5400000 L l hR A w hR cd2 5400000 Z',
      'nf M l hR A w hR cd2 mswAng L x1 y4 L r y6 L x1 y8 L x1 y7 A w hR stAng swAng L l hR A w hR cd2 cd4 L r th A w hR 3cd4 -5400000',
    ],
  ],
  curvedLeftArrow: [
    'adj1=25000 adj2=50000 adj3=25000',
    'maxAdj2 */ 50000 h ss; a2 pin 0 adj2 maxAdj2; a1 pin 0 adj1 a2; th */ ss a1 100000; aw */ ss a2 100000; q1 +/ th aw 4; hR +- hd2 0 q1; q7 */ hR 2 1; q8 */ q7 q7 1; q9 */ th th 1; q10 +- q8 0 q9; q11 sqrt q10; idx */ q11 w q7; maxAdj3 */ 100000 idx ss; a3 pin 0 adj3 maxAdj3; ah */ ss a3 100000; y3 +- hR th 0; q2 */ w w 1; q3 */ ah ah 1; q4 +- q2 0 q3; q5 sqrt q4; dy */ q5 hR w; y5 +- hR dy 0; y7 +- y3 dy 0; q6 +- aw 0 th; dh */ q6 1 2; y4 +- y5 0 dh; y8 +- y7 dh 0; aw2 */ aw 1 2; y6 +- b 0 aw2; swAng at2 ah dy; mswAng +- 0 0 swAng; x1 +- l ah 0',
    [
      'ns M l y6 L x1 y4 L x1 y5 A w hR swAng mswAng L r y3 A w hR 0 swAng L x1 y8 Z',
      'ns dl M r y3 A w hR 0 -5400000 L l t A w hR 3cd4 cd4 Z',
      'nf M r y3 A w hR 0 -5400000 L l t A w hR 3cd4 cd4 L r y3 A w hR 0 swAng L x1 y8 L l y6 L x1 y4 L x1 y5 A w hR swAng mswAng',
    ],
  ],
  curvedUpArrow: [
    'adj1=25000 adj2=50000 adj3=25000',
    'maxAdj2 */ 50000 w ss; a2 pin 0 adj2 maxAdj2; a1 pin 0 adj1 a2; th */ ss a1 100000; aw */ ss a2 100000; q1 +/ th aw 4; wR +- wd2 0 q1; q7 */ wR 2 1; q8 */ q7 q7 1; q9 */ th th 1; q10 +- q8 0 q9; q11 sqrt q10; idy */ q11 h q7; maxAdj3 */ 100000 idy ss; a3 pin 0 adj3 maxAdj3; ah */ ss a3 100000; x3 +- wR th 0; q2 */ h h 1; q3 */ ah ah 1; q4 +- q2 0 q3; q5 sqrt q4; dx */ q5 wR h; x5 +- wR dx 0; x7 +- x3 dx 0; q6 +- aw 0 th; dh */ q6 1 2; x4 +- x5 0 dh; x8 +- x7 dh 0; aw2 */ aw 1 2; x6 +- r 0 aw2; ang at2 dx ah; y1 +- t ah 0; up +- cd4 0 ang; down +- ang 0 cd4',
    [
      'ns M x6 t L x8 y1 L x7 y1 A wR h ang up L wR b A wR h cd4 down L x4 y1 Z',
      'ns dl M l t A wR h cd2 -5400000 L x3 b A wR h cd4 cd4 Z',
      'nf M x6 t L x8 y1 L x7 y1 A wR h ang up L wR b A wR h cd4 cd4 L th t A wR h cd2 -5400000 M x6 t L x4 y1 L x5 y1 A wR h ang up',
    ],
  ],
  curvedDownArrow: [
    'adj1=25000 adj2=50000 adj3=25000',
    'maxAdj2 */ 50000 w ss; a2 pin 0 adj2 maxAdj2; a1 pin 0 adj1 a2; th */ ss a1 100000; aw */ ss a2 100000; q1 +/ th aw 4; wR +- wd2 0 q1; q7 */ wR 2 1; q8 */ q7 q7 1; q9 */ th th 1; q10 +- q8 0 q9; q11 sqrt q10; idy */ q11 h q7; maxAdj3 */ 100000 idy ss; a3 pin 0 adj3 maxAdj3; ah */ ss a3 100000; x3 +- wR th 0; q2 */ h h 1; q3 */ ah ah 1; q4 +- q2 0 q3; q5 sqrt q4; dx */ q5 wR h; x5 +- wR dx 0; x7 +- x3 dx 0; q6 +- aw 0 th; dh */ q6 1 2; x4 +- x5 0 dh; x8 +- x7 dh 0; aw2 */ aw 1 2; x6 +- r 0 aw2; ang at2 dx ah; y1 +- b 0 ah; from +- 21600000 0 ang; up +- cd4 0 ang; down +- ang 0 cd4',
    [
      'ns M x6 b L x4 y1 L x5 y1 A wR h from down L x3 t A wR h 3cd4 up L x8 y1 Z',
      'ns dl M l b A wR h cd2 cd4 L x3 t A wR h 3cd4 -5400000 Z',
      'nf M l b A wR h cd2 cd4 L x3 t A wR h 3cd4 up L x8 y1 L x6 b L x4 y1 L x5 y1 A wR h from down M x3 t A wR h 3cd4 -5400000',
    ],
  ],
  swooshArrow: [
    '',
    'xa */ w 17 20; y1 */ h 1 8; y2 */ h 2 9; xb */ w 9 10; y4 */ h 1 2; xc */ w 5 6; y3 */ h 7 20',
    ['M l b Q wd6 hd3 xa y1 L xa t L r y2 L xb y4 L xc y3 Q wd4 hd2 l b Z'],
  ],
  circularArrow: circular(1, false),
  leftCircularArrow: circular(-1, false),
  leftRightCircularArrow: circular(1, true),
  cube: [
    'adj=25000',
    'a pin 0 adj 100000; y1 */ ss a 100000; x4 +- r 0 y1; y4 +- b 0 y1; x2 +/ y1 r 2',
    [
      'ns M l y1 L x4 y1 L x4 b L l b Z',
      'ns dl M x4 y1 L r t L r y4 L x4 b Z',
      'ns ll M l y1 L y1 t L r t L x4 y1 Z',
      'nf M l y1 L y1 t L r t L r y4 L x4 b L l b Z M l y1 L x4 y1 L r t M x4 y1 L x4 b',
    ],
    'l y1 x4 b',
  ],
  can: [
    'adj=25000',
    'maxAdj */ 50000 h ss; a pin 0 adj maxAdj; y1 */ ss a 200000; y2 +- y1 y1 0; y3 +- b 0 y1',
    [
      'ns M l y1 A wd2 y1 cd2 -10800000 L r y3 A wd2 y1 0 cd2 Z',
      'ns ll M l y1 A wd2 y1 cd2 21600000 Z',
      'nf M r y1 A wd2 y1 0 cd2 A wd2 y1 cd2 cd2 L r y3 A wd2 y1 0 cd2 L l y1',
    ],
    'l y2 r y3',
  ],
  lightningBolt: fixed('8472 0, 12860 6080, 11050 6797, 16577 12007, 14767 12877, 21600 21600, 10012 14915, 12222 13987, 5022 9705, 7602 8382, 0 3890', [], 'x8757 y7437 x13917 y14277'),
  heart: [
    '',
    'dx1 */ w 49 48; dx2 */ w 10 48; x1 +- hc 0 dx1; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- hc dx1 0; y1 +- t 0 hd3; il */ w 1 6; ir */ w 5 6; ib */ h 2 3',
    ['M hc hd4 C x3 y1 x4 hd4 hc b C x1 hd4 x2 y1 hc hd4 Z'],
    'il hd4 ir ib',
  ],
  frame: [
    'adj1=12500',
    'a1 pin 0 adj1 50000; x1 */ ss a1 100000; x4 +- r 0 x1; y4 +- b 0 x1',
    [`${RECT} M x1 x1 L x1 y4 L x4 y4 L x4 x1 Z`],
    'x1 x1 x4 y4',
  ],
  halfFrame: [
    'adj1=33333 adj2=33333',
    'maxAdj2 */ 100000 w ss; a2 pin 0 adj2 maxAdj2; x1 */ ss a2 100000; g1 */ h x1 w; g2 +- h 0 g1; maxAdj1 */ 100000 g2 ss; a1 pin 0 adj1 maxAdj1; y1 */ ss a1 100000; dx2 */ y1 w h; x2 +- r 0 dx2; dy2 */ x1 h w; y2 +- b 0 dy2',
    [poly('l t, r t, x2 y1, x1 y1, x1 y2, l b')],
  ],
  corner: [
    'adj1=50000 adj2=50000',
    'maxAdj1 */ 100000 h ss; maxAdj2 */ 100000 w ss; a1 pin 0 adj1 maxAdj1; a2 pin 0 adj2 maxAdj2; x1 */ ss a2 100000; dy1 */ ss a1 100000; y1 +- b 0 dy1',
    [poly('l t, x1 t, x1 y1, r y1, r b, l b')],
  ],
  diagStripe: ['adj=50000', 'a pin 0 adj 100000; x2 */ w a 100000; y2 */ h a 100000', [poly('l y2, x2 t, r t, l b')]],
  foldedCorner: [
    'adj=16667',
    'a pin 0 adj 50000; dy2 */ ss a 100000; dy1 */ dy2 1 5; x1 +- r 0 dy2; x2 +- x1 dy1 0; y2 +- b 0 dy2; y1 +- y2 dy1 0',
    ['ns M l t L r t L r y2 L x1 b L l b Z', 'ns dl M x1 b L x2 y1 L r y2 Z', 'nf M x1 b L x2 y1 L r y2 L x1 b L l b L l t L r t L r y2'],
    'l t r y2',
  ],
  bevel: [
    'adj=12500',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1',
    [
      'ns M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z',
      'ns ll M l t L r t L x2 x1 L x1 x1 Z',
      'ns dk M l b L x1 y2 L x2 y2 L r b Z',
      'ns lt M l t L x1 x1 L x1 y2 L l b Z',
      'ns dl M r t L r b L x2 y2 L x2 x1 Z',
      `nf ${RECT} M x1 x1 L x2 x1 L x2 y2 L x1 y2 Z M l t L x1 x1 M l b L x1 y2 M r t L x2 x1 M r b L x2 y2`,
    ],
    'x1 x1 x2 y2',
  ],
  leftBracket: bracket(true),
  rightBracket: bracket(false),
  leftBrace: brace(true),
  rightBrace: brace(false),
  bracketPair: [
    'adj=16667',
    'a pin 0 adj 50000; x1 */ ss a 100000; x2 +- r 0 x1; y2 +- b 0 x1; il */ x1 29289 100000; ir +- r 0 il; ib +- b 0 il',
    [
      'ns M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z',
      'nf M x1 b A x1 x1 cd4 cd4 L l x1 A x1 x1 cd2 cd4 M x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4',
    ],
    'il il ir ib',
  ],
  bracePair: [
    'adj=8333',
    'a pin 0 adj 25000; x1 */ ss a 100000; x2 */ ss a 50000; x3 +- r 0 x2; x4 +- r 0 x1; y2 +- vc 0 x1; y3 +- vc x1 0; y4 +- b 0 x1; il */ x1 29289 100000; il2 +- x1 il 0; ir +- r 0 il2; ib +- b 0 il2',
    [
      'ns M x2 b A x1 x1 cd4 cd4 L x1 y3 A x1 x1 0 -5400000 A x1 x1 cd4 -5400000 L x1 x1 A x1 x1 cd2 cd4 L x3 t A x1 x1 3cd4 cd4 L x4 y2 A x1 x1 cd2 -5400000 A x1 x1 3cd4 -5400000 L x4 y4 A x1 x1 0 cd4 Z',
      'nf M x2 b A x1 x1 cd4 cd4 L x1 y3 A x1 x1 0 -5400000 A x1 x1 cd4 -5400000 L x1 x1 A x1 x1 cd2 cd4 M x3 t A x1 x1 3cd4 cd4 L x4 y2 A x1 x1 cd2 -5400000 A x1 x1 3cd4 -5400000 L x4 y4 A x1 x1 0 cd4',
    ],
    'il2 il2 ir ib',
  ],
  sun: (() => {
    // Discul și opt raze.
    const rays: string[] = [];
    const gd = ['a pin 12500 adj 46875', 'g0 +- 50000 0 a', 'g1 */ g0 30274 32768', 'g2 */ g0 12540 32768', 'g5 */ w a 100000', 'g6 */ h a 100000', 'rx +- wd2 0 g5', 'ry +- hd2 0 g6', 'ix */ rx 9598 10000', 'iy */ ry 9598 10000'];
    for (let i = 0; i < 8; i++) {
      const ang = i * 2700000;
      gd.push(`tx${i} cos wd2 ${ang}`, `ty${i} sin hd2 ${ang}`, `ax${i} cos wd32 ${ang}`);
      gd.push(`bx${i} cos ix ${ang - 900000}`, `by${i} sin iy ${ang - 900000}`, `cx${i} cos ix ${ang + 900000}`, `cy${i} sin iy ${ang + 900000}`);
      gd.push(`Tx${i} +- hc tx${i} 0`, `Ty${i} +- vc ty${i} 0`, `Bx${i} +- hc bx${i} 0`, `By${i} +- vc by${i} 0`, `Cx${i} +- hc cx${i} 0`, `Cy${i} +- vc cy${i} 0`);
      rays.push(`M Tx${i} Ty${i} L Cx${i} Cy${i} L Bx${i} By${i} Z`);
    }
    gd.push('rxi */ rx 8200 10000', 'ryi */ ry 8200 10000', 'x0 +- hc 0 rxi');
    return ['adj=25000', gd.join(';'), [`${rays.join(' ')} M x0 vc A rxi ryi cd2 21600000 Z`]] as Spec;
  })(),
  moon: ['adj=50000', 'a pin 0 adj 87500; g0 */ ss a 100000; g0w */ g0 w ss; in +- w 0 g0w; sweep +- 0 cd2 0', ['M r b A w hd2 cd4 cd2 C in vc in vc r b Z']],
  smileyFace: [
    'adj=4653',
    'a pin -4653 adj 4653; x1 */ w 4969 21699; x2 */ w 6215 21600; x3 */ w 13135 21600; x4 */ w 16640 21600; y1 */ h 7570 21600; y3 */ h 16515 21600; dy2 */ h a 100000; y2 +- y3 0 dy2; y4 +- y3 dy2 0; dy3 */ h a 50000; y5 +- y4 dy3 0; wR */ w 1125 21600; hR */ h 1125 21600; ' + INSCRIBED,
    [
      `ns ${ELLIPSE}`,
      'dl M x2 y1 A wR hR cd2 21600000 Z M x3 y1 A wR hR cd2 21600000 Z',
      'nf M x1 y2 Q hc y5 x4 y2',
      `nf ${ELLIPSE}`,
    ],
    'il it ir ib',
  ],
  irregularSeal1: fixed('10800 5800, 14522 0, 14155 5325, 18380 4457, 16702 7315, 21097 8137, 17607 10475, 21600 13290, 16837 12942, 18145 18095, 14020 14457, 13247 19737, 10532 14935, 8485 21600, 7715 15627, 4762 17617, 5667 13937, 135 14587, 3722 11775, 0 8615, 4627 7617, 370 2295, 7312 6320, 8352 2295', [], 'x4627 y6320 x16702 y13937'),
  irregularSeal2: fixed('11462 4342, 14790 0, 14525 5777, 18007 3172, 16380 6532, 21600 6645, 16985 9402, 18270 11290, 16380 12310, 18877 15632, 14640 14350, 14942 17370, 12180 15935, 11612 18842, 9872 17370, 8700 19712, 7527 18125, 4917 21600, 4805 18240, 1285 17825, 3330 15370, 0 12877, 3935 11592, 1172 8270, 5372 7817, 4502 3625, 8550 6382, 9722 1887', [], 'x5372 y6382 x14640 y15935'),
  wave: [
    'adj1=12500 adj2=0',
    'a1 pin 0 adj1 20000; a2 pin -10000 adj2 10000; y1 */ h a1 100000; dy2 */ y1 10 3; y2 +- y1 0 dy2; y3 +- y1 dy2 0; y4 +- b 0 y1; y5 +- y4 0 dy2; y6 +- y4 dy2 0; of2 */ w a2 50000; x1 abs of2; dx2 ?: of2 0 of2; x2 +- l 0 dx2; dx5 ?: of2 of2 0; x5 +- r 0 dx5; dx3 +/ dx2 x5 3; x3 +- x2 dx3 0; x4 +/ x3 x5 2; x6 +- l dx5 0; x10 +- r dx2 0; x7 +- x6 dx3 0; x8 +/ x7 x10 2; il max x2 x6; ir min x5 x10; it */ h a1 50000; ib +- b 0 it',
    ['M x2 y1 C x3 y2 x4 y3 x5 y1 L x10 y4 C x8 y6 x7 y5 x6 y4 Z'],
    'il it ir ib',
  ],
  doubleWave: [
    'adj1=6250 adj2=0',
    'a1 pin 0 adj1 12500; y1 */ h a1 100000; dy2 */ y1 10 3; y2 +- y1 0 dy2; y3 +- y1 dy2 0; y4 +- b 0 y1; y5 +- y4 0 dy2; y6 +- y4 dy2 0; x1 */ w 1 6; x2 */ w 1 3; x3 */ w 2 3; x4 */ w 5 6; it */ h a1 50000; ib +- b 0 it',
    ['M l y1 C x1 y2 x2 y3 hc y1 C x3 y2 x4 y3 r y1 L r y4 C x4 y6 x3 y5 hc y4 C x2 y6 x1 y5 l y4 Z'],
    'l it r ib',
  ],
  verticalScroll: [
    'adj=12500',
    'a pin 0 adj 25000; ch */ ss a 100000; ch2 */ ch 1 2; ch4 */ ch 1 4; x3 +- ch ch2 0; x4 +- ch ch 0; x6 +- r 0 ch; x7 +- r 0 ch2; y3 +- b 0 ch; y4 +- b 0 ch2',
    [
      'ns M ch2 b A ch2 ch2 cd4 -5400000 L ch2 y4 L ch y4 L ch ch2 A ch2 ch2 cd2 cd4 L x7 t A ch2 ch2 3cd4 cd2 L x6 ch L x6 y3 A ch2 ch2 0 cd4 Z',
      'ns dl M x4 ch2 A ch2 ch2 0 cd4 A ch4 ch4 cd4 cd2 Z M ch y4 A ch2 ch2 0 cd4 A ch4 ch4 cd4 -10800000 Z',
      'nf M ch y3 L ch ch2 A ch2 ch2 cd2 cd4 L x7 t A ch2 ch2 3cd4 cd2 L x6 ch L x6 y3 A ch2 ch2 0 cd4 L ch2 b A ch2 ch2 cd4 cd2 Z M x3 t A ch2 ch2 3cd4 cd2 A ch4 ch4 cd4 cd2 L x4 ch2 M x6 ch L x3 ch M ch2 y3 A ch4 ch4 3cd4 cd2 L ch y4 M ch2 b A ch2 ch2 cd4 -5400000 L ch y3',
    ],
    'ch ch x6 y4',
  ],
  horizontalScroll: [
    'adj=12500',
    'a pin 0 adj 25000; ch */ ss a 100000; ch2 */ ch 1 2; ch4 */ ch 1 4; y3 +- ch ch2 0; y4 +- ch ch 0; y6 +- b 0 ch; y7 +- b 0 ch2; x3 +- r 0 ch; x4 +- r 0 ch2',
    [
      'ns M r ch2 A ch2 ch2 0 cd4 L x4 ch L x4 y6 A ch2 ch2 0 cd4 L ch y6 L ch y7 A ch2 ch2 0 cd2 L l y3 A ch2 ch2 cd2 cd4 L x3 ch L x3 ch2 A ch2 ch2 cd2 cd2 Z',
      'ns dl M ch2 y4 A ch2 ch2 cd4 -5400000 A ch4 ch4 0 -10800000 Z M x3 ch A ch2 ch2 cd4 -5400000 A ch4 ch4 3cd4 cd2 Z',
      'nf M l y3 A ch2 ch2 cd2 cd4 L x3 ch L x3 ch2 A ch2 ch2 cd2 cd2 L r y6 A ch2 ch2 0 cd4 L ch y6 L ch y7 A ch2 ch2 0 cd2 Z M x3 ch L x4 ch A ch2 ch2 cd4 -5400000 M ch y6 L ch y3 A ch4 ch4 0 cd2 A ch2 ch2 cd2 -10800000',
    ],
    'ch ch x4 y6',
  ],
  wedgeRectCallout: [
    'adj1=-20833 adj2=62500',
    'dxPos */ w adj1 100000; dyPos */ h adj2 100000; xPos +- hc dxPos 0; yPos +- vc dyPos 0; dq */ dxPos h w; adq abs dq; ady abs dyPos; dz +- ady 0 adq; xg1 ?: dxPos 7 2; xg2 ?: dxPos 10 5; x1 */ w xg1 12; x2 */ w xg2 12; yg1 ?: dyPos 7 2; yg2 ?: dyPos 10 5; y1 */ h yg1 12; y2 */ h yg2 12; t1 ?: dxPos l xPos; xl ?: dz l t1; t2 ?: dyPos x1 xPos; xt ?: dz t2 x1; t3 ?: dxPos xPos r; xr ?: dz r t3; t4 ?: dyPos xPos x1; xb ?: dz t4 x1; t5 ?: dxPos y1 yPos; yl ?: dz y1 t5; t6 ?: dyPos t yPos; yt ?: dz t6 t; t7 ?: dxPos yPos y1; yr ?: dz y1 t7; t8 ?: dyPos yPos b; yb ?: dz t8 b',
    [poly('l t, x1 t, xt yt, x2 t, r t, r y1, xr yr, r y2, r b, x2 b, xb yb, x1 b, l b, l y2, xl yl, l y1')],
  ],
  wedgeRoundRectCallout: [
    'adj1=-20833 adj2=62500 adj3=16667',
    'dxPos */ w adj1 100000; dyPos */ h adj2 100000; xPos +- hc dxPos 0; yPos +- vc dyPos 0; dq */ dxPos h w; adq abs dq; ady abs dyPos; dz +- ady 0 adq; xg1 ?: dxPos 7 2; xg2 ?: dxPos 10 5; x1 */ w xg1 12; x2 */ w xg2 12; yg1 ?: dyPos 7 2; yg2 ?: dyPos 10 5; y1 */ h yg1 12; y2 */ h yg2 12; t1 ?: dxPos l xPos; xl ?: dz l t1; t2 ?: dyPos x1 xPos; xt ?: dz t2 x1; t3 ?: dxPos xPos r; xr ?: dz r t3; t4 ?: dyPos xPos x1; xb ?: dz t4 x1; t5 ?: dxPos y1 yPos; yl ?: dz y1 t5; t6 ?: dyPos t yPos; yt ?: dz t6 t; t7 ?: dxPos yPos y1; yr ?: dz y1 t7; t8 ?: dyPos yPos b; yb ?: dz t8 b; u1 */ ss adj3 100000; u2 +- r 0 u1; v2 +- b 0 u1; il */ u1 29289 100000; ir +- r 0 il; ib +- b 0 il',
    ['M l u1 A u1 u1 cd2 cd4 L x1 t L xt yt L x2 t L u2 t A u1 u1 3cd4 cd4 L r y1 L xr yr L r y2 L r v2 A u1 u1 0 cd4 L x2 b L xb yb L x1 b L u1 b A u1 u1 cd4 cd4 L l y2 L xl yl L l y1 Z'],
    'il il ir ib',
  ],
  wedgeEllipseCallout: [
    'adj1=-20833 adj2=62500',
    'dxPos */ w adj1 100000; dyPos */ h adj2 100000; xPos +- hc dxPos 0; yPos +- vc dyPos 0; sdx */ dxPos h 1; sdy */ dyPos w 1; pang at2 sdx sdy; stAng +- pang 660000 0; enAng +- pang 0 660000; dx1 cos wd2 stAng; dy1 sin hd2 stAng; x1 +- hc dx1 0; y1 +- vc dy1 0; dx2 cos wd2 enAng; dy2 sin hd2 enAng; x2 +- hc dx2 0; y2 +- vc dy2 0; stAng1 at2 dx1 dy1; enAng1 at2 dx2 dy2; swAng1 +- enAng1 0 stAng1; swAng2 +- swAng1 21600000 0; swAng ?: swAng1 swAng1 swAng2; ' + INSCRIBED,
    ['M xPos yPos L x1 y1 A wd2 hd2 stAng1 swAng Z'],
    'il it ir ib',
  ],
  cloud: ['', '', []],
  cloudCallout: ['', '', []],
  borderCallout1: callout(2, false, true, 'adj1=18750 adj2=-8333 adj3=112500 adj4=-38333'),
  borderCallout2: callout(3, false, true, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=112500 adj6=-46667'),
  borderCallout3: callout(4, false, true, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=100000 adj6=-16667 adj7=112963 adj8=-8333'),
  callout1: callout(2, false, false, 'adj1=18750 adj2=-8333 adj3=112500 adj4=-38333'),
  callout2: callout(3, false, false, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=112500 adj6=-46667'),
  callout3: callout(4, false, false, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=100000 adj6=-16667 adj7=112963 adj8=-8333'),
  accentCallout1: callout(2, true, false, 'adj1=18750 adj2=-8333 adj3=112500 adj4=-38333'),
  accentCallout2: callout(3, true, false, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=112500 adj6=-46667'),
  accentCallout3: callout(4, true, false, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=100000 adj6=-16667 adj7=112963 adj8=-8333'),
  accentBorderCallout1: callout(2, true, true, 'adj1=18750 adj2=-8333 adj3=112500 adj4=-38333'),
  accentBorderCallout2: callout(3, true, true, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=112500 adj6=-46667'),
  accentBorderCallout3: callout(4, true, true, 'adj1=18750 adj2=-8333 adj3=18750 adj4=-16667 adj5=100000 adj6=-16667 adj7=112963 adj8=-8333'),
  ribbon: [
    'adj1=16667 adj2=50000',
    'a1 pin 0 adj1 33333; a2 pin 25000 adj2 75000; x10 +- r 0 wd8; dx2 */ w a2 200000; x2 +- hc 0 dx2; x9 +- hc dx2 0; x3 +- x2 wd32 0; x8 +- x9 0 wd32; x5 +- x2 wd8 0; x6 +- x9 0 wd8; x4 +- x5 0 wd32; x7 +- x6 wd32 0; y1 */ h a1 200000; y2 */ h a1 100000; y4 +- b 0 y2; y3 */ y4 1 2; hR */ h a1 400000; y5 +- b 0 hR; y6 +- y2 0 hR',
    [
      'ns M l t L x4 t A wd32 hR 3cd4 cd2 L x3 y1 A wd32 hR 3cd4 -10800000 L x8 y2 A wd32 hR cd4 -10800000 L x7 y1 A wd32 hR cd4 cd2 L r t L x10 y3 L r y4 L x9 y4 L x9 y5 A wd32 hR 0 cd4 L x3 b A wd32 hR cd4 cd4 L x2 y4 L l y4 L wd8 y3 Z',
      'ns dl M x5 hR A wd32 hR 0 cd4 L x3 y1 A wd32 hR 3cd4 -10800000 L x5 y2 Z M x6 hR A wd32 hR cd2 -5400000 L x8 y1 A wd32 hR 3cd4 cd2 L x6 y2 Z',
      'nf M l t L x4 t A wd32 hR 3cd4 cd2 L x3 y1 A wd32 hR 3cd4 -10800000 L x8 y2 A wd32 hR cd4 -10800000 L x7 y1 A wd32 hR cd4 cd2 L r t L x10 y3 L r y4 L x9 y4 L x9 y5 A wd32 hR 0 cd4 L x3 b A wd32 hR cd4 cd4 L x2 y4 L l y4 L wd8 y3 Z M x5 hR L x5 y2 M x6 y2 L x6 hR M x2 y4 L x2 y6 M x9 y6 L x9 y4',
    ],
    'x2 y2 x9 b',
  ],
  ribbon2: [
    'adj1=16667 adj2=50000',
    'a1 pin 0 adj1 33333; a2 pin 25000 adj2 75000; x10 +- r 0 wd8; dx2 */ w a2 200000; x2 +- hc 0 dx2; x9 +- hc dx2 0; x3 +- x2 wd32 0; x8 +- x9 0 wd32; x5 +- x2 wd8 0; x6 +- x9 0 wd8; x4 +- x5 0 wd32; x7 +- x6 wd32 0; dy1 */ h a1 200000; y1 +- b 0 dy1; dy2 */ h a1 100000; y2 +- b 0 dy2; y4 val dy2; y3 +/ y4 b 2; hR */ h a1 400000; y5 val hR; y6 +- b 0 hR',
    [
      'ns M l b L x4 b A wd32 hR cd4 -10800000 L x3 y1 A wd32 hR cd4 cd2 L x8 y2 A wd32 hR 3cd4 cd2 L x7 y1 A wd32 hR 3cd4 -10800000 L r b L x10 y3 L r y4 L x9 y4 L x9 y5 A wd32 hR 0 -5400000 L x3 t A wd32 hR 3cd4 -5400000 L x2 y4 L l y4 L wd8 y3 Z',
      'ns dl M x5 y6 A wd32 hR 0 -5400000 L x3 y1 A wd32 hR cd4 cd2 L x5 y2 Z M x6 y6 A wd32 hR cd2 cd4 L x8 y1 A wd32 hR cd4 -10800000 L x6 y2 Z',
      'nf M l b L x4 b A wd32 hR cd4 -10800000 L x3 y1 A wd32 hR cd4 cd2 L x8 y2 A wd32 hR 3cd4 cd2 L x7 y1 A wd32 hR 3cd4 -10800000 L r b L x10 y3 L r y4 L x9 y4 L x9 y5 A wd32 hR 0 -5400000 L x3 t A wd32 hR 3cd4 -5400000 L x2 y4 L l y4 L wd8 y3 Z M x5 y2 L x5 y6 M x6 y6 L x6 y2',
    ],
    'x2 t x9 y2',
  ],
  ellipseRibbon2: curvedRibbon(false),
  ellipseRibbon: curvedRibbon(true),
  leftRightRibbon: ['', 'x1 */ w 1 5; x2 */ w 4 5; y1 */ h 1 6; y2 */ h 5 6; y3 */ h 1 3; y4 */ h 2 3', [poly('l y3, x1 t, x1 y1, hc y1, hc y3, x2 y3, x2 y1, r y4, x2 b, x2 y2, hc y2, hc y4, x1 y4, x1 b')]],
  funnel: ['', 'y1 */ h 1 5; x1 */ w 3 8; x2 */ w 5 8; y2 */ h 4 5', ['M l y1 A wd2 y1 cd2 cd2 L x2 y2 Q hc b x1 y2 Z', 'nf M l y1 A wd2 y1 cd2 -10800000']],
  gear6: (() => gear(6))(),
  gear9: (() => gear(9))(),
  mathPlus: [
    'adj1=23520',
    'a1 pin 0 adj1 73490; dx1 */ w 73490 200000; dy1 */ h 73490 200000; dx2 */ ss a1 200000; x1 +- hc 0 dx1; x2 +- hc 0 dx2; x3 +- hc dx2 0; x4 +- hc dx1 0; y1 +- vc 0 dy1; y2 +- vc 0 dx2; y3 +- vc dx2 0; y4 +- vc dy1 0',
    [poly('x1 y2, x2 y2, x2 y1, x3 y1, x3 y2, x4 y2, x4 y3, x3 y3, x3 y4, x2 y4, x2 y3, x1 y3')],
    'x1 y2 x4 y3',
  ],
  mathMinus: [
    'adj1=23520',
    'a1 pin 0 adj1 100000; dy1 */ h a1 200000; dx1 */ w 73490 200000; y1 +- vc 0 dy1; y2 +- vc dy1 0; x1 +- hc 0 dx1; x2 +- hc dx1 0',
    [poly('x1 y1, x2 y1, x2 y2, x1 y2')],
    'x1 y1 x2 y2',
  ],
  mathMultiply: [
    'adj1=23520',
    'a1 pin 0 adj1 51965; th */ ss a1 100000; a at2 w h; sa sin 1 a; ca cos 1 a; dl mod w h 0; rw */ dl 51965 100000; lM +- dl 0 rw; xM */ ca lM 2; yM */ sa lM 2; dxAM */ sa th 2; dyAM */ ca th 2; xA +- xM 0 dxAM; yA +- yM dyAM 0; xB +- xM dxAM 0; yB +- yM 0 dyAM; xBC +- hc 0 xB; yBC */ xBC sa ca; yC +- yBC yB 0; xD +- r 0 xB; xE +- r 0 xA; yFE +- vc 0 yA; xFE */ yFE ca sa; xF +- xE 0 xFE; xL +- xA xFE 0; yG +- b 0 yA; yH +- b 0 yB; yI +- b 0 yC',
    [poly('xA yA, xB yB, hc yC, xD yB, xE yA, xF vc, xE yG, xD yH, hc yI, xB yH, xA yG, xL vc')],
  ],
  mathDivide: [
    'adj1=23520 adj2=5880 adj3=11760',
    'a1 pin 1000 adj1 36745; ma1 +- 0 0 a1; ma3h +/ 73490 ma1 4; ma3w */ 36745 w h; maxAdj3 min ma3h ma3w; a3 pin 1000 adj3 maxAdj3; m4a3 */ -4 a3 1; maxAdj2 +- 73490 m4a3 a1; a2 pin 0 adj2 maxAdj2; dy1 */ h a1 200000; yg */ h a2 100000; rad */ h a3 100000; dx1 */ w 73490 200000; y3 +- vc 0 dy1; y4 +- vc dy1 0; a9 +- yg rad 0; y2 +- y3 0 a9; y1 +- y2 0 rad; y5 +- b 0 y1; x1 +- hc 0 dx1; x3 +- hc dx1 0',
    ['M hc y1 A rad rad 3cd4 21600000 Z M hc y5 A rad rad cd4 21600000 Z M x1 y3 L x3 y3 L x3 y4 L x1 y4 Z'],
    'x1 y3 x3 y4',
  ],
  mathEqual: [
    'adj1=23520 adj2=11760',
    'a1 pin 0 adj1 36745; 2a1 */ a1 2 1; mAdj2 +- 100000 0 2a1; a2 pin 0 adj2 mAdj2; dy1 */ h a1 100000; dy2 */ h a2 200000; dx1 */ w 73490 200000; y2 +- vc 0 dy2; y3 +- vc dy2 0; y1 +- y2 0 dy1; y4 +- y3 dy1 0; x1 +- hc 0 dx1; x2 +- hc dx1 0',
    [`${poly('x1 y1, x2 y1, x2 y2, x1 y2')} ${poly('x1 y3, x2 y3, x2 y4, x1 y4')}`],
    'x1 y1 x2 y4',
  ],
  mathNotEqual: [
    'adj1=23520 adj2=6600000 adj3=11760',
    'a1 pin 0 adj1 50000; crAng pin 4200000 adj2 6600000; 2a1 */ a1 2 1; mAdj3 +- 100000 0 2a1; a3 pin 0 adj3 mAdj3; dy1 */ h a1 100000; dy2 */ h a3 200000; dx1 */ w 73490 200000; x1 +- hc 0 dx1; x8 +- hc dx1 0; y2 +- vc 0 dy2; y3 +- vc dy2 0; y1 +- y2 0 dy1; y4 +- y3 dy1 0; sw */ ss a1 100000; sx */ h 1 6; s1 +- hc sx 0; s2 +- hc 0 sx; s3 +- s1 sw 0; s4 +- s2 sw 0',
    [poly('x1 y1, x8 y1, x8 y2, x1 y2'), poly('x1 y3, x8 y3, x8 y4, x1 y4'), poly('s1 t, s3 t, s4 b, s2 b')],
  ],
  cornerTabs: ['', 'dx */ ss 1 8; x2 +- r 0 dx; y2 +- b 0 dx', [poly('l t, dx t, l dx'), poly('x2 t, r t, r dx'), poly('r y2, r b, x2 b'), poly('l y2, dx b, l b')]],
  squareTabs: ['', 'dx */ ss 1 8; x2 +- r 0 dx; y2 +- b 0 dx', ['M l t L dx t L dx dx L l dx Z', 'M x2 t L r t L r dx L x2 dx Z', 'M l y2 L dx y2 L dx b L l b Z', 'M x2 y2 L r y2 L r b L x2 b Z']],
  plaqueTabs: ['', 'dx */ ss 1 8; x2 +- r 0 dx; y2 +- b 0 dx', ['M l t L dx t A dx dx 0 cd4 Z', 'M r t L r dx A dx dx cd4 cd4 Z', 'M r b L x2 b A dx dx cd2 cd4 Z', 'M l b L l y2 A dx dx 3cd4 cd4 Z']],
  chartX: ['', '', ['ns ' + RECT, 'nf M l t L r b M l b L r t']],
  chartPlus: ['', '', ['ns ' + RECT, 'nf M hc t L hc b M l vc L r vc']],
  chartStar: ['', '', ['ns ' + RECT, 'nf M l t L r b M l b L r t M hc t L hc b']],

  flowChartProcess: ['', '', [RECT]],
  flowChartAlternateProcess: [
    '',
    'x1 */ ss 1 6; x2 +- r 0 x1; y2 +- b 0 x1; il */ x1 29289 100000; ir +- r 0 il; ib +- b 0 il',
    ['M l x1 A x1 x1 cd2 cd4 L x2 t A x1 x1 3cd4 cd4 L r y2 A x1 x1 0 cd4 L x1 b A x1 x1 cd4 cd4 Z'],
    'il il ir ib',
  ],
  flowChartDecision: ['', 'ir */ w 3 4; ib */ h 3 4', [poly('l vc, hc t, r vc, hc b')], 'wd4 hd4 ir ib'],
  flowChartInputOutput: ['', 'x3 */ w 2 5; x4 */ w 3 5; x5 */ w 4 5; x6 */ w 9 10', [poly('l b, wd5 t, r t, x5 b')], 'wd5 t x5 b'],
  flowChartPredefinedProcess: ['', 'x2 */ w 7 8', [`ns ${RECT}`, 'nf M wd8 t L wd8 b M x2 t L x2 b', `nf ${RECT}`], 'wd8 t x2 b'],
  flowChartInternalStorage: ['', '', [`ns ${RECT}`, 'nf M wd8 t L wd8 b M l hd8 L r hd8', `nf ${RECT}`], 'wd8 hd8 r b'],
  flowChartDocument: ['', 'y1 */ h 17322 21600; y2 */ h 20172 21600', ['M l t L r t L r y1 C hc y1 hc b l y2 Z'], 'l t r y1'],
  flowChartMultidocument: fixed('0 3600, 1500 3600, 1500 1800, 3000 1800, 3000 0, 21600 0, 21600 14409, 20100 14409, 20100 16209, 18600 16209, 18600 20172, 9298 21600, 0 20172', [], 'x0 y3600 x18600 y17322'),
  flowChartTerminator: fixedCurve(FLOW_TERM, 'x1018 y3163 x20582 y18437'),
  flowChartPreparation: ['', 'x2 */ w 4 5', [poly('l vc, wd5 t, x2 t, r vc, x2 b, wd5 b')], 'wd5 t x2 b'],
  flowChartManualInput: ['', 'y1 */ h 1 5', [poly('l y1, r t, r b, l b')], 'l y1 r b'],
  flowChartManualOperation: ['', 'x3 */ w 4 5; x4 */ w 9 10', [poly('l t, r t, x3 b, wd5 b')], 'wd5 t x3 b'],
  flowChartConnector: ['', INSCRIBED, [ELLIPSE], 'il it ir ib'],
  flowChartOffpageConnector: ['', 'y1 */ h 4 5', [poly('l t, r t, r y1, hc b, l y1')], 'l t r y1'],
  flowChartPunchedCard: ['', '', [poly('l hd5, wd5 t, r t, r b, l b')], 'l hd5 r b'],
  flowChartPunchedTape: ['', 'y2 */ h 9 10; y3 */ h 4 5', ['M l hd10 A wd4 hd10 cd2 -10800000 A wd4 hd10 cd2 cd2 L r y2 A wd4 hd10 0 -10800000 A wd4 hd10 0 cd2 Z'], 'l hd5 r y3'],
  flowChartSummingJunction: ['', INSCRIBED, [`ns ${ELLIPSE}`, 'nf M il it L ir ib M ir it L il ib', `nf ${ELLIPSE}`], 'il it ir ib'],
  flowChartOr: ['', INSCRIBED, [`ns ${ELLIPSE}`, 'nf M hc t L hc b M l vc L r vc', `nf ${ELLIPSE}`], 'il it ir ib'],
  flowChartCollate: ['', 'ir */ w 3 4; ib */ h 3 4', [poly('l t, r t, hc vc, r b, l b, hc vc')], 'wd4 hd4 ir ib'],
  flowChartSort: ['', 'ir */ w 3 4; ib */ h 3 4', [`ns ${poly('l vc, hc t, r vc, hc b')}`, 'nf M l vc L r vc', `nf ${poly('l vc, hc t, r vc, hc b')}`], 'wd4 hd4 ir ib'],
  flowChartExtract: ['', 'x2 */ w 3 4', [poly('l b, hc t, r b')], 'wd4 vc x2 b'],
  flowChartMerge: ['', 'x2 */ w 3 4', [poly('l t, r t, hc b')], 'wd4 t x2 vc'],
  flowChartOfflineStorage: ['', 'x2 */ w 3 8; x3 */ w 5 8; y1 */ h 3 4', [`ns ${poly('l t, r t, hc b')}`, 'nf M x2 y1 L x3 y1', `nf ${poly('l t, r t, hc b')}`]],
  flowChartOnlineStorage: ['', 'x2 */ w 5 6', ['M wd6 t L r t A wd6 hd2 3cd4 -10800000 L wd6 b A wd6 hd2 cd4 cd2 Z'], 'wd6 t x2 b'],
  flowChartDelay: ['', INSCRIBED, ['M l t L hc t A wd2 hd2 3cd4 cd2 L l b Z'], 'l it ir ib'],
  flowChartMagneticTape: ['', INSCRIBED + '; ang1 at2 w h; y1 +- vc idy 0', ['M hc b A wd2 hd2 cd4 cd4 A wd2 hd2 cd2 cd4 A wd2 hd2 3cd4 cd4 A wd2 hd2 0 ang1 L r y1 L r b Z'], 'il it ir ib'],
  flowChartMagneticDisk: ['', 'y3 */ h 5 6', ['ns M l hd6 A wd2 hd6 cd2 cd2 L r y3 A wd2 hd6 0 cd2 Z', 'nf M r hd6 A wd2 hd6 0 cd2', 'nf M l hd6 A wd2 hd6 cd2 cd2 L r y3 A wd2 hd6 0 cd2 Z'], 'l hd3 r y3'],
  flowChartMagneticDrum: ['', 'x2 */ w 2 3; xe */ w 5 6', ['ns M wd6 t L xe t A wd6 hd2 3cd4 cd2 L wd6 b A wd6 hd2 cd4 cd2 Z', 'nf M xe b A wd6 hd2 cd4 cd2', 'nf M wd6 t L xe t A wd6 hd2 3cd4 cd2 L wd6 b A wd6 hd2 cd4 cd2 Z'], 'wd6 t x2 b'],
  flowChartDisplay: ['', 'x2 */ w 5 6', ['M l vc L wd6 t L x2 t A wd6 hd2 3cd4 cd2 L wd6 b Z'], 'wd6 t x2 b'],

  actionButtonBlank: button(''),
  actionButtonHome: button(
    [poly('hc g9, g12 vc, g11 vc'), `dl ${poly('xq vc, xr vc, xr g10, xq g10')}`, poly('h1 h3, h2 h3, h2 g10, h1 g10')],
    ' h1 +- hc 0 q4; h2 +- hc q4 0; h3 +- vc q1 0; q4 */ dx2 1 8;',
  ),
  actionButtonBackPrevious: button(poly('g11 vc, g12 g9, g12 g10')),
  actionButtonForwardNext: button(poly('g12 vc, g11 g10, g11 g9')),
  actionButtonBeginning: button(`${poly('xq vc, g12 g9, g12 g10')} M g11 g9 L xq g9 L xq g10 L g11 g10 Z`),
  actionButtonEnd: button(`${poly('xr vc, g11 g10, g11 g9')} M xr g9 L g12 g9 L g12 g10 L xr g10 Z`),
  actionButtonReturn: button(poly('g12 yq, xr g9, hc yq, xr yq, xr vc, hc yr, xq vc, xq yq, g11 yq, g11 vc, hc g10, g12 vc')),
  actionButtonInformation: button(
    [
      'M hc g9 A dx2 dx2 3cd4 21600000 Z',
      'll M hc i7 A i8 i8 3cd4 21600000 Z',
      `ll ${poly('i1 i3, i4 i3, i4 i6, i2 i6, i2 i5, i1 i5')}`,
    ],
    ' i8 */ dx2 1 6; i1 +- hc 0 i8; i2 +- hc i8 0; i4 +- hc i8 0; i3 +- vc 0 i8; i5 +- vc q1 0; i6a +- vc q1 0; i6 +- i6a i8 0; i7 +- vc 0 q1;',
  ),
  actionButtonHelp: button(
    [
      'M p1 cy A p3 p3 cd2 cd2 A p9 p9 0 cd4 L p5 p6 L p7 p6 L p7 p8 A p4 p4 cd2 cd4 A p4 p4 cd4 -16200000 Z',
      'M hc p10 A p4 p4 3cd4 21600000 Z',
    ],
    ' p3 */ dx2 1 2; p4 */ dx2 1 6; p9 */ dx2 1 3; cy +- vc 0 p3; p1 +- hc 0 p3; p5 +- hc p4 0; p7 +- hc 0 p4; p6a +- cy p9 0; p6 +- p6a p9 0; p8 +- cy p9 0; p10 +- vc p3 0;',
  ),
  actionButtonDocument: button(poly('xq g9, hc g9, xr yq, xr g10, xq g10')),
  actionButtonSound: button(poly('g11 yq, xq yq, hc g9, hc g10, xq yr, g11 yr')),
  actionButtonMovie: button(poly('g11 yq, xr yq, g12 g9, g12 g10, xr yr, g11 yr')),
};

/** O formă cu coordonate din 21600 și arce (terminatorul din organigramă). */
function fixedCurve(path: string, text: string): Spec {
  const guides: string[] = [];
  const seen = new Set<string>();
  for (const m of `${path} ${text}`.matchAll(/\b([xy])(\d+)\b/g)) {
    if (seen.has(m[0])) continue;
    seen.add(m[0]);
    guides.push(`${m[0]} */ ${m[1] === 'x' ? 'w' : 'h'} ${m[2]} 21600`);
  }
  return ['', guides.join(';'), [path], text];
}

/** Roată dințată aproximativă. */
function gear(teeth: number): Spec {
  const guides: string[] = [];
  const points: string[] = [];
  const step = 21600000 / teeth;
  const profile: [number, number][] = [[-0.3, 76], [-0.17, 100], [0.17, 100], [0.3, 76]];
  for (let i = 0; i < teeth; i++) {
    profile.forEach(([offset, radius], k) => {
      const id = i * 4 + k;
      const ang = Math.round(16200000 + step * (i + offset));
      guides.push(`rx${id} */ wd2 ${radius} 100`, `ry${id} */ hd2 ${radius} 100`, `dx${id} cos rx${id} ${ang}`, `dy${id} sin ry${id} ${ang}`, `x${id} +- hc dx${id} 0`, `y${id} +- vc dy${id} 0`);
      points.push(`x${id} y${id}`);
    });
  }
  return ['', guides.join(';'), [poly(points.join(', '))]];
}

/** Norul: arcele lui în coordonatele proprii (43200 × 43200), ca în definiția standard. */
const CLOUD_PATH =
  'M 3900 14370 A 6753 9190 -11429249 7426832 A 5333 7267 -8646143 5396714 A 4365 5945 -8748475 5983381 A 4857 6595 -7859164 7034504 A 5333 7273 -4722533 6541615 A 6775 9220 -2776035 7816140 A 5785 7867 37501 6842000 A 6752 9215 1347096 6910353 A 7720 10543 3974558 4542661 A 4360 5918 -16496525 8804134 A 4345 5945 -14809710 9151131 Z';

/** Săgețile circulare (aproximate): arc între două unghiuri, cu vârf la capăt (sau la ambele). */
function circular(dir: 1 | -1, both: boolean): Spec {
  const av = both
    ? 'adj1=12500 adj2=1142319 adj3=20457681 adj4=11942319 adj5=12500'
    : dir > 0
      ? 'adj1=12500 adj2=1142319 adj3=20457681 adj4=10800000 adj5=12500'
      : 'adj1=12500 adj2=-1142319 adj3=1142319 adj4=10800000 adj5=12500';
  const point = (name: string, rx: string, ry: string, ang: string) =>
    `${name}a sin ${rx} ${ang}; ${name}b cos ${ry} ${ang}; ${name}dx cat2 ${rx} ${name}b ${name}a; ${name}dy sat2 ${ry} ${name}b ${name}a; ${name}x +- hc ${name}dx 0; ${name}y +- vc ${name}dy 0`;
  const gd = [
    'th */ ss adj1 100000', 'aw */ ss adj5 100000', 'th2 */ th 1 2',
    'w1 +- wd2 th2 aw', 'h1 +- hd2 th2 aw', 'w2 +- w1 0 th', 'h2 +- h1 0 th', 'wm +- w1 0 th2', 'hm +- h1 0 th2',
    'sw0 +- adj3 0 adj4', ...(dir > 0 ? ['sw1 +- sw0 21600000 0', 'sw ?: sw0 sw0 sw1'] : ['sw1 +- sw0 0 21600000', 'sw ?: sw0 sw1 sw0']),
    'msw +- 0 0 sw', 'tipAng +- adj3 adj2 0', 'headW +- wm aw 0', 'headH +- hm aw 0', 'footW +- wm 0 aw', 'footH +- hm 0 aw',
    point('s', 'w1', 'h1', 'adj4'), point('o', 'headW', 'headH', 'adj3'), point('t', 'wm', 'hm', 'tipAng'),
    point('i', 'footW', 'footH', 'adj3'), point('e', 'w2', 'h2', 'adj3'), point('q', 'w2', 'h2', 'adj4'),
  ];
  let start = '';
  if (both) {
    gd.push('tail +- adj4 0 adj2', point('u', 'footW', 'footH', 'adj4'), point('v', 'wm', 'hm', 'tail'), point('z', 'headW', 'headH', 'adj4'));
    start = ' L ux uy L vx vy L zx zy';
  }
  return [av, gd.join('; '), [`M sx sy A w1 h1 adj4 sw L ox oy L tx ty L ix iy L ex ey A w2 h2 adj3 msw${start} Z`]];
}

/** Panglicile curbate (aproximate): două cozi despicate și banda din mijloc. */
function curvedRibbon(down: boolean): Spec {
  const y = (v: number) => `r${v}`;
  const at = [0, 5, 10, 18, 25, 30, 65, 70, 80, 88, 95, 100];
  const guides = at.map((v) => `r${v} */ h ${down ? 100 - v : v} 100`);
  guides.push('xa */ w 1 4', 'xb */ w 3 4', 'n */ w 1 8', 'm +- r 0 n');
  return [
    '',
    guides.join('; '),
    [
      `M l ${y(30)} Q n ${y(18)} xa ${y(18)} L xa ${y(88)} Q n ${y(88)} l ${y(100)} L n ${y(65)} Z`,
      `M r ${y(30)} Q m ${y(18)} xb ${y(18)} L xb ${y(88)} Q m ${y(88)} r ${y(100)} L m ${y(65)} Z`,
      `M xa ${y(5)} Q hc ${down ? 'r25' : 'r0'} xb ${y(5)} L xb ${y(70)} Q hc ${down ? 'r95' : 'r65'} xa ${y(70)} Z`,
    ],
    `xa ${down ? y(70) : y(5)} xb ${down ? y(5) : y(70)}`,
  ];
}

const cache = new Map<string, SlideGeomDef | undefined>();

function toDef(spec: Spec): SlideGeomDef {
  const [av, gd, paths, text] = spec;
  const guides: [string, string][] = [];
  for (const pair of av.split(/\s+/).filter(Boolean)) {
    const [name, value] = pair.split('=');
    guides.push([name, `val ${value}`]);
  }
  for (const item of gd.split(';')) {
    const at = item.trim().indexOf(' ');
    if (at > 0) guides.push([item.trim().slice(0, at), item.trim().slice(at + 1)]);
  }
  return {
    guides,
    paths: paths.map((raw) => {
      const flags = raw.match(/^((?:(?:nf|ns|lt|ll|dk|dl) )*)/)![1];
      const names = flags.trim().split(' ');
      const fill = names.includes('nf') ? 'none' : names.map((n) => FLAGS[n]).find(Boolean);
      return { cmds: raw.slice(flags.length), ...(fill ? { fill } : {}), ...(names.includes('ns') ? { stroke: false } : {}) };
    }),
    ...(text ? { text: text.split(/\s+/) as [string, string, string, string] } : {}),
  };
}

export const PRESET_NAMES: string[] = Object.keys(P);

/** Definiția unei forme predefinite, cu ajustările din fișier puse peste cele implicite. */
export function presetGeometry(name: string, av: Record<string, string> = {}): SlideGeomDef | undefined {
  if (!cache.has(name)) {
    let def: SlideGeomDef | undefined;
    if (name === 'cloud' || name === 'cloudCallout') {
      def = {
        guides: [],
        paths: [{ cmds: CLOUD_PATH, w: 43200, h: 43200 }],
        text: ['2977', '3262', '17087', '17337'],
      };
    } else if (Object.prototype.hasOwnProperty.call(P, name)) def = toDef(P[name]);
    cache.set(name, def);
  }
  const base = cache.get(name);
  if (!base) return undefined;
  if (name === 'cloudCallout') {
    // Norul cu trei bule spre vârful cerut.
    const x = 0.5 + Number((av.adj1 ?? 'val -20833').split(' ')[1]) / 100000;
    const y = 0.5 + Number((av.adj2 ?? 'val 62500').split(' ')[1]) / 100000;
    const bubble = (t: number, r: number) => {
      const bx = Math.round((0.5 + (x - 0.5) * t) * 43200);
      const by = Math.round((0.5 + (y - 0.5) * t) * 43200);
      return { cmds: `M ${bx - r} ${by} A ${r} ${r} 10800000 21600000 Z`, w: 43200, h: 43200 };
    };
    return { guides: [], paths: [...base.paths, bubble(0.7, 2400), bubble(0.86, 1600), bubble(0.98, 800)] };
  }
  const names = Object.keys(av);
  if (names.length === 0) return base;
  return { ...base, guides: base.guides.map(([guide, fmla]) => [guide, av[guide] ?? fmla]) };
}
