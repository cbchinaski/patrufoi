/**
 * Formulele de geometrie DrawingML (ECMA-376, `gdLst` / `pathLst`), aceleași pentru formele predefinite și
 * pentru cele desenate liber. Unghiurile sunt în 60000-imi de grad. Funcții pure.
 */
import type { SlideGeomDef, SlidePathFill } from '@shared/types';

export interface GeomPath {
  /** Comenzile SVG, în coordonatele casetei. */
  d: string;
  fill: SlidePathFill;
  stroke: boolean;
  /** Capetele (punct și direcție spre exterior) ale unui contur deschis, pentru vârfurile de săgeată. */
  start?: { x: number; y: number; dx: number; dy: number };
  end?: { x: number; y: number; dx: number; dy: number };
}

export interface Geometry {
  paths: GeomPath[];
  /** Dreptunghiul textului [stânga, sus, dreapta, jos]. */
  text: [number, number, number, number];
}

const RAD = Math.PI / (180 * 60000);

function builtins(w: number, h: number): Map<string, number> {
  const ss = Math.min(w, h);
  const map = new Map<string, number>([
    ['w', w], ['h', h], ['l', 0], ['t', 0], ['r', w], ['b', h], ['hc', w / 2], ['vc', h / 2], ['ss', ss], ['ls', Math.max(w, h)],
    ['cd2', 10800000], ['cd4', 5400000], ['cd8', 2700000], ['3cd4', 16200000], ['3cd8', 8100000], ['5cd8', 13500000], ['7cd8', 18900000],
  ]);
  for (const n of [2, 3, 4, 5, 6, 8, 10, 12, 32]) {
    map.set(`wd${n}`, w / n);
    map.set(`hd${n}`, h / n);
  }
  for (const n of [2, 4, 6, 8, 16, 32]) map.set(`ssd${n}`, ss / n);
  return map;
}

function apply(op: string, x: number, y: number, z: number): number {
  switch (op) {
    case '*/': return z === 0 ? 0 : (x * y) / z;
    case '+-': return x + y - z;
    case '+/': return z === 0 ? 0 : (x + y) / z;
    case '?:': return x > 0 ? y : z;
    case 'abs': return Math.abs(x);
    case 'at2': return Math.atan2(y, x) / RAD;
    case 'cat2': return x * Math.cos(Math.atan2(z, y));
    case 'cos': return x * Math.cos(y * RAD);
    case 'max': return Math.max(x, y);
    case 'min': return Math.min(x, y);
    case 'mod': return Math.sqrt(x * x + y * y + z * z);
    case 'pin': return y < x ? x : y > z ? z : y;
    case 'sat2': return x * Math.sin(Math.atan2(z, y));
    case 'sin': return x * Math.sin(y * RAD);
    case 'sqrt': return Math.sqrt(Math.max(0, x));
    case 'tan': return x * Math.tan(y * RAD);
    default: return x;
  }
}

/** Ghizii, în ordine; `av` din fișier îi înlocuiește pe cei impliciți. */
export function evaluateGuides(def: SlideGeomDef, w: number, h: number): (token: string) => number {
  const vars = builtins(w, h);
  const value = (token: string): number => {
    const known = vars.get(token);
    if (known !== undefined) return known;
    const n = Number(token);
    return Number.isFinite(n) ? n : 0;
  };
  for (const [name, fmla] of def.guides) {
    const [op, x = '0', y = '0', z = '0'] = fmla.trim().split(/\s+/);
    const result = op === 'val' ? value(x) : apply(op, value(x), value(y), value(z));
    vars.set(name, Number.isFinite(result) ? result : 0);
  }
  return value;
}

const n2 = (v: number) => Math.round(v * 100) / 100;

interface Pt {
  x: number;
  y: number;
}

/** Desenează comenzile unei căi; `A wR hR stAng swAng` pleacă din punctul curent. */
function buildPath(cmds: string, value: (t: string) => number, sx: number, sy: number): Pick<GeomPath, 'd' | 'start' | 'end'> {
  const tokens = cmds.trim().split(/\s+/);
  let d = '';
  let i = 0;
  let cur: Pt = { x: 0, y: 0 };
  let first: Pt = cur;
  let closed = false;
  let start: GeomPath['start'];
  let end: GeomPath['end'];
  const next = () => value(tokens[i++]);
  const point = (): Pt => ({ x: next() * sx, y: next() * sy });
  /** Segmentul de la `from`, cu direcția de plecare spre `a` și cea de sosire dinspre `b` în `to`. */
  const segment = (from: Pt, a: Pt, b: Pt, to: Pt) => {
    const out = Math.hypot(from.x - a.x, from.y - a.y) > 0.01 ? a : to;
    const inn = Math.hypot(to.x - b.x, to.y - b.y) > 0.01 ? b : from;
    if (!start && Math.hypot(from.x - out.x, from.y - out.y) > 0.01) {
      start = { x: from.x, y: from.y, dx: from.x - out.x, dy: from.y - out.y };
    }
    if (Math.hypot(to.x - inn.x, to.y - inn.y) > 0.01) end = { x: to.x, y: to.y, dx: to.x - inn.x, dy: to.y - inn.y };
  };

  while (i < tokens.length) {
    const cmd = tokens[i++];
    if (cmd === 'M') {
      cur = point();
      first = cur;
      d += `M${n2(cur.x)} ${n2(cur.y)}`;
    } else if (cmd === 'L') {
      const p = point();
      d += `L${n2(p.x)} ${n2(p.y)}`;
      segment(cur, p, cur, p);
      cur = p;
    } else if (cmd === 'Q') {
      const c = point();
      const p = point();
      d += `Q${n2(c.x)} ${n2(c.y)} ${n2(p.x)} ${n2(p.y)}`;
      segment(cur, c, c, p);
      cur = p;
    } else if (cmd === 'C') {
      const c1 = point();
      const c2 = point();
      const p = point();
      d += `C${n2(c1.x)} ${n2(c1.y)} ${n2(c2.x)} ${n2(c2.y)} ${n2(p.x)} ${n2(p.y)}`;
      segment(cur, c1, c2, p);
      cur = p;
    } else if (cmd === 'A') {
      const wr = Math.abs(next());
      const hr = Math.abs(next());
      const st = next();
      const sw = Math.max(-21600000, Math.min(21600000, next()));
      const rx = wr * sx;
      const ry = hr * sy;
      // Unghiul din fișier e al razei; punctul de pe elipsă are alt unghi parametric.
      const param = (ang: number) => Math.atan2(wr * Math.sin(ang * RAD), hr * Math.cos(ang * RAD));
      const t0 = param(st);
      let t1 = param(st + sw);
      if (sw > 0) while (t1 <= t0 + 1e-9) t1 += 2 * Math.PI;
      else if (sw < 0) while (t1 >= t0 - 1e-9) t1 -= 2 * Math.PI;
      if (Math.abs(sw) >= 21600000) t1 = t0 + Math.sign(sw) * 2 * Math.PI;
      if (sw === 0 || (rx < 0.01 && ry < 0.01)) continue;
      const cx = cur.x - rx * Math.cos(t0);
      const cy = cur.y - ry * Math.sin(t0);
      const at = (t: number): Pt => ({ x: cx + rx * Math.cos(t), y: cy + ry * Math.sin(t) });
      const pieces = Math.max(1, Math.ceil(Math.abs(t1 - t0) / (Math.PI / 2) - 1e-6));
      const step = (t1 - t0) / pieces;
      const k = (4 / 3) * Math.tan(step / 4);
      for (let p = 0; p < pieces; p++) {
        const a = t0 + step * p;
        const b = a + step;
        const from = at(a);
        const to = at(b);
        const c1 = { x: from.x - k * rx * Math.sin(a), y: from.y + k * ry * Math.cos(a) };
        const c2 = { x: to.x + k * rx * Math.sin(b), y: to.y - k * ry * Math.cos(b) };
        d += `C${n2(c1.x)} ${n2(c1.y)} ${n2(c2.x)} ${n2(c2.y)} ${n2(to.x)} ${n2(to.y)}`;
        segment(cur, c1, c2, to);
        cur = to;
      }
    } else if (cmd === 'Z') {
      d += 'Z';
      closed = true;
      cur = first;
    }
  }
  return { d, ...(closed ? {} : { ...(start ? { start } : {}), ...(end ? { end } : {}) }) };
}

/**
 * Geometria pentru o casetă de `w` × `h`. Formulele se socotesc în `unit` unități pe px (EMU la formele
 * desenate liber, ale căror constante sunt în EMU); rezultatul e în px.
 */
export function evaluateGeometry(def: SlideGeomDef, w: number, h: number, unit = 1): Geometry {
  const W = w * unit;
  const H = h * unit;
  const value = evaluateGuides(def, W, H);
  const paths = def.paths.map((path) => {
    // O cale cu `w`/`h` proprii are coordonatele ei, întinse apoi pe casetă.
    const own = path.w || path.h ? evaluateGuides(def, path.w || W, path.h || H) : value;
    return {
      ...buildPath(path.cmds, own, (path.w ? W / path.w : 1) / unit, (path.h ? H / path.h : 1) / unit),
      fill: path.fill ?? 'norm',
      stroke: path.stroke !== false,
    };
  });
  const rect = def.text ? (def.text.map((t) => value(t) / unit) as [number, number, number, number]) : undefined;
  const ok = rect && rect[2] > rect[0] && rect[3] > rect[1];
  return { paths, text: ok ? rect : [0, 0, w, h] };
}
