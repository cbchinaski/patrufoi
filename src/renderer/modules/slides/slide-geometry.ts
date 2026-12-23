/** Mutarea și redimensionarea casetelor rotite: limitele se pun pe ce se vede, nu pe caseta dreaptă. */

export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
  rot?: number;
}

const turn = (rot: number) => {
  const a = (rot * Math.PI) / 180;
  return { cos: Math.cos(a), sin: Math.sin(a) };
};

/** Între ce valori poate sta colțul casetei ca obiectul să rămână pe slide. */
export function moveLimits(box: Rect, slideW: number, slideH: number) {
  if (!box.rot) return { minX: 0, maxX: slideW - box.w, minY: 0, maxY: slideH - box.h };
  const { cos, sin } = turn(box.rot);
  // Cât depășește dreptunghiul care cuprinde obiectul rotit caseta nerotită, pe fiecare parte.
  const ex = Math.round((box.w * Math.abs(cos) + box.h * Math.abs(sin) - box.w) / 2);
  const ey = Math.round((box.w * Math.abs(sin) + box.h * Math.abs(cos) - box.h) / 2);
  // Un obiect care iese deja din slide nu sare când e apucat.
  return {
    minX: Math.min(ex, box.x),
    maxX: Math.max(slideW - box.w - ex, box.x),
    minY: Math.min(ey, box.y),
    maxY: Math.max(slideH - box.h - ey, box.y),
  };
}

/**
 * Tragerea de colțul din dreapta-jos al unei casete rotite: mișcarea se citește pe axele casetei,
 * iar colțul opus rămâne pe loc pe ecran.
 */
export function resizeRotated(box: Rect, dx: number, dy: number, minW: number, minH: number, keepAspect = false) {
  const { cos, sin } = turn(box.rot ?? 0);
  const w = Math.round(Math.max(Math.min(minW, box.w), box.w + dx * cos + dy * sin));
  const h = keepAspect
    ? Math.round((w * box.h) / box.w)
    : Math.round(Math.max(Math.min(minH, box.h), box.h - dx * sin + dy * cos));
  const dw = w - box.w;
  const dh = h - box.h;
  return {
    x: Math.round(box.x + (dw * cos - dh * sin) / 2 - dw / 2),
    y: Math.round(box.y + (dw * sin + dh * cos) / 2 - dh / 2),
    w,
    h,
  };
}
