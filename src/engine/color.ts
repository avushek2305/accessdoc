// Colour maths for WCAG 1.4.3: relative luminance, contrast ratio, and finding the
// nearest colour of the same hue that passes.

export type RGB = [number, number, number];

export const WHITE: RGB = [255, 255, 255];
export const BLACK_RGB: RGB = [0, 0, 0];

export function parseHex(hex: string | null | undefined): RGB | null {
  if (!hex) return null;
  const h = hex.trim().replace(/^#/, "");
  if (!/^[0-9a-fA-F]{6}$/.test(h)) return null;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

export function toHex(c: RGB): string {
  return c.map((v) => Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, "0")).join("").toUpperCase();
}

/** WCAG 2.1 relative luminance. */
export function luminance([r, g, b]: RGB): number {
  const ch = (v: number) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b);
}

export function contrastRatio(a: RGB, b: RGB): number {
  const la = luminance(a);
  const lb = luminance(b);
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** Mix two colours; t = share of `b` (0..1). Used for Word's percentage shading patterns. */
export function mix(a: RGB, b: RGB, t: number): RGB {
  return [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t, a[2] + (b[2] - a[2]) * t].map(Math.round) as RGB;
}

// ---------- HSL ----------

function toHsl([r, g, b]: RGB): [number, number, number] {
  const R = r / 255, G = g / 255, B = b / 255;
  const max = Math.max(R, G, B), min = Math.min(R, G, B);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === R) h = (G - B) / d + (G < B ? 6 : 0);
  else if (max === G) h = (B - R) / d + 2;
  else h = (R - G) / d + 4;
  return [h / 6, s, l];
}

function fromHsl(h: number, s: number, l: number): RGB {
  if (s === 0) return [l * 255, l * 255, l * 255].map(Math.round) as RGB;
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)].map((v) => Math.round(v * 255)) as RGB;
}

/**
 * Nearest colour with the same hue and saturation that reaches `required` contrast
 * against `bg`. Darkens on light backgrounds (lightens on dark ones); falls back to
 * black or white if no shade of the hue passes.
 */
export function fixContrast(fg: RGB, bg: RGB, required: number): RGB {
  if (contrastRatio(fg, bg) >= required) return fg;
  const [h, s, l] = toHsl(fg);
  const step = 0.002;
  const search = (dir: -1 | 1): RGB | null => {
    for (let L = l + dir * step; L >= 0 && L <= 1; L += dir * step) {
      const c = fromHsl(h, s, L);
      if (contrastRatio(c, bg) >= required) return c;
    }
    return null;
  };
  const darkFirst = luminance(bg) >= 0.18;
  const found = darkFirst ? search(-1) ?? search(1) : search(1) ?? search(-1);
  if (found) return found;
  const black: RGB = [0, 0, 0];
  return contrastRatio(black, bg) >= contrastRatio(WHITE, bg) ? black : WHITE;
}

// Word's named highlight colours (w:highlight w:val).
export const HIGHLIGHT: Record<string, string> = {
  black: "000000", blue: "0000FF", cyan: "00FFFF", green: "00FF00", magenta: "FF00FF",
  red: "FF0000", yellow: "FFFF00", white: "FFFFFF", darkBlue: "000080", darkCyan: "008080",
  darkGreen: "008000", darkMagenta: "800080", darkRed: "800000", darkYellow: "808000",
  darkGray: "808080", lightGray: "C0C0C0",
};

/** A friendly colour description for messages. */
export function describe(c: RGB): string {
  const hex = toHex(c);
  if (hex === "FFFFFF") return "white";
  if (hex === "000000") return "black";
  return `#${hex}`;
}
