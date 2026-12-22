// Whether a person sees words of one colour on another. The contrast a reader needs counts light alone, so that red
// words on blue come out as none, which everyone sees; nobody sees two colours that are near in light and in hue.
import { contrast } from "@agentic-office/service/core/checks";

/** The least contrast, and distance in the CIE Lab space, one of which words on a ground need to show at all. */
const SEEN = { contrast: 1.5, apart: 30 };
/** The same on a ground this near black, by its contrast to it, where the eye tells less apart: black on navy is 1.8 to 1. */
const DARK = { ground: 2.2, contrast: 2, apart: 36 };

const linear = (v: number): number => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4);
const root = (v: number): number => (v > 0.008856 ? Math.cbrt(v) : 7.787 * v + 16 / 116);

function lab(hex: string): readonly [number, number, number] {
  const [r = 0, g = 0, b = 0] = [0, 2, 4].map((i) => linear(Number.parseInt(hex.slice(i, i + 2), 16) / 255));
  const x = root((0.4124 * r + 0.3576 * g + 0.1805 * b) / 0.9505);
  const y = root(0.2126 * r + 0.7152 * g + 0.0722 * b);
  const z = root((0.0193 * r + 0.1192 * g + 0.9505 * b) / 1.089);
  return [116 * y - 16, 500 * (x - y), 200 * (y - z)];
}

const apart = (a: string, b: string): number => {
  const [p, q] = [lab(a), lab(b)];
  return Math.hypot(p[0] - q[0], p[1] - q[1], p[2] - q[2]);
};

export function showsOn(ink: string, on: string): boolean {
  const least = contrast(on, "000000") < DARK.ground && contrast(ink, "000000") < DARK.ground ? DARK : SEEN;
  return contrast(ink, on) >= least.contrast || apart(ink, on) >= least.apart;
}
