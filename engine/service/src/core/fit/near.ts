// The face a workbook's text is measured with. One of the pack is measured as itself. A common one the pack lacks
// goes by the pack's face nearest to it, made as wide as its digits are: Aptos Narrow, Excel's own default, has
// Calibri's digits and letters up to a twentieth narrower. Any other goes by the pack's face of its class.
import type { FaceMetrics } from "@agentic-office/contracts";
import { classOf, type FaceClass } from "./classes.ts";
import { letterEm } from "./east-asian.ts";
import { packFace, type PackFace } from "./fonts.ts";

export interface NearFace {
  readonly metrics: FaceMetrics;
  /** What the metrics' widths are multiplied by to be the face's. */
  readonly scale: number;
  /** The least of its measure a text is likely to take in the face itself: 1 for a face of the pack. */
  readonly least: number;
  /** The pack's face it goes by, `known` where that is about as wide, not only of its class; null for one of the pack. */
  readonly by: { readonly as: string; readonly known: boolean } | null;
}

/** Each face the pack lacks: the pack's nearest, and its digit over that one's, regular and bold (the fonts' own
 * advances). A line of words then measures within a tenth of the face's own, Aptos Narrow's within a twentieth; a
 * short word alone can be further out. */
const NEAR: ReadonlyMap<string, readonly [as: string, regular: number, bold: number]> = new Map([
  ["aptos narrow", ["calibri", 1, 1]],
  ["aptos", ["calibri", 1.054, 1.054]],
  ["calibri light", ["calibri", 1, 1]],
  ["segoe ui", ["calibri", 1.064, 1.135]],
  ["tahoma", ["calibri", 1.077, 1.256]],
  ["verdana", ["calibri", 1.254, 1.403]],
  ["trebuchet ms", ["calibri", 1.035, 1.156]],
  ["century gothic", ["calibri", 1.093, 1.105]],
  ["comic sans ms", ["calibri", 1.204, 1.204]],
  ["arial black", ["calibri", 1.316, 1.316]],
  ["microsoft sans serif", ["arial", 1, 1]],
  ["consolas", ["courier new", 0.916, 0.916]],
  ["lucida console", ["courier new", 1.004, 1.004]],
]);
const NEAR_LEAST = 0.95;
/** Chinese and Japanese faces whose Latin letters and digits are half an em each, by either of their names. */
const HALF_WIDTH: ReadonlySet<string> = new Set([
  "simsun", "nsimsun", "simhei", "kaiti", "fangsong", "ms gothic", "ms mincho",
  "宋体", "新宋体", "黑体", "楷体", "仿宋", "ｍｓ ゴシック", "ｍｓ 明朝",
]);
/** Half an em over the one advance of the pack's face of typewriter letters. */
const HALF = ["courier new", 0.833, 0.833] as const;

const BY_CLASS: Readonly<Record<FaceClass, string>> = {
  sans: "arial",
  serif: "times new roman",
  mono: "courier new",
};
const CLASS_LEAST = 0.85;

function inPack(name: string, bold: boolean, italic: boolean): PackFace {
  const face = packFace(name, bold, italic) ?? packFace(name, false, false);
  if (face === null) throw new Error(`the metrics table has no ${name}`);
  return face;
}

export function nearFace(name: string, bold: boolean, italic: boolean): NearFace {
  const own = packFace(name, bold, italic);
  if (own !== null) return { metrics: own.metrics, scale: 1, least: 1, by: null };
  const key = name.trim().toLowerCase();
  const near = HALF_WIDTH.has(key) ? HALF : NEAR.get(key);
  const { metrics, row } = inPack(near?.[0] ?? BY_CLASS[classOf(name, null)], bold, italic);
  return {
    metrics,
    scale: near?.[bold ? 2 : 1] ?? 1,
    least: near === undefined ? CLASS_LEAST : NEAR_LEAST,
    by: { as: row.microsoft, known: near !== undefined },
  };
}

/** The advances of a face's first characters, which most texts are written in. */
const FIRST = 128;
const ADVANCES = new WeakMap<FaceMetrics, Float64Array>();
function advancesOf(m: FaceMetrics): Float64Array {
  const had = ADVANCES.get(m) ?? Float64Array.from({ length: FIRST }, (_, c) => m.advance(c) ?? m.advance(48) ?? 0);
  ADVANCES.set(m, had);
  return had;
}

/** The units of a text written in those characters alone; null for any other. */
function plainUnits(text: string, m: FaceMetrics): number | null {
  const advances = advancesOf(m);
  let units = 0;
  for (let k = 0; k < text.length; k++) {
    const c = text.charCodeAt(k);
    if (c >= FIRST) return null;
    units += advances[c] ?? 0;
  }
  return units;
}

/**
 * A text's width in ems of its face, a character the face measured with lacks counted as a digit. An East Asian letter
 * is as wide in every face.
 */
export function emsOf(text: string, f: NearFace): number {
  const plain = plainUnits(text, f.metrics);
  if (plain !== null) return (plain / f.metrics.unitsPerEm) * f.scale;
  let [units, eastern] = [0, 0];
  for (const ch of text) {
    const em = letterEm(ch);
    if (em !== null) eastern += em;
    else units += f.metrics.advance(ch.codePointAt(0) ?? 32) ?? f.metrics.advance(48) ?? 0;
  }
  return (units / f.metrics.unitsPerEm) * f.scale + eastern;
}
