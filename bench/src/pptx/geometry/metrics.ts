// What draws a run, for the bench's line breaker (the bench's own code): a face of the metric table, by its Microsoft
// or open name, measures with its own advances; any other face measures with one table face of its class, Liberation
// Sans, Serif or Mono, and is approximate. A character a face has no advance for takes the class fallback's, and is
// approximate too.
import { METRICS } from "./generated/metrics.ts";
import type { MetricsRow } from "./metrics-types.ts";

export interface Face {
  readonly name: string;
  readonly unitsPerEm: number;
  readonly winAscent: number;
  readonly winDescent: number;
  /** The advance in font units, or null where the face has no glyph. */
  advance(cp: number): number | null;
}
export interface FaceAnswer {
  readonly face: Face;
  /** "same_widths" for a face of the metric table; "substitute" when a class fallback measures it. */
  readonly status: "same_widths" | "substitute";
  readonly drawnWith: string;
}

/** Serif and monospaced faces a deck commonly names; every other face counts as sans (inferred). */
const SERIF = new Set([
  "times new roman",
  "cambria",
  "georgia",
  "garamond",
  "book antiqua",
  "palatino linotype",
  "constantia",
  "century schoolbook",
  "bookman old style",
  "baskerville old face",
  "californian fb",
  "perpetua",
  "rockwell",
  "sylfaen",
  "caladea",
  "liberation serif",
  "gelasio",
  "times",
]);
const MONO = new Set([
  "courier new",
  "consolas",
  "lucida console",
  "courier",
  "liberation mono",
  "menlo",
  "monaco",
]);

function decode(text: string): Map<number, number | null> {
  const out = new Map<number, number | null>();
  for (const run of text.split(";")) {
    const [start, vals = ""] = run.split(":");
    vals.split(",").forEach((v, i) => out.set(Number(start) + i, v === "-" ? null : Number(v)));
  }
  return out;
}

const faces = new Map<string, Face>();
function faceOf(row: MetricsRow): Face {
  const key = `${row.open}|${row.bold}|${row.italic}`;
  const hit = faces.get(key);
  if (hit !== undefined) return hit;
  const adv = decode(row.advances);
  const face: Face = {
    name: row.open,
    unitsPerEm: row.unitsPerEm,
    winAscent: row.winAscent,
    winDescent: row.winDescent,
    advance: (cp) => adv.get(cp) ?? null,
  };
  faces.set(key, face);
  return face;
}

function row(name: string, bold: boolean, italic: boolean): MetricsRow | undefined {
  const n = name.trim().toLowerCase();
  return METRICS.faces.find(
    (r) =>
      (r.ms.toLowerCase() === n || r.open.toLowerCase() === n) &&
      r.bold === bold &&
      r.italic === italic,
  );
}

/** Half an em for every character: the last resort when the table holds no fallback at all. */
const FLAT: Face = {
  name: "flat",
  unitsPerEm: 1000,
  winAscent: 900,
  winDescent: 300,
  advance: () => 500,
};

export function classOf(name: string): "sans" | "serif" | "mono" {
  const n = name.trim().toLowerCase();
  return SERIF.has(n) ? "serif" : MONO.has(n) ? "mono" : "sans";
}

export function fallback(name: string, bold: boolean, italic: boolean): Face {
  const open = { sans: "Liberation Sans", serif: "Liberation Serif", mono: "Liberation Mono" }[
    classOf(name)
  ];
  const r = row(open, bold, italic) ?? row(open, false, false);
  return r === undefined ? FLAT : faceOf(r);
}

export function faceFor(name: string, bold: boolean, italic: boolean): FaceAnswer {
  const r = row(name, bold, italic);
  if (r !== undefined) return { face: faceOf(r), status: "same_widths", drawnWith: r.open };
  const f = fallback(name, bold, italic);
  return { face: f, status: "substitute", drawnWith: f.name };
}
