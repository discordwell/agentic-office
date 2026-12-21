// The faces a drawing put in place of those its source names: each face the file's parts name that the drawn PDF
// does not hold, with the clone of the same widths that drew it, or the faces the drawing holds that the file never
// named. Read from the parts' text and the PDF's font dictionaries; nothing is measured.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, partBytes } from "../core/opc/index.ts";

export interface FaceSwap {
  /** The face the file names. */
  readonly named: string;
  /** The face that drew it, or null when the drawing holds no face the file did not name. */
  readonly drawnWith: string | null;
  /** The face that drew it has the named face's widths: lines end where they would. */
  readonly sameWidths: boolean;
}

/** The clones LibreOffice draws a Microsoft face with, by lower-case name, and whether their widths are the face's. */
const CLONES: ReadonlyMap<string, readonly [string, boolean]> = new Map([
  ["calibri", ["carlito", true]],
  ["calibri light", ["carlito", false]],
  ["cambria", ["caladea", true]],
  ["arial", ["liberation sans", true]],
  ["helvetica", ["liberation sans", true]],
  ["arial narrow", ["liberation sans narrow", true]],
  ["times new roman", ["liberation serif", true]],
  ["courier new", ["liberation mono", true]],
]);

const key = (name: string): string => name.toLowerCase().replace(/[\s_-]+/gu, "");

/** A PDF's font name as a reader writes it: "LiberationSans" is "Liberation Sans", "DejaVuSans" "DejaVu Sans". */
const shown = (name: string): string =>
  name
    .replace(/#20/gu, " ")
    .replace(/([a-z])([A-Z])/gu, "$1 $2")
    .replace(/\bDeja Vu\b/u, "DejaVu");

/** Every face the file's XML parts name: a theme's or a run's, a Word run's fonts, a workbook style's. */
export function facesNamed(doc: OpenDocument): string[] {
  const out = new Set<string>();
  const forms = [
    /<a:(?:latin)\b[^>]*?\btypeface="([^"]*)"/gu,
    /\bw:(?:ascii|hAnsi)="([^"]*)"/gu,
    /<(?:\w+:)?name\s+val="([^"]*)"/gu,
  ];
  for (const part of packageParts(doc)) {
    if (!/\.xml$/iu.test(part.name) || /\/(?:chart|drawing|diagram)/iu.test(part.name)) continue;
    const bytes = partBytes(doc, part.name);
    if (bytes === undefined || !bytes.ok) continue;
    const text = new TextDecoder().decode(bytes.bytes);
    for (const re of forms)
      for (const m of text.matchAll(re)) {
        const face = (m[1] ?? "").trim();
        if (face !== "" && !face.startsWith("+")) out.add(face);
      }
  }
  return [...out];
}

/** The faces a PDF's font dictionaries name, without a subset's tag or a style. */
export function facesDrawn(pdf: Uint8Array): string[] {
  const text = new TextDecoder("latin1").decode(pdf);
  const out = new Map<string, string>();
  for (const m of text.matchAll(/\/BaseFont\s*\/(?:[A-Z]{6}\+)?([^\s/[\]<>()]+)/gu)) {
    const name = (m[1] ?? "").replace(/-(?:Regular|Bold|Italic|BoldItalic|Oblique|BoldOblique)$/u, "");
    const k = key(name);
    if (k !== "" && !out.has(k)) out.set(k, shown(name));
  }
  return [...out.values()];
}

/** Each named face the drawing does not hold, and what drew it. */
export function faceSwaps(named: readonly string[], drawn: readonly string[]): FaceSwap[] {
  const held = new Set(drawn.map(key));
  const accounted = new Set<string>();
  const swaps: FaceSwap[] = [];
  const missing: string[] = [];
  for (const face of named) {
    if (held.has(key(face))) {
      accounted.add(key(face));
      continue;
    }
    const clone = CLONES.get(face.toLowerCase());
    if (clone !== undefined && held.has(key(clone[0]))) {
      accounted.add(key(clone[0]));
      const drawnWith = drawn.find((d) => key(d) === key(clone[0])) ?? clone[0];
      swaps.push({ named: face, drawnWith, sameWidths: clone[1] });
    } else missing.push(face);
  }
  const others = drawn.filter((d) => !accounted.has(key(d)) && key(d) !== "opensymbol");
  // A named face with no stand-in in the drawing drew no words: only one some face stood in for is said.
  if (others.length > 0)
    for (const face of missing) swaps.push({ named: face, drawnWith: others.join(" or "), sameWidths: false });
  return swaps;
}
