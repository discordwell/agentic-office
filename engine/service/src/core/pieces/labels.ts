// How a class and a look read in the view: "heading font, 36 pt, dk2, left". A face the theme names reads as the
// heading or body font; a colour as its reference, else its hex. A title class adds its alignment and a body
// class its bullet; a shape class leads with its geometry and fill.
import type { ClassLook, DeckClass, FontRef } from "@agentic-office/contracts";
import presets from "../connect/presets.generated.json" with { type: "json" };

const ALIGN: Readonly<Record<string, string>> = {
  l: "left",
  ctr: "centred",
  r: "right",
  just: "justified",
  dist: "distributed",
};

export const alignWord = (a: string): string => ALIGN[a] ?? a;

/** A bullet key of looks.ts as the view prints it: the character in quotes, "numbered", or "no bullet". */
export function bulletWord(key: string): string {
  if (key.startsWith("char:")) return `"${key.slice(5)}"`;
  if (key.startsWith("auto:")) return "numbered";
  return key === "picture" ? "picture bullet" : "no bullet";
}

export function faceWord(face: { readonly ref: FontRef; readonly name: string }): string {
  if ("theme" in face.ref) return face.ref.theme === "major" ? "heading font" : "body font";
  return face.name;
}

const pt = (n: number): string => `${Number.isInteger(n) ? n : Math.round(n * 10) / 10} pt`;

/** The run half of a look: face, size, bold, italic, colour. */
export function runWords(look: ClassLook): string[] {
  return [
    ...(look.face === undefined ? [] : [faceWord(look.face)]),
    ...(look.sizePt === undefined ? [] : [pt(look.sizePt)]),
    ...(look.bold === true ? ["bold"] : []),
    ...(look.italic === true ? ["italic"] : []),
    ...(look.color === undefined ? [] : [look.color.ref ?? look.color.rgb]),
  ];
}

export function classLabel(c: Pick<DeckClass, "role" | "look">): string {
  const words = runWords(c.look);
  if ((c.role === "title" || c.role === "cover.title") && c.look.align !== undefined)
    words.push(alignWord(c.look.align));
  if (c.role === "body" && c.look.bullet !== undefined) words.push(bulletWord(c.look.bullet));
  return words.length === 0 ? "no shared look" : words.join(", ");
}

const GEOMETRY: Readonly<Record<string, string>> = {
  rect: "rectangle",
  roundRect: "rounded rectangle",
  ellipse: "oval",
  triangle: "triangle",
  rtTriangle: "right triangle",
  diamond: "diamond",
  pentagon: "pentagon",
  hexagon: "hexagon",
  octagon: "octagon",
  parallelogram: "parallelogram",
  trapezoid: "trapezoid",
  chevron: "chevron",
  homePlate: "pentagon arrow",
  rightArrow: "right arrow",
  leftArrow: "left arrow",
  upArrow: "up arrow",
  downArrow: "down arrow",
  line: "line",
  star5: "star",
  wedgeRectCallout: "rectangular callout",
  wedgeRoundRectCallout: "rounded callout",
  cloudCallout: "cloud callout",
  flowChartProcess: "process box",
  flowChartDecision: "decision diamond",
  custom: "freeform",
};

const NAMES: ReadonlySet<string> = new Set(Object.values(GEOMETRY));
/** Whether words name a shape as a slide's lines do. */
export const isShapeName = (words: string): boolean => NAMES.has(words);

/** A preset geometry in a person's words: "roundRect" is a rounded rectangle. */
export function geometryWord(prst: string): string {
  return GEOMETRY[prst] ?? prst.replace(/([a-z])([A-Z0-9])/gu, "$1 $2").toLowerCase();
}

/** The presets by the words a person reads them in, and two that people write for an oval; none that is only a line. */
const PRESET_OF: ReadonlyMap<string, string> = new Map([
  ...[...Object.keys(GEOMETRY), ...Object.keys(presets)]
    .filter((prst) => !/^(?:line|lineInv|custom)$/u.test(prst))
    .map((prst) => [geometryWord(prst), prst] as const),
  ["ellipse", "ellipse"],
  ["circle", "ellipse"],
]);

/** The preset a shape's words name, as a slide's lines print them: "rounded rectangle" is roundRect; null for none. */
export const presetNamed = (words: string): string | null => PRESET_OF.get(words.trim().toLowerCase()) ?? null;

/** A shape class's label: "rounded rectangle, fill accent2, body font 16 pt bold lt1". */
export function shapeLabel(look: ClassLook): string {
  const parts = [
    ...(look.geometry === undefined ? [] : [geometryWord(look.geometry)]),
    ...(look.fill === undefined ? [] : [`fill ${look.fill.ref ?? look.fill.rgb}`]),
  ];
  const text = runWords(look);
  if (text.length > 0) parts.push(text.join(" "));
  return parts.join(", ");
}
