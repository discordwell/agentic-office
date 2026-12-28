// Objects inside a run that the reader keeps whole: pictures, text boxes, embedded objects and symbols. Which
// construct each one is decides how the projection shows it (coverage table); this file only names it.
import type { ConstructId } from "@agentic-office/contracts";
import { equationLabel } from "@agentic-office/contracts/marks";
import { TOKEN } from "../xml/index.ts";
import { formOf, mathRead } from "./math.ts";
import type { InnerText } from "./model.ts";
import { attr, otherForm, type Named } from "./names.ts";

export interface ObjectFacts {
  readonly construct: ConstructId;
  readonly label: string;
  /** A picture's alt text, "" for none; null for an object that shows none. */
  readonly alt: string | null;
  /** The w:txbxContent of each text box in it: a group of shapes holds several; none where it is no text box. */
  readonly contents: readonly number[];
  /** What the pending changes inside an equation hold. */
  readonly within?: readonly InnerText[];
}

/** The first element named `name` inside element i, or -1. */
export function descendant(n: Named, i: number, name: string): number {
  const end = n.t.kind[i] === TOKEN.start ? (n.t.pair[i] ?? i) : i;
  for (let j = i + 1; j < end; j++) if (n.name[j] === name) return j;
  return -1;
}

/**
 * The elements named `name` inside element i, in order, but those inside another of them, and those of a form of an
 * mc:AlternateContent that is passed over (names.ts otherForm).
 */
export function outermost(n: Named, i: number, name: string): number[] {
  const end = n.t.kind[i] === TOKEN.start ? (n.t.pair[i] ?? i) : i;
  const out: number[] = [];
  for (let j = i + 1; j < end; j++) {
    if (n.name[j] === name) out.push(j);
    else if (!otherForm(n, j)) continue;
    if (n.t.kind[j] === TOKEN.start) j = n.t.pair[j] ?? j;
  }
  return out;
}

function quoted(s: string): string {
  return `"${s.replace(/\s+/g, " ").trim()}"`;
}

/** A w:drawing: an inline picture, a floating one, or a text box (ECMA-376 20.4). */
function drawing(n: Named, i: number): ObjectFacts {
  const contents = outermost(n, i, "w:txbxContent");
  const docPr = descendant(n, i, "wp:docPr");
  const name = docPr < 0 ? "" : (attr(n, docPr, "", "name") ?? "");
  const alt =
    docPr < 0
      ? ""
      : (attr(n, docPr, "", "descr") ?? "").trim() || (attr(n, docPr, "", "title") ?? "").trim();
  if (contents.length > 0)
    return { construct: "textbox", label: "text box", alt: null, contents };
  const floating = descendant(n, i, "wp:anchor") >= 0;
  const shown = name === "" ? "" : ` ${quoted(name)}`;
  return floating
    ? { construct: "drawing.floating", label: `floating picture${shown}`, alt, contents }
    : { construct: "drawing.inline", label: `picture${shown}`, alt, contents };
}

/** The elements VML draws a shape by, one that most pictures are first. */
export const VML_SHAPES: readonly string[] = ["v:shape", "v:group", "v:rect", "v:roundrect", "v:oval", "v:line"];
/** The shape whose alt text an older picture shows, or -1. */
export const vmlShape = (n: Named, el: number): number =>
  VML_SHAPES.map((name) => descendant(n, el, name)).find((s) => s >= 0) ?? -1;
/** The shape that sizes an older picture, or -1: a group's own, as those in it are measured in its units. */
export const vmlFrame = (n: Named, el: number): number =>
  VML_SHAPES.map((name) => descendant(n, el, name)).reduce((least, s) => (s >= 0 && (least < 0 || s < least) ? s : least), -1);

/** A VML w:pict: a text box when it holds one, otherwise a picture. */
function pict(n: Named, i: number): ObjectFacts {
  const contents = outermost(n, i, "w:txbxContent");
  if (contents.length > 0)
    return { construct: "textbox", label: "text box", alt: null, contents };
  const shape = vmlShape(n, i);
  const alt = shape < 0 ? "" : (attr(n, shape, "", "alt") ?? "").trim();
  return {
    construct: "drawing.inline",
    label: "picture",
    alt,
    contents,
  };
}

function symbol(n: Named, i: number): ObjectFacts {
  const font = attr(n, i, "w", "font") ?? "";
  const char = (attr(n, i, "w", "char") ?? "").toUpperCase();
  return {
    construct: "symbol",
    label: `symbol ${char}${font === "" ? "" : ` ${font}`}`,
    alt: null,
    contents: [],
  };
}

/** An equation, with its linear form where it has one, and its pending changes (math.ts). */
function equation(n: Named, i: number): ObjectFacts {
  const read = mathRead(n, i);
  const label = equationLabel(read === null ? null : formOf(read.parts));
  const within = read === null || read.changed.length === 0 ? {} : { within: read.changed };
  return { construct: "symbol", label, alt: null, contents: [], ...within };
}
const EMBEDDED: ObjectFacts = {
  construct: "drawing.inline",
  label: "embedded object",
  alt: null,
  contents: [],
};
const OBJECTS: Readonly<Record<string, (n: Named, i: number) => ObjectFacts>> = {
  "w:drawing": drawing,
  "w:pict": pict,
  "w:object": () => EMBEDDED,
  "w:sym": symbol,
  "m:oMath": equation,
  "m:oMathPara": equation,
};

/** The facts of a run's object child, or null when the element is not one. */
export function objectFacts(n: Named, i: number): ObjectFacts | null {
  return OBJECTS[n.name[i] ?? ""]?.(n, i) ?? null;
}
