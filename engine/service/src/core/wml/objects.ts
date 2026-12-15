// Objects inside a run that the reader keeps whole: pictures, text boxes, embedded objects and symbols. Which
// construct each one is decides how the projection shows it (coverage table); this file only names it.
import type { ConstructId } from "@agentic-office/contracts";
import { equationLabel } from "@agentic-office/contracts/marks";
import { TOKEN } from "../xml/index.ts";
import { formOf, mathRead } from "./math.ts";
import type { InnerText } from "./model.ts";
import { attr, type Named } from "./names.ts";

export interface ObjectFacts {
  readonly construct: ConstructId;
  readonly label: string;
  readonly alt: "present" | "absent" | "n/a";
  /** The w:txbxContent of a text box, or -1. */
  readonly content: number;
  /** What the pending changes inside an equation hold. */
  readonly within?: readonly InnerText[];
}

/** The first element named `name` inside element i, or -1. */
export function descendant(n: Named, i: number, name: string): number {
  const end = n.t.kind[i] === TOKEN.start ? (n.t.pair[i] ?? i) : i;
  for (let j = i + 1; j < end; j++) if (n.name[j] === name) return j;
  return -1;
}

function quoted(s: string): string {
  return `"${s.replace(/\s+/g, " ").trim()}"`;
}

/** A w:drawing: an inline picture, a floating one, or a text box (ECMA-376 20.4). */
function drawing(n: Named, i: number): ObjectFacts {
  const content = descendant(n, i, "w:txbxContent");
  const docPr = descendant(n, i, "wp:docPr");
  const name = docPr < 0 ? "" : (attr(n, docPr, "", "name") ?? "");
  const alt =
    docPr < 0
      ? ""
      : (attr(n, docPr, "", "descr") ?? "").trim() || (attr(n, docPr, "", "title") ?? "").trim();
  const altText = alt === "" ? "absent" : "present";
  if (content >= 0) return { construct: "textbox", label: "text box", alt: "n/a", content };
  const floating = descendant(n, i, "wp:anchor") >= 0;
  const shown = name === "" ? "" : ` ${quoted(name)}`;
  return floating
    ? { construct: "drawing.floating", label: `floating picture${shown}`, alt: altText, content }
    : { construct: "drawing.inline", label: `picture${shown}`, alt: altText, content };
}

/** A VML w:pict: a text box when it holds one, otherwise a picture. */
function pict(n: Named, i: number): ObjectFacts {
  const content = descendant(n, i, "w:txbxContent");
  if (content >= 0) return { construct: "textbox", label: "text box", alt: "n/a", content };
  const shape = descendant(n, i, "v:shape");
  const alt = shape < 0 ? "" : (attr(n, shape, "", "alt") ?? "").trim();
  return {
    construct: "drawing.inline",
    label: "picture",
    alt: alt === "" ? "absent" : "present",
    content,
  };
}

function symbol(n: Named, i: number): ObjectFacts {
  const font = attr(n, i, "w", "font") ?? "";
  const char = (attr(n, i, "w", "char") ?? "").toUpperCase();
  return {
    construct: "symbol",
    label: `symbol ${char}${font === "" ? "" : ` ${font}`}`,
    alt: "n/a",
    content: -1,
  };
}

/** An equation, with its linear form where it has one, and its pending changes (math.ts). */
function equation(n: Named, i: number): ObjectFacts {
  const read = mathRead(n, i);
  const label = equationLabel(read === null ? null : formOf(read.parts));
  const within = read === null || read.changed.length === 0 ? {} : { within: read.changed };
  return { construct: "symbol", label, alt: "n/a", content: -1, ...within };
}
const EMBEDDED: ObjectFacts = {
  construct: "drawing.inline",
  label: "embedded object",
  alt: "n/a",
  content: -1,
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
