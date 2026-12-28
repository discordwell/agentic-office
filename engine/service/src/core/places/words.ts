// A paragraph's own words, element by element: what its runs show, the codes of its fields between, and nothing of a
// pending deletion or of a text box that hangs on it, whose paragraphs are paragraphs of their own.
import { attr, type Named } from "../wml/index.ts";
import { textContent, TOKEN } from "../xml/index.ts";

export type AtomKind = "text" | "gap" | "begin" | "code" | "separate" | "end";

/** One child of a run. */
export interface Atom {
  readonly kind: AtomKind;
  readonly el: number;
  readonly run: number;
  /** The words of a text or a hyphen, or the code of a field; what no name holds for any other. */
  readonly text: string;
}

/** What stands in a paragraph's text where something that is no word does: a tab, a line break, a picture, a field. */
export const GAP = "\uFFFC";

/** What holds none of a paragraph's own words. */
const APART = new Set(["w:pPr", "w:rPr", "w:sdtPr", "w:sdtEndPr", "w:del", "w:moveFrom", "w:txbxContent", "w:instrText"]);
/** What a run holds that shows nothing: where a line broke to a new page when the file was last saved. */
const UNSEEN = new Set(["w:rPr", "w:lastRenderedPageBreak"]);
/** Signs that a run holds as elements of their own. */
const LETTERS: Readonly<Record<string, string>> = { "w:noBreakHyphen": "\u2011", "w:softHyphen": "\u00AD" };
const MARKERS: Readonly<Record<string, AtomKind>> = { begin: "begin", separate: "separate", end: "end" };

const isElement = (n: Named, i: number): boolean => n.t.kind[i] === TOKEN.start || n.t.kind[i] === TOKEN.empty;
/** The token after element `i` and all in it. */
export const past = (n: Named, i: number): number => (n.t.kind[i] === TOKEN.start ? (n.t.pair[i] ?? i) : i) + 1;

/** The atoms of the runs in element `el`, in reading order; of a paragraph, those of no paragraph in it. */
export function atomsIn(n: Named, el: number): Atom[] {
  const out: Atom[] = [];
  const own = n.name[el] === "w:p";
  const end = past(n, el);
  for (let i = el + 1; i < end; ) {
    if (!isElement(n, i)) {
      i += 1;
      continue;
    }
    const name = n.name[i] ?? "";
    const parent = n.t.parent[i] ?? -1;
    const letter = LETTERS[name];
    if (n.name[parent] === "w:r" && UNSEEN.has(name)) i = past(n, i);
    else if (n.name[parent] === "w:r") {
      const kind = name === "w:t" || letter !== undefined ? "text" : name === "w:instrText" ? "code" : name === "w:fldChar" ? (MARKERS[attr(n, i, "w", "fldCharType") ?? ""] ?? "gap") : "gap";
      out.push({ kind, el: i, run: parent, text: letter ?? (kind === "text" || kind === "code" ? textContent(n.t, i) : GAP) });
      i = past(n, i);
    } else i = APART.has(name) || (own && name === "w:p") ? past(n, i) : i + 1;
  }
  return out;
}

/** The paragraphs of a part, those in cells, controls and text boxes too, in the order of the XML. */
export function paragraphsOf(n: Named): number[] {
  const out: number[] = [];
  for (let i = 0; i < n.t.count; i++) if (n.name[i] === "w:p") out.push(i);
  return out;
}

/** Whether an element stands in the copy of a text box that only old programs read. */
export const isTwin = (n: Named, i: number): boolean => around(n, i, new Set(["mc:Fallback"])) >= 0;

/** The nearest element round `i` of one of these names, or -1; none past `stop`. */
export function around(n: Named, i: number, names: ReadonlySet<string>, stop: ReadonlySet<string> = new Set()): number {
  for (let el = n.t.parent[i] ?? -1; el >= 0; el = n.t.parent[el] ?? -1) {
    const name = n.name[el] ?? "";
    if (names.has(name)) return el;
    if (stop.has(name)) return -1;
  }
  return -1;
}
