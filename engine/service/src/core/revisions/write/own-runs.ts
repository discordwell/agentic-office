// A moved paragraph's own runs: the paragraph's words as the accepted view shows them, in the runs that hold them, each
// with its properties as they are, so a word keeps a look no line shows, such as capitals or letter spacing. A pending
// insertion's words are plain runs of it, a pending deletion's stay behind, and so does a pending change of a run's
// look: the revisions are the old place's. A link goes around its runs as it is, to the address it has in the part. A
// field goes with its code and its result, a w:fldSimple as the runs of a field, since a change holds none. A picture in
// the line goes with its run.
import { attr, child, children, fieldName, type Named, type Piece, type WPara } from "../../wml/index.ts";
import { elementRange, escapeText, tokenText } from "../../xml/index.ts";
import { removes } from "../read/shape.ts";
import { wAt } from "./xml.ts";

/** What a run holds of a paragraph's words. */
const WORDS = new Set([
  "w:t",
  "w:tab",
  "w:ptab",
  "w:br",
  "w:cr",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:fldChar",
  "w:instrText",
  "w:sym",
  "w:drawing",
  "w:pict",
  "mc:AlternateContent",
]);
const INSERTED = new Set(["w:ins", "w:moveTo"]);
/** Elements around runs that are no change, kept around them, and their properties. */
const AROUND = new Set(["w:smartTag", "w:customXml", "w:dir", "w:bdo"]);
const AROUND_PROPS = new Set(["w:smartTagPr", "w:customXmlPr"]);
/** What stands between runs, on a paragraph's words. */
const MARKS = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:permStart",
  "w:permEnd",
]);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};
const closing = (n: Named, el: number): string => tokenText(n.t, n.t.pair[el] ?? el);

/** Fields that read the same wherever their paragraph stands, or that a write refreshes (ops/refs.ts), a caption's number among them. */
const MOVING = new Set(["REF", "PAGEREF", "NOTEREF", "DOCPROPERTY", "MERGEFIELD", "DATE", "SEQ"]);
const movesWithWords = (instr: string): boolean => MOVING.has(fieldName(instr));

/**
 * Whether a piece is words a run holds, or none of the paragraph's: a comment's end, or what a change takes out. Words
 * no line shows are `hidden`'s to take.
 */
function held(p: Piece, hidden: boolean): boolean {
  const all = (xs: readonly Piece[]): boolean => xs.every((x) => held(x, hidden));
  if (p.k === "link") return all(p.children);
  if (p.k === "mark" || ("revs" in p && removes(p.revs))) return true;
  if (p.k === "field")
    return p.box === undefined && p.end >= 0 && movesWithWords(p.instr) && all(p.result);
  if (p.k === "object") return p.construct === "drawing.inline" && p.alt !== null;
  return (p.k === "text" || p.k === "tab" || p.k === "break") && (hidden || p.props.vanish !== true);
}

/**
 * Whether a paragraph's shown words are all text, tabs, line breaks, pictures and such fields, which its runs alone hold.
 * `hidden`: words set hidden count as such too.
 */
export const heldByRuns = (para: WPara, hidden = false): boolean =>
  para.pieces.every((p) => held(p, hidden));

/** A run without its pending look change; "" for one that holds no words. */
function ownRun(n: Named, run: number): string {
  const kids = children(n, run);
  const words = kids.filter((c) => WORDS.has(n.name[c] ?? ""));
  if (words.length === 0) return "";
  const rPr = child(n, run, "w:rPr");
  const change = rPr < 0 ? -1 : child(n, rPr, "w:rPrChange");
  const whole = rPr < 0 ? "" : source(n, rPr);
  const look = change < 0 ? whole : whole.replace(source(n, change), "");
  return `${tokenText(n.t, run)}${look}${words.map((c) => source(n, c)).join("")}${closing(n, run)}`;
}

/** Markup of runs, and what stands in no change: links, each whole with its runs already in one, and marks. */
type Part = { readonly runs: string } | { readonly link: string };

/** Each stretch of runs between two links in a change. */
const wrapped = (parts: readonly Part[], wrap: (runs: string) => string): string => {
  const out: string[] = [];
  let runs = "";
  for (const p of [...parts, { link: "" }]) {
    if ("runs" in p) runs += p.runs;
    else {
      out.push(runs === "" ? "" : wrap(runs), p.link);
      runs = "";
    }
  }
  return out.join("");
};

/** A content control round runs as it goes along, from its element and the markup of what it holds, its runs in changes of their own. */
export type ControlCopy = (el: number, inner: string) => string;

/** A w:fldSimple as the runs of a field: its code between its begin and separate marks, its result, its end. */
function asRuns(n: Named, el: number, wrap: (runs: string) => string, marks: boolean, control?: ControlCopy): string {
  const w = wAt(n.t, el);
  const mark = (type: string): string =>
    `<${w.el("r")}><${w.el("fldChar")} ${w.el("fldCharType")}="${type}"/></${w.el("r")}>`;
  const code = escapeText(attr(n, el, "w", "instr") ?? "");
  const text = `<${w.el("instrText")} xml:space="preserve">${code}</${w.el("instrText")}>`;
  const instr = `<${w.el("r")}>${text}</${w.el("r")}>`;
  const result = wrapped(partsIn(n, el, wrap, marks, control), (runs) => runs);
  return `${mark("begin")}${instr}${mark("separate")}${result}${mark("end")}`;
}

function partsIn(n: Named, el: number, wrap: (runs: string) => string, marks: boolean, control?: ControlCopy): Part[] {
  return children(n, el).flatMap((c): Part[] => {
    const name = n.name[c] ?? "";
    if (marks && MARKS.has(name)) return [{ link: source(n, c) }];
    if (marks && child(n, c, "w:commentReference") >= 0) return [{ runs: source(n, c) }];
    if (name === "w:r") return [{ runs: ownRun(n, c) }];
    if (INSERTED.has(name)) return partsIn(n, c, wrap, marks, control);
    if (name === "w:sdt" && control !== undefined) return [{ link: control(c, wrapped(partsIn(n, child(n, c, "w:sdtContent"), wrap, marks, control), wrap)) }];
    if (name === "w:hyperlink") {
      const inner = wrapped(partsIn(n, c, wrap, marks, control), wrap);
      return inner === "" ? [] : [{ link: `${tokenText(n.t, c)}${inner}${closing(n, c)}` }];
    }
    if (name === "w:fldSimple") return [{ runs: asRuns(n, c, wrap, marks, control) }];
    if (!AROUND.has(name)) return [];
    const inner = wrapped(partsIn(n, c, wrap, marks, control), (runs) => runs);
    const props = children(n, c).filter((x) => AROUND_PROPS.has(n.name[x] ?? ""));
    return inner === ""
      ? []
      : [
          {
            runs: `${tokenText(n.t, c)}${props.map((x) => source(n, x)).join("")}${inner}${closing(n, c)}`,
          },
        ];
  });
}

/**
 * The runs of paragraph `p` that hold the words it shows, as markup, each stretch of them in the change `wrap` writes:
 * a link's in one of its own inside it, since a change holds no link (ECMA-376 CT_RunTrackChange). With `marks`, the
 * bookmarks and comments on them too, for a paragraph that leaves the file at once; with `control`, the content
 * controls among them, which are left out else.
 */
export const ownRuns = (
  n: Named,
  p: number,
  wrap: (runs: string) => string,
  marks: boolean,
  control?: ControlCopy,
): string => wrapped(partsIn(n, p, wrap, marks, control), wrap);
