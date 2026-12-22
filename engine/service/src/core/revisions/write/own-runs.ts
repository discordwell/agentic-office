// A moved paragraph's own runs: the paragraph's words as the accepted view shows them, in the runs that hold them, each
// with its properties as they are, so a word keeps a look no line shows, such as capitals or letter spacing. A pending
// insertion's words are plain runs of it, a pending deletion's stay behind, and so does a pending change of a run's
// look: the revisions are the old place's.
import { child, children, type Named, type Piece, type WPara } from "../../wml/index.ts";
import { elementRange, tokenText } from "../../xml/index.ts";
import { removes } from "../read/shape.ts";

/** What a run holds of a paragraph's words. */
const WORDS = new Set([
  "w:t",
  "w:tab",
  "w:ptab",
  "w:br",
  "w:cr",
  "w:noBreakHyphen",
  "w:softHyphen",
]);
const INSERTED = new Set(["w:ins", "w:moveTo"]);
/** Elements around runs that are no change, kept around them, and their properties. */
const AROUND = new Set(["w:smartTag", "w:customXml", "w:dir", "w:bdo"]);
const AROUND_PROPS = new Set(["w:smartTagPr", "w:customXmlPr"]);

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};
const closing = (n: Named, el: number): string => tokenText(n.t, n.t.pair[el] ?? el);

/** Whether a piece is words a run holds, or none of the paragraph's: a comment's end, or what a change takes out. */
function held(p: Piece): boolean {
  if (p.k === "mark" || ("revs" in p && removes(p.revs))) return true;
  return (p.k === "text" || p.k === "tab" || p.k === "break") && p.props.vanish !== true;
}

/** Whether a paragraph's shown words are all text, tabs and line breaks, which its runs alone hold. */
export const heldByRuns = (para: WPara): boolean => para.pieces.every(held);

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

function runsIn(n: Named, el: number): string {
  return children(n, el)
    .map((c) => {
      const name = n.name[c] ?? "";
      if (name === "w:r") return ownRun(n, c);
      if (INSERTED.has(name)) return runsIn(n, c);
      if (!AROUND.has(name)) return "";
      const inner = runsIn(n, c);
      const props = children(n, c).filter((x) => AROUND_PROPS.has(n.name[x] ?? ""));
      return inner === ""
        ? ""
        : `${tokenText(n.t, c)}${props.map((x) => source(n, x)).join("")}${inner}${closing(n, c)}`;
    })
    .join("");
}

/** The runs of paragraph `p` that hold the words it shows, as markup. */
export const ownRuns = (n: Named, p: number): string => runsIn(n, p);
