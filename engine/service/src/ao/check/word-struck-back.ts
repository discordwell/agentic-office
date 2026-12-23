// Two markups of one draft, a later one made anew from it: a paragraph that the earlier one strikes whole, and that
// stands in the later one as text that nobody changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { WBlock, WPara } from "../../core/index.ts";
import { wordRead } from "./word-read.ts";
import { bodyOf, texts } from "./word-refused.ts";

/** Words below which a paragraph says too little to be known again. */
const LONG = 8;
/** Past this many the later one takes back what the earlier one struck. */
const FEW = 3;
/** The share of what the earlier one strikes that the later one strikes too, where it goes on from it. */
const GOES_ON = 0.5;

interface Marked {
  /** What each paragraph with a strike in it has struck, and those struck whole. */
  readonly struck: ReadonlySet<string>;
  readonly whole: ReadonlySet<string>;
  readonly plain: ReadonlySet<string>;
}

/** Each paragraph, those too whose mark is struck with them, which the view leaves out. */
const parasIn = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) => (b.k === "sdt" ? parasIn(b.blocks) : b.k === "tbl" ? b.rows.flatMap((r) => r.cells.flatMap((c) => parasIn(c.blocks))) : [b]));

function markedIn(doc: OpenDocument): Marked {
  const [struck, whole, plain] = [new Set<string>(), new Set<string>(), new Set<string>()];
  for (const { pieces } of parasIn(bodyOf(wordRead(doc)))) {
    const all = [...texts(pieces)].filter((p) => p.text.trim() !== "");
    const out = all.filter((p) => p.revs.some((r) => r.kind === "del" || r.kind === "moveFrom"));
    const text = (of: typeof all): string => of.map((p) => p.text).join("").replace(/\s+/gu, " ").trim();
    if (out.length > 0) struck.add(text(out));
    if (out.length > 0 && out.length === all.length) whole.add(text(all));
    if (all.length > 0 && all.every((p) => p.revs.length === 0)) plain.add(text(all));
  }
  return { struck, whole, plain };
}

/** Those paragraphs; none where the later markup does not go on from the earlier. */
export function struckBack(earlier: OpenDocument, later: OpenDocument): readonly string[] {
  const [a, b] = [markedIn(earlier), markedIn(later)];
  const back = [...a.whole].filter((t) => b.plain.has(t) && !a.plain.has(t) && !b.struck.has(t) && t.split(" ").length >= LONG);
  const still = [...a.struck].filter((t) => b.struck.has(t)).length;
  return back.length <= FEW && still >= a.struck.size * GOES_ON ? back : [];
}
