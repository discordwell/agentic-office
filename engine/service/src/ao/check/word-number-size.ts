// A page number in a Word file's header or footer that shows in another size than the words it stands among, "Page 2 of
// 7" with the figures larger: the run its field shows was given no look. Only one right behind a word or a slash is
// told of, since a number that stands apart is often large on purpose.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, fieldName, viewOf, type Named, type Piece, type WBlock, type WPara } from "../../core/index.ts";

export interface NumberSize {
  readonly at: "header" | "footer";
  /** In points. */
  readonly number: number;
  readonly words: number;
}

const COUNTS = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);
const BEHIND_WORD = /(?:\p{L}\.?|\/)\s*$/u;
/** Half points: one point more or less is no eyesore. */
const SEEN = 3;
/** The size of a run no style gives one, in half points. */
const PLAIN = "20";

type Text = Extract<Piece, { k: "text" }>;
type Field = Extract<Piece, { k: "field" }>;

const parasIn = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) =>
    b.k === "p" ? [b] : b.k === "sdt" ? parasIn(b.blocks) : b.k === "tbl" ? b.rows.flatMap((r) => r.cells.flatMap((c) => parasIn(c.blocks))) : [],
  );

const counts = (f: Field): boolean => COUNTS.has(fieldName(f.instr));

/** The texts of a line in their order and the fields that count pages among them, whole. */
const items = (pieces: readonly Piece[]): (Text | Field)[] =>
  pieces.flatMap((p) => {
    if (p.k === "text") return [p];
    if (p.k === "field") return counts(p) ? [p] : items(p.result);
    return p.k === "link" || p.k === "control" ? items(p.children) : [];
  });

const sizeOf = (t: Text): number => Number(t.props.sz ?? PLAIN);

/** Whether a run of the field states this size, in which Word may then show the number once it counts. */
function states(n: Named, f: Field, size: number): boolean {
  for (let i = f.at; i < (n.t.pair[f.end] ?? f.end); i++) if (n.name[i] === "w:sz" && attr(n, i, "w", "val") === `${size}`) return true;
  return false;
}

function inLine(n: Named, para: WPara, at: NumberSize["at"]): NumberSize[] {
  const all = items(para.pieces);
  return all.flatMap((f, k): NumberSize[] => {
    const before = all[k - 1];
    const shown = f.k === "field" ? f.result.find((x) => x.k === "text") : undefined;
    if (f.k !== "field" || before?.k !== "text" || shown === undefined || !BEHIND_WORD.test(before.text)) return [];
    const [number, words] = [sizeOf(shown), sizeOf(before)];
    return Math.abs(number - words) < SEEN || states(n, f, words) ? [] : [{ at, number: number / 2, words: words / 2 }];
  });
}

/** The page numbers of the file's headers and footers that show in another size than the word before them. */
export const numberSizes = (doc: OpenDocument): NumberSize[] =>
  viewOf(doc).wdoc.stories.flatMap((s) =>
    /^(?:hdr|ftr)/u.test(s.scope) ? parasIn(s.blocks).flatMap((p) => inLine(s.named, p, s.scope.startsWith("hdr") ? "header" : "footer")) : [],
  );
