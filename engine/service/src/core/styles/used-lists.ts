// The lists a document's body uses, for a file made like it (starters/like.ts): each definition its paragraphs number
// by, directly or through their style, the one most of them use first, with the style most of its items have. A
// heading's numbers are no list, and a definition no paragraph uses, as a generator leaves one, is no look of its.
import type { OwnList } from "@agentic-office/contracts";
import type { WBlock, WDoc, WPara } from "../wml/index.ts";
import { headingLevel, styleNumbering } from "./styles.ts";
import { levelsOf } from "./numbering.ts";

const paragraphs = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) =>
    b.k === "p"
      ? [b]
      : b.k === "sdt"
        ? paragraphs(b.blocks)
        : b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))),
  );

/** The entries of a count, the greatest first, those alike in the order they were met. */
const most = <K>(count: ReadonlyMap<K, number>): K[] =>
  [...count].sort((a, b) => b[1] - a[1]).map(([k]) => k);

export function listsUsed({ stories, sheet, numbering }: WDoc): OwnList[] {
  const uses = new Map<string, number>();
  const styles = new Map<string, Map<string | null, number>>();
  for (const p of stories.filter((s) => s.scope === "body").flatMap((s) => paragraphs(s.blocks))) {
    const numId = p.numPr?.numId ?? styleNumbering(sheet, p.styleId)?.numId;
    const num = numId === undefined || numId === null ? undefined : numbering.nums.get(numId);
    if (num === undefined || headingLevel(sheet, p.styleId, p.outlineLvl) !== null) continue;
    const abstract = levelsOf(numbering, sheet, num.abstract);
    const of = styles.get(abstract) ?? new Map<string | null, number>();
    uses.set(abstract, (uses.get(abstract) ?? 0) + 1);
    styles.set(abstract, of.set(p.styleId, (of.get(p.styleId) ?? 0) + 1));
  }
  return most(uses).map((abstract) => ({
    abstract,
    style: most(styles.get(abstract) ?? new Map<string | null, number>())[0] ?? null,
  }));
}
