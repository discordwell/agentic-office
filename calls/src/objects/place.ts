// Where a new object goes when the text edits of the same call are written: after the lines that the edits before it put
// after the same line, and where that line itself went, where it stood.
import type { Applied } from "@agentic-office/contracts";
import type { ChangeLine } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { Written } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Numbered } from "../change.ts";
import type { PlaceOf } from "./write.ts";

/** The line whose block stands for `l` in the text round it: a row's table. */
const outer = (l: Laid, lines: readonly Laid[]): Laid =>
  l.kind !== "row" ? l : (lines.findLast((x) => x.kind === "table" && x.scope === l.scope && x.path.length < l.path.length && x.path.every((k, i) => l.path[i] === k)) ?? l);

/** `receipts`: what the save of the text edits wrote. */
export function placesAfter(
  { lines }: Layout,
  texts: Numbered,
  written: Written,
  said: readonly ChangeLine[],
  receipts: readonly Applied[],
): PlaceOf {
  const deleted = new Set(receipts.flatMap((r) => r.changed.flatMap((u) => (u.change === "deleted" ? [u.anchor] : []))));
  const standing = (l: Laid): boolean => !deleted.has(l.line);
  const news = new Map<number, AnchorId>();
  for (const c of said) {
    const edit = c.k === "inserted" ? written.editAt(c.at) : undefined;
    const last = c.k === "inserted" ? c.anchors.at(-1) : undefined;
    if (edit !== undefined && last !== undefined) news.set(edit, last);
  }
  /** The last block that an edit before `until` put after the line. */
  const put = (l: Laid, until: number): AnchorId | undefined => {
    const [edit] = texts.findLast(([k, e]) => k < until && news.has(k) && (e as { readonly after?: unknown }).after === l.line) ?? [];
    return edit === undefined ? undefined : news.get(edit);
  };
  return ({ after, edit }) => {
    const at = lines.indexOf(after);
    for (let i = at; i >= 0; i--) {
      const l = lines[i] as Laid;
      const last = put(l, i === at ? edit : Number.POSITIVE_INFINITY);
      if (last !== undefined) return { where: "after", anchor: last };
      const block = outer(l, lines);
      if (l.scope === after.scope && standing(block)) return { where: "after", anchor: block.line };
    }
    const next = lines.slice(at + 1).find((l) => l.scope === after.scope && standing(l));
    return next === undefined ? { where: "after", anchor: after.line } : { where: "before", anchor: next.line };
  };
}
