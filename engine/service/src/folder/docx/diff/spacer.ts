// A new line with no words. One whose [ ] says what an empty paragraph of the document's own says, as the "[0 pt after] "
// under each of its tables, is another such paragraph, a copy of that one. Any other is refused by itself: the lines
// around it are saved (places.ts apart), and its refusal offers a line for its space (problems.ts spacer), the next line
// with words given 12 pt before, else the line before it 12 pt after, and 12 pt more than the line has where it has that
// much already, by its own words or its style, so the line offered never keeps the space it has, which would change
// nothing.
import type { AnchorId } from "@agentic-office/types";
import type { BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { blockText, type BlockLine } from "./line.ts";
import type { Spaced } from "./problems.ts";
import type { Entry } from "./seq.ts";

/** The space an empty line was typed for, about a line of body text. */
const GAP = 12;
const SPACE = /^(\d+(?:\.\d+)?) pt (before|after)$/u;

const withWords = (e: Entry | undefined): BlockLine | null =>
  e?.line.kind === "block" && e.line.text.some((t) => t.t !== "text" || t.text.trim() !== "")
    ? e.line
    : null;

/** The style of a line's paragraph: its tag's, its block's, else its marker's with no tag. */
export function styleOf(view: BaseView, line: BlockLine, heading: (level: number) => string): string {
  const tag = tagOf(line.meta);
  if (tag !== null) return tag;
  const b = line.anchor === "new" ? undefined : view.entries.get(line.anchor)?.block;
  if (b !== undefined && "style" in b) return b.style;
  if (line.marker?.m === "heading") return heading(line.marker.level);
  return view.defaults.get(line.marker === null ? "" : "-") ?? "Normal";
}

const NO_HEADING = (): string => "Heading 1";

/** What a line's [ ] says, its style by name whether it is said or not, its words in any order. */
const said = (view: BaseView, line: BlockLine): string => {
  const tag = tagOf(line.meta);
  return [styleOf(view, line, NO_HEADING), ...line.meta.filter((m) => m !== tag).sort()].join(" · ");
};

/** The nearest empty paragraph of the document whose line says what the empty new line at `k` says; null for none. */
export function emptyLike(view: BaseView, entries: readonly Entry[], k: number, line: BlockLine): AnchorId | null {
  if (line.marker !== null || line.label !== null) return null;
  const asked = said(view, line);
  let like: { readonly a: AnchorId; readonly d: number } | null = null;
  for (const [j, { base }] of entries.entries()) {
    if (base?.block?.kind !== "paragraph" || base.block.inCell !== null || base.block.text !== "") continue;
    if (base.line?.kind !== "block" || said(view, base.line) !== asked) continue;
    const d = Math.abs(j - k);
    if (like === null || d < like.d) like = { a: base.block.anchor, d };
  }
  return like?.a ?? null;
}

/**
 * The line the empty line at `k` gives its space to, written with that space; null where neither line beside it has
 * words. `heading`: the style a new heading of a level takes.
 */
export function spacedLine(
  view: BaseView,
  entries: readonly Entry[],
  k: number,
  heading: (level: number) => string,
): Spaced | null {
  const next = withWords(entries[k + 1]);
  const line = next ?? withWords(entries[k - 1]);
  if (line === null) return null;
  const side = next === null ? "after" : "before";
  const own = line.meta.map((m) => SPACE.exec(m)).find((m) => m !== null && m[2] === side);
  const has = own?.[1] ?? view.base.gaps?.get(styleOf(view, line, heading))?.[side] ?? 0;
  const want = Number(has) < GAP ? GAP : Number(has) + GAP;
  const meta = [...line.meta.filter((m) => m !== own?.[0]), `${want} pt ${side}`];
  return {
    at: line.at,
    line: blockText(line.anchor === "new" ? null : line.anchor, { ...line, meta }),
    side,
  };
}
