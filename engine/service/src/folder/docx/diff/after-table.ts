// The space above a new plain line or list item under a new table, which would else sit tight against the table's foot:
// as much as the line under the nearest of the document's other tables has, else as much as the line's own style leaves
// after its paragraphs. A line that gives its own space before, or whose style has some, keeps that; one of another
// style, as a caption or a heading, stands as its style has it, and one with no words is itself the space. A line whose
// [ ] names the style it would have without, as [Normal], is plain.
import type { BaseEntry, BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { metaLook } from "./looks.ts";
import type { BlockLine } from "./line.ts";
import { wordless } from "./mark-look.ts";
import type { Entry } from "./seq.ts";
import { styleOf } from "./spacer.ts";

const NO_HEADING = (): string => "Heading 1";

/** The space before a line's paragraph, in points: its own, else its style's. */
const before = (view: BaseView, line: BlockLine): number =>
  metaLook(line.meta)?.spaceBefore ??
  view.base.gaps?.get(styleOf(view, line, NO_HEADING))?.before ??
  0;

/** The space above the plain line under the nearest table before entry `order` of the body, else after; null for none. */
function theirs(view: BaseView, order: number): number | null {
  const seq = view.groups.get("body") ?? [];
  const under = seq.flatMap((e, k): { readonly e: BaseEntry; readonly space: number }[] => {
    const prior = seq[k - 1]?.block;
    if (prior?.kind !== "row" || e.line.kind !== "block" || e.block.kind !== "paragraph") return [];
    return e.block.text.trim() === "" ? [] : [{ e, space: before(view, e.line) }];
  });
  const above = under.filter((x) => x.e.order < order).at(-1);
  return (above ?? under[0])?.space ?? null;
}

/** The points of space before to give the new line at entry `k`, which stands under a new table; 0: none. */
export function spaceUnder(view: BaseView, entries: readonly Entry[], k: number): number {
  const line = entries[k]?.line;
  if (line?.kind !== "block" || wordless(line)) return 0;
  const tag = tagOf(line.meta);
  const plain = view.defaults.get(line.marker === null ? "" : "-") ?? "Normal";
  if ((tag !== null && tag !== plain) || line.marker?.m === "heading") return 0;
  if (metaLook(line.meta)?.spaceBefore !== undefined || before(view, line) > 0) return 0;
  const gap = view.base.gaps?.get(styleOf(view, line, NO_HEADING))?.after ?? 0;
  const order = entries.slice(0, k).findLast((e) => e.base !== null)?.base?.order ?? -1;
  return theirs(view, order + 1) ?? gap;
}
