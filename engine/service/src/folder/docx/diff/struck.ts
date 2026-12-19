// A new comment whose words the agent's line no longer holds: words this save deletes or a pending deletion strikes.
// Tracked, the save puts it on the struck words (core/comments/struck.ts) from the block that lists their deletion: the
// line itself, or, for a line or row the save takes out, the line or row the projection lists that deletion under
// (projection/flatten.ts, table-view.ts), and for a row a pending deletion took, the row that lists it; on a row, the
// cell paragraph whose pending deletion strikes words of the quote, where the core finds them as in a paragraph
// (core/comments/struck.ts). Words this save deletes, direct, go with the save, so the comment is refused in words
// that say so and name the ways that work.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FolderLine } from "@agentic-office/contracts/folder";
import { pendingLine } from "@agentic-office/contracts/view";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId } from "@agentic-office/types";
import { listedUnder } from "../render/attach.ts";
import type { BaseEntry, BaseView } from "./base.ts";

export type StruckTarget =
  | { readonly k: "on"; readonly anchor: AnchorId }
  | { readonly k: "refused"; readonly said: string };

const gone = (quote: string): string =>
  `This save deletes "${quote}" outright, since it does not track changes, so a comment has no words to sit on: quote words the line keeps, or delete them in a tracked save, where a comment can quote struck words.`;

/** The words a line shows now, a row's cell by cell. */
function nowText(now: FolderLine | undefined): string {
  if (now?.kind === "block") return tokensMatchText(now.text);
  if (now?.kind === "row") return now.cells.flat().map(tokensMatchText).join("\n");
  return "";
}

/** A base block's words, a row's cell paragraphs' too. */
function baseTexts(view: BaseView, e: BaseEntry): string[] {
  if ("text" in e.block) return [e.block.text];
  return (e.cells ?? []).flat().flatMap((a) => {
    const b = view.base.blocks.get(a)?.block;
    return b !== undefined && "text" in b ? [b.text] : [];
  });
}

/** A row's first cell paragraph, which lists what the row lists (projection/table-view.ts). */
const firstCell = (e: BaseEntry): AnchorId | null => e.cells?.[0]?.[0] ?? null;

const isRow = (b: ProjectedBlock): b is Extract<ProjectedBlock, { kind: "row" }> =>
  b.kind === "row";

/**
 * The block that lists the deletion of `e`, a line or row this save takes out: for a row the next row of its table
 * the save keeps, else the last one before it; for any other line the next text line or row it keeps, else the last
 * text line before it. Its anchor, a row's first cell paragraph's; null for none.
 */
function listingOf(
  lines: readonly BaseEntry[],
  kept: ReadonlySet<string>,
  e: BaseEntry,
): AnchorId | null {
  const at = lines.indexOf(e);
  const keptAt = (x: BaseEntry): boolean => kept.has(x.anchor);
  if (isRow(e.block)) {
    const table = e.block.table;
    const rows = (xs: readonly BaseEntry[]) =>
      xs.filter((x) => isRow(x.block) && x.block.table === table && keptAt(x));
    const row = rows(lines.slice(at + 1))[0] ?? rows(lines.slice(0, at)).at(-1);
    return row === undefined ? null : firstCell(row);
  }
  const shown = (x: BaseEntry): boolean => keptAt(x) && ("text" in x.block || isRow(x.block));
  const next = lines.slice(at + 1).find(shown);
  if (next !== undefined) return "text" in next.block ? next.anchor : firstCell(next);
  return lines.slice(0, at).findLast((x) => keptAt(x) && "text" in x.block)?.anchor ?? null;
}

/** The one cell paragraph of a row whose pending deletion strikes words of `expect`, or null for none or several. */
function struckCell(view: BaseView, owner: BaseEntry, expect: string): StruckTarget | null {
  const struck = (owner.cells ?? []).flat().filter((a) => {
    const b = view.base.blocks.get(a)?.block;
    return (
      b !== undefined &&
      "text" in b &&
      b.pending.some((x) => {
        const words = x.text.trim();
        return x.kind === "deletion" && words !== "" && (expect.includes(words) || words.includes(expect));
      })
    );
  });
  const one = struck.length === 1 ? struck[0] : undefined;
  return one === undefined ? null : { k: "on", anchor: one };
}

/**
 * Where a new comment on `expect` goes when the owner's line no longer shows it, or why it cannot; null when the
 * owner's line shows it or nothing here holds it. `kept`: the base anchors the agent's lines keep.
 */
export function struckTarget(
  view: BaseView,
  kept: ReadonlySet<string>,
  owner: BaseEntry,
  now: FolderLine | undefined,
  quote: string,
  expect: string,
): StruckTarget | null {
  if (nowText(now).includes(expect)) return null;
  const lines = view.groups.get(owner.group) ?? [];
  const here = lines.indexOf(owner);
  const taken = lines
    .filter((e) => !kept.has(e.anchor) && baseTexts(view, e).some((t) => t.includes(expect)))
    .sort((a, b) => Math.abs(lines.indexOf(a) - here) - Math.abs(lines.indexOf(b) - here))[0];
  const own = baseTexts(view, owner).some((t) => t.includes(expect));
  if (view.tracked !== true)
    return own || taken !== undefined
      ? { k: "refused", said: gone(quote) }
      : struckCell(view, owner, expect);
  if (own) return null;
  if (taken !== undefined) {
    const anchor = listingOf(lines, kept, taken);
    return anchor === null ? null : { k: "on", anchor };
  }
  // A row a pending deletion took is listed under this row: its first cell paragraph lists that row's words.
  const struckRow =
    isRow(owner.block) &&
    listedUnder(view.base)(owner.block).some(
      (p) => p.kind === "row_deletion" && pendingLine(p).includes(expect),
    );
  const cell = firstCell(owner);
  return struckRow && cell !== null ? { k: "on", anchor: cell } : struckCell(view, owner, expect);
}
