// A read-back's fault on a line, as what the line would read once saved and the line that works instead. A paragraph
// line written among a list's items that the save made one of them (a [like] of an item copies its numbering) names
// its number there, the number the list's next item would take, and the line with the items' indent as its own.
import type { FolderLine, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { blockContent, LIKE, lineText } from "../docx/diff/index.ts";
import { coreFault } from "./problems.ts";

type Shown = Exclude<FolderLine, { kind: "attach" }>;
type Block = Extract<Shown, { kind: "block" }>;

/** The read-back's word for a line whose kind or list level differs (readback.ts tagDiffers). */
export const KIND = "the line's kind or level";

export interface ReadSides {
  /** The rendering's lines, in order, and the place of the one that differs. */
  readonly lines: readonly Shown[];
  readonly at: number;
  /** The base's line of each anchor. */
  readonly was: ReadonlyMap<string, Shown>;
  /** Each list item's indent as look words (render/source.ts). */
  readonly indents: ReadonlyMap<AnchorId, readonly string[]> | undefined;
}

/** A look word of a line's left or first-line indent, which the items' indent replaces on the line that works. */
const INDENT = /^(?:indent|first line|hanging) /u;

/** The line's words with no {anchor}. */
const content = (l: Shown): string =>
  l.kind === "block" ? blockContent(l) : lineText(l).replace(/^\{[0-9a-z]{6}\} /u, "");

/** The first item after `at` the base had, with its label then and now: the list's next item, renumbered. */
function nextItem(s: ReadSides): { readonly was: string; readonly now: string } | null {
  for (const l of s.lines.slice(s.at + 1)) {
    if (l.kind !== "block" || l.marker?.m !== "item") return null;
    const was = s.was.get(l.anchor);
    if (was?.kind === "block" && was.label !== null && l.label !== null)
      return { was: was.label, now: l.label };
  }
  return null;
}

/** A paragraph line the save made an item of the list beside it: its number there, and the line that keeps it out. */
function joined(at: LineAt | null, a: Block, r: Block, s: ReadSides): FolderProblem {
  const label = r.label ?? "";
  const next = nextItem(s);
  const numbered = /[0-9a-z]/iu.test(label);
  const reads = !numbered
    ? "one of its items"
    : `its item "${label}"${next === null || next.was === next.now ? "" : `, and the list's "${next.was}" would become "${next.now}"`}`;
  const indent = r.anchor === "new" ? undefined : s.indents?.get(r.anchor);
  const own = a.meta.filter((m) => !LIKE.test(m) && (indent === undefined || !INDENT.test(m)));
  const meta = [...(indent ?? []), ...own];
  const instead = blockContent({ ...a, meta, marker: null, label: null });
  return coreFault(at, `readback: joins the list of {${r.anchor}}`, lineText(a), {
    reads,
    instead,
  });
}

/** The fault `what` on the agent's line `a`, which the rendering reads as `r`. */
export function readFault(
  at: LineAt | null,
  what: string,
  a: Shown,
  r: Shown,
  s: ReadSides,
): FolderProblem {
  const item = r.kind === "block" && r.marker?.m === "item";
  if (what === KIND && a.kind === "block" && a.marker === null && r.kind === "block" && item)
    return joined(at, a, r, s);
  const was = a.anchor === "new" ? undefined : s.was.get(a.anchor);
  return coreFault(at, `readback: ${what} of {${r.anchor}}`, lineText(a), {
    reads: content(r),
    instead: was === undefined ? null : lineText(was),
  });
}
