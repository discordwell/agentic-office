// Where the lines of the file given stand in the draft that the text edits of the same call left: a new object goes after
// the lines that the edits before it put after the same line, and where that line itself went, where it stood.
import type { Applied } from "@agentic-office/contracts";
import type { ChangeLine } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import type { Numbered } from "../change.ts";
import type { Written } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";

/** A place beside a block of the draft. */
export interface Beside {
  readonly where: "before" | "after";
  readonly anchor: AnchorId;
}
export interface Places {
  /** Where what an edit puts after a line goes. */
  after(line: Laid, edit: number): Beside;
  /** Where what is put before a line goes; where that line went, after the one before it. */
  before(line: Laid): Beside;
  /** The last block that a typed edit has written after its line: a later one of the same line goes after it. */
  put(edit: number, last: AnchorId): void;
  /** Whether the draft still has the line's block. */
  standing(line: Laid): boolean;
  /** The lines taken out whose paragraphs stay, empty, as the last of their part. */
  readonly emptied: ReadonlySet<AnchorId>;
}

/** The line whose block stands for `l` in the text round it: a row's table. */
export const outer = (l: Laid, lines: readonly Laid[]): Laid =>
  l.kind !== "row" ? l : (lines.findLast((x) => x.kind === "table" && x.scope === l.scope && x.path.length < l.path.length && x.path.every((k, i) => l.path[i] === k)) ?? l);

/** `edits`: all of the call. `said`, `receipts`: what the save of the text edits reports and wrote. */
export function placesOf({ lines }: Layout, edits: Numbered, written: Written, said: readonly ChangeLine[], receipts: readonly Applied[]): Places {
  const deleted = new Set(receipts.flatMap((r) => r.changed.flatMap((u) => (u.change === "deleted" ? [u.anchor] : []))));
  const standing = (l: Laid): boolean => !deleted.has(l.line);
  const news = new Map<number, AnchorId>();
  for (const c of said) {
    const edit = c.k === "inserted" ? written.editAt(c.at) : undefined;
    const last = c.k === "inserted" ? c.anchors.at(-1) : undefined;
    if (edit !== undefined && last !== undefined) news.set(edit, last);
  }
  /** The last block that an edit before `until` put after the line. */
  const putAfter = (l: Laid, until: number): AnchorId | undefined => {
    const [edit] = edits.findLast(([k, e]) => k < until && news.has(k) && (e as { readonly after?: unknown }).after === l.line) ?? [];
    return edit === undefined ? undefined : news.get(edit);
  };
  const after = (line: Laid, edit: number): Beside => {
    const at = lines.indexOf(line);
    for (let i = at; i >= 0; i--) {
      const l = lines[i] as Laid;
      const last = putAfter(l, i === at ? edit : Number.POSITIVE_INFINITY);
      if (last !== undefined) return { where: "after", anchor: last };
      const block = outer(l, lines);
      if (l.scope === line.scope && standing(block)) return { where: "after", anchor: block.line };
    }
    const next = lines.slice(at + 1).find((l) => l.scope === line.scope && standing(l));
    return next === undefined ? { where: "after", anchor: line.line } : { where: "before", anchor: next.line };
  };
  const emptied = new Set(said.flatMap((c) => (c.k === "deleted" && c.emptied === true ? [c.anchor] : [])));
  const before = (line: Laid): Beside => {
    const block = outer(line, lines);
    const above = lines.slice(0, lines.indexOf(block)).findLast((l) => l.scope === line.scope);
    return standing(block) ? { where: "before", anchor: block.line } : after(above ?? block, Number.POSITIVE_INFINITY);
  };
  return { after, before, put: (edit, last) => void news.set(edit, last), standing, emptied };
}
