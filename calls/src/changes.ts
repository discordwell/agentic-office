// What a save changed, line by line: each line a receipt names, with its words in the file given and in the one given
// back, the edit that asked for it or none, and the tracked changes that make it.
import type { Applied } from "@agentic-office/contracts";
import type { ChangeLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, AnchorMap } from "@agentic-office/types";
import { withIds } from "./change-id.ts";
import { commentChanges, type AskedOf } from "./comments.ts";
import type { Decided, Written } from "./edits.ts";
import { idOf, placed, within, type Laid, type Layout } from "./layout.ts";
import { newRevisions, pendingBefore, sameMarkup } from "./revisions.ts";
import { movesTold } from "./moves.ts";
import type { WordChange } from "./types.ts";

export interface Saved {
  readonly before: Layout;
  /** The file given back, read anew, so that its lines are those of any later call. */
  readonly after: Layout;
  /** The blocks of the file given back as the save's own session names them: one of the file given keeps its name. */
  readonly entries: ReadonlyMap<AnchorId, AnchorMap["entries"][number]>;
  /** The line of the file given back that such a block is on. */
  readonly lineNow: (anchor: AnchorId) => Laid | undefined;
  readonly receipts: readonly Applied[];
  /** The lines of tables of contents brought to the headings. */
  readonly contents: readonly Laid[];
  readonly said: readonly ChangeLine[];
  /** The lines' edits; null where there are none. */
  readonly written: Written | null;
  /** What the edits asked of comments. */
  readonly asked: AskedOf;
  /** The lines whose fields the edits gave values, each with the first edit that did, and those of a table with each edit of its columns. */
  readonly lines: ReadonlyMap<Laid, readonly number[]>;
  /** The edits are tracked. */
  readonly tracked: boolean;
  readonly author: string;
}

/** A change before it is given its id. */
export type SaidChange = Omit<WordChange, "id" | "pending">;
/** The changes between two files as a caller gets them. */
export const toldChanges = (changes: readonly SaidChange[]): WordChange[] =>
  withIds(changes).map((c) => ({ ...c, pending: c.revisions.length === 0 ? null : idOf(c.revisions) }));

/** Where the folder as written has each block a save wrote. */
function placesOf(said: readonly ChangeLine[]): Map<AnchorId, LineAt> {
  const out = new Map<AnchorId, LineAt>();
  for (const c of said) {
    if (c.k === "deleted") continue;
    for (const a of c.k === "inserted" ? c.anchors : c.anchor === null ? [] : [c.anchor]) if (!out.has(a)) out.set(a, c.at);
  }
  return out;
}

export function changesOf({ before, after, entries, lineNow, receipts, contents, said, written, asked, lines, tracked, author }: Saved): SaidChange[] {
  // A line of the file given stands in the new one where its block does, unless that is now part of another's line.
  const was = new Map<Laid, Laid>();
  const nowOf = new Map<Laid, Laid>();
  for (const l of before.lines) {
    const now = lineNow(l.line);
    if (now === undefined || now.path.length !== entries.get(l.line)?.path.length) continue;
    was.set(now, l);
    nowOf.set(l, now);
  }
  /** Each line changed, by its line in the new file or, gone, in the old, and what the receipts say of it. */
  const touched = new Map<Laid, { words: boolean; at: LineAt | undefined }>();
  const places = placesOf(said);
  const touch = (l: Laid | undefined, words: boolean, at: LineAt | undefined): void => {
    if (l === undefined) return;
    const had = touched.get(l);
    touched.set(l, { words: words || had?.words === true, at: had?.at ?? at });
  };
  for (const u of receipts.flatMap((r) => r.changed)) {
    if (u.change === "comment") continue;
    const old = before.lineOf(u.anchor);
    const now = lineNow(u.anchor) ?? (old === undefined ? undefined : nowOf.get(old));
    touch(now ?? old, u.change !== "format", places.get(u.anchor));
  }
  // A link's new address changes neither the words nor the look that a receipt compares.
  for (const c of said) if (c.k === "op" && c.anchor !== null) touch(lineNow(c.anchor), false, c.at);
  for (const l of contents) touch(l, true, undefined);
  // A field in a text box or a control that is one line: no receipt tells of what is inside one.
  for (const l of lines.keys()) touch(nowOf.get(l) ?? l, true, undefined);
  const gone = before.lines.filter((l) => !nowOf.has(l));
  for (const l of gone) touch(l, true, undefined);
  for (const l of after.lines) if (!was.has(l)) touch(l, true, undefined);
  const revisions = newRevisions(before, after, was, gone, tracked, pendingBefore(before, after, author));
  for (const l of [...after.lines, ...gone]) if (revisions.has(l)) touch(l, false, undefined);
  // A line that reads otherwise is told whatever the receipts name, as a joined row that a column left. Its number in a
  // list is a note's to tell, a table's rows are lines themselves, and the names of a cell's paragraphs are no words.
  for (const [now, old] of was) if (!touched.has(now) && worded(now.text) !== worded(old.text)) touch(now, true, undefined);
  const comments = commentChanges(before, after, { nowOf, asked, isSame: (x, y) => x.text === y.text });
  const all = orderOf(before, after, nowOf).flatMap((l): SaidChange[] => {
      const isGone = gone.includes(l);
      const old = isGone ? l : was.get(l);
      const now = isGone ? null : l;
      const place = {
        ...placed(l, old),
        ...(old === undefined ? { after: lineBefore(after, l) } : {}),
        was: old?.text ?? null,
        now: now?.text ?? null,
      };
      const decisions = old === undefined || written === null ? [] : written.decided.filter((d) => d.line === old);
      const t = touched.get(l);
      const at = t?.at === undefined ? undefined : written?.editAt(t.at);
      // A new note's line is written with the line its mark is on, which is all the save says of it.
      const note = old === undefined ? written?.editNew(l.text) : undefined;
      const inside = (old === undefined ? undefined : lines.get(old)) ?? [];
      const edit = (old === undefined ? undefined : written?.named.get(old)) ?? at ?? note ?? inside[0];
      const all = edit === undefined ? [] : [...new Set([...(written?.together.get(edit) ?? [edit]), ...inside])];
      // A decision beside a line, or in its table, names it too where it leaves it as it was.
      const still = (): boolean => old !== undefined && now !== null && old.text === l.text && !revisions.has(l) && sameMarkup(before, old, after, l);
      const own: SaidChange[] =
        t === undefined || still() || decisions.some((d) => edit === undefined || edit === d.edit)
          ? []
          : [
              {
                kind: isGone ? "removed" : old === undefined ? "added" : t.words && old.text !== l.text ? "text" : "format",
                ...place,
                revisions: revisions.get(l) ?? [],
                ...(edit === undefined ? { followed: true as const } : { edit }),
                ...(all.length < 2 ? {} : { edits: all.sort((a, b) => a - b) }),
              },
            ];
      return [...own, ...Map.groupBy(decisions, (d) => d.edit).values().map((of) => decision(of, place)), ...(comments.get(l) ?? [])];
    });
  const wide = widened(all, before, lines);
  return written === null ? wide : movesTold(wide, { written, before, after, nowOf });
}

/** The change of a table's own line, where a column came or went, with the revisions of its rows: one decision takes all. */
function widened(changes: readonly SaidChange[], { lines: all }: Layout, lines: Saved["lines"]): SaidChange[] {
  return changes.map((c) => {
    const table = all.find((l) => l.kind === "table" && l.line === c.oldLine);
    const edits = table === undefined ? undefined : lines.get(table);
    if (table === undefined || edits === undefined || c.comment !== undefined) return c;
    const rows = new Set(all.filter((l) => within(l, table)).map((l) => l.line as string));
    return { ...c, revisions: [...new Set([c, ...changes.filter((x) => rows.has(x.oldLine ?? ""))].flatMap((x) => x.revisions))].sort((a, b) => a - b) };
  });
}

const worded = (text: string): string => text.replace(/⟨\S*\d\S*⟩ |\{[0-9a-z]{6}\}|⟦table · \d+ rows?/gu, "");

/** The line that stands before one in its part. */
export function lineBefore({ lines }: Layout, l: Laid): string | null {
  const before = lines[lines.indexOf(l) - 1];
  return before?.part === l.part ? before.line : null;
}

/** What one edit decides on a line. */
function decision(of: readonly Decided[], place: Omit<SaidChange, "kind" | "revisions">): SaidChange {
  const revisions = of.flatMap((d) => (d.line.pending[d.nth]?.id ?? "").split("+").map(Number)).sort((a, b) => a - b);
  const [first] = of;
  return { kind: first?.choice === "reject" ? "rejected" : "accepted", ...place, revisions, edit: first?.edit ?? 0 };
}

/** The new file's lines in their order, each line that is gone after the one it followed. */
export function orderOf(before: Layout, after: Layout, nowOf: ReadonlyMap<Laid, Laid>): Laid[] {
  const follow = new Map<Laid | null, Laid[]>();
  let last: Laid | null = null;
  for (const l of before.lines) {
    const now = nowOf.get(l);
    if (now !== undefined) last = now;
    else follow.set(last, [...(follow.get(last) ?? []), l]);
  }
  return [...(follow.get(null) ?? []), ...after.lines.flatMap((l) => [l, ...(follow.get(l) ?? [])])];
}
