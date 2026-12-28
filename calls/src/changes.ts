// What a save changed, line by line: each line a receipt names, with its words in the file given and in the one given
// back, the edit that asked for it or none, and the tracked changes that make it.
import type { Applied } from "@agentic-office/contracts";
import type { ChangeLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { withIds } from "./change-id.ts";
import { commentChanges, type AskedOf } from "./comments.ts";
import { lastPageChange, PAGE, stylesBeside, styleTurns } from "./compare/beside.ts";
import type { Decided, Written } from "./edits.ts";
import { idOf, placed, unsectioned, unworded, within, type Laid, type Layout } from "./layout.ts";
import { movesTold } from "./moves.ts";
import { drawingLines, drawnOtherwise } from "./objects/drawn.ts";
import { movedLines } from "./objects/moved.ts";
import { pageEdits, pagesChanged } from "./objects/pages.ts";
import { itemTurns } from "./repeats.ts";
import { restyled, unlooked } from "./objects/styles.ts";
import type { Wrote } from "./objects/write.ts";
import { columnRevisions, hasColumnPending, lastPageRevisions, newRevisions, pendingBefore, sameMarkup, storiesOf } from "./revisions.ts";
import type { WordChange } from "./types.ts";

export interface Saved {
  readonly before: Layout;
  /** The file given back, read anew, so that its lines are those of any later call. */
  readonly after: Layout;
  /** The line of the file given back that a block is on, as the save's own session names it: one of the file given keeps its name. */
  readonly lineNow: (anchor: AnchorId) => Laid | undefined;
  /** Whether that is the block's own line, and not that of a block round it. */
  readonly isOwn: (anchor: AnchorId, line: Laid) => boolean;
  readonly receipts: readonly Applied[];
  /** The lines of tables of contents brought to the headings. */
  readonly contents: readonly Laid[];
  /** The edit that asked for that; undefined where it only followed. */
  readonly refresh: number | undefined;
  readonly said: readonly ChangeLine[];
  /** The lines' edits; null where there are none. */
  readonly written: Written | null;
  /** What the typed edits made or changed, each with its edit. */
  readonly typed: Pick<Wrote, "by" | "pages" | "styles" | "wrote">;
  /** What the edits asked of comments. */
  readonly asked: AskedOf;
  /** The lines whose fields the edits gave values, each with the first edit that did, and those of a table with each edit of its columns. */
  readonly lines: ReadonlyMap<Laid, readonly number[]>;
  /** The tables whose columns came or went, by their own lines. */
  readonly widths: ReadonlySet<Laid>;
  /** The edits are tracked. */
  readonly tracked: boolean;
  readonly author: string;
}

/** A change before it is given its id. */
export type SaidChange = Omit<WordChange, "id" | "pending">;
/** The changes between two files as a caller gets them. */
export const toldChanges = (changes: readonly SaidChange[]): WordChange[] =>
  withIds(changes).map((c) => ({ ...c, pending: c.revisions.length === 0 ? null : idOf(c.revisions) }));

/** The lines whose text says how their paragraphs look beside their styles; another such text of the same markup is a style's change. */
const PARAGRAPHS: ReadonlySet<string> = new Set(["paragraph", "heading", "list_item", "row"]);

/** A text without the numbers of its notes, which count on where a new one stands before them, as those of a list do. */
const unnumbered = (text: string): string => text.replace(/\[\^(e?)\d+\]/gu, "[^$1]");

/** Where the folder as written has each block a save wrote. */
function placesOf(said: readonly ChangeLine[]): Map<AnchorId, LineAt> {
  const out = new Map<AnchorId, LineAt>();
  for (const c of said) {
    if (c.k === "deleted") continue;
    for (const a of c.k === "inserted" ? c.anchors : c.anchor === null ? [] : [c.anchor]) if (!out.has(a)) out.set(a, c.at);
  }
  return out;
}

/** The changes, and the edits that made one: a line moved has two, which takes it out and which puts it in. */
export function changesOf({ before, after, lineNow, isOwn, receipts, contents, refresh, said, written, typed, asked, lines, widths, tracked, author }: Saved): {
  readonly changes: readonly SaidChange[];
  readonly made: ReadonlySet<number>;
  /** Each line of the file given back that the file given had, by its line there. */
  readonly was: ReadonlyMap<Laid, Laid>;
} {
  // A line of the file given stands in the new one where its block does, unless that is now part of another's line.
  const was = new Map<Laid, Laid>();
  const nowOf = new Map<Laid, Laid>();
  for (const l of before.lines) {
    const now = lineNow(l.line);
    if (now === undefined || !isOwn(l.line, now)) continue;
    was.set(now, l);
    nowOf.set(l, now);
  }
  // A section that names another header or footer now, which says the same there, shows the line it showed.
  for (const l of after.lines) {
    if (was.has(l) || (l.part !== "header" && l.part !== "footer")) continue;
    const old = before.lines.find((x) => x.part === l.part && unsectioned(x.text) === unsectioned(l.text) && !nowOf.has(x));
    if (old === undefined) continue;
    was.set(l, old);
    nowOf.set(old, l);
  }
  const moved = new Set<Laid>();
  for (const l of movedLines(before, after, was, (old) => written?.named.has(old) === true || written?.moved.has(old) === true)) moved.add(l);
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
  const listed = new Set(contents);
  for (const l of [...contents, ...moved]) touch(l, true, undefined);
  // A field in a text box or a control that is one line: no receipt tells of what is inside one.
  for (const l of lines.keys()) touch(nowOf.get(l) ?? l, true, undefined);
  // Which sections show a header, and whose a section shows, stands on their lines, and no receipt names them for it.
  // A table drawn narrower to stay on a page that is narrower now is as silent. How the section after a break starts is
  // that section's to tell.
  const page = (l: Laid): string => l.text.replace(/⟦.*$/u, "");
  for (const [now, old] of was) {
    const ofPlace = now.part === "header" || now.part === "footer" || (now.kind === "table" && typed.pages.size > 0);
    if (ofPlace ? unsectioned(old.text) !== unsectioned(now.text) : now.kind === "section_mark" && page(old) !== page(now)) touch(now, true, undefined);
  }
  // The last section's page stands on no line.
  const paged = pagesChanged(before, after, was);
  // No receipt names a line whose look alone a rejection takes back.
  const decidedOn = (written?.decided ?? []).flatMap((d) => nowOf.get(d.line) ?? []);
  const styled = restyled(before, after, was, new Set([...touched.keys(), ...decidedOn]));
  const items = itemTurns(before, after, was);
  const beside = new Map([...new Set([...styled.keys(), ...drawingLines(after), ...items.keys(), ...paged.keys()])].flatMap((now) => {
    const old = was.get(now);
    if (old === undefined) return [];
    const what = [styled.get(now) ?? null, drawnOtherwise(before, old, after, now), items.get(now) ?? null, paged.get(now) ?? null].filter((x) => x !== null);
    return what.length === 0 ? [] : [[now, what.join(" · ")] as const];
  }));
  for (const [l, what] of paged) if (!beside.has(l)) beside.set(l, what);
  for (const l of beside.keys()) touch(l, false, undefined);
  /** Whether the line changed in nothing but the page of the section it ends. */
  const pageAlone = (l: Laid, old: Laid | undefined): boolean =>
    paged.has(l) && old !== undefined && beside.get(l) === paged.get(l) && (l.kind === "section_mark" || old.text === l.text);
  const last = after.end?.line;
  const ofPages = pageEdits(after, typed.pages, lineNow);
  const byPage = new Map([...ofPages].filter(([l]) => l !== last));
  const byTyped = new Map<Laid, readonly number[]>();
  for (const [a, some] of typed.by) {
    const l = lineNow(a);
    if (l !== undefined) byTyped.set(l, [...(byTyped.get(l) ?? []), ...some]);
  }
  const gone = before.lines.filter((l) => !nowOf.has(l));
  for (const l of gone) touch(l, true, undefined);
  for (const l of after.lines) if (!was.has(l)) touch(l, true, undefined);
  const revisions = newRevisions(before, after, was, gone, tracked, pendingBefore(before, after, author));
  const ofLast = lastPageRevisions(after, revisions);
  for (const l of [...after.lines, ...gone]) if (revisions.has(l)) touch(l, false, undefined);
  // A line that reads otherwise is told whatever the receipts name, as a joined row that a column left. Its number in a
  // list is a note's to tell, a table's rows are lines themselves, and the names of a cell's paragraphs are no words.
  for (const [now, old] of was) if (!touched.has(now) && worded(now.text) !== worded(old.text)) touch(now, true, undefined);
  const order = orderOf(before, after, nowOf);
  const comments = commentChanges(before, after, { nowOf, asked, isSame: (x, y) => x.text === y.text });
  /** Every edit that had a part in a line that changed, though its change names one. */
  const had = new Set<number>();
  const decided = new Set(written?.decided.map((d) => d.line));
  const all = [...order]
    .filter((l) => touched.has(l) || comments.has(l) || decided.has(was.get(l) ?? l))
    .flatMap((l): SaidChange[] => {
      const isGone = gone.includes(l);
      const old = isGone ? l : was.get(l);
      const now = isGone ? null : l;
      const place = {
        ...placed(l, old),
        ...(old === undefined || moved.has(l) ? { after: lineBefore(after, l) } : {}),
        was: old?.text ?? null,
        now: now?.text ?? null,
      };
      const decisions = old === undefined || written === null ? [] : written.decided.filter((d) => d.line === old);
      const t = touched.get(l);
      const at = t?.at === undefined ? undefined : written?.editAt(t.at);
      // A new note's line is written with the line its mark is on, which is all the save says of it.
      const note = old === undefined ? written?.editNew(l.text) : undefined;
      const [inside, put] = old === undefined ? [[], []] : [lines.get(old) ?? [], written?.moved.get(old) ?? []];
      const edits = [...put, old === undefined ? undefined : written?.named.get(old), ...(byTyped.get(l) ?? []), byPage.get(l), listed.has(l) ? refresh : undefined, at, note, ...inside].filter((x) => x !== undefined);
      // A decision on the line is a change of its own, beside what another edit did there.
      const [edit] = [...edits.filter((x) => !decisions.some((d) => d.edit === x)), ...edits];
      const all = [...new Set([...edits, ...(old === undefined ? [] : (written?.together.get(old) ?? []))])].sort((a, b) => a - b);
      // A decision beside a line, or in its table, names it too where it leaves it as it was.
      const still = (): boolean =>
        !moved.has(l) && !beside.has(l) && old !== undefined && now !== null && !revisions.has(l) &&
        (old.text === l.text || (PARAGRAPHS.has(l.kind) && unnumbered(unlooked(old)) === unnumbered(unlooked(l)))) && sameMarkup(before, old, after, l);
      // A line whose move is refused is gone from here, and there again where it was.
      const isBack = isGone && decisions.some((d) => d.choice === "reject" && l.pending[d.nth]?.kind === "move");
      const own: SaidChange[] =
        t === undefined || still() || (!isBack && decisions.some((d) => edit === undefined || edit === d.edit))
          ? []
          : [
              {
                kind: isGone ? "removed" : old === undefined ? "added" : moved.has(l) ? "moved" : pageAlone(l, old) ? "pages" : t.words && l.kind !== "table" && unworded(old.text) !== unworded(l.text) ? "text" : "format",
                ...place,
                revisions: revisions.get(l) ?? [],
                ...(beside.has(l) ? { what: beside.get(l) ?? "" } : {}),
                ...(edit === undefined ? { followed: true as const } : { edit }),
                ...(all.length < 2 ? {} : { edits: all }),
              },
            ];
      if (own.length > 0) for (const x of edits) had.add(x);
      return [...own, ...Map.groupBy(decisions, (d) => d.edit).values().map((of) => decision(of, place)), ...(comments.get(l) ?? [])];
    });
  const wide = widened(all, before, after, widths, author);
  const told = written === null ? wide : movesTold(wide, { written, before, after, nowOf });
  const by = (edit: number | undefined): Pick<SaidChange, "edit" | "followed"> => (edit === undefined ? { followed: true } : { edit });
  const lastPage = lastPageChange(before, after);
  const ofNoLine = [
    ...(lastPage === null && ofLast.length === 0 ? [] : [{ ...(lastPage ?? PAGE), revisions: ofLast, ...by(last === undefined ? undefined : ofPages.get(last)) }]),
    ...stylesBeside(before, after, styleTurns(before, after), true).map(({ name, change }) => ({ ...change, ...by(typed.styles.get(name.toLowerCase())) })),
  ];
  const did = new Set([...told.flatMap((c) => [c.edit ?? [], c.edits ?? []].flat()), ...had, ...typed.wrote]);
  // The words of a line that another edit moved are told with the move.
  const took = [...(written?.moved ?? [])].flatMap(([l, edits]) => (edits.some((x) => did.has(x)) ? [...edits, written?.named.get(l) ?? []].flat() : []));
  return { changes: [...told, ...ofNoLine], made: new Set([...did, ...took]), was };
}

/**
 * The change of a table's own line, where a column came or went, with the revisions of its rows, and of an earlier
 * column that is pending: one decision takes all.
 */
function widened(changes: readonly SaidChange[], before: Layout, after: Layout, widths: Saved["widths"], author: string): SaidChange[] {
  const all = before.lines;
  return changes.map((c) => {
    const table = all.find((l) => l.kind === "table" && l.line === c.oldLine);
    if (table === undefined || !widths.has(table) || c.comment !== undefined) return c;
    const rows = new Set(all.filter((l) => within(l, table)).map((l) => l.line as string));
    const own = [c, ...changes.filter((x) => rows.has(x.oldLine ?? ""))].flatMap((x) => x.revisions);
    const now = after.lines.find((l) => l.line === c.line);
    const n = now === undefined ? undefined : storiesOf(after.doc).get(now.scope);
    const earlier = n === undefined || now === undefined || own.length === 0 || !hasColumnPending(before, table, author) ? [] : columnRevisions(n, now.el, author);
    return { ...c, revisions: [...new Set([...own, ...earlier])].sort((a, b) => a - b) };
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
