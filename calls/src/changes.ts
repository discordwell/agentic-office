// What a save changed, line by line: each line a receipt names, with its words in the file given and in the one given
// back, the edit that asked for it or none, and the tracked changes that make it.
import type { Applied } from "@agentic-office/contracts";
import type { ChangeLine, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId, AnchorMap } from "@agentic-office/types";
import type { Decided, Written } from "./edits.ts";
import { idOf, type Laid, type Layout } from "./layout.ts";
import { drawnOtherwise } from "./objects/drawn.ts";
import { movedLines } from "./objects/moved.ts";
import { pageEdits, pagesChanged } from "./objects/pages.ts";
import { restyled, stylesChanged, unlooked } from "./objects/styles.ts";
import type { Wrote } from "./objects/write.ts";
import { newRevisions, sameMarkup, sectionRevisions } from "./revisions.ts";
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
  readonly written: Written;
  /** What the typed edits made or changed, each with its edit. */
  readonly typed: Pick<Wrote, "by" | "pages" | "styles" | "wrote">;
  /** The edits are tracked. */
  readonly tracked: boolean;
  readonly author: string;
}

/** The lines whose text says how their paragraphs look beside their styles; another such text of the same markup is a style's change. */
const PARAGRAPHS: ReadonlySet<string> = new Set(["paragraph", "heading", "list_item", "row"]);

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
export function changesOf({ before, after, entries, lineNow, receipts, contents, said, written, typed, tracked, author }: Saved): {
  readonly changes: readonly WordChange[];
  readonly made: ReadonlySet<number>;
  /** Each line of the file given back that the file given had, by its line there. */
  readonly was: ReadonlyMap<Laid, Laid>;
} {
  // A line of the file given stands in the new one where its block does, unless that is now part of another's line.
  const was = new Map<Laid, Laid>();
  const nowOf = new Map<Laid, Laid>();
  for (const l of before.lines) {
    const now = lineNow(l.line);
    if (now === undefined || now.path.length !== entries.get(l.line)?.path.length) continue;
    was.set(now, l);
    nowOf.set(l, now);
  }
  // A section that names another header or footer now, which says the same there, shows the line it showed.
  for (const l of after.lines) {
    if (was.has(l) || (l.part !== "header" && l.part !== "footer")) continue;
    const old = before.lines.find((x) => x.part === l.part && x.text === l.text && !nowOf.has(x));
    if (old === undefined) continue;
    was.set(l, old);
    nowOf.set(old, l);
  }
  // Without tracking, a line taken out and put in elsewhere as it was is that line, moved.
  const again = new Map(tracked ? [] : before.lines.flatMap((l) => (nowOf.has(l) || l.text === "" ? [] : [[l.text, l] as const])));
  const moved = new Set<Laid>();
  for (const l of again.size === 0 ? [] : after.lines) {
    const old = was.has(l) ? undefined : again.get(l.text);
    if (old === undefined || nowOf.has(old) || old.scope !== l.scope) continue;
    was.set(l, old);
    nowOf.set(old, l);
    moved.add(l);
  }
  for (const l of movedLines(before, after, was, (old) => written.named.has(old))) moved.add(l);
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
  for (const l of [...contents, ...moved]) touch(l, true, undefined);
  // Which sections show a header, and whose a section shows, stands on their lines, and no receipt names them for it.
  // A table drawn narrower to stay on a page that is narrower now is as silent.
  for (const [now, old] of was)
    if (old.text !== now.text && (now.part === "header" || now.part === "footer" || now.kind === "section_mark" || (now.kind === "table" && typed.pages.size > 0)))
      touch(now, true, undefined);
  // The last section ends with a line that no break shows, whose own words may be others too: its page is a change apart.
  const pages = pagesChanged(before, after, was);
  const last = after.end?.line;
  const lastPage = last === undefined ? undefined : pages.get(last);
  const paged = new Map([...pages].filter(([l]) => l !== last));
  const styled = restyled(before, after, was);
  const beside = new Map([...was].flatMap(([now, old]) => {
    const what = [styled.get(now) ?? null, drawnOtherwise(before, old, after, now), paged.get(now) ?? null].filter((x) => x !== null);
    return what.length === 0 ? [] : [[now, what.join(" · ")] as const];
  }));
  for (const [l, what] of paged) if (!beside.has(l)) beside.set(l, what);
  for (const l of beside.keys()) touch(l, false, undefined);
  /** Whether the line changed in nothing but the page of the section it ends. */
  const pageAlone = (l: Laid, old: Laid | undefined): boolean =>
    paged.has(l) && old !== undefined && beside.get(l) === paged.get(l) && (l.kind === "section_mark" || old.text === l.text);
  const ofPages = pageEdits(after, typed.pages, lineNow);
  const byPage = new Map([...ofPages].filter(([l]) => l !== last));
  const byTyped = new Map([...typed.by].flatMap(([a, edit]) => {
    const l = lineNow(a);
    return l === undefined ? [] : [[l, edit] as const];
  }));
  const gone = before.lines.filter((l) => !nowOf.has(l));
  for (const l of gone) touch(l, true, undefined);
  for (const l of after.lines) if (!was.has(l)) touch(l, true, undefined);
  const revisions = newRevisions(before, after, was, gone, tracked, author);
  const ofPage = sectionRevisions(after);
  const [ofLast = [], ofLine = []] = last === undefined ? [] : [true, false].map((of) => (revisions.get(last) ?? []).filter((id) => ofPage.has(id) === of));
  if (last !== undefined && ofLast.length > 0) {
    if (ofLine.length > 0) revisions.set(last, ofLine);
    else revisions.delete(last);
  }
  for (const l of [...after.lines, ...gone]) if (revisions.has(l)) touch(l, false, undefined);
  const order = orderOf(before, after, nowOf);
  const made = (c: Omit<WordChange, "id">): WordChange => ({ id: changeId(c), ...c });
  /** Every edit that had a part in a line that changed, though its change names one. */
  const had = new Set<number>();
  const all = [...order]
    .flatMap((l): WordChange[] => {
      const isGone = gone.includes(l);
      const old = isGone ? l : was.get(l);
      const now = isGone ? null : l;
      const place = {
        part: l.part,
        line: l.line,
        para: l.para,
        oldLine: old?.line ?? null,
        oldPara: old?.para ?? null,
        ...(old === undefined || moved.has(l) ? { after: lineBefore(after, l) } : {}),
        was: old?.text ?? null,
        now: now?.text ?? null,
      };
      const decisions = old === undefined ? [] : written.decided.filter((d) => d.line === old);
      const t = touched.get(l);
      const at = t?.at === undefined ? undefined : written.editAt(t.at);
      // A new note's line is written with the line its mark is on, which is all the save says of it.
      const note = old === undefined ? written.editNew(l.text) : undefined;
      const put = moved.has(l) ? written.editNew(l.text) : undefined;
      const edits = [put, old === undefined ? undefined : written.named.get(old), byTyped.get(l), byPage.get(l), at, note].filter((x) => x !== undefined);
      const [edit] = edits;
      // A decision beside a line, or in its table, names it too where it leaves it as it was.
      const still =
        !moved.has(l) && !beside.has(l) && old !== undefined && now !== null && !revisions.has(l) &&
        (old.text === l.text || (PARAGRAPHS.has(l.kind) && unlooked(old) === unlooked(l))) && sameMarkup(before, old, after, l);
      const own =
        t === undefined || still || decisions.some((d) => edit === undefined || edit === d.edit)
          ? []
          : [
              made({
                kind: isGone ? "removed" : old === undefined ? "added" : moved.has(l) ? "moved" : pageAlone(l, old) ? "pages" : t.words && old.text !== l.text ? "text" : "format",
                ...place,
                revisions: revisions.get(l) ?? [],
                ...(beside.has(l) ? { what: beside.get(l) ?? "" } : {}),
                ...(edit === undefined ? { followed: true as const } : { edit }),
              }),
            ];
      if (own.length > 0) for (const x of edits) had.add(x);
      return [...own, ...Map.groupBy(decisions, (d) => d.edit).values().map((of) => decision(of, place, made))];
    });
  const ended = before.end?.line;
  const byLast = last === undefined ? undefined : ofPages.get(last);
  const page = last === undefined || (lastPage === undefined && ofLast.length === 0) ? [] : [
    made({
      kind: "pages",
      part: last.part,
      line: last.line,
      para: last.para,
      oldLine: ended?.line ?? null,
      oldPara: ended?.para ?? null,
      was: ended?.text ?? null,
      now: last.text,
      revisions: ofLast,
      ...(lastPage === undefined ? {} : { what: lastPage }),
      ...(byLast === undefined ? { followed: true as const } : { edit: byLast }),
    }),
  ];
  const styles = stylesChanged(before, after, typed.styles).map((s): WordChange => {
    const edit = typed.styles.get((s.now ?? s.was ?? "").toLowerCase());
    const none = { part: null, line: null, para: null, oldLine: null, oldPara: null, revisions: [] };
    return { id: `style:${s.now ?? s.was}`, kind: "style", ...none, ...s, ...(edit === undefined ? { followed: true as const } : { edit }) };
  });
  const took = [...moved].flatMap((l) => written.named.get(was.get(l) as Laid) ?? []);
  return { changes: [...all, ...page, ...styles], made: new Set([...all.flatMap((c) => c.edit ?? []), ...had, ...typed.wrote, ...took]), was };
}

/** A change's id: its revisions, or the names of its line in both files, the same whichever file is the older. */
export function changeId({ kind, revisions, line, oldLine, now }: Omit<WordChange, "id">): string {
  if (revisions.length > 0) return idOf(revisions);
  return `${kind === "pages" ? "pages:" : ""}${[oldLine, now === null ? null : line].flatMap((name) => name ?? []).sort().join(".")}`;
}

/** The line that stands before one in its part. */
function lineBefore({ lines }: Layout, l: Laid): string | null {
  const before = lines[lines.indexOf(l) - 1];
  return before?.part === l.part ? before.line : null;
}

/** What one edit decides on a line. */
function decision(of: readonly Decided[], place: Omit<WordChange, "id" | "kind" | "revisions">, made: (c: Omit<WordChange, "id">) => WordChange): WordChange {
  const revisions = of.flatMap((d) => (d.line.pending[d.nth]?.id ?? "").split("+").map(Number)).sort((a, b) => a - b);
  const [first] = of;
  return made({ kind: first?.choice === "reject" ? "rejected" : "accepted", ...place, revisions, edit: first?.edit ?? 0 });
}

/** The new file's lines in their order, each line that is gone after the one it followed. */
function orderOf(before: Layout, after: Layout, nowOf: ReadonlyMap<Laid, Laid>): Laid[] {
  const follow = new Map<Laid | null, Laid[]>();
  let last: Laid | null = null;
  for (const l of before.lines) {
    const now = nowOf.get(l);
    if (now !== undefined) last = now;
    else follow.set(last, [...(follow.get(last) ?? []), l]);
  }
  return [...(follow.get(null) ?? []), ...after.lines.flatMap((l) => [l, ...(follow.get(l) ?? [])])];
}
