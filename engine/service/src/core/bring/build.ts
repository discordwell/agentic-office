// One merge of the copies into the file, with what the bring's own check has left out so far: the changes written
// with the fates their clashes gave them, a move or a new paragraph written or left out whole, the comment marks
// placed, the rows, the comments and styles; then checked (check.ts). The same inputs give the same file, so the
// bring can merge again with one more thing left out (bring.ts).
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts } from "../opc/index.ts";
import { commentLook, type CommentLook } from "../comments/look.ts";
import { commentPartEdits } from "../comments/parts.ts";
import { struckRanges } from "../comments/visible.ts";
import { commentText } from "../projection/blocks.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { revisionsOf, type RawEntry } from "../revisions/registry/index.ts";
import { readDocument, type CommentInfo, type WDoc } from "../wml/index.ts";
import { escapeAttribute, spliceXml, type XmlSplice } from "../xml/index.ts";
import { asideText, type AsideDate, type Stamp } from "./aside.ts";
import type { Atom, Para, Rev } from "./atoms.ts";
import { rowMarkOf, type Body } from "./blocks.ts";
import type { Change } from "./changes.ts";
import { checked } from "./check.ts";
import type { Fate, Noted } from "./clash.ts";
import { commentWork, type Brought, type CopyComments } from "./comments.ts";
import { Writer } from "./emit.ts";
import { mergedAtoms, type CopyPart, type NoteMarks } from "./merge.ts";
import type { Moves } from "./moves.ts";
import type { Asked } from "./only.ts";
import { firstWords, type CopyIn, type Paired, type UnitIn } from "./pair.ts";
import type { ChangeSaid, Count, Left } from "./report.ts";
import { rowWork, type RowDone } from "./rows.ts";
import { stylesBrought } from "./styles.ts";
import { widened } from "./widen.ts";

export interface CopyFile {
  readonly name: string;
  readonly doc: OpenDocument;
}

/** What every merge starts from: the copies read and lined up, and their changes' fates after the clashes. */
export interface Base {
  readonly file: OpenDocument;
  readonly copies: readonly CopyFile[];
  readonly fileW: WDoc;
  readonly body: Body;
  readonly ins: readonly (CopyIn & { readonly moves: Moves })[];
  readonly p: Paired;
  readonly left: readonly Left[];
  readonly fates: ReadonlyMap<Change, Fate>;
  readonly excused: ReadonlySet<string>;
  /** The left-out changes of clashes whose words go in a comment, and where the comment sits (clash.ts). */
  readonly notes: readonly Note[];
  /** What `--only` asks for (only.ts); null brings everything. */
  readonly asked: Asked | null;
  /** Whose and when the comments that say left-out changes are. */
  readonly stamp: Stamp;
}

/** A left-out change the merge writes as a comment that says it, under the session's author (aside.ts). */
export interface Note {
  readonly change: Change;
  readonly at: Noted;
}

/** What a left-out change did, as its comment says it: in the words a later save turns back into the change. */
const noteText = (c: Change): string =>
  asideText(c.author, { deleted: c.deleted, inserted: c.inserted });
/** The same, as ao wrote it before under the change's own author and date. */
const olderText = (c: Change): string =>
  c.inserted === "" ? `Delete "${c.deleted}"` : `Replace "${c.deleted}" with "${c.inserted}"`;

/** What the check has left out: changes, rows by their key (rows.ts), comments by "copy:id". */
export interface Leave {
  readonly changes: ReadonlySet<Change>;
  readonly rows: ReadonlySet<string>;
  readonly comments: ReadonlySet<string>;
}

/** A thing a merge wrote, which the check can leave out: a change with what goes with it, a row, or a comment. */
export type Item =
  | { readonly k: "changes"; readonly changes: readonly Change[] }
  | { readonly k: "row"; readonly row: RowDone }
  | { readonly k: "comment"; readonly comment: Brought };

export interface Built {
  /** null when there was nothing to bring. */
  readonly doc: OpenDocument | null;
  readonly left: Left[];
  readonly counts: Count[];
  /** Why the check found the merge wrong, in words; null when it holds. */
  readonly problem: string | null;
  /** What it wrote, in the order the check leaves things out to find the one at fault. */
  readonly items: Item[];
  /** The own date of each left-out change its comment says, by the comment's durableId. */
  readonly aside: AsideDate[];
}

export const said = (c: Change): ChangeSaid => ({
  copy: c.copy,
  author: c.author,
  deleted: c.deleted,
  inserted: c.inserted,
});

/** The w:ids the bring writes, above every id in the file, and whose copy each revision element is. */
class Ids {
  last: number;
  readonly owner = new Map<number, number>();
  constructor(floor: number) {
    this.last = floor;
  }
  next(owner: number | null): number {
    this.last += 1;
    if (owner !== null) this.owner.set(this.last, owner);
    return this.last;
  }
}

/** A new comment a copy's marks name, while the marks are placed: its new id and the marks placed. */
interface Candidate {
  readonly b: Brought;
  readonly placed: Set<string>;
}

const commentWords = (c: CopyComments, from: CommentInfo): string => commentText(c.wdoc, from.id);

class Comments {
  readonly byKey = new Map<string, Candidate | null>();
  readonly byWho = new Map<string, number>();
  readonly left: Left[] = [];
  brought: ReadonlySet<string> | null = null;
  private readonly ids: Ids;
  private readonly copies: readonly CopyComments[];
  /** Whether a copy's comment, by "copy:id", is asked for. */
  readonly asked: (key: string) => boolean;

  constructor(ids: Ids, copies: readonly CopyComments[], asked: (key: string) => boolean) {
    this.ids = ids;
    this.copies = copies;
    this.asked = asked;
  }

  private candidate(k: number, id: string): Candidate | null {
    const key = `${k}:${id}`;
    const had = this.byKey.get(key);
    if (had !== undefined) return had;
    const c = this.copies[k];
    const from = c?.wdoc.comments.get(id);
    if (c === undefined || from === undefined || c.matched.has(id) || !this.asked(key)) {
      this.byKey.set(key, null);
      return null;
    }
    const text = commentWords(c, from);
    const who = `${from.author}\u0000${from.date}\u0000${text}`;
    const first = this.byWho.get(who);
    if (first !== undefined && first !== k) {
      this.left.push({ k: "comment", copy: k, author: from.author, text, why: "same" });
      this.byKey.set(key, null);
      return null;
    }
    this.byWho.set(who, k);
    const made: Candidate = {
      b: { copy: k, from, id: String(this.ids.next(null)), text },
      placed: new Set(),
    };
    this.byKey.set(key, made);
    return made;
  }

  /** A copy's comment mark with its new id, or null when its comment is not brought. */
  mark(k: number): (a: Extract<Atom, { k: "mark" }>) => string | null {
    return (a) => {
      const c = this.candidate(k, a.id ?? "");
      if (c === null || (this.brought !== null && !this.brought.has(`${k}:${c.b.from.id}`)))
        return null;
      c.placed.add(a.kind);
      return a.xml.replace(/(\sw:id=)(["'])[^"']*\2/u, `$1"${c.b.id}"`);
    };
  }
}

const esc = (s: string): string => escapeAttribute(s, '"');

/** A left-out change's comment marks: its start at `at.from`, its end and reference at `at.to`, as ao writes them. */
function noteMarks(id: string, at: Noted, look: CommentLook): NoteMarks {
  const mark = (kind: "start" | "end", el: string): Atom => ({
    k: "mark",
    kind,
    id,
    xml: `<w:${el} w:id="${id}"/>`,
    run: null,
    chain: [],
  });
  const rPr = look.ref === null ? "" : `<w:rPr><w:rStyle w:val="${esc(look.ref)}"/></w:rPr>`;
  return {
    id,
    from: at.from,
    to: at.to,
    start: mark("start", "commentRangeStart"),
    end: [
      mark("end", "commentRangeEnd"),
      {
        k: "mark",
        kind: "ref",
        id,
        xml: `<w:commentReference w:id="${id}"/>`,
        run: { key: `note:${id}`, open: "<w:r>", rPr },
        chain: [],
      },
    ],
  };
}

/** The paragraph's properties with its mark deleted or moved away by `rev`, under `id`. */
function withRemovedMark(pPr: string, rev: Rev, id: number): string {
  const el = rev.kind === "moveFrom" ? "w:moveFrom" : "w:del";
  const del = `<${el} w:id="${id}" w:author="${esc(rev.author)}" w:date="${esc(rev.date)}"/>`;
  if (pPr === "" || /^<w:pPr\s*\/>$/u.test(pPr)) return `<w:pPr><w:rPr>${del}</w:rPr></w:pPr>`;
  const rPr = /<w:rPr(?=[\s>/])[^>]*?(\/?)>/u.exec(pPr);
  if (rPr !== null) {
    const at = rPr.index + rPr[0].length;
    return rPr[1] === "/"
      ? `${pPr.slice(0, rPr.index)}<w:rPr>${del}</w:rPr>${pPr.slice(at)}`
      : `${pPr.slice(0, at)}${del}${pPr.slice(at)}`;
  }
  const end = /<w:sectPr\b|<w:pPrChange\b|<\/w:pPr>/u.exec(pPr);
  const at = end?.index ?? pPr.length;
  return `${pPr.slice(0, at)}<w:rPr>${del}</w:rPr>${pPr.slice(at)}`;
}

/** Changes that go together, per copy: those that share a link, and so on. */
export function linkGroups(changes: readonly Change[]): Change[][] {
  const groups: Change[][] = [];
  const byLink = new Map<string, Change[]>();
  for (const c of changes) {
    const joined = [...c.links].flatMap((l) => {
      const g = byLink.get(`${c.copy}|${l}`);
      return g === undefined ? [] : [g];
    });
    const into = joined[0] ?? [];
    if (joined.length === 0) groups.push(into);
    for (const g of joined.slice(1))
      if (g !== into) {
        into.push(...g);
        groups.splice(groups.indexOf(g), 1);
        for (const x of g) for (const l of x.links) byLink.set(`${x.copy}|${l}`, into);
      }
    into.push(c);
    for (const l of c.links) byLink.set(`${c.copy}|${l}`, into);
  }
  return groups;
}

/** Each group with a change left out is left out whole; the changes so turned off. */
function whole(groups: readonly Change[][], fates: Map<Change, Fate>): Change[] {
  const off: Change[] = [];
  for (const g of groups)
    if (g.some((c) => (fates.get(c) ?? "none") === "none"))
      for (const c of g)
        if ((fates.get(c) ?? "none") !== "none") {
          fates.set(c, "none");
          off.push(c);
        }
  return off;
}

/** The merge with what `leave` leaves out, checked. */
export function built(base: Base, leave: Leave): Built {
  const { body, ins, p, file, copies } = base;
  const fates = new Map(base.fates);
  const excused = new Set(base.excused);
  const left: Left[] = [...base.left];
  const units = [...p.units.values()];
  const all = units.flatMap((u) => u.parts.flatMap((x) => x.changes));
  const groups = linkGroups(all);
  const unitOf = new Map(units.map((u) => [u.unit.index, u] as const));
  const where = (c: Change): string => firstWords(unitOf.get(c.unit)?.unit.text ?? "");
  const off = (c: Change): void => {
    fates.set(c, "none");
    excused.add(`${c.copy}:${c.unit}`);
  };
  for (const c of leave.changes) off(c);
  const ids = new Ids(maxPackageId(file));
  const asked = base.asked;
  const comments = new Comments(
    ids,
    ins.map((c) => c.comments),
    (key) => asked === null || asked.comments.has(key),
  );
  const look = commentLook(file, base.fileW.sheet);
  // A clash's comment the file holds already, from a bring of the same copy before, is not written again: under
  // anyone, or in the older form under the change's own author and date.
  const who = (author: string, date: string, text: string): string =>
    `${author}\u0000${date}\u0000${text}`;
  const had = new Set(
    [...base.fileW.comments.values()].flatMap((c) => {
      const text = commentText(base.fileW, c.id);
      return [text, who(c.author, c.date, text)];
    }),
  );
  const made = base.notes
    .filter(
      (x) =>
        !had.has(noteText(x.change)) &&
        !had.has(who(x.change.author, x.change.date, olderText(x.change))),
    )
    .map((x) => ({ ...x, id: String(ids.next(null)) }));
  const notesIn = new Map<number, NoteMarks[]>();
  for (const x of made)
    notesIn.set(x.change.unit, [
      ...(notesIn.get(x.change.unit) ?? []),
      noteMarks(x.id, x.at, look.look),
    ]);
  // A move's range marks pair by w:name and close by w:id: both kept unique, one map per copy. A range is written
  // only with its move.
  const moved = new Map<string, number>();
  const writtenMoves = new Set<string>();
  const moveXml = (k: number, xml: string): string | null => {
    const name = ins[k]?.moves.ranged(xml) ?? null;
    if (name === null || !writtenMoves.has(`${k}|${name}`)) return null;
    return xml
      .replace(/(\sw:id=)(["'])([^"']*)\2/u, (_m, pre: string, _q: string, id: string) => {
        const key = `${k}:${id}`;
        const to = moved.get(key) ?? ids.next(null);
        moved.set(key, to);
        return `${pre}"${to}"`;
      })
      .replace(
        /(\sw:name=)(["'])([^"']*)\2/u,
        (_m, pre: string, _q: string, n: string) => `${pre}"${n}-${k + 1}"`,
      );
  };
  const partsOf = (u: UnitIn): CopyPart[] =>
    u.parts.map((x) => ({
      ...x,
      mark: (a) => (a.kind === "move" ? moveXml(x.copy, a.xml) : comments.mark(x.copy)(a)),
      para: (q: Para): Para => ({
        ...q,
        open: q.open.replace(/\sw14:(?:paraId|textId)=(["'])[^"']*\1/gu, ""),
        pPr: q.pPr.replace(
          /(\sw:id=)(["'])[^"']*\2/gu,
          (_m, pre: string) => `${pre}"${ids.next(x.copy)}"`,
        ),
      }),
    }));
  const settle = (): void => {
    for (const c of whole(groups, fates)) {
      excused.add(`${c.copy}:${c.unit}`);
      left.push({ k: "linked", change: said(c), where: where(c) });
    }
    writtenMoves.clear();
    for (const c of all)
      if ((fates.get(c) ?? "none") !== "none")
        for (const l of c.links)
          if (l.startsWith("move:")) writtenMoves.add(`${c.copy}|${l.slice(5)}`);
  };
  settle();
  // First pass: changes that cannot be written here are left out; second: the comment marks placed.
  for (const u of units)
    for (const c of mergedAtoms(u.laid, partsOf(u), fates).failed) {
      off(c);
      left.push({ k: "unsupported", change: said(c), where: firstWords(u.unit.text) });
    }
  settle();
  for (const c of comments.byKey.values()) c?.placed.clear();
  for (const u of units) mergedAtoms(u.laid, partsOf(u), fates);
  const placed = [...comments.byKey.values()].flatMap((c) => (c === null ? [] : [c]));
  const keyOf = (c: Candidate): string => `${c.b.copy}:${c.b.from.id}`;
  let kept = placed.filter((c) => c.placed.has("ref") && !leave.comments.has(keyOf(c)));
  for (const c of placed)
    if (!c.placed.has("ref"))
      left.push({
        k: "comment",
        copy: c.b.copy,
        author: c.b.from.author,
        text: c.b.text,
        why: "unplaced",
      });
  // A reply needs its thread: the file's own comment, or one brought with it.
  for (let changed = true; changed;) {
    const keys = new Set(kept.map(keyOf));
    const next = kept.filter((c) => {
      const up = c.b.from.replyTo;
      return (
        up === null ||
        ins[c.b.copy]?.comments.matched.has(up) === true ||
        keys.has(`${c.b.copy}:${up}`)
      );
    });
    changed = next.length !== kept.length;
    for (const c of kept)
      if (!next.includes(c))
        left.push({
          k: "comment",
          copy: c.b.copy,
          author: c.b.from.author,
          text: c.b.text,
          why: "thread",
        });
    kept = next;
  }
  const every = commentWork(
    file,
    base.fileW,
    ins.map((c) => c.comments),
    kept.map((c) => c.b),
    made.map((x) => ({
      id: x.id,
      author: base.stamp.author,
      date: base.stamp.date,
      text: noteText(x.change),
    })),
  );
  // A done flag a copy set on the file's own comment comes, with --only, when that comment's words are asked for.
  const doneAsked = (paraId: string): boolean => {
    const c = [...base.fileW.comments.values()].find((x) => x.paraId === paraId);
    return c !== undefined && asked?.holds(commentText(base.fileW, c.id)) === true;
  };
  const work =
    asked === null ? every : { ...every, marked: every.marked.filter((m) => doneAsked(m.paraId)) };
  comments.brought = new Set(
    work.added
      .map((a) => kept.find((c) => c.b.id === a.id))
      .flatMap((c) => (c === undefined ? [] : [keyOf(c)])),
  );
  for (const o of work.orphans)
    left.push({
      k: "comment",
      copy: o.copy,
      author: o.from.author,
      text: commentWords(ins[o.copy]?.comments as CopyComments, o.from),
      why: "thread",
    });
  left.push(...comments.left);
  for (const [k, c] of ins.entries())
    for (const id of c.comments.wdoc.comments.keys())
      if (
        !c.comments.matched.has(id) &&
        !comments.byKey.has(`${k}:${id}`) &&
        comments.asked(`${k}:${id}`)
      ) {
        const from = c.comments.wdoc.comments.get(id) as CommentInfo;
        left.push({
          k: "comment",
          copy: k,
          author: from.author,
          text: commentWords(c.comments, from),
          why: "unplaced",
        });
      }
  const writer = new Writer({ next: (owner) => ids.next(owner) });
  const splices: XmlSplice[] = [];
  // The brought comments Word showed in their copy: one the merge leaves on deleted words only is widened.
  const shown = new Map(
    work.added.flatMap((a) => {
      const c = kept.find((x) => x.b.id === a.id);
      const was = c === undefined ? undefined : ins[c.b.copy]?.comments.wdoc;
      return c === undefined ||
        was === undefined ||
        struckRanges(was).get(c.b.from.id)?.kept === null
        ? []
        : [[a.id, c.b] as const];
    }),
  );
  const widenedIds = new Set<string>();
  for (const u of units) {
    const here = notesIn.get(u.unit.index) ?? [];
    const m = mergedAtoms(u.laid, partsOf(u), fates, here);
    if (!m.touched) continue;
    const w = widened(m.atoms, [...shown.keys(), ...here.map((x) => x.id)]);
    for (const [id, words] of w.widened) {
      const b = shown.get(id);
      widenedIds.add(id);
      if (b !== undefined && b.from.replyTo === null)
        left.push({ k: "widened", copy: b.copy, author: b.from.author, text: b.text, kept: words });
    }
    const last = u.group.paras.at(-1) as Para;
    const para =
      m.markDel === null
        ? last
        : { ...last, pPr: withRemovedMark(last.pPr, m.markDel.rev, ids.next(m.markDel.copy)) };
    splices.push({ from: u.group.from, to: u.group.to, text: writer.paragraphs(w.atoms, para) });
  }
  const rows = rowWork(
    body,
    ins.map((c) => c.body),
    p.pairs,
    (k) => ids.next(k),
    leave.rows,
    asked === null ? () => true : asked.holds,
  );
  splices.push(...rows.splices);
  left.push(...rows.left);
  for (const x of rows.excused) excused.add(x);
  for (const key of leave.rows) excused.add(key.split(":").slice(0, 2).join(":"));
  const items: Item[] = [
    ...groups
      .filter((g) => g.some((c) => (fates.get(c) ?? "none") !== "none"))
      .map((g): Item => ({ k: "changes", changes: g })),
    ...rows.done.map((row): Item => ({ k: "row", row })),
  ];
  const aside = made.flatMap((x) => {
    const durableId = work.added.find((a) => a.id === x.id)?.durableId;
    return durableId === undefined ? [] : [{ durableId, date: x.change.date }];
  });
  const result = (doc: OpenDocument | null, counts: Count[], problem: string | null): Built => ({
    doc,
    left,
    counts,
    problem,
    items,
    aside,
  });
  if (splices.length === 0 && work.marked.length === 0) return result(null, [], null);
  const main = { part: body.part, text: spliceXml(body.n.t.source, splices) };
  const parts =
    work.added.length + work.marked.length === 0
      ? []
      : commentPartEdits(file, { added: work.added, marked: work.marked, look: look.look }, [
          body.part,
        ]);
  const named = [...splices.map((s) => s.text), ...work.added.map((a) => a.xml ?? "")];
  const styled = stylesBrought(
    file,
    copies.map((c) => c.doc),
    named,
    made.length === 0 ? [] : look.defs,
  ).filter((s) => !parts.some((x) => x.part === s.part));
  const merged = replaceParts(file, [main, ...parts, ...styled]);
  if (!merged.ok) return result(null, [], "the merged file would not read as a Word file");
  const counts = countsOf(merged.doc, ids, work.added, kept);
  const broughtComments = kept
    .filter((c) => comments.brought?.has(keyOf(c)) === true)
    .map((c) => c.b);
  items.push(...broughtComments.map((comment): Item => ({ k: "comment", comment })));
  // A comment on words another copy deletes now holds deleted words only, which Word does not draw.
  const struck = struckRanges(readDocument(merged.doc));
  for (const b of broughtComments) {
    const was = ins[b.copy]?.comments.wdoc;
    if (b.from.replyTo !== null || struck.get(b.id)?.kept !== null || was === undefined) continue;
    if (struckRanges(was).get(b.from.id)?.kept !== null)
      left.push({ k: "hidden", copy: b.copy, author: b.from.author, text: b.text });
  }
  const problem = checked(file, merged.doc, copies, {
    ids: ids.owner,
    pairs: p.pairs,
    excused,
    widened: widenedIds,
    comments: broughtComments,
  });
  return result(merged.doc, counts, problem);
}

/**
 * The revisions as the folder lists them: each its own line, but the changes inside a row its author deletes, which
 * the row's line holds.
 */
export function listed(doc: OpenDocument): RawEntry[] {
  const raw = revisionsOf(doc);
  return raw.entries.filter((e) => {
    const n = raw.named.get(e.part);
    const el = e.elements[0]?.el ?? -1;
    if (n === undefined || n.name[n.t.parent[el] ?? -1] === "w:trPr") return true;
    for (let a = n.t.parent[el] ?? -1; a !== -1; a = n.t.parent[a] ?? -1) {
      if (n.name[a] !== "w:tr") continue;
      const m = rowMarkOf(n, a);
      return !(m !== null && m.kind === "del" && m.author === e.author && m.date === e.date);
    }
    return true;
  });
}

/** Per copy and author: the revisions brought, as the folder lists them, and the comments. */
function countsOf(
  doc: OpenDocument,
  ids: Ids,
  added: readonly { id: string }[],
  kept: readonly Candidate[],
): Count[] {
  const out = new Map<
    string,
    { copy: number; author: string; changes: number; comments: number }
  >();
  const at = (copy: number, author: string) => {
    const key = `${copy}\u0000${author}`;
    let c = out.get(key);
    if (c === undefined) out.set(key, (c = { copy, author, changes: 0, comments: 0 }));
    return c;
  };
  for (const e of listed(doc)) {
    const owner = ids.owner.get(Number(e.key.slice(4)));
    if (owner !== undefined) at(owner, e.author).changes++;
  }
  for (const a of added) {
    const c = kept.find((x) => x.b.id === a.id);
    if (c !== undefined) at(c.b.copy, c.b.from.author).comments++;
  }
  return [...out.values()].sort((a, b) => a.copy - b.copy);
}
