// bringCopies: the tracked changes and comments of other copies of a Word document, brought into the file, each under
// its own author and date with the extent its copy gives it. Each copy lines up with the file on what each holds with
// tracked changes rejected (pair.ts); each copy's new atoms per paragraph make its changes (changes.ts); where copies
// meet, the first is written and the meeting named (clash.ts); a move, or a new paragraph and the words typed in it,
// is written whole or left out whole; the file's paragraphs are written again only where a change or a comment lands
// (merge.ts, emit.ts); new comments are copied whole (comments.ts). The result is checked with ao's own review and
// compare before it is returned (check.ts): one that fails is never returned.
import type { OpenDocument } from "@agentic-office/contracts";
import { replaceParts } from "../opc/index.ts";
import { commentPartEdits } from "../comments/parts.ts";
import { struckRanges } from "../comments/visible.ts";
import { commentText } from "../projection/blocks.ts";
import { maxPackageId } from "../revisions/write/ids.ts";
import { revisionsOf, type RawEntry } from "../revisions/registry/index.ts";
import { readDocument, type CommentInfo } from "../wml/index.ts";
import { escapeAttribute, spliceXml, type XmlSplice } from "../xml/index.ts";
import type { Atom, Para, Rev } from "./atoms.ts";
import { bodyOf, rowMarkOf } from "./blocks.ts";
import type { Change } from "./changes.ts";
import { checked } from "./check.ts";
import { resolve, type Fate } from "./clash.ts";
import { commentWork, copyComments, type Brought, type CopyComments } from "./comments.ts";
import { Writer } from "./emit.ts";
import { mergedAtoms, type CopyPart } from "./merge.ts";
import { movesOf } from "./moves.ts";
import { firstWords, paired, type UnitIn } from "./pair.ts";
import type { BringReport, ChangeSaid, Count, Left } from "./report.ts";
import { rowWork } from "./rows.ts";
import { stylesBrought } from "./styles.ts";
import { widened } from "./widen.ts";

export interface CopyFile {
  readonly name: string;
  readonly doc: OpenDocument;
}

export type BringOutcome =
  | { readonly ok: true; readonly doc: OpenDocument | null; readonly report: BringReport }
  | { readonly ok: false; readonly why: string; readonly report: BringReport };

const said = (c: Change): ChangeSaid => ({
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

class Comments {
  readonly byKey = new Map<string, Candidate | null>();
  readonly byWho = new Map<string, number>();
  readonly left: Left[] = [];
  brought: ReadonlySet<string> | null = null;
  private readonly ids: Ids;
  private readonly copies: readonly CopyComments[];

  constructor(ids: Ids, copies: readonly CopyComments[]) {
    this.ids = ids;
    this.copies = copies;
  }

  private candidate(k: number, id: string): Candidate | null {
    const key = `${k}:${id}`;
    const had = this.byKey.get(key);
    if (had !== undefined) return had;
    const c = this.copies[k];
    const from = c?.wdoc.comments.get(id);
    if (c === undefined || from === undefined || c.matched.has(id)) {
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

const commentWords = (c: CopyComments, from: CommentInfo): string => commentText(c.wdoc, from.id);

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
const esc = (s: string): string => escapeAttribute(s, '"');

/** Tracked changes in a copy's parts that the bring does not read (headers, footers, notes), by part. */
function otherParts(file: OpenDocument, copies: readonly CopyFile[]): Left[] {
  const keyOf = (e: { story: string; author: string; date: string; text: string }): string =>
    `${e.story}\u0000${e.author}\u0000${e.date}\u0000${e.text}`;
  const own = new Set(revisionsOf(file).entries.map(keyOf));
  return copies.flatMap((c, k) => {
    const by = new Map<string, number>();
    for (const e of revisionsOf(c.doc).entries)
      if (e.story !== "body" && !own.has(keyOf(e))) by.set(e.part, (by.get(e.part) ?? 0) + 1);
    return [...by].map(([part, count]): Left => ({ k: "part", copy: k, part, count }));
  });
}

/** The copies' changes in every unit resolved, and the clashes named; each named change's unit excused for its copy. */
function resolved(
  units: ReadonlyMap<number, UnitIn>,
  excused: Set<string>,
): { fates: Map<Change, Fate>; left: Left[] } {
  const fates = new Map<Change, Fate>();
  const left: Left[] = [];
  for (const u of units.values()) {
    const r = resolve(
      u.parts.flatMap((p) => p.changes),
      u.laid,
    );
    for (const [c, f] of r.fates) fates.set(c, f);
    for (const x of r.clashes) {
      left.push({
        k: x.k,
        change: said(x.change),
        other: x.other === null ? null : said(x.other),
        where: firstWords(u.unit.text),
      });
      excused.add(`${x.change.copy}:${u.unit.index}`);
    }
  }
  return { fates, left };
}

/** Changes that go together, per copy: those that share a link, and so on. */
function linkGroups(changes: readonly Change[]): Change[][] {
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

export function bringCopies(file: OpenDocument, copies: readonly CopyFile[]): BringOutcome {
  const fileW = readDocument(file);
  const body = bodyOf("file", file, "f");
  const ins = copies.map((c, k) => {
    const b = bodyOf(c.name, c.doc, `c${k}`);
    const moves = movesOf(c.doc, b.n);
    const comments = copyComments(fileW, readDocument(c.doc), c.doc, k);
    return { body: b, comments, moveOf: moves.of, moves };
  });
  const p = paired(body, ins);
  const left: Left[] = [...p.left, ...otherParts(file, copies)];
  const r = resolved(p.units, p.excused);
  left.push(...r.left);
  const units = [...p.units.values()];
  const all = units.flatMap((u) => u.parts.flatMap((x) => x.changes));
  const groups = linkGroups(all);
  const ids = new Ids(maxPackageId(file));
  const comments = new Comments(
    ids,
    ins.map((c) => c.comments),
  );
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
  const unitOf = new Map(units.map((u) => [u.unit.index, u] as const));
  const settle = (): void => {
    for (const c of whole(groups, r.fates)) {
      p.excused.add(`${c.copy}:${c.unit}`);
      left.push({
        k: "linked",
        change: said(c),
        where: firstWords(unitOf.get(c.unit)?.unit.text ?? ""),
      });
    }
    writtenMoves.clear();
    for (const c of all)
      if ((r.fates.get(c) ?? "none") !== "none")
        for (const l of c.links)
          if (l.startsWith("move:")) writtenMoves.add(`${c.copy}|${l.slice(5)}`);
  };
  settle();
  // First pass: changes that cannot be written here are left out; second: the comment marks placed.
  for (const u of units)
    for (const c of mergedAtoms(u.laid, partsOf(u), r.fates).failed) {
      r.fates.set(c, "none");
      left.push({ k: "unsupported", change: said(c), where: firstWords(u.unit.text) });
      p.excused.add(`${c.copy}:${u.unit.index}`);
    }
  settle();
  for (const c of comments.byKey.values()) c?.placed.clear();
  for (const u of units) mergedAtoms(u.laid, partsOf(u), r.fates);
  const placed = [...comments.byKey.values()].flatMap((c) => (c === null ? [] : [c]));
  const keyOf = (c: Candidate): string => `${c.b.copy}:${c.b.from.id}`;
  let kept = placed.filter((c) => c.placed.has("ref"));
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
  const work = commentWork(
    file,
    fileW,
    ins.map((c) => c.comments),
    kept.map((c) => c.b),
  );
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
      if (!c.comments.matched.has(id) && !comments.byKey.has(`${k}:${id}`)) {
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
    const m = mergedAtoms(u.laid, partsOf(u), r.fates);
    if (!m.touched) continue;
    const w = widened(m.atoms, shown.keys());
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
  );
  splices.push(...rows.splices);
  left.push(...rows.left);
  for (const x of rows.excused) p.excused.add(x);
  const report = (counts: readonly Count[], doc: OpenDocument): BringReport => {
    const pending = new Map<string, number>();
    for (const e of listed(doc)) pending.set(e.author, (pending.get(e.author) ?? 0) + 1);
    return {
      copies: copies.map((c) => c.name),
      counts,
      left,
      pending: [...pending].map(([author, n]) => ({ author, n })),
      comments: readDocument(doc).comments.size,
    };
  };
  if (splices.length === 0 && work.marked.length === 0)
    return { ok: true, doc: null, report: report([], file) };
  const main = { part: body.part, text: spliceXml(body.n.t.source, splices) };
  const parts =
    work.added.length + work.marked.length === 0
      ? []
      : commentPartEdits(file, { added: work.added, marked: work.marked }, [body.part]);
  const named = [...splices.map((s) => s.text), ...work.added.map((a) => a.xml ?? "")];
  const styled = stylesBrought(
    file,
    copies.map((c) => c.doc),
    named,
  ).filter((s) => !parts.some((x) => x.part === s.part));
  const merged = replaceParts(file, [main, ...parts, ...styled]);
  if (!merged.ok)
    return {
      ok: false,
      why: `the merged file does not read: ${merged.refusal.detail}`,
      report: report([], file),
    };
  const counts = countsOf(merged.doc, ids, work.added, kept);
  const broughtComments = kept
    .filter((c) => comments.brought?.has(keyOf(c)) === true)
    .map((c) => c.b);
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
    excused: p.excused,
    widened: widenedIds,
    comments: broughtComments,
  });
  if (problem !== null) return { ok: false, why: problem, report: report(counts, file) };
  return { ok: true, doc: merged.doc, report: report(counts, merged.doc) };
}

/**
 * The revisions as the folder lists them: each its own line, but the changes inside a row its author deletes, which
 * the row's line holds.
 */
function listed(doc: OpenDocument): RawEntry[] {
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
