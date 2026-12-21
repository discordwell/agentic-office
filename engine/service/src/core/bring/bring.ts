// bringCopies: the tracked changes and comments of other copies of a Word document, brought into the file, each under
// its own author and date with the extent its copy gives it. Each copy lines up with the file on what each holds with
// tracked changes rejected (pair.ts); each copy's new atoms per paragraph make its changes (changes.ts); where copies
// meet, the first is written and the meeting named (clash.ts); the merge writes the file's paragraphs again only
// where a change or a comment lands, and is checked with ao's own review and compare (build.ts, check.ts). A merge the
// check finds wrong is never returned: the one thing at fault is found and left out, named with what its reviewer
// did, and the rest is merged again, so one change never stops a bring whole.
import type { OpenDocument } from "@agentic-office/contracts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { withAside, type Stamp } from "./aside.ts";
import { readDocument } from "../wml/index.ts";
import { bodyOf, type Body } from "./blocks.ts";
import {
  built,
  linkGroups,
  listed,
  said,
  type Base,
  type Built,
  type CopyFile,
  type Item,
  type Leave,
  type Note,
} from "./build.ts";
import type { Change } from "./changes.ts";
import { accepted } from "./check.ts";
import { resolve, type Fate } from "./clash.ts";
import { copyComments } from "./comments.ts";
import { movesOf } from "./moves.ts";
import { askedOf, type Asked } from "./only.ts";
import { firstWords, paired, type Paired, type UnitIn } from "./pair.ts";
import type { BringReport, Failed, Left } from "./report.ts";
import { rowText } from "./rows.ts";
import { standing } from "./settle.ts";

export type { CopyFile } from "./build.ts";

export type BringOutcome =
  | { readonly ok: true; readonly doc: OpenDocument | null; readonly report: BringReport }
  | { readonly ok: false; readonly why: string; readonly report: BringReport };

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

/**
 * The copies' changes in every unit resolved, and the clashes named; each named change's unit excused for its copy,
 * but where both changes are written (the check then holds each copy to its words), and the left-out changes whose
 * words go in a comment.
 */
function resolved(
  units: ReadonlyMap<number, UnitIn>,
  excused: Set<string>,
): { fates: Map<Change, Fate>; left: Left[]; notes: Note[] } {
  const fates = new Map<Change, Fate>();
  const left: Left[] = [];
  const notes: Note[] = [];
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
        noted: x.noted !== null,
      });
      if (x.noted !== null) notes.push({ change: x.change, at: x.noted });
      if (x.k !== "inside") excused.add(`${x.change.copy}:${u.unit.index}`);
    }
  }
  return { fates, left, notes };
}

/** The words of the rows the file has and those the copies insert: the rows `--only` can name. */
function rowTexts(body: Body, copies: readonly Body[]): string[] {
  return [
    ...body.units.filter((u) => u.cls === "row").map((u) => u.text),
    ...copies.flatMap((c) => c.units.flatMap((u) => u.added.map((tr) => rowText(c.n, tr)))),
  ];
}

/**
 * The units with only the changes `asked` names, each unit where a copy's change is not asked excused for that copy;
 * and of the lines about the copies, those of the units asked for, and the copy that is another document.
 */
function narrowed(p: Paired, asked: Asked): Left[] {
  for (const u of p.units.values())
    u.parts.forEach((part, i) => {
      const changes = part.changes.filter((c) => asked.changes.has(c));
      if (changes.length < part.changes.length) p.excused.add(`${part.copy}:${u.unit.index}`);
      u.parts[i] = { ...part, changes };
    });
  return [
    ...p.left.filter((l) => {
      const at = p.at.get(l);
      return l.k === "other_document" || (at !== undefined && asked.units.has(at));
    }),
    ...asked.none.map((words): Left => ({ k: "unasked", words })),
  ];
}

function prepared(
  file: OpenDocument,
  copies: readonly CopyFile[],
  only: readonly string[],
  stamp: Stamp,
): Base {
  const fileW = readDocument(file);
  const body = bodyOf("file", file, "f");
  const ins = copies.map((c, k) => {
    const b = bodyOf(c.name, c.doc, `c${k}`);
    const moves = movesOf(c.doc, b.n);
    const comments = copyComments(fileW, file, readDocument(c.doc), c.doc, k);
    return { body: b, comments, moveOf: moves.of, moves };
  });
  const p = paired(body, ins);
  const changes = [...p.units.values()].flatMap((u) => u.parts.flatMap((x) => x.changes));
  const asked =
    only.length === 0
      ? null
      : askedOf(
          only,
          p.units,
          ins,
          linkGroups(changes),
          rowTexts(
            body,
            ins.map((c) => c.body),
          ),
        );
  const lines = asked === null ? [...p.left, ...otherParts(file, copies)] : narrowed(p, asked);
  const r = resolved(p.units, p.excused);
  const left = [...lines, ...r.left];
  return {
    file,
    copies,
    fileW,
    body,
    ins,
    p,
    left,
    fates: r.fates,
    excused: p.excused,
    notes: r.notes,
    standing: standing(file, body, ins, p.pairs),
    asked,
    stamp,
  };
}

const leaving = (leave: Leave, items: readonly Item[]): Leave => ({
  changes: new Set([
    ...leave.changes,
    ...items.flatMap((i) => (i.k === "changes" ? i.changes : [])),
  ]),
  rows: new Set([...leave.rows, ...items.flatMap((i) => (i.k === "row" ? [i.row.key] : []))]),
  comments: new Set([
    ...leave.comments,
    ...items.flatMap((i) => (i.k === "comment" ? [`${i.comment.copy}:${i.comment.from.id}`] : [])),
  ]),
});

/**
 * The thing at fault in a merge the check found wrong: the first of its items that, written after those before it,
 * makes the check fail, found by halving; with the check's words for it. null when the check fails with none written.
 */
function atFault(base: Base, leave: Leave, b: Built): { item: Item; why: string } | null {
  const items = b.items;
  const fails = (k: number): string | null => built(base, leaving(leave, items.slice(k))).problem;
  if (fails(0) !== null) return null;
  let lo = 0;
  let hi = items.length;
  let why = b.problem ?? "";
  while (hi - lo > 1) {
    const mid = (lo + hi) >> 1;
    const w = fails(mid);
    if (w === null) lo = mid;
    else [hi, why] = [mid, w];
  }
  const item = items[hi - 1];
  return item === undefined ? null : { item, why };
}

const plain = (s: string): string => s.replace(/[¶⏎]/gu, " ").replace(/\s+/gu, " ").trim();

/** What the reviewer did, for the line that names a thing the check left out. */
function failedOf(base: Base, item: Item): Failed[] {
  if (item.k === "row") return [{ k: "row", ...item.row }];
  if (item.k === "comment")
    return [
      {
        k: "comment",
        copy: item.comment.copy,
        author: item.comment.from.author,
        text: item.comment.text,
      },
    ];
  const unit = (c: Change) => base.p.units.get(c.unit);
  const theirs = (c: Change) =>
    base.ins[c.copy]?.body.units[base.p.pairs[c.copy]?.get(c.unit) ?? -1]?.group ?? null;
  const from = item.changes.find((c) => c.kind === "moveFrom");
  const to = item.changes.find((c) => c.kind === "moveTo");
  if (from !== undefined && to !== undefined) {
    // The moved paragraphs where they land: the copy's paragraphs before the one they go before.
    const there = theirs(to);
    const cut = there === null ? -1 : there.atoms.findLastIndex((a) => a.k === "split");
    const landed =
      there === null || cut < 0
        ? to.inserted
        : accepted({ ...there, atoms: there.atoms.slice(0, cut), paras: there.paras.slice(0, 1) });
    return [
      {
        k: "move",
        copy: from.copy,
        author: from.author,
        text: plain(from.deleted),
        to: firstWords(unit(to)?.unit.text ?? ""),
        after: plain(landed),
      },
    ];
  }
  return item.changes.map((c): Failed => {
    const mine = unit(c)?.group;
    const there = theirs(c);
    return {
      k: "change",
      change: said(c),
      where: firstWords(unit(c)?.unit.text ?? ""),
      before: mine === undefined ? "" : plain(accepted(mine)),
      after: there === null ? "" : plain(accepted(there)),
    };
  });
}

function reportOf(base: Base, b: Built, failed: readonly Left[], doc: OpenDocument): BringReport {
  const pending = new Map<string, number>();
  for (const e of listed(doc)) pending.set(e.author, (pending.get(e.author) ?? 0) + 1);
  return {
    copies: base.copies.map((c) => c.name),
    counts: b.counts,
    left: [...b.left, ...failed],
    pending: [...pending].map(([author, n]) => ({ author, n })),
    comments: readDocument(doc).comments.size,
  };
}

/**
 * `stamp`: whose and when the comments that say left-out changes are; `only`: words that name what to bring
 * (only.ts), none bringing everything.
 */
export function bringCopies(
  file: OpenDocument,
  copies: readonly CopyFile[],
  stamp: Stamp,
  only: readonly string[] = [],
): BringOutcome {
  const base = prepared(file, copies, only, stamp);
  let leave: Leave = { changes: new Set(), rows: new Set(), comments: new Set() };
  const failed: Left[] = [];
  // Each round leaves out one more of a finite set of things, so the rounds end.
  for (;;) {
    const b = built(base, leave);
    const doc = b.doc === null || b.problem !== null ? b.doc : withAside(b.doc, b.aside);
    if (typeof doc === "string") return { ok: false, why: doc, report: reportOf(base, b, failed, file) };
    if (b.problem === null)
      return { ok: true, doc, report: reportOf(base, b, failed, doc ?? file) };
    const found = atFault(base, leave, b);
    if (found === null)
      return {
        ok: false,
        why: `${b.problem}, even with no change of the copies brought`,
        report: reportOf(base, b, failed, file),
      };
    for (const what of failedOf(base, found.item))
      failed.push({ k: "failed", what, why: found.why });
    leave = leaving(leave, [found.item]);
  }
}
