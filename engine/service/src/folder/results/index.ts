// doc_save's result as text: the facts of a SaveResult put in the report the folder's renderer prints
// (contracts/src/folder/results.ts), from the base, the diff's changes and notes, the plan's map from changes to
// operations, the claim the save carried, and the folder the save left.
import type { Applied, FinishInput, ReceiptNote, TurnStatement } from "@agentic-office/contracts";
import {
  renderSaveReport,
  type ClaimedLine,
  type ChangeOutcome,
  type ClaimReport,
  type FolderBase,
  type FolderChange,
  type FolderFile,
  type FolderNote,
  type Held,
  type KeptRows,
  type LineAt,
  type MovedLine,
  type Rewritten,
  type SaveReport,
  type SaveResult,
} from "@agentic-office/contracts/folder";
import { foldMap } from "@agentic-office/contracts/fold";
import { builtBody, differLine, openText, recordedAs } from "@agentic-office/contracts/results";
import { COMMENT_OPS, type AnchorId, type ChangeMode, type DocOp } from "@agentic-office/types";
import { remarked } from "../docx/note-marks.ts";
import { STYLES_FILE, stylesText } from "../docx/diff/styles.ts";
import { decidedFirst } from "../docx/plan/decided.ts";
import { lineOf } from "../docx/plan/lines.ts";
import { anchorLine, unshownOf, wholeSpans } from "./after.ts";
import { heldPast } from "./held-past.ts";
import { saidNow } from "./line-said.ts";
import { lookAfter } from "./look-after.ts";
import { changesLines, decidedLines, refitLines, type LineFacts } from "./lines.ts";
import { unshownLines } from "./unshown.ts";
import { unchangedOf } from "./unchanged.ts";

export { atomName, keptOf } from "./lines.ts";
export { excerpts } from "./excerpts.ts";
export { unshownIn } from "./unshown.ts";

export interface SaveFacts {
  readonly result: SaveResult;
  readonly base: FolderBase;
  /** The diff's changes and notes, and planFolder's byChange for an applied save. */
  readonly changes: readonly FolderChange[];
  readonly notes: readonly FolderNote[];
  readonly byChange: readonly (readonly number[])[];
  /** The tables whose rows' keeps this save set by the engine's rule (diff/table-keep.ts), counted as no change. */
  readonly kept?: readonly KeptRows[];
  /** The claim the save carried, as parseClaim read it. */
  readonly claim: FinishInput | null;
  /** The folder the save left, which the rewritten lines are read from, and each file as the agent left it. */
  readonly after: readonly FolderFile[];
  /** The document's blocks as the save left them, which a new item's number is read from; absent where none was written. */
  readonly now?: FolderBase["blocks"];
  readonly agent: ReadonlyMap<string, string>;
  /** After a partial save: where each line it kept as the agent wrote it stands, by "file:line" in the agent's file. */
  readonly keptAt?: ReadonlyMap<string, number>;
  /** After a partial save: its refused lines kept on another line, under their style's new marker. */
  readonly moved?: readonly MovedLine[];
  /**
   * After a partial save: by the "file:line" in the agent's file of each line it kept, the note marks that read
   * otherwise now, by the mark as written (session/held-notes.ts).
   */
  readonly marks?: ReadonlyMap<string, ReadonlyMap<string, string>>;
  /** After a partial save: the notes.md lines of the new notes that wait with the line that holds their mark. */
  readonly waiting?: readonly LineAt[];
  /** The committed version as the agent reads it, "2" for a document's second version; the door knows it. */
  readonly version: string | null;
  /** How the session writes, from the document's view: what a save with no receipt is tracked as. */
  readonly mode: ChangeMode;
  readonly author: string;
  /**
   * This document's part of the turn's statement, once this save's claim closed the turn: accepted, or at its last
   * attempt, when the kernel saves what passes the checks. Null while the turn is open.
   */
  readonly closed: TurnStatement["documents"][number] | null;
  /** Each deleted line's claim that said so in words, read as the deletion's "". */
  readonly repaired: readonly { readonly anchor: string; readonly now: string }[];
  /** The lines a mismatch names, with what a claim of each may quote. */
  readonly claimed: readonly ClaimedLine[];
}

function claimOf(f: SaveFacts, result: Extract<SaveResult, { outcome: "applied" }>): ClaimReport {
  const finish = result.finish;
  const committed = f.closed?.committed ?? null;
  const version = committed === null ? null : (f.version ?? committed);
  if (finish.accepted) return { k: "accepted", version };
  const named = f.claim?.outcome === "edited" ? (f.claim.changes ?? []).map((c) => c.anchor) : [];
  const mismatches = "mismatches" in finish ? finish.mismatches : [];
  const lines = f.claimed;
  if (f.closed !== null)
    return {
      k: "closed",
      version,
      failedChecks: f.closed.applied === "failed_checks",
      named,
      mismatches,
      lines,
    };
  return { k: "mismatch", attemptsLeft: finish.attemptsLeft, named, mismatches, lines };
}

/** The words of a rewritten line that differ from the agent's, look-alikes aside: what the agent should read again. */
function changedWords(was: string, now: string): string {
  const a = was.split(" ");
  const b = now.split(" ");
  const same = (x: string | undefined, y: string | undefined): boolean =>
    foldMap(x ?? "").folded === foldMap(y ?? "").folded;
  let h = 0;
  while (h < a.length && h < b.length && same(a[h], b[h])) h++;
  let t = 0;
  while (t < a.length - h && t < b.length - h && same(a[a.length - 1 - t], b[b.length - 1 - t]))
    t++;
  const words = b.slice(h, b.length - t);
  return words.length === 0 ? now : words.join(" ");
}

const lineIn = (text: string | undefined, n: number): string => text?.split("\n")[n - 1] ?? "";

const ANCHOR = /^\{([0-9a-z]{6})\}/u;

/**
 * Each rewritten line, numbered as the agent's file has it: a new line by the anchor the save minted for it, in order;
 * any other by the words its block's new line holds that the agent's does not. A decided line's change line shows it.
 */
function rewrittenOf(
  f: SaveFacts,
  at: readonly LineAt[],
  minted: readonly AnchorId[],
  decided: ReadonlySet<string>,
): Rewritten[] {
  const files = new Map<string, Rewritten["lines"][number][]>();
  const fresh = [...minted];
  for (const l of [...at].sort((a, b) => a.line - b.line)) {
    const wrote = lineIn(f.agent.get(l.file), l.line);
    const anchor = ANCHOR.exec(wrote)?.[1];
    if (anchor !== undefined && decided.has(anchor)) continue;
    const after = (f.after.find((x) => x.path === l.file)?.text ?? "").split("\n");
    const now = anchor === undefined ? undefined : after.find((x) => x.startsWith(`{${anchor}}`));
    // A moved line, or one made a row, left its anchor with the block it was: it starts with a minted one now.
    const next = now === undefined ? fresh.shift() : undefined;
    const line =
      next !== undefined
        ? { line: l.line, starts: next }
        : { line: l.line, reads: changedWords(wrote, now ?? wrote) };
    files.set(l.file, [...(files.get(l.file) ?? []), line]);
  }
  return [...files].map(([file, lines]) => ({ file, lines }));
}

/** Where a block's line is in the files as the agent left them, else in the base. */
function agentLine(f: SaveFacts, anchor: AnchorId): LineAt | null {
  for (const [file, text] of f.agent) {
    const k = text.split("\n").findIndex((l) => l.startsWith(`{${anchor}}`));
    if (k >= 0) return { file, line: k + 1 };
  }
  return f.base.blocks.get(anchor)?.at ?? null;
}

/** Whether a change edits words: a line typed as the save's reject leaves it is the reject's alone (toldOf). */
const editsWords = (c: FolderChange): boolean => c.c !== "text" || c.before !== c.after;

/** The changes, each text as the save edited it: on what the rejects it was typed without leave (plan/decided.ts). */
const toldOf = (f: Pick<SaveFacts, "changes" | "base">): readonly FolderChange[] =>
  decidedFirst(f.changes, f.base).changes;

/** A format change on a block whose text also changed is one change of the line. */
function counted(changes: readonly FolderChange[]): number {
  const texts = new Set(changes.flatMap((c) => (c.c === "text" && editsWords(c) ? [c.anchor] : [])));
  return changes.filter((c) => editsWords(c) && !(c.c === "format" && texts.has(c.anchor))).length;
}

const COMMENTS: ReadonlySet<DocOp["op"]> = new Set<DocOp["op"]>([...COMMENT_OPS, "review_revisions"]);
const NUMBERING: ReadonlySet<string> = new Set(["op", "anchor", "after", "pageNumbersFrom"]);

/**
 * An operation Word has no tracked form for: a link, a bookmark, a picture's alt text, a style's look, the file's properties and
 * language, and the number a section's pages start from where nothing else of its setup changes (core/ops/section.ts).
 */
const formless = (op: DocOp): boolean =>
  op.op === "set_properties" ||
  op.op === "set_link" ||
  op.op === "add_bookmark" ||
  op.op === "set_alt" ||
  (op.op === "set_paragraph" && op.toStyle === true) ||
  (op.op === "set_section" && Object.keys(op).every((k) => NUMBERING.has(k)));

/**
 * Whether every change a tracked save wrote, its comments and reviews aside, is one Word has no tracked form for; not
 * where runs went along with a style's new typeface, each by a tracked change.
 */
function untracked(f: SaveFacts, receipts: readonly Applied[]): boolean {
  const wrote = f.changes.filter((_, k) => (f.byChange[k] ?? []).length > 0);
  const ops = wrote.flatMap((c) => (c.c === "format" ? c.ops : []));
  return (
    receipts.some((x) => x.mode === "tracked") &&
    !receipts.some((x) => x.notes.some((n) => n.note === "style_changed" && n.along === true)) &&
    wrote.every((c) => c.c === "format" && c.ops.every((op) => formless(op) || COMMENTS.has(op.op))) &&
    ops.some(formless)
  );
}

/** What a save that wrote receipts says of its lines: each change's line, and the lines the folder now writes otherwise. */
function writtenParts(f: SaveFacts, receipts: readonly Applied[], at: readonly LineAt[]) {
  const flat = receipts.flatMap((receipt) => receipt.asked.map((asked) => ({ asked, receipt })));
  const after = (a: AnchorId): string | null => anchorLine(f.after, a)?.slice(9) ?? null;
  const facts: LineFacts = {
    base: f.base,
    asked: (c) => (f.byChange[c] ?? []).flatMap((k) => (flat[k] === undefined ? [] : [flat[k]])),
    after,
    now: (anchor) => f.now?.get(anchor)?.block,
    whole: (anchor, spans) => wholeSpans(f.base.files, f.after, anchor, spans),
  };
  const decided = new Set(receipts.flatMap((x) => decidedLines(x, after).map((l) => l.anchor)));
  // Of the lines that start with an anchor, a new table's head line is the core's: the agent wrote only its rows.
  const wrote = (a: AnchorId): boolean => {
    const starting = f.after.flatMap((x) => (x.text.startsWith(`{${a}}`) || x.text.includes(`\n{${a}}`) ? [x.text] : []));
    return starting.length > 0 && !starting.some((t) => t.startsWith(`{${a}} ⟦table · `) || t.includes(`\n{${a}} ⟦table · `));
  };
  const minted = flat.flatMap((x) =>
    x.asked.kind === "insert_blocks"
      ? x.asked.anchors.filter((a) => !f.base.blocks.has(a) && wrote(a))
      : [],
  );
  const first = receipts[0];
  const last = receipts.at(-1);
  const formOf = untracked(f, receipts)
    ? { mode: "direct" as const, untracked: true as const }
    : { mode: first?.mode ?? f.mode };
  return {
    facts,
    kinds: flat.map((x) => x.asked.kind),
    rewritten: rewrittenOf(f, at, minted, decided),
    // A save that carries only a claim has no receipt: it is at the folder's draft, written as the view says.
    draft: {
      before: first?.draft.before ?? f.base.draft,
      after: last?.draft.after ?? f.base.draft,
    },
    form: formOf,
    author: first?.actor.author ?? f.author,
  };
}

/**
 * The receipt notes a folder save says, each a thing the save did that no line asked for: the look the core gave what
 * it wrote, stale fields, a definition or a page numbering written directly, atoms a format kept, a comment's range taken in to kept
 * words so that Word shows it, and a comment that went with the words it sat on.
 */
const LOOKS: ReadonlySet<ReceiptNote["note"]> = new Set([
  "table_look",
  "style_changed",
  "spacers_removed",
  "tied_followed",
  "paragraph_emptied",
  "style_first_use",
  "fields_left",
  "runs_left",
  "runs_right",
  "definition_added",
  "numbering_direct",
  "atoms_unformatted",
  "thread_moved",
  "comment_taken",
  "languages_marked",
  "ref_doubt",
]);
/** A note on a comment in a cell's paragraph names the row, whose line lists the cell's comments. */
function onLine(base: FolderBase, n: ReceiptNote): ReceiptNote {
  if (n.note !== "thread_moved" && n.note !== "comment_taken") return n;
  const b = base.blocks.get(n.anchor)?.block;
  if (b === undefined || !("text" in b) || b.inCell === null) return n;
  const row = [...base.blocks.values()].find(
    ({ block }) => block.kind === "row" && block.cells.some((c) => c.includes(n.anchor)),
  );
  return row === undefined ? n : { ...n, anchor: row.block.anchor };
}

/**
 * A definition once, though each format of a batch that makes it says it (core styles/levels.ts); a style's first use
 * not where the save changes that style too, whose note says the look it ends with.
 */
const looksOf = (receipts: readonly Applied[], { base, after }: SaveFacts): ReceiptNote[] => {
  // styles.md is read whole for it, so only once a note asks.
  let read: ReturnType<typeof lookAfter> | null = null;
  const inEffect: ReturnType<typeof lookAfter> = (n) => {
    read ??= lookAfter(stylesText(base), after.find((f) => f.path === STYLES_FILE)?.text ?? "");
    return read(n);
  };
  const said = new Set<string>();
  const changed = new Set(
    receipts.flatMap((x) => x.notes.flatMap((n) => (n.note === "style_changed" ? [n.style] : []))),
  );
  return receipts.flatMap((x) =>
    x.notes
      .filter((n) => {
        if (!LOOKS.has(n.note)) return false;
        if (n.note === "style_first_use") return !changed.has(n.style);
        const ways = n.note === "runs_left" || n.note === "runs_right";
        if (n.note !== "definition_added" && !ways) return true;
        const key = ways ? n.note : `${n.what}:${n.name}`;
        if (said.has(key)) return false;
        said.add(key);
        return true;
      })
      .map((n) => inEffect(heldPast(base, onLine(base, n)))),
  );
};

/** A built closing save's record (built.ts), as doc.finish prints its body. */
function builtOf(finish: Extract<SaveResult, { outcome: "applied" }>["finish"]) {
  if ("invalid" in finish || "notJudged" in finish || finish.built === undefined) return {};
  const statement = finish.statement;
  const said = statement === undefined ? null : recordedAs(finish.built, statement);
  const body = [
    ...(said === null ? [] : [`outcome: ${said}`]),
    ...differLine(finish.built).map((l) => l.text),
    ...builtBody(finish, finish.built, (t) => t).map((l) => l.text),
  ];
  const open = finish.accepted || statement !== undefined ? null : openText(finish);
  return { built: { body, open } };
}

function appliedReport(f: SaveFacts, r: Extract<SaveResult, { outcome: "applied" }>): SaveReport {
  const w = writtenParts(f, r.receipts, r.rewritten);
  const refit = refitLines(f.base, r.receipts, (a) => agentLine(f, a));
  return {
    outcome: "applied",
    replayed: r.replayed,
    changes: counted(toldOf(f)) + refit.length,
    draft: w.draft,
    ...w.form,
    author: w.author,
    kinds: w.kinds,
    lines: [...changesLines(w.facts, toldOf(f)), ...unshownLines(f.base, r.receipts), ...refit],
    marks: r.notes.flatMap((n) => (n.note === "marks_given" ? [n] : [])),
    notes: r.notes,
    looks: looksOf(r.receipts, f),
    kept: f.kept ?? [],
    unshown: unshownOf(f.base.files, f.after),
    claim: claimOf(f, r),
    rewritten: w.rewritten,
    unchanged: unchangedOf(f.base, f.changes, r.receipts),
    card: f.closed?.card ?? null,
    repaired: f.repaired,
    ...builtOf(r.finish),
  };
}

/** The lines a table moved whole left: its own and its rows'. */
const leftBy = (f: SaveFacts, table: AnchorId): AnchorId[] =>
  [...f.base.blocks].flatMap(([a, { block: b }]) =>
    a === table || (b.kind === "row" && b.table === table) ? [a] : [],
  );

/**
 * The changes not saved with a refused line, by their lines, with the styles.md lines that wait with them; a
 * deletion by its anchors, and a table's move by both. The refused line of an insert holds back the lines it goes in
 * with.
 */
function heldOf(f: SaveFacts, outcomes: readonly ChangeOutcome[]): Held[] {
  return outcomes.flatMap((o): Held[] => {
    const c = f.changes[o.change];
    if (o.state === "applied" || c === undefined) return [];
    if (o.state === "refused" && c.c !== "inserted") return [];
    if (c.c === "deleted") return [{ deleted: c.anchors }];
    const own = c.c === "inserted" ? c.at : [lineOf(c)];
    const lines = { lines: "rows" in c ? [...own, ...(c.rows ?? [])] : own };
    return c.c === "moved" ? [lines, { deleted: leftBy(f, c.anchor) }] : [lines];
  });
}

/**
 * A partial save's problems and held lines at the lines the folder now holds them on (keptAt), with the lines their
 * words name and its note marks as they read there; a refused deletion's problem names the base's line, which the folder
 * no longer shows, and stays.
 */
function nowAt(f: SaveFacts, r: Extract<SaveResult, { outcome: "partial" }>) {
  const now = (at: LineAt): LineAt => {
    const line = f.keptAt?.get(`${at.file}:${at.line}`);
    return line === undefined ? at : { ...at, line };
  };
  const read = (text: string, at: LineAt): string =>
    remarked(text, f.marks?.get(`${at.file}:${at.line}`) ?? new Map());
  const marks = new Map(
    [...(f.marks ?? [])].flatMap(([key, m]) => {
      const cut = key.lastIndexOf(":");
      const line = lineIn(f.agent.get(key.slice(0, cut)), Number(key.slice(cut + 1)));
      return [...m].filter(([was]) => line.includes(was));
    }),
  );
  const waiting = f.waiting ?? [];
  const deletions = new Set(
    r.changes.flatMap((o) =>
      o.state === "refused" && f.changes[o.change]?.c === "deleted" ? [o.problem] : [],
    ),
  );
  return {
    problems: r.problems.map((p, k) =>
      p.at === null || deletions.has(k)
        ? p
        : {
            ...p,
            at: now(p.at),
            said: read(saidNow(p.said, p.at.file, now), p.at),
            wrote: p.wrote === null ? null : read(p.wrote, p.at),
            instead: p.instead === null ? null : read(p.instead, p.at),
          },
    ),
    held: [...heldOf(f, r.changes), ...(waiting.length === 0 ? [] : [{ lines: waiting }])].map(
      (h) => ("lines" in h ? { lines: h.lines.map(now) } : h),
    ),
    ...(marks.size === 0 ? {} : { marks: [...marks].map(([was, reads]) => ({ was, reads })) }),
  };
}

function partialReport(f: SaveFacts, r: Extract<SaveResult, { outcome: "partial" }>): SaveReport {
  const w = writtenParts(f, r.receipts, r.rewritten);
  const done = new Set(r.changes.flatMap((o) => (o.state === "applied" ? [o.change] : [])));
  const refit = refitLines(f.base, r.receipts, (a) => agentLine(f, a));
  return {
    outcome: "partial",
    changes: counted(toldOf(f).filter((_, k) => done.has(k))) + refit.length,
    draft: w.draft,
    ...w.form,
    author: w.author,
    kinds: w.kinds,
    lines: [
      ...changesLines(w.facts, toldOf(f), (k) => done.has(k)),
      ...unshownLines(f.base, r.receipts),
      ...refit,
    ],
    notes: r.notes,
    looks: looksOf(r.receipts, f),
    rewritten: w.rewritten,
    ...nowAt(f, r),
    ...((f.moved ?? []).length === 0 ? {} : { moved: f.moved }),
    kept: f.kept ?? [],
    unshown: unshownOf(f.base.files, f.after),
    ...(r.pages === undefined ? {} : { pages: r.pages }),
  };
}

function refusedReport(f: SaveFacts, r: Extract<SaveResult, { outcome: "refused" }>): SaveReport {
  return {
    outcome: "refused",
    problems: r.problems,
    held: heldOf(f, r.changes),
    marks: f.notes.flatMap((n) => (n.note === "marks_given" ? [n] : [])),
  };
}

export function saveReport(f: SaveFacts): SaveReport {
  if (f.result.outcome === "applied") return appliedReport(f, f.result);
  return f.result.outcome === "partial" ? partialReport(f, f.result) : refusedReport(f, f.result);
}

export function renderSave(f: SaveFacts, budgetChars: number): string {
  return renderSaveReport(saveReport(f), budgetChars);
}
