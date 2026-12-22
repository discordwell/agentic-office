// A partial save: the changes that were valid applied, and the lines that were not left in the folder as the
// agent wrote them, each with its refusal, so the next save needs only the fixes. It judges no claim and uses no
// attempt: the claim covers the turn, and the turn still holds the refused lines.
import type { FinishInput } from "@agentic-office/contracts";
import type {
  ChangeOutcome,
  FolderBase,
  FolderFile,
  FolderNote,
  FolderProblem,
  LineAt,
  MovedLine,
  SaveResult,
} from "@agentic-office/contracts/folder";
import type { AnchorId, OpId } from "@agentic-office/types";
import { lineOf, opLines, type FolderPlan } from "../docx/plan/index.ts";
import type { SaveFacts } from "../results/index.ts";
import type { AppliedDoc } from "./apply.ts";
import { keptStyles, STYLES_FILE } from "../docx/diff/index.ts";
import { NOTES_FILE } from "../docx/parse/file.ts";
import { withText } from "./file.ts";
import { heldMarks, type HeldMarks } from "./held-notes.ts";
import { keepUnsaved, madeBlocks, renumbered } from "./keep.ts";
import { keyOf } from "./key.ts";
import { numbersMoved } from "./numbers-moved.ts";
import { leftPointing } from "./pointing.ts";
import type { ReadDoc } from "./read.ts";
import type { Rendered } from "./render.ts";
import type { TypedLabels } from "./read-lines.ts";
import { labelsKept, saidNotes } from "./restored.ts";
import type { SessionState } from "./types.ts";

/** What a partial save holds back, per document. */
export interface Part {
  /** Each document as the save read it: every change and every line. */
  readonly full: readonly ReadDoc[];
  /** Each document's problems: the diff's, the trial's and the read-back's. */
  readonly problems: readonly (readonly FolderProblem[])[];
  /** Each document's applied changes, by their index in its full list. */
  readonly kept: readonly (readonly number[])[];
  /** The agent's lines the save did not write, as "file:line". */
  readonly lines: readonly ReadonlySet<string>[];
  /** The base's blocks those lines stand for. */
  readonly anchors: readonly ReadonlySet<AnchorId>[];
}

/** The folder a partial save leaves a document's, where each line kept as written stands now, and those moved. */
interface KeptFolder {
  readonly files: readonly FolderFile[];
  readonly at: ReadonlyMap<string, number>;
  readonly moved: readonly MovedLine[];
  /** The note marks of the kept lines that read otherwise now. */
  readonly marks: HeldMarks;
}

/**
 * The new draft's rendering, which the next save compares with, the agent's unsaved lines kept as it wrote them; in
 * styles.md, the lines its problems name and those that wait with a held new line of the body (diff/places.ts ride).
 */
function keptFolder(
  w: Written,
  d: ReadDoc,
  lines: ReadonlySet<string>,
  anchors: ReadonlySet<AnchorId>,
  problems: readonly FolderProblem[],
): KeptFolder {
  const marks = heldMarks(d, lines, w.before, w.rendered.base);
  const kept = keepUnsaved(
    w.rendered.files,
    d.agent,
    lines,
    anchors,
    new Map([...d.places.kept, ...madeBlocks(w.read.changes, w.plan.byChange, w.applied.receipts)]),
    renumbered(w.before, w.rendered.base),
    marks,
  );
  const at = new Map(kept.at);
  const moved: MovedLine[] = [];
  const files = kept.files.map((f) => {
    const mine = d.agent.get(f.path);
    const base = w.before.files.find((x) => x.path === f.path)?.text;
    if (f.path !== STYLES_FILE || mine === undefined || base === undefined) return f;
    const rode = [...lines].flatMap((k) =>
      k.startsWith(`${f.path}:`) ? [Number(k.slice(f.path.length + 1))] : [],
    );
    const unsaved = new Set([
      ...problems.flatMap((p) => (p.at?.file === f.path ? [p.at.line] : [])),
      ...rode,
    ]);
    const s = keptStyles(f.text, mine, base, unsaved);
    for (const [n, now] of s.at) {
      at.set(`${f.path}:${n}`, now);
      const wrote = mine.split("\n")[n - 1] ?? "";
      if (s.moved.has(now)) moved.push({ at: { file: f.path, line: now }, wrote });
    }
    return withText(f, s.text);
  });
  return { files, at, moved, marks };
}

/** The notes.md lines of new notes the save did not write. */
const noteLinesIn = (d: ReadDoc, held: ReadonlySet<string>): LineAt[] =>
  (d.lines.get(NOTES_FILE) ?? []).flatMap((l) => {
    const key = `${l.at.file}:${l.at.line}`;
    return d.newNotes.lines.has(key) && held.has(key) ? [l.at] : [];
  });

/** One document the save wrote to. */
interface Written {
  readonly read: ReadDoc;
  readonly applied: AppliedDoc;
  readonly plan: FolderPlan;
  readonly rendered: Rendered;
  readonly before: FolderBase;
  /** The new lines that show look words they did not write (read-lines.ts noteTaken). */
  readonly taken: readonly FolderNote[];
  /** The labels typed on its lines, and those their saved lines show (read-lines.ts labelShown). */
  readonly typed: TypedLabels;
}

export function rewrittenOf(
  after: readonly FolderFile[],
  agent: ReadonlyMap<string, string>,
): LineAt[] {
  return after.flatMap((f) => {
    const was = agent.get(f.path);
    if (!f.editable || was === undefined || was === f.text) return [];
    const now = new Set(f.text.split("\n"));
    return was.split("\n").flatMap((l, i) => {
      if (l.trim() === "" || l.trimStart().startsWith("↳")) return [];
      return l.startsWith("{") && now.has(l) ? [] : [{ file: f.path, line: i + 1 }];
    });
  });
}

const same = (a: LineAt | null, b: LineAt): boolean =>
  a !== null && a.file === b.file && a.line === b.line;

/** Each change of one document: applied, refused by the problem on its line, or held with a line it goes with. */
function outcomesOf(
  d: ReadDoc,
  problems: readonly FolderProblem[],
  kept: readonly number[],
  ops: (j: number) => OpId[],
  from = 0,
  pFrom = 0,
): ChangeOutcome[] {
  return d.changes.map((c, k): ChangeOutcome => {
    const j = kept.indexOf(k);
    if (j >= 0) return { change: from + k, state: "applied", ops: ops(j) };
    const lines = c.c === "deleted" ? c.was : [lineOf(c)];
    // A deletion's lines are the base's: only a problem told on a base line (no line written) can be its own, never one
    // on the agent's line of the same number (and named nowhere).
    const own = (x: FolderProblem): boolean => c.c !== "deleted" || x.wrote === null;
    const p = problems.findIndex((x) => own(x) && lines.some((l) => same(x.at, l)));
    return p < 0
      ? { change: from + k, state: "held" }
      : { change: from + k, state: "refused", problem: pFrom + p };
  });
}

/** The op ids of a written document's j-th applied change. */
function opsOf(w: Written | undefined): (j: number) => OpId[] {
  const ids = (w?.applied.receipts ?? []).flatMap((r) => r.asked.map((a) => a.op));
  return (j) => (w?.plan.byChange[j] ?? []).flatMap((k) => (ids[k] === undefined ? [] : [ids[k]]));
}

/**
 * `pages`: the layout notes the save made, which its result names. A save with no refused line that they hold open
 * judges no claim either: a later save closes the turn.
 */
export async function partialLanded(
  st: SessionState,
  written: readonly Written[],
  part: Part,
  claim: FinishInput,
  input: unknown,
  pages?: readonly string[],
): Promise<SaveResult> {
  const held = (pages?.length ?? 0) > 0 && part.problems.every((p) => p.length === 0);
  const docs = part.full.map((d, i) => {
    const w = written.find((x) => x.read.doc.file === d.doc.file);
    const problems = part.problems[i] ?? [];
    const kept =
      w === undefined
        ? null
        : keptFolder(w, d, part.lines[i] ?? new Set(), part.anchors[i] ?? new Set(), problems);
    const files =
      kept?.files ?? d.doc.base.files.map((f) => ({ ...f, text: d.agent.get(f.path) ?? f.text }));
    return {
      d,
      w,
      files,
      at: kept?.at ?? new Map<string, number>(),
      moved: kept?.moved ?? [],
      marks: kept?.marks ?? new Map(),
      waiting: noteLinesIn(d, part.lines[i] ?? new Set()),
      kept: part.kept[i] ?? [],
      problems,
    };
  });
  for (const x of docs) {
    // Every file is the rendering's, the refused lines kept: pages.md too, which the result points to, or the next
    // save would put it back as a read-only file changed.
    const writes = x.files.filter((f) => x.d.agent.get(f.path) !== f.text);
    if (x.w !== undefined && writes.length > 0) await st.store.write(x.d.doc.file, writes);
  }
  st.saved = true;
  st.ledger.applied();
  const notesOf = (x: (typeof docs)[number], i: number): FolderNote[] => [
    ...saidNotes(x.d.notes, x.w?.typed ?? labelsKept(x.d)).filter(
      (n) => !(part.lines[i] ?? new Set()).has(`${n.at.file}:${n.at.line}`),
    ),
    ...(x.w === undefined
      ? []
      : [
          ...leftPointing(x.w.before, x.w.rendered.base),
          ...numbersMoved(x.w.before, x.w.rendered.base),
          ...x.w.taken,
        ]),
  ];
  const resultOf = (xs: readonly (typeof docs)[number][], at: readonly number[]): SaveResult => {
    let from = 0;
    let pFrom = 0;
    const changes = xs.flatMap((x) => {
      const out = outcomesOf(x.d, x.problems, x.kept, opsOf(x.w), from, pFrom);
      from += x.d.changes.length;
      pFrom += x.problems.length;
      return out;
    });
    return {
      outcome: "partial",
      receipts: xs.flatMap((x) => x.w?.applied.receipts ?? []),
      lines: xs.flatMap((x) =>
        x.w === undefined ? [] : opLines(x.w.read.changes, x.w.plan.byChange, x.w.applied.receipts),
      ),
      changes,
      problems: xs.flatMap((x) => x.problems),
      notes: xs.flatMap((x, k) => notesOf(x, at[k] ?? 0)),
      rewritten: xs.flatMap((x) => (x.w === undefined ? [] : rewrittenOf(x.files, x.d.agent))),
      attemptUsed: false,
      ...(pages === undefined || pages.length === 0 ? {} : { pages }),
    };
  };
  const result = resultOf(
    docs,
    docs.map((_, i) => i),
  );
  const facts = docs.map((x, i): SaveFacts => {
    const byChange = x.d.changes.map((_, k) => {
      const j = x.kept.indexOf(k);
      return j < 0 ? [] : (x.w?.plan.byChange[j] ?? []);
    });
    return {
      result: resultOf([x], [i]),
      base: x.w?.before ?? x.d.doc.base,
      changes: x.d.changes,
      notes: notesOf(x, i),
      byChange,
      kept: x.w?.plan.kept ?? [],
      claim,
      after: x.files,
      ...(x.w === undefined ? {} : { now: x.w.rendered.base.blocks }),
      agent: x.d.agent,
      keptAt: x.at,
      moved: x.moved,
      marks: x.marks,
      waiting: x.waiting,
      version: null,
      mode: x.d.doc.header.mode,
      author: x.d.doc.header.editAuthor,
      closed: null,
      repaired: [],
      claimed: [],
    };
  });
  const left = docs.map((x) => ({
    ...x.d,
    agent: new Map(x.files.map((f) => [f.path, f.text] as const)),
  }));
  const batches = written.flatMap((w) =>
    w.applied.sent.map((batch) => ({ file: w.applied.file, batch })),
  );
  // A held save is not repeated by its key: the same call again finds the folder saved and closes the turn.
  if (!held) st.stored.push({ key: keyOf(input, left), result, facts, batches });
  st.last = facts;
  st.lastRefused = held ? null : facts;
  return result;
}

/** A part that holds nothing back: every change of each document saved. */
export function wholePart(docs: readonly ReadDoc[]): Part {
  return {
    full: docs,
    problems: docs.map(() => []),
    kept: docs.map((d) => d.changes.map((_, k) => k)),
    lines: docs.map(() => new Set<string>()),
    anchors: docs.map(() => new Set<AnchorId>()),
  };
}
