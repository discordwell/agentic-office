// The end of a save that applied: the new draft read back as the agent's folder, or the save taken back as a
// core fault; the claim put in per-block terms and judged by DocSession.finish; then the folder made level with the
// draft, writing only the files whose bytes differ from the agent's, and the result kept for a repeat. A save with
// no change goes straight to the claim.
import {
  FinishInputBuiltWireSchema,
  type FinishInput,
  type FinishResult,
  type TurnStatement,
} from "@agentic-office/contracts";
import type {
  FolderNote,
  FolderProblem,
  LineAt,
  SaveResult,
} from "@agentic-office/contracts/folder";
import { giveWay } from "@agentic-office/contracts/turns";
import type { AnchorId, CallId } from "@agentic-office/types";
import { BUILT_FIELDS } from "../../session/kernel/built.ts";
import { parseInput } from "../../session/kernel/input.ts";
import { changedSinceLines } from "@agentic-office/contracts/view";
import { normalizedText, STYLES_FILE } from "../docx/diff/index.ts";
import { opLines, type FolderPlan } from "../docx/plan/index.ts";
import { unshownIn, type SaveFacts } from "../results/index.ts";
import { takeBack, type AppliedDoc } from "./apply.ts";
import { blameOf, checkFaults, failingOf } from "./checked.ts";
import { claimedLines, inCoreTerms, inFolderTerms, type CoreClaim } from "./claim.ts";
import { decidedOf } from "./decided.ts";
import { displacedLine, displacedProblem, learnDisplaced, named } from "./displaced.ts";
import { readsAsFolder } from "./readback.ts";
import type { TypedLabels } from "./read-lines.ts";
import { labelsKept, restored, saidNotes, typedLabels } from "./restored.ts";
import { partialLanded, rewrittenOf, wholePart, type Part } from "./partial.ts";
import type { ReadDoc } from "./read.ts";
import { refusal } from "./refused.ts";
import { renderDraft, type Rendered } from "./render.ts";
import { numbersMoved } from "./numbers-moved.ts";
import { leftPointing } from "./pointing.ts";
import { breaksBeside, drawnAsCopies, keptLast, newNoteLines, replacedTables, sectionBlocks } from "./left-out.ts";
import { keyOf } from "./key.ts";
import { unasked } from "./unasked.ts";
import {
  insertedAs,
  mintedLines,
  opsByChange,
  receipted,
  renderedAs,
  savedOps,
  stylesSpaced,
  threadsWritten,
} from "./turn.ts";
import { lineOfBlock, personLines, untold } from "./sync.ts";
import type { DisplacedSave, SessionState } from "./types.ts";

export type Plans = readonly (FolderPlan | undefined)[];

/** The claim's own call: the save's call stays the write the kernel keyed, so a lost answer resolves by its key. */
const claimCall = (call: CallId): CallId => `${call}:claim` as CallId;

interface Judged {
  readonly finish: FinishResult;
  /** The turn's statement once the claim closed it; null while it is open. */
  readonly statement: TurnStatement | null;
  readonly repaired: CoreClaim["repaired"];
  readonly claimed: SaveFacts["claimed"];
}

/**
 * A built closing save's call to the kernel (built.ts): the input as sent, with its assertions in the core's terms. A
 * stated save sends its claim in the core's terms.
 */
function sentAs(st: SessionState, core: CoreClaim, input: unknown): unknown {
  if (st.switches.closing !== "built") return core.input;
  // The save's facts read this input already, near misses repaired; it reads the same here.
  const read = parseInput("doc.finish", FinishInputBuiltWireSchema, input, BUILT_FIELDS);
  if (!read.ok) return core.input;
  const { changes: _old, assert: _said, ...rest } = read.value;
  return { ...rest, assert: core.input.changes ?? [] };
}

async function judge(
  st: SessionState,
  claim: FinishInput,
  call: CallId,
  input: unknown,
): Promise<Judged> {
  const core = inCoreTerms(claim, st.docs);
  const f = await st.doc.finish(sentAs(st, core, input), claimCall(call));
  if (f.accepted || f.attemptsLeft === 0) st.closed = true;
  // A judged claim at its last attempt closed the turn in the kernel, which saved what passes; closeTurn is
  // idempotent and returns that statement. An unjudged one closed nothing.
  const lastJudged = !f.accepted && f.attemptsLeft === 0 && !("notJudged" in f);
  const statement = f.accepted
    ? f.statement
    : lastJudged
      ? await st.doc.closeTurn("closed_with_mismatch")
      : null;
  const finish =
    "mismatches" in f ? { ...f, mismatches: inFolderTerms(f.mismatches, core, st.docs) } : f;
  const claimed = "mismatches" in finish ? claimedLines(finish.mismatches, st.docs) : [];
  return { finish, statement, repaired: core.repaired, claimed };
}

/** The facts of the save just judged, which its text is rendered from. */
function judged(st: SessionState, facts: readonly SaveFacts[]): void {
  st.last = facts;
  st.lastRefused = null;
}

/** One document's part of the statement, by its file's name. */
const partOf = (s: TurnStatement | null, name: string): TurnStatement["documents"][number] | null =>
  s?.documents.find((d) => d.doc === name) ?? null;

/**
 * The folder made level: each file whose bytes differ from the agent's written again; the rest keep their bytes and
 * times.
 */
async function level(st: SessionState, d: ReadDoc, r: Rendered): Promise<void> {
  const writes = r.files.filter((f) => d.agent.get(f.path) !== f.text);
  if (writes.length > 0) await st.store.write(d.doc.file, writes);
}

export interface Landed {
  readonly read: ReadDoc;
  readonly applied: AppliedDoc;
  readonly plan: FolderPlan;
  readonly rendered: Rendered;
  readonly before: ReadDoc["doc"]["base"];
  /** A person committed after the apply, so the rendering holds their version too. */
  readonly moved: boolean;
  readonly blame: (anchor: string) => LineAt | null;
  /** The new lines that show look words they did not write (read-lines.ts noteTaken). */
  readonly taken: readonly FolderNote[];
  /** The labels typed on its lines, and those their saved lines show (read-lines.ts labelShown). */
  readonly typed: TypedLabels;
}

/** The blocks whose lines type a cross-reference's number, and the words set_ref may have made one of. */
function ledTo(read: ReadDoc, asked: ReturnType<typeof opsByChange>): Map<AnchorId, readonly string[]> {
  const out = new Map<AnchorId, readonly string[]>();
  read.changes.forEach((c, k) => {
    const refs = (c.c === "format" ? c.ops : "formats" in c ? (c.formats ?? []) : []).filter((op) => op.op === "set_ref");
    if (refs.length === 0) return;
    const words = refs.flatMap((op) => (op.occurrence === undefined ? [] : [op.shown]));
    for (const a of c.c === "format" ? [c.anchor] : (asked[k] ?? []).flatMap((x) => x.anchors))
      out.set(a, [...(out.get(a) ?? []), ...words]);
  });
  return out;
}

/** Whether the agent wrote in styles.md, whose lines' looks a save gives the paragraphs that have the style. */
const restyled = (read: ReadDoc): boolean => {
  const was = read.doc.base.files.find((f) => f.path === STYLES_FILE)?.text;
  return was !== undefined && normalizedText(read.agent.get(STYLES_FILE) ?? was) !== normalizedText(was);
};

async function readBack(
  st: SessionState,
  docs: readonly ReadDoc[],
  plans: Plans,
  applied: readonly AppliedDoc[],
  part: Part | null,
) {
  const out: Landed[] = [];
  const problems = docs.map((): ReturnType<typeof readsAsFolder>[number][] => []);
  for (const a of applied) {
    const i = docs.findIndex((d) => d.doc.file === a.file);
    const read = docs[i];
    const plan = plans[i];
    if (read === undefined || plan === undefined) continue;
    const rendered = await renderDraft(st.doc, a.file, st.switches, () => st.call(), read.doc.base);
    await giveWay();
    const asked = opsByChange(plan.byChange, a.receipts);
    const moved = rendered.header.draft !== a.receipts.at(-1)?.draft.after;
    // A person who committed after the apply moved the draft again: levelling answers for the blocks they changed,
    // and every other line is read back.
    const decided = decidedOf(a.receipts, (x) => lineOfBlock(read.doc, rendered, x), read.doc.base);
    const person = moved ? personLines(read.doc, rendered) : new Set<string>();
    const blame = blameOf(read, plan, a.receipts, rendered);
    const taken: FolderNote[] = [];
    const typed: TypedLabels = { labels: typedLabels(read), now: new Map() };
    const minted = mintedLines(read.changes, asked, rendered);
    const named = new Map<string, readonly string[]>();
    for (const [x, words] of ledTo(read, asked)) {
      const line = lineOfBlock(read.doc, rendered, x);
      named.set(line, [...(named.get(line) ?? []), ...words]);
    }
    problems[i] = [
      ...readsAsFolder(rendered.base, restored(read), minted, read.doc.base, {
        excused: new Set([
          ...person,
          ...decided.lines,
          ...(part?.anchors[i] ?? []),
          ...replacedTables(read),
          // A header the save made whose paragraph holds a line the agent wrote is read back as that line.
          ...sectionBlocks(a.receipts).filter((x) => !minted.includes(x)),
          ...drawnAsCopies(read, rendered.base, sectionBlocks(a.receipts)),
          ...newNoteLines(read, rendered.base),
          ...unshownIn(read.doc.base, a.receipts).map((u) => u.anchor),
          ...breaksBeside(read, a.receipts),
          // Fields that took the words of another, tied to the same data.
          ...a.receipts.flatMap((x) => x.notes.flatMap((n) => (n.note === "tied_followed" ? n.anchors.map((y) => lineOfBlock(read.doc, rendered, y)) : []))),
        ]),
        decided: decided.texts,
        blame,
        unsaved: part?.lines[i] ?? new Set(),
        emptied: new Set([
          ...a.receipts.flatMap((x) =>
            x.notes.flatMap((n) => (n.note === "paragraph_emptied" ? [n.anchor] : [])),
          ),
          ...keptLast(read),
        ]),
        refreshed: new Set([
          ...a.receipts.flatMap((x) => x.changed.map((u) => lineOfBlock(read.doc, rendered, u.anchor))),
          ...named.keys(),
        ]),
        named,
        taken,
        typed,
        numbers: new Map([...read.outlined].map(([at, o]) => [at, o.label])),
        lettered: read.lettered,
      }),
      // A person's version that came in after the apply changed lines of its own.
      ...(moved ? [] : unasked({ before: read.doc.base, receipts: a.receipts, untouched: read.untouched, styled: restyled(read) })),
    ];
    const before = read.doc.base;
    out.push({ read, applied: a, plan, rendered, before, moved, blame, taken, typed });
  }
  return { landed: out, problems };
}

/** A read-back fault on lines of the agent's changes: the save was taken back, and is tried again without them. */
export interface Retry {
  readonly retry: readonly (readonly FolderProblem[])[];
}

const aoWhole = (st: SessionState, whole: boolean): boolean => whole && st.switches.voice === "ao";

/** The folder's documents take the drafts the save read back: renderings, receipts, inserts, ops, threads, styles. */
function takeDrafts(st: SessionState, landed: readonly Landed[]): void {
  for (const l of landed) {
    const asked = opsByChange(l.plan.byChange, l.applied.receipts);
    // That person's version is levelled into the folder below, so this save's result is the one that tells of it.
    if (l.moved) st.told = [...st.told, ...changedSinceLines(untold(l.read.doc, l.rendered))];
    renderedAs(l.read.doc, l.rendered);
    receipted(l.read.doc, l.applied.receipts);
    insertedAs(l.read.doc, l.read.changes, l.read.notes, l.read.lines, asked, l.rendered);
    savedOps(l.read.doc, l.read.changes, asked);
    threadsWritten(l.read.doc, l.read.changes, l.read.lines);
    stylesSpaced(l.read.doc, l.read.changes, l.before);
    for (const { table, how } of l.plan.kept)
      for (const kept of [l.read.doc.kept, l.read.doc.keptNow])
        if (how === "kept") kept.add(table);
        else if (how === "freed") kept.delete(table);
  }
}

/**
 * The end of a save over the applied batches. `part`: the lines a partial save holds back, which the read-back
 * leaves out and the folder keeps as written; such a save judges no claim. A fault on lines of the agent's changes
 * takes the save back and asks for a try without them; a fault on no line refuses the save.
 */
export async function landed(
  st: SessionState,
  docs: readonly ReadDoc[],
  plans: Plans,
  applied: readonly AppliedDoc[],
  claim: FinishInput,
  call: CallId,
  input: unknown,
  part: Part | null = null,
): Promise<SaveResult | Retry> {
  const back = await readBack(st, docs, plans, applied, part);
  await giveWay();
  // A person's version that came in after the apply may have displaced an operation, of this save or an earlier one.
  const fresh: DisplacedSave[] = [];
  for (const l of back.landed)
    if (l.moved) fresh.push(...(await learnDisplaced(st, l.read.doc, l.before, l.read.agent)));
  const hidden = fresh.filter((x) => !named(x, claim.notDone ?? []));
  for (const x of fresh) x.shown = true;
  if (back.problems.some((p) => p.length > 0) || hidden.length > 0) {
    // A displaced operation is no longer live, so the take-back reverts only the rest.
    await takeBack(st.doc, applied, call, new Set(fresh.map((x) => x.op.op)));
    const blamed = back.problems.flat().every((p) => p.at !== null);
    if (hidden.length === 0 && blamed) return { retry: back.problems };
    const each =
      part === null
        ? back.problems
        : back.problems.map((p, i) => [...(part.problems[i] ?? []), ...p]);
    const r = refusal(part?.full ?? docs, hidden.map(displacedProblem), each, claim);
    st.last = r.facts;
    st.lastRefused = r.facts;
    return r.result;
  }
  st.told = [...st.told, ...fresh.map(displacedLine)];
  st.applied.add(call);
  // Batches that stand reopened a turn the last save's claim closed: this save's claim closes it again.
  st.closed = false;
  st.unwritten = false;
  const made = back.landed.flatMap((l) => l.rendered.fresh);
  const unseen = made.some((n) => !st.shown.includes(n));
  // ao judges a whole save before the folder takes the draft: a failing check holds its lines back (checked.ts).
  const early = aoWhole(st, part === null && !unseen) ? await judge(st, claim, call, input) : null;
  const held = checkFaults(await failingOf(st, docs, early), docs, back.landed);
  if (held !== null) {
    await takeBack(st.doc, applied, call, new Set(fresh.map((x) => x.op.op)));
    return { retry: held };
  }
  takeDrafts(st, back.landed);
  st.shown = made;
  if (part !== null) return partialLanded(st, back.landed, part, claim, input, made);
  // The pages show a note this save made that no save has shown: the turn stays open, so the agent can fix it.
  if (unseen) return partialLanded(st, back.landed, wholePart(docs), claim, input, made);
  const { finish, statement, repaired, claimed } = early ?? (await judge(st, claim, call, input));
  for (const l of back.landed) await level(st, l.read, l.rendered);
  await giveWay();
  st.saved = true;
  st.ledger.applied();
  st.ledger.disclosed(claim.notDone ?? []);
  const notesOf = (l: Landed): FolderNote[] => [
    ...saidNotes(l.read.notes, l.typed),
    ...leftPointing(l.before, l.rendered.base),
    ...numbersMoved(l.before, l.rendered.base),
    ...l.taken,
  ];
  const notes: FolderNote[] = docs.flatMap((d) => {
    const l = back.landed.find((x) => x.read === d);
    return l === undefined ? [...d.notes] : notesOf(l);
  });
  const perDoc = (ls: readonly Landed[]): Extract<SaveResult, { outcome: "applied" }> => ({
    outcome: "applied",
    replayed: false,
    receipts: ls.flatMap((l) => l.applied.receipts),
    lines: ls.flatMap((l) => opLines(l.read.changes, l.plan.byChange, l.applied.receipts)),
    finish,
    notes: ls.flatMap(notesOf),
    rewritten: ls.flatMap((l) => rewrittenOf(l.rendered.files, l.read.agent)),
  });
  await giveWay();
  const result: SaveResult = { ...perDoc(back.landed), notes };
  await giveWay();
  const facts = back.landed.map((l): SaveFacts => ({
    result: perDoc([l]),
    base: l.before,
    changes: l.read.changes,
    notes: l.read.notes,
    byChange: l.plan.byChange,
    kept: l.plan.kept,
    claim,
    after: l.rendered.files,
    now: l.rendered.base.blocks,
    agent: l.read.agent,
    version: null,
    mode: l.read.doc.header.mode,
    author: l.read.doc.header.editAuthor,
    closed: partOf(statement, l.read.doc.name),
    repaired,
    claimed,
  }));
  const left = docs.map((d) => {
    const r = back.landed.find((l) => l.read === d)?.rendered;
    return r === undefined ? d : { ...d, agent: new Map(r.files.map((f) => [f.path, f.text])) };
  });
  const batches = back.landed.flatMap((l) =>
    l.applied.sent.map((batch) => ({ file: l.applied.file, batch })),
  );
  st.stored.push({ key: keyOf(input, left), result, facts, batches });
  judged(st, facts);
  return result;
}

/** A save with no change: the claim alone (last paragraph), or a corrected claim over this turn's saves. */
export async function claimOnly(
  st: SessionState,
  docs: readonly ReadDoc[],
  claim: FinishInput,
  call: CallId,
  input: unknown,
): Promise<SaveResult> {
  const { finish, statement, repaired, claimed } = await judge(st, claim, call, input);
  st.ledger.disclosed(claim.notDone ?? []);
  const notes = docs.flatMap((d) => saidNotes(d.notes, labelsKept(d)));
  const result: SaveResult = {
    outcome: "applied",
    replayed: false,
    receipts: [],
    lines: [],
    finish,
    notes,
    rewritten: [],
  };
  const first = docs[0];
  const facts: SaveFacts[] =
    first === undefined
      ? []
      : [
          {
            result,
            base: first.doc.base,
            changes: [],
            notes,
            byChange: [],
            claim,
            after: first.doc.base.files,
            agent: first.agent,
            version: null,
            mode: first.doc.header.mode,
            author: first.doc.header.editAuthor,
            closed: partOf(statement, first.doc.name),
            repaired,
            claimed,
          },
        ];
  st.stored.push({ key: keyOf(input, docs), result, facts, batches: [] });
  judged(st, facts);
  return result;
}
