// A save's trial: the plan's batches through DocSession.trial, which runs applyBatch's checks on a copy of the draft
// and stores nothing. A refused operation is mapped back to its change and line, every operation of that change is
// taken out, and the batches are tried again, at most ten times, so one save lists every core refusal.
import type {
  Applied,
  DocSession,
  OpBatch,
  RefusalReason,
  Refused,
} from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import type { AnchorId, CallId, DocOp, DraftRev, FileId } from "@agentic-office/types";
import { hasPending, lineOf, mintedOf, resolved, withoutHeld, type FolderPlan } from "../docx/plan/index.ts";
import { markupIn } from "../../core/ops/text.ts";
import { STYLES_FILE } from "../docx/diff/index.ts";
import { END_LINE } from "../docx/parse/line.ts";
import { coreProblem } from "./problems.ts";
import { styleAsText } from "./unknown-style.ts";

/** A refusal shows at most ten lines, so ten tries find all it can show. */
export const TRIES = 10;

interface Placed {
  readonly batch: number;
  readonly op: DocOp;
  readonly change: number;
}

export interface Planned {
  readonly placed: readonly Placed[];
  readonly draft: DraftRev;
}

/** Each operation of the plan with its batch and the change it came from. */
export function placedOf(plan: FolderPlan, draft: DraftRev): Planned {
  const changeOf = new Map<number, number>();
  plan.byChange.forEach((ops, c) => {
    for (const k of ops) changeOf.set(k, c);
  });
  let k = 0;
  const placed = plan.batches.flatMap((b, batch) =>
    b.ops.map((op) => ({ batch, op, change: changeOf.get(k++) ?? -1 })),
  );
  return { placed, draft };
}

/** The batches of what is left, empty ones dropped, batch k on the draft plus k. */
export function batchesOf(p: Planned): { readonly batch: OpBatch; readonly placed: Placed[] }[] {
  const groups = new Map<number, Placed[]>();
  for (const x of p.placed) groups.set(x.batch, [...(groups.get(x.batch) ?? []), x]);
  return [...groups.keys()]
    .sort((a, b) => a - b)
    .map((key, i) => {
      const placed = groups.get(key) ?? [];
      return { batch: { base: (p.draft + i) as DraftRev, ops: placed.map((x) => x.op) }, placed };
    });
}

/** The blocks an operation names. */
export const targets = (op: DocOp): AnchorId[] =>
  op.op === "delete_blocks" ? op.targets.map((t) => t.anchor) : "anchor" in op ? [op.anchor] : [];

/** The style an operation names. */
/** The styles an operation names: a paragraph's, a table's, or a new table's. */
const stylesOf = (op: DocOp): readonly (string | undefined)[] =>
  op.op === "set_style"
    ? [op.style]
    : op.op === "set_table"
      ? [op.tableStyle]
      : op.op === "insert_blocks"
        ? op.blocks.map((b) => b.tableStyle)
        : [];

/** The operation an input refusal's first issue names by its path, as "ops[2].text" names the third. */
function pathIndex(reason: RefusalReason): number | null {
  if (reason.code !== "invalid_input") return null;
  const k = /^ops\[(\d+)\]/u.exec(reason.issues[0]?.path ?? "")?.[1];
  return k === undefined ? null : Number(k);
}

/**
 * The operations of a batch a refusal names: by its index or its input's path, else by the block it names, else each
 * that names the style it did not find; empty when it names none.
 */
export function refusedOps(reason: RefusalReason, ops: readonly DocOp[]): number[] {
  if ("index" in reason && typeof reason.index === "number" && reason.index < ops.length)
    return [reason.index];
  const at = pathIndex(reason);
  if (at !== null && at < ops.length) return [at];
  // Reviews share a batch (core/ops/review.ts applyReviews): a refused revision names the review that chose it.
  const rev =
    reason.code === "revision_not_found"
      ? reason.key
      : "rev" in reason && typeof reason.rev === "string"
        ? reason.rev
        : null;
  const chose = ops.findIndex(
    (op) =>
      op.op === "review_revisions" &&
      op.select.by === "keys" &&
      op.select.keys.some((k) => k === rev),
  );
  if (rev !== null && chose >= 0) return [chose];
  if (reason.code === "style_not_found")
    return ops.flatMap((op, k) => (stylesOf(op).includes(reason.style) ? [k] : []));
  const anchor = "anchor" in reason ? reason.anchor : null;
  if (typeof anchor !== "string") return [];
  const k = ops.findIndex((op) => targets(op).includes(anchor as AnchorId));
  return k < 0 ? [] : [k];
}

/** The line as the base shows it: what a refused change's line is put back to. */
export function baseLine(base: FolderBase, anchor: AnchorId | null): string | null {
  const b = anchor === null ? undefined : base.blocks.get(anchor);
  const file = b === undefined ? undefined : base.files.find((f) => f.path === b.at.file);
  return b === undefined ? null : (file?.text.split("\n")[b.at.line - 1] ?? null);
}

/** The body's last line as the base shows it, with the last section's page setup. */
const lastLine = (base: FolderBase): string | null =>
  base.files.flatMap((f) => f.text.split("\n")).findLast((l) => l.endsWith(END_LINE)) ?? null;

export interface TrialFacts {
  readonly doc: DocSession;
  readonly file: FileId;
  readonly base: FolderBase;
  readonly changes: readonly FolderChange[];
  /** Each file as the agent left it. */
  readonly agent: ReadonlyMap<string, string>;
  readonly call: CallId;
  /** The changes that go with change c and leave the plan with it; c alone without it. */
  readonly together?: (c: number) => readonly number[];
}

type Lines = Pick<TrialFacts, "base" | "changes" | "agent">;

/** The block a refusal names, where it names one. */
const named = (r: RefusalReason): string | null =>
  "anchor" in r && typeof r.anchor === "string" ? r.anchor : null;

/** The cell of a cells change a refusal names by its path, "ops[2].cells[3]", as its place in the change. */
function cellIndex(change: FolderChange, reason: RefusalReason): number | null {
  if (change.c !== "format" || change.cellsAt === undefined || reason.code !== "invalid_input")
    return null;
  const k = /^ops\[\d+\]\.cells\[(\d+)\]/u.exec(reason.issues[0]?.path ?? "")?.[1];
  return k === undefined ? null : Number(k);
}

/** The row whose grid holds this cell. */
const rowOfCell = (base: FolderBase, cell: AnchorId): AnchorId | null =>
  [...base.blocks.values()].find(
    ({ block: b }) => b.kind === "row" && b.grid.some((g) => g.anchor === cell),
  )?.block.anchor ?? null;

/**
 * Of new lines that go in together, the one whose [ ] names the style refused: a paragraph's own line, or a new
 * table's ⟦table⟧ line, which stands right above its first row (diff/table-line.ts); undefined for none.
 */
function styledAt(
  change: Extract<FolderChange, { c: "inserted" }>,
  reason: RefusalReason,
): LineAt | undefined {
  if (reason.code !== "style_not_found") return undefined;
  const self = (change.formats ?? []).flatMap((o) =>
    o.op === "set_style" && o.style === reason.style ? [o.anchor] : [],
  )[0];
  const k = /^@(\d+)$/u.exec(self ?? "")?.[1];
  if (k !== undefined) return change.at[Number(k)];
  const row = change.at[change.blocks.findIndex((b) => b.tableStyle === reason.style)];
  return row === undefined ? undefined : { ...row, line: row.line - 1 };
}

/** The line of the new block an operation names, "@3.1" for the second of its change's, "@3.r2c0" in a table's row. */
function lineOfNew(change: Extract<FolderChange, { c: "inserted" }>, op?: DocOp): LineAt | undefined {
  const m = /^@\d+\.(?:(\d+)$|r(\d+)c)/u.exec(op === undefined ? "" : (targets(op)[0] ?? ""));
  if (m?.[1] !== undefined) return change.at[Number(m[1])];
  const table = change.blocks.findIndex((b) => b.rows !== undefined);
  const at = change.at[table];
  return m?.[2] === undefined || at === undefined ? undefined : { ...at, line: at.line + Number(m[2]) };
}

/**
 * The line a refusal names: of new lines that go in together, the one whose text holds the markup refused or whose
 * [ ] names the style refused, or that `op`, the operation refused, is of; of lines deleted together, the one whose
 * block the core refused; of a table's cells, the row line of the cell refused.
 */
function refusedLine(change: FolderChange, reason: RefusalReason, op?: DocOp): LineAt {
  const cell = cellIndex(change, reason);
  const row = cell === null || change.c !== "format" ? undefined : change.cellsAt?.[cell];
  if (row !== undefined) return row;
  if (change.c === "deleted") {
    const at = change.was[change.anchors.findIndex((a) => a === named(reason))];
    if (at !== undefined) return at;
  }
  if (change.c === "inserted") {
    const at =
      reason.code === "markup_in_text"
        ? change.at[
            change.blocks.findIndex(
              (b) => b.text !== undefined && markupIn(b.text, 0, "", true, "") !== null,
            )
          ]
        : (styledAt(change, reason) ?? lineOfNew(change, op));
    if (at !== undefined) return at;
  }
  return lineOf(change);
}

function problemOf(f: Lines, reason: RefusalReason, c: number, refused?: DocOp): FolderProblem {
  const change = f.changes[c];
  const at = change === undefined ? null : refusedLine(change, reason, refused);
  // A deleted line's place is the base's: the agent's file holds another line there, or none.
  const wrote =
    at === null || change?.c === "deleted"
      ? null
      : (f.agent.get(at.file)?.split("\n")[at.line - 1] ?? null);
  const cell = change === undefined ? null : cellIndex(change, reason);
  const op = change?.c === "format" ? change.ops[0] : undefined;
  const asked = cell === null || op?.op !== "set_table" ? undefined : op.cells?.[cell]?.anchor;
  const anchor =
    change === undefined || change.c === "inserted"
      ? null
      : asked !== undefined
        ? rowOfCell(f.base, asked)
        : change.c === "deleted"
          ? (change.anchors.find((a) => a === named(reason)) ?? change.anchors[0] ?? null)
          : "anchor" in change
            ? change.anchor
            : change.table;
  // A styles.md line names its style by a body paragraph, whose body line is no line to write there. A ↳ line that
  // decides a change is put back pending, not to the line above it.
  const review = change?.c === "format" && change.ops.every((o) => o.op === "review_revisions");
  // A ↳ line of any other kind stands under its paragraph's line, which is no line to write in its place.
  const under = wrote?.trimStart().startsWith("↳") === true;
  const added = change?.c === "rows" && change.change === "added";
  // The body's last line has no anchor: its set_section names the section's first block.
  const ends = wrote?.endsWith(END_LINE) === true;
  const was = added ? null : ends ? lastLine(f.base) : baseLine(f.base, anchor);
  const instead = review
    ? (wrote?.trim().replace(/^(↳ (?:your )?)(?:accept|reject) /u, "$1pending ") ?? null)
    : at?.file === STYLES_FILE || under
      ? null
      : (styleAsText(wrote, was, reason) ?? was);
  return coreProblem(reason, at, wrote, instead);
}

/** A refusal at apply time, after the trial passed: mapped to its line as the trial maps one. */
export function problemFor(
  d: {
    readonly doc: { readonly base: FolderBase };
    readonly changes: readonly FolderChange[];
    readonly agent: ReadonlyMap<string, string>;
  },
  plan: FolderPlan,
  batch: number,
  r: Refused,
): FolderProblem {
  const all = placedOf(plan, d.doc.base.draft).placed;
  const placed = batchesOf(placedOf(plan, d.doc.base.draft))[batch]?.placed ?? [];
  const j = refusedOps(
    r.reason,
    all.map((x) => x.op),
  )[0];
  const change = (j === undefined ? placed[0] : all[j])?.change ?? 0;
  return problemOf({ base: d.doc.base, changes: d.changes, agent: d.agent }, r.reason, change);
}

/**
 * The batches through the trial door. A batch that names a block the save makes is tried after the batches
 * before it, whose receipts give that block's anchor; a block made by such a batch (an insert after a new cell's
 * paragraph) is named after it in turn.
 */
async function tried(
  f: TrialFacts,
  batches: readonly { readonly batch: OpBatch; readonly placed: readonly Placed[] }[],
): Promise<readonly (Applied | Refused)[]> {
  const all = batches.map((b) => b.batch);
  let now = all;
  for (;;) {
    const k = now.findIndex((b) => b.ops.some(hasPending));
    if (k <= 0) return f.doc.trial(f.file, now, f.call);
    const head = await f.doc.trial(f.file, now.slice(0, k), f.call);
    if (head.some((r) => r.outcome === "refused")) return head;
    const minted = mintedOf(
      batches.slice(0, k).flatMap((b) => b.placed),
      head as readonly Applied[],
    );
    const next = all.map((b) => resolved(b, minted));
    // A name no receipt so far fills is left for the door to refuse.
    if (next.findIndex((b) => b.ops.some(hasPending)) <= k)
      return f.doc.trial(f.file, next, f.call);
    now = next;
  }
}

/**
 * An operation already in effect: the folder does not show a paragraph's own look words again, nor a table's [rows not
 * split], and a line can ask for a style or a list a paragraph has, so the core answers no_change. That operation is
 * left out, not refused, and its removal uses no try: the plan shrinks by it, so the loop ends.
 */
const inEffect = (reason: RefusalReason, ops: readonly DocOp[]): boolean =>
  reason.code === "no_change" && ops.length > 0;

/**
 * A decision an earlier batch of the trial took with its own (a change's other half): the review that names it is
 * done, as a line already as asked is. Reviews go in batches of DOC_MAX_OPS (cut.ts), so the two can part.
 */
const takenBefore = (reason: RefusalReason, results: readonly (Applied | Refused)[]): boolean =>
  reason.code === "revision_not_found" &&
  results.some(
    (r) =>
      r.outcome === "applied" &&
      (r.decisions ?? []).some((d) => [d.key, ...d.with].some((key) => key === reason.key)),
  );

/**
 * A typed reference the core led nowhere (core constructs/reference.ts), as the line to write: none for a number typed
 * as words (SetRef.was), which stays so. Null for another cause.
 */
function refLeft(reason: RefusalReason, op: DocOp): { readonly said: string | null } | null {
  const issue = reason.code === "invalid_input" ? reason.issues[0] : undefined;
  if (op.op !== "set_ref" || issue === undefined || !issue.path.endsWith(".shown")) return null;
  if (op.was !== undefined) return { said: null };
  const said = `⟦field REF: "${op.shown}"⟧ was not written, as ${issue.problem} once the rest of the save is written. Write ${issue.expected}.`;
  return { said };
}

/**
 * Every core refusal of the plan, each as a problem on its change's line, and the changes they refuse or take out;
 * `done`: each operation already in effect, by its change.
 */
export async function trialOf(
  f: TrialFacts,
  plan: Planned,
): Promise<{
  readonly problems: FolderProblem[];
  readonly refused: ReadonlySet<number>;
  readonly out: ReadonlySet<number>;
  readonly done: readonly { readonly change: number; readonly op: DocOp }[];
  /** The typed references that name no one clause, which stay as they are while the rest of their lines is written. */
  readonly left: readonly { readonly at: LineAt; readonly said: string }[];
}> {
  let left = plan;
  const problems: FolderProblem[] = [];
  const refused = new Set<number>();
  const out = new Set<number>();
  const done: { readonly change: number; readonly op: DocOp }[] = [];
  const leftOut: { readonly at: LineAt; readonly said: string }[] = [];
  for (let n = 0; n < TRIES;) {
    const batches = batchesOf(left);
    if (batches.length === 0) break;
    const results = await tried(f, batches);
    const k = results.findIndex((r) => r.outcome === "refused");
    const r = results[k] as Refused | undefined;
    const placed = batches[k]?.placed ?? [];
    if (r === undefined) break;
    const js = refusedOps(
      r.reason,
      placed.map((x) => x.op),
    );
    const named = js.flatMap((j) => (placed[j] === undefined ? [] : [placed[j]]));
    const ops = named.map((x) => x.op);
    if (inEffect(r.reason, ops) || (ops.length > 0 && takenBefore(r.reason, results.slice(0, k)))) {
      done.push(...named.map((x) => ({ change: x.change, op: x.op })));
      left = { ...left, placed: left.placed.filter((x) => !named.includes(x)) };
      continue;
    }
    const refs = named.flatMap((x) => {
      const change = f.changes[x.change];
      const left = refLeft(r.reason, x.op);
      return left === null || change === undefined
        ? []
        : [{ at: refusedLine(change, r.reason, x.op), said: left.said }];
    });
    if (refs.length > 0 && refs.length === named.length) {
      done.push(...named.map((x) => ({ change: x.change, op: x.op })));
      leftOut.push(...refs.flatMap(({ at, said }) => (said === null ? [] : [{ at, said }])));
      left = { ...left, placed: left.placed.filter((x) => !named.includes(x)) };
      continue;
    }
    // Reviews share batches, so a refused decision costs no try: the plan shrinks by it all the same.
    if (!placed.every((x) => x.op.op === "review_revisions")) n++;
    const hit = new Set(
      js.length === 0 ? placed.map((x) => x.change) : js.map((j) => placed[j]?.change ?? -1),
    );
    for (const c of hit) {
      refused.add(c);
      problems.push(problemOf(f, r.reason, c, named.find((x) => x.change === c)?.op));
      for (const x of f.together?.(c) ?? [c]) out.add(x);
    }
    const kept = left.placed.filter((x) => !out.has(x.change) && !hit.has(x.change));
    const there = new Set(kept.map((x) => x.change));
    left = { ...left, placed: kept.map((x) => ({ ...x, op: withoutHeld(x.op, there) })) };
  }
  return { problems, refused, out, done, left: leftOut };
}
