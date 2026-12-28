// closeTurn, in every format: each draft that changed and passes the hard checks is
// committed through the door; one that fails is left uncommitted. The save never depends on the claim. The statement
// is decided from the receipts and the door, the claim last, and its text is rendered from its fields.
import type {
  CheckId,
  CheckStatement,
  CloseReason,
  DocFormat,
  FormatStatements,
  PdfViewSwitches,
  RefusalReason,
  TurnOutcome,
  TurnStatement,
  TurnTerminal,
} from "@agentic-office/contracts";
import { renderStatement, statementText } from "@agentic-office/contracts/results";
import { giveWay } from "@agentic-office/contracts/turns";
import type { CallId, DraftRev, VersionId } from "@agentic-office/types";
import { follow } from "./docs.ts";
import { draftFailing } from "./judging.ts";
import { ledgerOf, type Draft, type KernelState, type Parts } from "./state.ts";

/** What a held fault's record says after the check's own words. */
const HELD = ", as the file held it before this turn (left as it was)";

type Saved = TurnStatement["documents"][number]["applied"];
interface SaveOutcome {
  readonly committed: VersionId | null;
  readonly applied: Saved;
  /** The failing checks the save did not stop for: the closing record names them as not confirmed. */
  readonly unconfirmed: readonly CheckStatement[];
  /** Faults of the file the base held already (judging.ts draftFailing): saved over, and named as the file's. */
  readonly held: readonly CheckStatement[];
}
const COMMIT_TRIES = 3;
/**
 * The checks of the file itself: a part that does not parse, a signature broken, rights the file forbids. A failure
 * of one keeps the draft out of the door, unless the base of a deck or a workbook held the same fault (draftFailing). Every other check
 * is on what the turn declared, and a failure is recorded, never a reason to save nothing.
 */
const OF_THE_FILE: ReadonlySet<CheckId> = new Set(["package", "signatures", "rights"]);

/** A workbook's entry and a deck's go in the statement's own lists, by the card's format. */
const isWorkbook = (e: FormatStatements[DocFormat]): e is FormatStatements["xlsx"] =>
  "format" in e.card && e.card.format === "xlsx";
const isDeck = (e: FormatStatements[DocFormat]): e is FormatStatements["pptx"] =>
  "format" in e.card && e.card.format === "pptx";
const isPdf = (e: FormatStatements[DocFormat]): e is FormatStatements["pdf"] =>
  "format" in e.card && e.card.format === "pdf";

/** The view a PDF's card prints under, its file's arm's: plain names no field by its label. */
function pdfViewOf<X extends Parts>(s: KernelState<X>): PdfViewSwitches | undefined {
  const pdf = [...s.docs.values()].find((d) => d.core.format === "pdf");
  return pdf === undefined ? undefined : s.deps.policy.pdfView(pdf.file);
}

const NOTHING: SaveOutcome = {
  committed: null,
  applied: "nothing_to_apply",
  unconfirmed: [],
  held: [],
};

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
  a.length === b.length && a.every((x, i) => x === b[i]);

/**
 * A draft that changed committed through the door. A turn closed again after a write commits over its own
 * version, and keeps that version when the draft holds what it committed.
 */
async function save<X extends Parts>(s: KernelState<X>, doc: Draft<X>): Promise<SaveOutcome> {
  for (let i = 0; i < COMMIT_TRIES; i++) {
    await follow(s, doc);
    const own = doc.committed;
    // A draft back at its base still differs from the turn's own commit, which then holds changes it no longer has.
    if (own === null && !doc.core.changed(doc)) return NOTHING;
    doc.state = doc.core.closing?.(doc) ?? doc.state;
    const { failing, held } = await draftFailing(doc);
    if (failing.some((r) => OF_THE_FILE.has(r.check)))
      return { committed: null, applied: "failed_checks", unconfirmed: [], held: [] };
    const unconfirmed = failing.flatMap((r) => r.statements);
    const applied = doc.displaced.length > 0 ? "applied_with_conflicts" : "applied";
    await giveWay();
    const bytes = doc.core.save(doc.state);
    await giveWay();
    if (own !== null && sameBytes(bytes, own.bytes))
      return { committed: own.version, applied, unconfirmed, held };
    const r = await s.deps.door.commitWrite({
      file: doc.file,
      baseVersion: own?.version ?? doc.baseVersion,
      bytes,
      via: "tool",
      actor: s.actor,
      provenance: { session: s.session, turn: s.turn, ref: doc.proposal },
    });
    if ("committed" in r) {
      await doc.core.saved(r.committed, doc.state);
      s.commits.push(r.committed);
      doc.committed = { version: r.committed, bytes, entries: doc.entries.length };
      return { committed: r.committed, applied, unconfirmed, held };
    }
  }
  return NOTHING;
}

/** The refusal of a write after the host closed the turn; null while the turn is open or the model's call closed it. */
export function shut<X extends Parts>(s: KernelState<X>): RefusalReason | null {
  return s.closed?.by === "end_of_turn" ? { code: "turn_closed", closedBy: "end_of_turn" } : null;
}

/**
 * A write that landed after the model's closing call reopens the turn: the edits are kept, and the next close, a
 * claim's or the host's, commits them over the turn's own version and states the turn again.
 */
export function reopenOn<X extends Parts>(
  s: KernelState<X>,
  out: { readonly outcome: string; readonly replayed?: boolean },
): void {
  if (s.closed === null || out.outcome !== "applied" || out.replayed === true) return;
  s.closed = null;
  s.reopened = true;
}

function terminalOf<X extends Parts>(
  s: KernelState<X>,
  why: CloseReason,
  failed: boolean,
): TurnTerminal {
  if (failed) return "failed_checks";
  const repaired = s.repairRound || s.attempts.some((a) => !a.accepted);
  switch (why) {
    case "claim_accepted":
      return repaired ? "finished_after_repair" : "finished";
    case "end_of_turn":
      return s.attempts.length > 0 ? "closed_with_mismatch" : "closed_without_claim";
    case "closed_with_mismatch":
    case "cancelled":
    case "died":
    case "budget_exhausted":
      return why;
  }
}

function claimOf<X extends Parts>(s: KernelState<X>, why: CloseReason): TurnStatement["claim"] {
  const first = s.attempts[0];
  const last = s.attempts.at(-1);
  const final: TurnStatement["claim"]["final"] =
    why === "claim_accepted"
      ? "matches"
      : last === undefined
        ? why === "end_of_turn"
          ? "inferred"
          : "missing"
        : last.accepted && !s.reopened
          ? "matches"
          : "mismatch";
  return {
    first: first === undefined ? "missing" : first.accepted ? "matches" : "mismatch",
    final,
  };
}

function outcomeOf<X extends Parts>(
  s: KernelState<X>,
  saved: readonly { applied: Saved; committed: VersionId | null }[],
): TurnOutcome {
  if (saved.some((d) => d.applied === "failed_checks")) return "failed_checks";
  if (saved.some((d) => d.committed !== null)) return "edited";
  const claimed = s.attempts.findLast((a) => a.outcome !== null)?.outcome;
  return claimed === "asked" || claimed === "declined" || claimed === "no_change"
    ? claimed
    : "silent";
}

interface Lists {
  readonly documents: TurnStatement["documents"][number][];
  readonly workbooks: NonNullable<TurnStatement["workbooks"]>[number][];
  readonly decks: NonNullable<TurnStatement["decks"]>[number][];
  readonly pdfs: NonNullable<TurnStatement["pdfs"]>[number][];
}
type Head = Pick<TurnStatement["documents"][number], "doc" | "committed" | "applied" | "ledger">;

/** A draft's entry in the list of its format. */
function place(lists: Lists, entry: FormatStatements[DocFormat], head: Head): void {
  if (isWorkbook(entry))
    lists.workbooks.push({ ...head, changes: entry.changes, card: entry.card });
  else if (isDeck(entry)) lists.decks.push({ ...head, changes: entry.changes, card: entry.card });
  else if (isPdf(entry)) lists.pdfs.push({ ...head, changes: entry.changes, card: entry.card });
  else lists.documents.push({ ...head, changes: entry.changes, card: entry.card });
}

/** Where the next turn goes on from. A draft that was not saved is gone, and its number with it. */
function carried<X extends Parts>(
  doc: Draft<X>,
  committed: VersionId | null,
  changed: boolean,
): { readonly draft: DraftRev; readonly version: VersionId } {
  if (committed !== null) return { draft: doc.draft, version: committed };
  return {
    draft: (changed ? doc.draft + 1 : doc.draft) as DraftRev,
    version: doc.committed?.version ?? doc.baseVersion,
  };
}

export async function closeTurn<X extends Parts>(
  s: KernelState<X>,
  why: CloseReason,
  by: CallId | null,
): Promise<TurnStatement> {
  if (s.closed !== null) return s.closed.statement;
  const lists: Lists = { documents: [], workbooks: [], decks: [], pdfs: [] };
  const saved: { applied: Saved; committed: VersionId | null }[] = [];
  // A file doc.create made this turn is said to be new. A Word file's changes were written direct; a workbook and
  // a deck have no tracked changes, so there is nothing more to say of them.
  const made: string[] = [];
  const unconfirmed: { readonly doc: string; readonly text: string }[] = [];
  let changedAny = false;
  for (const doc of s.docs.values()) {
    const r = await save(s, doc);
    const changed = doc.core.changed(doc);
    changedAny ||= changed;
    saved.push(r);
    for (const st of r.unconfirmed) unconfirmed.push({ doc: doc.name, text: statementText(st) });
    for (const st of r.held)
      unconfirmed.push({ doc: doc.name, text: `${statementText(st)}${HELD}` });
    await s.deps.sidecar.carry(s.session, doc.file, carried(doc, r.committed, changed));
    await giveWay();
    const ledger = ledgerOf(s, doc);
    if (s.deps.policy.unstated === true) continue;
    const entry: FormatStatements[DocFormat] = doc.core.statement(doc, ledger);
    await giveWay();
    const head = { doc: doc.name, committed: r.committed, applied: r.applied };
    if (s.made.has(doc.file))
      made.push(
        `${doc.name}: a new file this turn${isWorkbook(entry) || isDeck(entry) ? "" : ", so its changes are direct, not tracked"}`,
      );
    place(lists, entry, { ...head, ledger });
  }
  const failed = saved.some((d) => d.applied === "failed_checks");
  const named = new Set(saved.map((d) => d.committed));
  const earlier = s.commits.filter((v) => !named.has(v));
  const fields: Omit<TurnStatement, "text"> = {
    turn: s.turn,
    outcome: outcomeOf(s, saved),
    terminal: terminalOf(s, why, failed),
    documents: lists.documents,
    ...(lists.workbooks.length === 0 ? {} : { workbooks: lists.workbooks }),
    ...(lists.decks.length === 0 ? {} : { decks: lists.decks }),
    ...(lists.pdfs.length === 0 ? {} : { pdfs: lists.pdfs }),
    checks: !changedAny ? "not_run" : failed || unconfirmed.length > 0 ? "fail" : "pass",
    claim: claimOf(s, why),
    ...(earlier.length === 0 ? {} : { earlier }),
    ...(unconfirmed.length === 0 ? {} : { unconfirmed }),
  };
  const statement: TurnStatement = {
    ...fields,
    text: [renderStatement(fields, pdfViewOf(s)), ...made].join("\n"),
  };
  await s.deps.sidecar.closeTurn(s.turn, statement.terminal, statement);
  s.closed = { statement, by: by ?? "end_of_turn" };
  s.reopened = false;
  return statement;
}
