// What a stated claim and a built closing call are judged with alike (finish.ts, built.ts): the attempts left, the
// journal entry, the failing hard checks, the text a claimed phrase is not in, and the schema the result must meet.
import {
  FinishResultSchema,
  type CheckResult,
  type CheckStatement,
  type ClaimMismatch,
  type DocTurnFinding,
  type HeldText,
  type JournalEntry,
} from "@agentic-office/contracts";
import type { CoreOf, Draft, KernelState, Parts } from "./state.ts";

const ATTEMPTS = 2;
/** The session's own checks name themselves so, as the folder's name "documents.folder". */
const CHECKER = "documents.session";

export function finding(
  subject: string,
  statement: string,
  data: unknown,
  fix: DocTurnFinding["fix"] = null,
): DocTurnFinding {
  return { checker: CHECKER, severity: "hard", subject, statement, fix, data };
}

export async function journalClaim<X extends Parts>(
  s: KernelState<X>,
  entry: Extract<JournalEntry, { kind: "claim" }>,
): Promise<void> {
  for (const doc of s.docs.values()) await s.deps.sidecar.appendJournal(doc.proposal, entry);
}

/** A claim parseClaim refused has no outcome and used no attempt. */
export const left = <X extends Parts>(s: KernelState<X>): 0 | 1 =>
  ATTEMPTS - s.attempts.filter((a) => !a.accepted && a.outcome !== null).length >= 1 ? 1 : 0;

export const failing = (results: readonly CheckResult[]): CheckResult[] =>
  results.filter((r) => r.state === "fail");

/** Whether a `package` statement may be the file's own fault: a deck's, or a workbook's of any part that parses. */
const mayBeHeld = <X extends Parts>(doc: Draft<X>, st: CheckStatement): boolean =>
  st.kind.startsWith("deck.") ||
  (doc.core.format === "xlsx" && st.kind.startsWith("package.") && st.kind !== "package.part_not_well_formed");

/**
 * A draft's failing checks, less the `package` statements of a deck or a workbook its base produces too: a link, an id
 * or an index at fault before the turn is the file's and fails nothing; it comes back as `held` for the record. Faults
 * are counted by kind, so one that moved with its slide or its row stays the file's, and only a kind the turn made
 * more of fails. Every other package statement (a part that does not parse, a part past the limits) fails as before.
 */
export async function draftFailing<X extends Parts>(
  doc: Draft<X>,
): Promise<{ readonly failing: CheckResult[]; readonly held: CheckStatement[] }> {
  const all = failing(await doc.core.check(doc));
  const pkg = all.find((r) => r.check === "package");
  if (pkg === undefined || !pkg.statements.some((st) => mayBeHeld(doc, st)))
    return { failing: all, held: [] };
  const asBase = { ...doc, state: doc.base, entries: [], history: [] };
  const left = new Map<string, number>();
  for (const r of await doc.core.check(asBase))
    if (r.check === "package")
      for (const st of r.statements) left.set(st.kind, (left.get(st.kind) ?? 0) + 1);
  const held: CheckStatement[] = [];
  const own: CheckStatement[] = [];
  for (const st of pkg.statements) {
    const n = mayBeHeld(doc, st) ? (left.get(st.kind) ?? 0) : 0;
    left.set(st.kind, n - 1);
    (n > 0 ? held : own).push(st);
  }
  const rest = all.filter((r) => r !== pkg);
  return { failing: own.length === 0 ? rest : [...rest, { ...pkg, statements: own }], held };
}

/** The hard checks of every draft, the failing ones. */
export async function failingChecks<X extends Parts>(s: KernelState<X>): Promise<CheckResult[]> {
  const out: CheckResult[] = [];
  for (const d of s.docs.values()) out.push(...(await draftFailing(d)).failing);
  return out;
}

/** Each target any draft changed, as a claim names it. */
export function netChanges<X extends Parts>(
  s: KernelState<X>,
): ReturnType<CoreOf<X>["netChanges"]> {
  return [...s.docs.values()].flatMap((d) => d.core.netChanges(d));
}

/** Each target a claimed phrase is not in, with its text now as its line prints it; a PDF's is a field's value. */
export function heldOf<X extends Parts>(
  s: KernelState<X>,
  found: readonly ClaimMismatch[],
): HeldText[] {
  return found.flatMap((m) => {
    if (m.kind !== "claimed_text_not_in_block") return [];
    for (const d of s.docs.values()) {
      const text = d.core.lineText?.(d, m.anchor) ?? null;
      const field = d.core.format === "pdf" ? { field: true as const } : {};
      if (text !== null) return [{ anchor: m.anchor, text, ...field }];
    }
    return [];
  });
}

/**
 * A judged result the host would refuse to show uses no attempt: it is checked against doc.finish's output schema
 * before the attempt is recorded, and thrown as a fault, so the next claim is judged afresh.
 */
export function assertShowable(
  mismatches: readonly ClaimMismatch[],
  held: readonly HeldText[],
  failing: readonly CheckResult[],
): void {
  const result = { accepted: false, mismatches, held, failing, attemptsLeft: 1 };
  const checked = FinishResultSchema["~standard"].validate(result);
  const issue = checked instanceof Promise ? undefined : checked.issues?.[0];
  if (checked instanceof Promise || issue !== undefined)
    throw new Error(
      `doc.finish's result breaks its schema, so the claim was not counted: ${issue?.message ?? ""}`,
    );
}
