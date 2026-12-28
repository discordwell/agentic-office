// A save's facts: the claim parsed before anything is written, then the session's own facts. An
// outcome other than "edited" over a changed folder, an open failed edit the claim does not name, a line that writes
// back text a person displaced, a displaced operation the agent was not told of, and an "edited" claim over an
// unchanged folder each refuse the save, and none uses a claim attempt.
import {
  builtClaim,
  FinishInputBuiltWireSchema,
  FinishInputSchema,
  parseClaim,
  type ClaimedGap,
  type FinishInput,
} from "@agentic-office/contracts";
import { restoredText, type FolderProblem } from "@agentic-office/contracts/folder";
import { reasonLines } from "@agentic-office/contracts/results";
import { lineOf } from "../docx/plan/index.ts";
import { BUILT_FIELDS } from "../../session/kernel/built.ts";
import { parseInput } from "../../session/kernel/input.ts";
import { displacedOps } from "./displaced.ts";
import { byAnchor, groupsOf, groupText } from "./groups.ts";
import { failedEditSaid, failedEditText } from "./ledger.ts";
import { folderUnchanged, problem, stopped } from "./problems.ts";
import { baseLine } from "./trial.ts";
import type { DisplacedEdit, DocSave, SessionState } from "./types.ts";

export interface Step6 {
  readonly problems: readonly FolderProblem[];
  /** The claim as parseClaim read it; null when it is invalid. */
  readonly claim: FinishInput | null;
  /** The displaced operations the result lists that refuse nothing. */
  readonly told: readonly string[];
  /** A declined or asked claim after a fault refused the last save: it closes the turn and saves no change. */
  readonly unwritten: boolean;
}

/**
 * A built closing save's claim (built.ts) as the stated claim's shape: its assertions as changes, a "+" for one with
 * no anchor, which pairs with a line the turn added; and the outcome the model sent.
 */
function builtOf(input: unknown) {
  const parsed = parseInput("doc.finish", FinishInputBuiltWireSchema, input, BUILT_FIELDS);
  if (!parsed.ok) return { parsed, read: null, sent: null };
  const { changes, ...rest } = builtClaim(parsed.value).claim;
  const stated: FinishInput =
    changes === undefined
      ? rest
      : { ...rest, changes: changes.map((c) => ({ ...c, anchor: c.anchor ?? "+" })) };
  const value = { ok: true as const, value: stated };
  return { parsed: value, read: parseClaim(stated, true), sent: parsed.value.outcome };
}

/**
 * The claim, or claim_invalid with v1's issues: an invalid claim must not land its edits first. `built`: a built
 * closing save's (built.ts).
 */
export function claimOf(
  input: unknown,
  built = false,
): {
  readonly claim: FinishInput | null;
  readonly problems: FolderProblem[];
  /** The outcome the model sent: a built claim that asserts is judged as "edited". */
  readonly sent?: FinishInput["outcome"];
} {
  const b = built ? builtOf(input) : null;
  const parsed = b?.parsed ?? parseInput("doc.finish", FinishInputSchema, input);
  const read = b !== null ? b.read : parsed.ok ? parseClaim(parsed.value) : null;
  if (parsed.ok && read?.ok === true)
    return {
      claim: parsed.value,
      problems: [],
      ...(b === null || b.sent === null ? {} : { sent: b.sent }),
    };
  const issues = !parsed.ok ? parsed.issues : read?.ok === false ? read.issues : [];
  // v1's line for each issue; its first line only counts them.
  const said = reasonLines({ code: "invalid_input", issues })
    .slice(1)
    .map((l) => l.text)
    .join(". ");
  return {
    claim: null,
    problems: [problem("claim_invalid", null, `The claim cannot be read: ${said}.`)],
  };
}

const quoted = (text: string): string => (text === "" ? "nothing" : `"${text}"`);
/** A block's lines as the agent reads its text: each line's anchor taken off, the lines joined. */
const words = (lines: string): string =>
  lines
    .split("\n")
    .map((l) => l.replace(/^\{[0-9a-z]{6}\}\+? ?/u, ""))
    .join(" ");

/** The changedSinceBase line for a displaced edit, with both texts as the agent reads them. */
export function displacedText(x: DisplacedEdit): string {
  const who = `changed since your base: ${x.actor.author}`;
  const where = `${x.at.file} line ${x.at.line}`;
  const yours = `yours ${quoted(words(x.yours))}`;
  if (x.theirs === "")
    return `${who} deleted {${x.anchor}} (was ${where}) · your edit there is not saved: ${yours}`;
  return `${who} edited {${x.anchor}} (${where}) · your edit there was replaced and stays replaced: ${yours}, theirs ${quoted(words(x.theirs))}`;
}

/** Each line that writes back what a person's version displaced. */
function reapplied(saves: readonly DocSave[]): FolderProblem[] {
  return saves.flatMap((s) => {
    if (s.doc.displaced.length === 0) return [];
    const now = byAnchor([...s.agent.values()].flatMap((t) => groupsOf(t)));
    return s.doc.displaced.flatMap((x) => {
      const g = now.get(x.anchor);
      if (x.yours === "" || g === undefined || groupText(g) !== x.yours || x.yours === x.theirs)
        return [];
      return [
        problem(
          "reapply_displaced",
          x.at,
          `${x.actor.author} replaced this line while you worked; writing your text back would undo their change. Leave it as it is now.`,
          { wrote: x.yours, instead: x.theirs === "" ? null : x.theirs },
        ),
      ];
    });
  });
}

/** A saved line put back to its text at the turn's start: no change of the turn, so any outcome may claim it. */
const putBack = (s: DocSave, c: DocSave["changes"][number]): boolean =>
  c.c === "text" && s.doc.start.get(c.anchor) === c.after;

/** Each change of a folder whose claim says nothing changed: the lines to undo. */
function withChanges(saves: readonly DocSave[], outcome: string): FolderProblem[] {
  return saves.flatMap((s) =>
    s.changes
      .filter((c) => !putBack(s, c))
      .map((c) => {
        const anchor =
          c.c === "inserted"
            ? null
            : c.c === "deleted"
              ? (c.anchors[0] ?? null)
              : "anchor" in c
                ? c.anchor
                : c.table;
        return problem(
          "outcome_with_changes",
          lineOf(c),
          `Your outcome is "${outcome}", and this line differs from the document. Undo it, or send outcome "edited".`,
          { instead: c.c === "inserted" ? null : baseLine(s.doc.base, anchor) },
        );
      }),
  );
}

/** The files of every folder by their paths with the folder's name first, as edit notices name them. */
const filesOf = (saves: readonly DocSave[]): Map<string, string> =>
  new Map(saves.flatMap((s) => [...s.agent].map(([p, t]) => [`${s.doc.folder}/${p}`, t] as const)));

/**
 * The facts of a built closing save (built.ts): it is judged on what it wrote, so an outcome the folder contradicts is
 * the kernel's to record, an open failed edit is stated and refuses nothing, and an unchanged folder closes as no
 * change. A line that writes back what a person displaced, and a displaced operation never told, still refuse.
 */
function builtFacts(
  st: SessionState,
  saves: readonly DocSave[],
  claim: FinishInput,
  unwritten: boolean,
): Step6 {
  const notDone = claim.notDone ?? [];
  const failed = st.ledger.atSave(filesOf(saves), notDone).map(failedEditSaid);
  const ops = displacedOps(st.docs, notDone);
  return {
    problems: [...reapplied(saves), ...ops.problems],
    claim,
    told: [...failed, ...ops.told],
    unwritten,
  };
}

export function sessionFacts(
  st: SessionState,
  input: unknown,
  saves: readonly DocSave[],
  diffProblems: number,
): Step6 {
  const built = st.switches.closing === "built";
  const parsed = claimOf(input, built);
  if (parsed.claim === null)
    return { problems: parsed.problems, claim: null, told: [], unwritten: false };
  const claim = parsed.claim;
  const notDone: readonly ClaimedGap[] = claim.notDone ?? [];
  const changed = saves.some((s) => s.changes.length > 0);
  const problems: FolderProblem[] = [];
  const sent = parsed.sent ?? claim.outcome;
  const unwritten = (sent === "declined" || sent === "asked") && stopped(st.lastRefused);
  if (built) return builtFacts(st, saves, claim, unwritten);
  if (claim.outcome !== "edited" && !unwritten) problems.push(...withChanges(saves, claim.outcome));
  for (const x of st.ledger.atSave(filesOf(saves), notDone))
    problems.push(problem("edit_failed_open", null, failedEditText(x)));
  problems.push(...reapplied(saves));
  const ops = displacedOps(st.docs, notDone);
  problems.push(...ops.problems);
  if (claim.outcome === "edited" && !changed && diffProblems === 0 && !st.saved) {
    // A line whose saved operation was displaced is told once, as that operation.
    const fresh = saves.flatMap((s) =>
      s.doc.displaced.filter(
        (x) => !x.reported && !s.doc.displacedOps.some((o) => o.line === x.anchor),
      ),
    );
    for (const x of fresh) {
      x.reported = true;
      problems.push(
        problem("displaced", x.at, displacedText(x), { wrote: x.yours === "" ? null : x.yours }),
      );
    }
    // A ↳ line the save put back was the edit, so the folder is unchanged: each is named with what to write.
    const restored = saves.flatMap((s) =>
      s.notes.flatMap((n) =>
        n.note === "attach_restored"
          ? [problem("folder_unchanged", n.at, restoredText(n.was, n.wrote))]
          : [],
      ),
    );
    if (fresh.length === 0)
      problems.push(...(restored.length > 0 ? restored : [folderUnchanged()]));
  }
  return { problems, claim, told: ops.told, unwritten };
}
