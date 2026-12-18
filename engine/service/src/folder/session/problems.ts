// The problems the session finds itself, each one sentence the agent reads, with the line it came from and the line
// to write where one fits. The diff's own problems are in folder/docx/diff.
import type { RefusalReason } from "@agentic-office/contracts";
import type { FolderProblem, FolderProblemCode, LineAt } from "@agentic-office/contracts/folder";
import { reasonLines } from "@agentic-office/contracts/results";
import type { SaveFacts } from "../results/index.ts";

export function problem(
  code: FolderProblemCode,
  at: LineAt | null,
  said: string,
  more: Partial<Pick<FolderProblem, "reason" | "capability" | "wrote" | "instead">> = {},
): FolderProblem {
  return {
    code,
    at,
    reason: more.reason ?? null,
    capability: more.capability ?? null,
    said,
    wrote: more.wrote ?? null,
    instead: more.instead ?? null,
  };
}

/** v1's first line of a reason, as one sentence. */
export function reasonSentence(reason: RefusalReason): string {
  const first = reasonLines(reason)[0]?.text ?? reason.code;
  return /[.!?]$/u.test(first) ? first : `${first}.`;
}

/** A core refusal mapped to the folder's line: v1's reason, and the line as the base had it. */
export function coreProblem(
  reason: RefusalReason,
  at: LineAt | null,
  wrote: string | null,
  instead: string | null,
): FolderProblem {
  return problem("core", at, reasonSentence(reason), { reason, wrote, instead });
}

/** No cause is guessed: the save cannot tell an edit not yet run from one never made. */
export const folderUnchanged = (): FolderProblem =>
  problem(
    "folder_unchanged",
    null,
    'Your folder equals the document, so nothing was saved: change a line and call doc_save again, or send outcome "no_change" or "declined".',
  );

export const STOP_CLAIM =
  'end the turn with doc_save, outcome "declined", why "not_possible_with_tools", and in text what you tell the user';

/** `reads`: the line as the save would leave it; `instead`: the line that works. */
export function coreFault(
  at: LineAt | null,
  id: string,
  wrote: string | null,
  read: { readonly reads?: string; readonly instead?: string | null } = {},
): FolderProblem {
  const reason: RefusalReason = {
    code: "core_fault",
    guard: "effect_mismatch",
    id,
    ...(read.reads === undefined ? {} : { reads: read.reads }),
  };
  return problem(
    "core",
    at,
    `The document would not read back as your folder (${id}). Nothing was saved: ${STOP_CLAIM}.`,
    { reason, wrote, instead: read.instead ?? null },
  );
}

/**
 * A read-back fault on a line a partial save left out: the other changes saved, so the agent is told to write
 * the line another way, never to give up the turn.
 */
export function leftOut(p: FolderProblem): FolderProblem {
  if (p.reason?.code !== "core_fault" || p.at === null) return p;
  const id = p.reason.id;
  return {
    ...p,
    said: `The save could not write this line as you wrote it (${id}), so it left the line out and saved the rest. Write the line another way, or put it back as the document has it and name it in notDone.`,
  };
}

/**
 * A read-back fault on a line of a save that wrote nothing, after each try held another place back: the line can be
 * written another way, so the agent is not told to give up the turn.
 */
export function notWritten(p: FolderProblem): FolderProblem {
  if (p.reason?.code !== "core_fault" || p.at === null) return p;
  return {
    ...p,
    said: `The save could not write this line as you wrote it (${p.reason.id}). Write the line another way, or put it back as the document has it and name it in notDone.`,
  };
}

export const stopped = (last: readonly SaveFacts[] | null): boolean =>
  (last ?? []).some(
    (f) =>
      f.result.outcome === "refused" &&
      f.result.problems.some((p) => p.reason?.code === "core_fault" && p.at === null),
  );
