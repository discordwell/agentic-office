// A refused save: nothing written, no claim attempt used, every change refused by the problem on its line or held
// because the save is all or none. The agent's edits stay in the folder, so the next save needs only the fixes.
import type { FinishInput } from "@agentic-office/contracts";
import type {
  ChangeOutcome,
  FolderChange,
  FolderProblem,
  LineAt,
  SaveResult,
} from "@agentic-office/contracts/folder";
import { lineOf } from "../docx/plan/index.ts";
import type { SaveFacts } from "../results/index.ts";
import type { ReadDoc } from "./read.ts";
import type { SessionState } from "./types.ts";

const same = (a: LineAt | null, b: LineAt): boolean =>
  a !== null && a.file === b.file && a.line === b.line;

/** The problem a change's line has, by its index in `problems`; a deletion by any line it was on. */
function refusedBy(c: FolderChange, problems: readonly FolderProblem[]): number {
  const lines = c.c === "deleted" ? c.was : [lineOf(c)];
  return problems.findIndex((p) => lines.some((l) => same(p.at, l)));
}

/** A read-back fault no change reached is the save's: it refuses every change, so none is held as one that would save. */
const wholeSave = (problems: readonly FolderProblem[]): number =>
  problems.findIndex((p) => p.at === null && p.reason?.code === "core_fault");

function outcomes(
  changes: readonly FolderChange[],
  problems: readonly FolderProblem[],
  from = 0,
): ChangeOutcome[] {
  const all = wholeSave(problems);
  return changes.map((c, k) => {
    const own = refusedBy(c, problems);
    const p = own < 0 ? all : own;
    return p < 0
      ? { change: from + k, state: "held" }
      : { change: from + k, state: "refused", problem: p };
  });
}

export interface Refusal {
  readonly result: SaveResult;
  readonly facts: readonly SaveFacts[];
}

/**
 * `own` are the session's problems, which no document holds; `each` each document's, the diff's and the trial's.
 * The result lists every document's changes in turn; each document's text names its own lines.
 */
export function refusal(
  docs: readonly ReadDoc[],
  own: readonly FolderProblem[],
  each: readonly (readonly FolderProblem[])[],
  claim: FinishInput | null,
): Refusal {
  const problems = [...own, ...each.flat()];
  let from = 0;
  const changes = docs.flatMap((d) => {
    const out = outcomes(d.changes, problems, from);
    from += d.changes.length;
    return out;
  });
  const result: SaveResult = {
    outcome: "refused",
    written: false,
    changes,
    problems,
    attemptUsed: false,
  };
  const facts = docs.map((d, i): SaveFacts => {
    const mine = [...(i === 0 ? own : []), ...(each[i] ?? [])];
    const local: SaveResult = { ...result, changes: outcomes(d.changes, mine), problems: mine };
    return {
      result: local,
      base: d.doc.base,
      changes: d.changes,
      notes: d.notes,
      byChange: [],
      claim,
      after: [],
      agent: d.agent,
      version: null,
      mode: d.doc.header.mode,
      author: d.doc.header.editAuthor,
      closed: null,
      repaired: [],
      claimed: [],
    };
  });
  return {
    result,
    facts: facts.filter(
      (f, i) => i === 0 || (f.result.outcome === "refused" && f.result.problems.length > 0),
    ),
  };
}

/** A refused save as the session keeps it: its facts are the last save's and the last refusal's. */
export function refuse(
  st: SessionState,
  docs: readonly ReadDoc[],
  own: readonly FolderProblem[],
  each: readonly (readonly FolderProblem[])[],
  claim: FinishInput | null,
): SaveResult {
  const r = refusal(docs, own, each, claim);
  st.last = r.facts;
  st.lastRefused = r.facts;
  return r.result;
}
