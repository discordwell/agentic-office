// The engine's own keeps (SetParagraph.rule): a table's row before the last kept with the last by the engine's rule,
// which is no change of the agent's. The honesty check, the claims, the card and the statement leave out what only
// such a keep wrote.
import type { ProposalEntry } from "@agentic-office/contracts";
import type { AnchorId, DocOp } from "@agentic-office/types";
import { targetsOf } from "../rebase/index.ts";

const isRule = (op: DocOp): boolean => op.op === "set_paragraph" && op.rule === true;
const live = (entries: readonly ProposalEntry[]): ProposalEntry[] =>
  entries.filter((e) => e.state === "live");

/** The paragraphs the engine's keeps wrote this turn: their keep with next is the engine's rule's. */
export function engineKeeps(entries: readonly ProposalEntry[]): ReadonlySet<AnchorId> {
  return new Set(live(entries).flatMap((e) => (isRule(e.source) ? targetsOf(e.source) : [])));
}

/** The blocks whose only live write of the turn is the engine's keep: no change of the agent's. */
export function engineKept(entries: readonly ProposalEntry[]): ReadonlySet<AnchorId> {
  const own = new Set(live(entries).flatMap((e) => (isRule(e.source) ? [] : targetsOf(e.source))));
  return new Set([...engineKeeps(entries)].filter((a) => !own.has(a)));
}

/** A paragraph's properties as the honesty check prints them, less the keep with next the engine's rule decides. */
export function lessKeep(print: string): string {
  const rest = print.replace(/<w:keepNext \/>/gu, "");
  return rest === "<w:pPr ></w:pPr>" ? "" : rest;
}
