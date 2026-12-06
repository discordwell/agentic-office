// The operations of this turn's saves that a person's version displaced. v1's rebase marks each in the turn's ledger,
// which doc.check's card lists, and the folder names it by the line it was on. A claim written before the agent was
// told of one cannot name it, so a save whose notDone does not is refused as `displaced` with no attempt used; every
// later result lists it, as v1 lists turn.displaced, and the claim must name it in notDone.
import type { ClaimedGap } from "@agentic-office/contracts";
import type { FolderBase, FolderProblem, LineAt } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { anchorOf, wordAnchor } from "./groups.ts";
import { problem } from "./problems.ts";
import type { DisplacedSave, DocFolder, SessionState } from "./types.ts";

/** The line that starts with this anchor in the folder's files, by path. */
function lineIn(files: ReadonlyMap<string, string>, a: AnchorId): LineAt | null {
  for (const [file, text] of files) {
    const i = text.split("\n").findIndex((l) => anchorOf(l) === a);
    if (i >= 0) return { file, line: i + 1 };
  }
  return null;
}

/**
 * The ledger's displaced operations this folder has not recorded, each on its line in `now`, the folder's files as
 * they read after the rebase, or where it was in `before`, the rendering the folder was compared with.
 */
export async function learnDisplaced(
  st: SessionState,
  d: DocFolder,
  before: FolderBase,
  now: ReadonlyMap<string, string>,
): Promise<DisplacedSave[]> {
  const report = await st.doc.check({ doc: d.file }, st.call());
  if ("outcome" in report)
    throw new Error(`the folder could not read the turn's ledger: ${report.reason.code}`);
  const known = new Set(d.displacedOps.map((x) => x.op.op));
  const fresh = report.card.notDone.flatMap((n) =>
    n.kind === "displaced" && !known.has(n.op.op) ? [n.op] : [],
  );
  const out = fresh.map((op): DisplacedSave => {
    const line = d.heldBy.get(wordAnchor(op.anchor)) ?? wordAnchor(op.anchor);
    const here = lineIn(now, line);
    const at = here ?? before.blocks.get(line)?.at ?? null;
    return { op, line, at, gone: here === null, shown: false };
  });
  d.displacedOps.push(...out);
  return out;
}

const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");

/** notDone names the operation by its line's anchor or its own. */
export const named = (x: DisplacedSave, notDone: readonly ClaimedGap[]): boolean =>
  notDone.some((g) => bare(g.on) === x.line || bare(g.on) === x.op.anchor);

const quoted = (text: string): string => (text === "" ? "nothing" : `"${text}"`);

/** v1's displaced line in the folder's terms: the line, both texts and the person. */
function said(x: DisplacedSave): string {
  const where = x.at === null ? "" : ` (${x.gone ? "was " : ""}${x.at.file} line ${x.at.line})`;
  return (
    `your saved change on {${x.line}}${where} was displaced by ${x.op.actor.author}'s change: ` +
    `yours ${quoted(x.op.yours)}, theirs ${quoted(x.op.theirs)}. ` +
    `Do not restore text a person replaced; name {${x.line}} in notDone.`
  );
}

export const displacedProblem = (x: DisplacedSave): FolderProblem =>
  problem("displaced", x.at, `Y${said(x).slice(1)}`);

export const displacedLine = (x: DisplacedSave): string => `displaced: ${said(x)}`;

/**
 * The save's check of the claim: each recorded operation no result has named and `notDone` does not name refuses
 * the save; the rest are lines of its result. Either way the agent is told of each from now on.
 */
export function displacedOps(
  docs: readonly DocFolder[],
  notDone: readonly ClaimedGap[],
): { readonly problems: FolderProblem[]; readonly told: string[] } {
  const problems: FolderProblem[] = [];
  const told: string[] = [];
  for (const x of docs.flatMap((d) => d.displacedOps)) {
    if (!x.shown && !named(x, notDone)) problems.push(displacedProblem(x));
    else told.push(displacedLine(x));
    x.shown = true;
  }
  return { problems, told };
}
