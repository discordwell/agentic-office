// A pass's writes in one turn of the file's session: the changes sent (send.ts), the turn closed, and what the close
// said of the file: the checks that stopped it, so nothing was written, and what its checks could not confirm.
import { statementText } from "@agentic-office/contracts/results";
import type { VersionId } from "@agentic-office/files";
import type { Change } from "./change.ts";
import type { DeckTurn } from "./engine.ts";
import type { Turned } from "./outcome.ts";
import { sendAll } from "./send.ts";
import type { Holds } from "./waits.ts";

async function current(t: DeckTurn): Promise<number> {
  const out = await t.s.read({ layouts: true }, t.call(), t.render);
  if ("outcome" in out || !("projection" in out))
    throw new Error("the save could not read the deck");
  return out.projection.header.draft;
}

/** A turn's writes of a pass's changes, closed keeping `before`, with what the close said of the file. */
export interface Wrote extends Turned {
  readonly t: DeckTurn;
  /** Whether a check of the file stopped the close, so nothing was written. */
  readonly notSaved: boolean;
  /** What the close's checks could not confirm. */
  readonly unconfirmed: readonly string[];
}

export async function writes(
  t: DeckTurn,
  changes: readonly Change[],
  deleted: ReadonlySet<string>,
  before: VersionId,
  holds: Holds,
): Promise<Wrote> {
  const sent = await sendAll(t, changes, deleted, await current(t), holds);
  const statement = await t.s.closeTurn("end_of_turn");
  const notSaved = statement.decks?.some((d) => d.applied === "failed_checks") === true;
  const failed = notSaved ? await failedChecks(t) : [];
  await t.close([before]);
  const unconfirmed = (statement.unconfirmed ?? []).map((u) => u.text);
  return { t, sent, failed, notSaved, unconfirmed, after: t.door.onDisk().version };
}

/** The words of each check the turn's deck fails, read after a close that wrote nothing for them. */
async function failedChecks(t: DeckTurn): Promise<string[]> {
  const r = await t.s.check({}, t.call());
  if ("outcome" in r) return ["a check of the file"];
  return r.results
    .filter((x) => x.state === "fail")
    .flatMap((x) => x.statements.map(statementText));
}
