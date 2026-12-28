// A deck's turn as its folder's step works in it, over whatever holds the file: the deck session, reached by its doors.
// One save's pass is one turn: the folder reads the projection whole, and a save sends the typed tools' own calls, then
// closes the turn, which writes.
import type { DeckApplied, DeckProjection, Refused } from "@agentic-office/contracts";
import type { VersionId } from "@agentic-office/files";
import type { DeckSession } from "@agentic-office/service/engine";
import type { CallRenderer } from "@agentic-office/tools";
import type { CallId } from "@agentic-office/types";

export type { DeckSession };
export type DeckTool = Parameters<DeckSession["write"]>[0];

export interface DeckTurn {
  readonly s: DeckSession;
  readonly render: CallRenderer;
  /** Nothing is done to suit what the lines ask (DocPolicy.onlyAsked). */
  readonly onlyAsked?: true;
  /** A new call's id in this turn. */
  call(): CallId;
  /** The version of the file as it stands, before the turn is closed or after, and its bytes. */
  version(): VersionId;
  bytes(): Uint8Array;
  /** One typed write in this turn. */
  write(tool: DeckTool, input: object): Promise<DeckApplied | Refused>;
  /** Ends the turn, which writes what its writes left. `also`: versions to be kept beside those a later turn needs. */
  close(also?: readonly VersionId[]): Promise<void>;
}

/** A file the deck session refuses to read, with the refusal's reason. */
export class DeckUnreadable extends Error {}

async function read(t: DeckTurn, input: object): Promise<DeckProjection> {
  const out = await t.s.read(input, t.call(), t.render);
  if ("outcome" in out) throw new DeckUnreadable(JSON.stringify(out.reason));
  if (!("projection" in out)) throw new DeckUnreadable("the read gave no projection");
  return out.projection;
}

/** Every slide, under the header of a read with every layout of the masters (a read that asks for the layouts prints no slide). */
export async function wholeProjection(t: DeckTurn): Promise<DeckProjection> {
  const { header } = await read(t, { layouts: true });
  return { ...(await read(t, {})), header };
}
