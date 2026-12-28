// The finders of a deck's check whose faults a look at the slides says beside their drawings too, so that they are put
// right before the check. They read the file alone and take no drawing.
import type { Limit } from "../limit.ts";
import { findingLines, readDeckOf } from "@agentic-office/service/ao/found";
import { SHOWN } from "@agentic-office/deck/found/rules";
import { foundBy } from "./found-by.ts";


/** What they say of a deck, a line each as the check has it. `old`: the deck as it was, null where none is known. */
export async function shownWrong(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<string[]> {
  const now = old !== null && Buffer.from(old).equals(bytes) ? "as it was" : readDeckOf(bytes);
  if (typeof now === "string") return [];
  const was = old === null ? null : readDeckOf(old);
  return findingLines(await foundBy(SHOWN, { was: typeof was === "string" ? null : was, now, bytes: { was: old, now: bytes }, env, limit, toFill: false, laid: () => Promise.resolve(null) }));
}
