// What ao check finds in what a session's saves made of a file, said once before the work is called done (hand-over.ts),
// so that nobody has to know the command. It is held against the last version that none of them wrote: the file as it
// was first laid out, or as somebody else saved it since, another session too. What they made of it, or another program did, is not said: it
// may be what they meant, and an agent told of it would undo a person's work. Only what no save looks for is, the
// check's first part: a receipt says the rest. Each version is checked once, within a few seconds, and what does not come
// out in them is not said: nobody asked for it.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { givenTo, versionAt } from "@agentic-office/host/door";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import type { Finding } from "@agentic-office/service/ao/check";
import { limitOf, LIMIT_VAR, type Limit } from "../limit.ts";
import { firstParts } from "./apart.ts";

/** What the check may take of a close or a turn's end, in seconds. */
const CHECK_S = 20;

const CheckedSchema = z.strictObject({
  version: z.string(),
  /** The keys of what was said. */
  said: z.array(z.string()),
});
const recordIn = (p: Paths): string => join(p.state, "checked.json");

function recordOf(p: Paths): z.infer<typeof CheckedSchema> | null {
  try {
    return readJson(recordIn(p), CheckedSchema);
  } catch {
    return null;
  }
}

/** Counts the file as it is as checked. */
export function noteChecked(p: Paths, said: readonly string[] = []): void {
  writeJson(recordIn(p), { version: versionAt(p.file), said: [...new Set([...(recordOf(p)?.said ?? []), ...said])] });
}

export interface Due {
  readonly found: readonly Finding[];
  /** Where the file as it was stands from now on, where something of it is gone; null where nothing is. */
  readonly old: string | null;
  /** Whether that is the file as somebody else saved it while its folder was open. */
  readonly later: boolean;
}
export const NOTHING: Due = { found: [], old: null, later: false };

/** Whether the file as it was shows what the finding says is gone. */
const isGone = (f: Finding): boolean => f.key.startsWith("gone ");

/** What the folder shows as a mark or a line of its own, which goes only by an edit to it: a field, a change answered. */
const MARKED = /^(?:reference|caption number|bookmark|field|tracked change|comment) /u;

/**
 * Whether a save looks for it too: words a viewer leaves blank and a field that leads nowhere, which its receipt names;
 * words changed without a record, which a save writes so by its own rule and says so ("made directly"); and a mark
 * that is gone, as the edit asked.
 */
const saveLooks = ({ key }: Finding): boolean =>
  /^(?:unshown|reference to nothing|unrecorded) /u.test(key) || (key.startsWith("gone ") && key.slice(5).split("|").every((t) => MARKED.test(t)));

/** What the check finds that no hand-over said before; from now on it is said. */
export async function checkDue(p: Paths, session: string | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<Due> {
  const [version, record] = [versionAt(p.file), recordOf(p)];
  const given = record?.version === version ? null : givenTo(p, session);
  if (given === null) return NOTHING;
  const dir = join(p.state, "as-it-was");
  const old = join(dir, p.name);
  const removed = (): void => rmSync(dir, { recursive: true, force: true });
  // A command that is stopped while the check runs ends its process there.
  process.once("exit", removed);
  let kept = false;
  try {
    mkdirSync(dir, { recursive: true });
    writeFileSync(old, given.bytes);
    const within = limitOf({ [LIMIT_VAR]: String(Math.min(CHECK_S, limit.left() / 1000)) });
    const { done } = await firstParts(p.file, old, 1, env, within);
    const found = done.flatMap((d) => d.found ?? []).filter((f) => record?.said.includes(f.key) !== true && !saveLooks(f));
    noteChecked(p, found.map((f) => f.key));
    kept = found.some(isGone);
    return { found, old: kept ? old : null, later: given.later };
  } finally {
    process.off("exit", removed);
    if (!kept) removed();
  }
}
