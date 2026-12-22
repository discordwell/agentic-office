// What ao check finds in a file a session worked on, against the file as the session first laid it out, said once
// before the work is called done (hand-over.ts), so that nobody has to know the command. In a file that only ao's saves
// wrote it is what no save looks for, the check's first part: a receipt says the rest. In one that anything else wrote
// it is all of it. Each version is checked once, within a few seconds, and what does not come out in them is not said:
// nobody asked for it.
import { mkdirSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { onlySaved, versionAt } from "@agentic-office/host/door";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import type { Finding } from "@agentic-office/service/ao/check";
import { limitOf, LIMIT_VAR, type Limit } from "../limit.ts";
import { seedOf } from "../look.ts";
import { firstParts } from "./apart.ts";

/** What the check may take of a close or a turn's end, in seconds. */
const CHECK_S = 5;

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
  /** Where the file as it was stands from now on, for what is put back from it; null where nothing is. */
  readonly old: string | null;
}
export const NOTHING: Due = { found: [], old: null };

/** Whether a finding is put right from the file as it was. */
const fromOld = (f: Finding): boolean => f.fix.includes("from the file as it was");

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
export async function checkDue(p: Paths, env: NodeJS.ProcessEnv, limit: Limit): Promise<Due> {
  const [seed, version, record] = [seedOf(p), versionAt(p.file), recordOf(p)];
  if (seed === null || seed.version === version || record?.version === version) return NOTHING;
  const dir = join(p.state, "as-it-was");
  const old = join(dir, p.name);
  mkdirSync(dir, { recursive: true });
  writeFileSync(old, seed.bytes);
  const within = limitOf({ [LIMIT_VAR]: String(Math.min(CHECK_S, limit.left() / 1000)) });
  const saved = onlySaved(p, version);
  const done = await firstParts(p.file, old, saved ? 1 : Infinity, env, within);
  const found = done.flatMap((d) => d.found ?? []).filter((f) => record?.said.includes(f.key) !== true && !(saved && saveLooks(f)));
  noteChecked(p, found.map((f) => f.key));
  if (found.some(fromOld)) return { found, old };
  rmSync(dir, { recursive: true, force: true });
  return { found, old: null };
}
