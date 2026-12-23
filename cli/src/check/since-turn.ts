// The documents that the person, or a program of theirs, changed after a session's turn came to its end. The
// plugin's hooks keep each as the turn left it and as it was at the next request (plugin/hooks/since.sh): what
// changed in it stands beside that request, and what of it the work then lost is named as the turn ends.
import { existsSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { readJson, writeJson } from "@agentic-office/host/state";
import { asOver, isAnew, isOther, isTold, type Finding } from "@agentic-office/service/ao/check";
import { beforeLimit, LATE, limitOf, LIMIT_VAR, type Limit } from "../limit.ts";
import { handChanges, handLost, isOtherwise } from "./by-hand.ts";
import { copiesOf, linesIn } from "./copy-of.ts";
import { findingLines } from "./say.ts";

/** What the comparison may take of a request, in seconds, and of a turn's end. */
const REQUEST_S = 4.5;
const TURN_S = 30;
/** Documents compared; the others are named. */
const FILES = 8;
/** Changes of a document said one by one. */
const LINES = 6;

/** A document changed so: as the turn before left it, and as it was at the request. */
interface Handed {
  readonly file: string;
  readonly left: string;
  readonly by: string;
}
const handedIn = (dir: string): Handed[] =>
  linesIn(join(dir, "changed")).map((file) => ({ file, left: join(dir, "a", file), by: join(dir, "b", file) })).filter((h) => existsSync(h.left) && existsSync(h.by));

/** An answer that came in time and without an error; else null. */
async function inTime<T>(work: () => Promise<T | null>, limit: Limit): Promise<T | null> {
  const answer = await beforeLimit(work, limit).catch(() => null);
  return answer === LATE ? null : answer;
}

/** What a request is told of session `id`'s documents: a head for each that changed, with what changed in it. */
export async function changedSince(id: string, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number): Promise<string> {
  const dir = copiesOf(id, env);
  if (dir === null) return "";
  const limit = limitOf({ [LIMIT_VAR]: String(REQUEST_S) }, start);
  const said = handedIn(join(dir, "hand")).map(async ({ file, left, by }, k): Promise<string[]> => {
    const lines = k < FILES ? await inTime(() => handChanges(left, by, env, limit), limit) : null;
    const head = `"${nameOf(file)}" was changed after your last turn, by the person or a program of theirs`;
    if (lines === null) return [`${head}.`];
    if (lines.length === 0) return (await inTime(() => isOtherwise(left, by, env, limit), limit)) === true ? [`${head}, in something ao cannot name: look at it again before you go by it.`] : [];
    const list = lines.map((l) => `- ${l}`);
    if (list.length <= LINES) return [`${head}:`, ...list];
    const all = join(dir, "hand", `${k + 1}.txt`);
    writeFileSync(all, `${list.join("\n")}\n`);
    return [`${head}, in ${list.length} places:`, ...list.slice(0, LINES), `All ${list.length}: cat "${all}"`];
  });
  return (await Promise.all(said)).flat().join("\n");
}

const SaidSchema = z.record(z.string(), z.strictObject({ version: z.string(), said: z.array(z.string()) }));

/** What is said of that as a turn ends, what waits for the next request, and of each document the places in it that it is said of. */
export interface Lost {
  readonly said: readonly string[];
  /** What is not as the person left it nor as it was before: they may have asked for that. */
  readonly changed: readonly { readonly file: string; readonly lines: readonly string[] }[];
  readonly places: ReadonlyMap<string, ReadonlySet<string>>;
}

/** What the person changed in a document before this request or the one before it, and the work since took out again.
 *  `forAll`: whether another figure in place of theirs holds the turn too; their words in other ones hold none. */
export async function lostSince(id: string, reply: string, forAll: boolean, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number): Promise<Lost> {
  const dir = copiesOf(id, env);
  const of = new Map<string, Set<string>>();
  if (dir === null) return { said: [], changed: [], places: of };
  const waiting: { file: string; lines: string[] }[] = [];
  const waits = (f: Finding): boolean => isAnew(f) || (!forAll && isOther(f));
  const limit = limitOf({ [LIMIT_VAR]: String(TURN_S) }, start);
  const changed = new Set(linesIn(join(dir, "changed")));
  // Where start.sh has put the person's file by the next request.
  const later = { hand: "hand.old/b", "hand.old": "found" };
  const lines = (["hand", "hand.old"] as const).map(async (d): Promise<string[]> => {
    const record = join(dir, d, "said.json");
    const had = readJson(record, SaidSchema) ?? {};
    const looked = handedIn(join(dir, d))
      .filter(({ file }) => changed.has(file) && existsSync(file) && had[file]?.version !== versionAt(file))
      .slice(0, FILES)
      .map(async ({ file, left, by }): Promise<string[]> => {
        const said = had[file]?.said ?? [];
        const lost = (await inTime(() => handLost(left, by, file, env, limit), limit)) ?? [];
        had[file] = { version: versionAt(file), said: [...new Set([...said, ...lost.map((f) => f.key)])] };
        const untold = lost.filter((f) => !isTold(f, reply));
        of.set(file, new Set([...(of.get(file) ?? []), ...untold.flatMap((f) => f.places ?? [])]));
        const fresh = untold.filter((f) => !waits(f) && !said.includes(f.key));
        // In the turn it is found in, it waits again where the document was written once more; the next one says no word of it.
        const next = untold.filter((f) => waits(f) && (d === "hand" || !said.includes(f.key)));
        if (next.length > 0)
          waiting.push({
            file,
            lines: [`"${nameOf(file)}": of what the person had typed there by hand, your last turn changed this:`, ...findingLines(next.map(asOver)), `The file as they left it is ${join(dir, later[d], file)}.`],
          });
        return fresh.length === 0 ? [] : [`"${nameOf(file)}" against the file as the person left it:`, ...findingLines(fresh), `The file as they left it is ${by}.`];
      });
    const out = (await Promise.all(looked)).flat();
    if (looked.length > 0) writeJson(record, had);
    return out;
  });
  return { said: (await Promise.all(lines)).flat(), changed: waiting, places: of };
}
