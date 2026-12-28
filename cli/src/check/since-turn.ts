// The documents that the person, or a program of theirs, changed after a session's turn came to its end, or while one
// was at work and none of its tools ran. The plugin's hooks keep each as it was before and after (plugin/hooks/since.sh,
// during.sh): what changed in it stands beside the next request, and what of it the work then lost is named as the turn
// ends.
import { existsSync, readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { readJson, writeJson } from "@agentic-office/host/state";
import { asOver, isAnew, isOther, isTold, madeAt, type Finding } from "@agentic-office/service/ao/check";
import { beforeLimit, LATE, limitOf, LIMIT_VAR, type Limit } from "../limit.ts";
import { handChanges, handLost, isOtherwise } from "./by-hand.ts";
import { copiesOf, linesIn } from "./copy-of.ts";
import { canRead } from "./kinds.ts";
import { findingLines, LINES, some } from "@agentic-office/service/ao/found";
import { othersWrote } from "./tool-times.ts";
import { isInside } from "./typed-in-look.ts";

/** What the comparison may take of a request, in seconds, and of a turn's end. */
const REQUEST_S = 4.5;
const TURN_S = 30;
/** Documents compared; the others are named. */
const FILES = 8;

/** A document changed so: as it was before, and as it was then. */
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

/** What waits of a document for the next request. `now`: what a turn is told of it that something else has go on: it may write the file again. */
export interface Waits {
  readonly file: string;
  readonly lines: readonly string[];
  readonly now?: readonly string[];
}

/** What waits of a document that the person changed while a turn was at work, and nothing the turn made lacks. `against`: what it was held against, where that is said. */
export const typedMeanwhile = (file: string, name: string, changes: readonly string[], against = ""): Waits => {
  const [by, list] = ["by the person or a program of theirs", some(changes)];
  return {
    file,
    lines: [`"${name}" was changed while you worked on the last request, ${by}${against}:`, ...list],
    now: [`"${name}" was changed while you worked, ${by}:`, ...list, "Keep that: change the file as it stands now, and write no earlier version over it."],
  };
};

/** What is said of that as a turn ends, what waits for the next request, and of each document the places in it that it is said of. */
export interface Lost {
  readonly said: readonly string[];
  /** What is not as the person left it nor as it was before: they may have asked for that. */
  readonly changed: readonly Waits[];
  readonly places: ReadonlyMap<string, ReadonlySet<string>>;
}

/** A folder of such documents, by its name in the session's: what the person did before it follows it here. */
interface Kept {
  readonly at: string;
  /** Where the change was made while a turn was at work, which one that was. */
  readonly typed: string | null;
  /** Whether that is the turn that ends now, or it was made right before that. */
  readonly isOfNow: boolean;
  /** Where the person's file is by the next request; null where it is gone then. */
  readonly later: string | null;
}
function keptIn(dir: string): Kept[] {
  const each = (folder: string): string[] => (existsSync(join(dir, folder)) ? readdirSync(join(dir, folder)) : []).toSorted((a, b) => Number(b) - Number(a));
  return [
    ...each("typed").map((n) => ({ at: `typed/${n}`, typed: "while you worked", isOfNow: true, later: `typed.old/${n}/b` })),
    { at: "hand", typed: null, isOfNow: true, later: "hand.old/b" },
    ...each("typed.old").map((n) => ({ at: `typed.old/${n}`, typed: "while you worked on the last request", isOfNow: false, later: null })),
    { at: "hand.old", typed: null, isOfNow: false, later: "found" },
  ];
}

/** What the person changed in a document since the request before this one came, and the work since took out again.
 *  `record`: the session's own; `forAll`: whether another figure in place of theirs holds the turn too; their words in
 *  other ones hold none. */
export async function lostSince(id: string, reply: string, record: string | null, forAll: boolean, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number): Promise<Lost> {
  const dir = copiesOf(id, env);
  const of = new Map<string, Set<string>>();
  if (dir === null) return { said: [], changed: [], places: of };
  const waiting: Waits[] = [];
  const waits = (f: Finding): boolean => isAnew(f) || (!forAll && isOther(f));
  const limit = limitOf({ [LIMIT_VAR]: String(TURN_S) }, start);
  const changed = new Set(linesIn(join(dir, "changed")));
  const kept = keptIn(dir);
  // The hook saw that it was written after one tool and before the next, unless that one failed, which no hook follows, or runs on.
  const isTheirs = record !== null && kept.some((k) => k.typed !== null) ? othersWrote(record) : () => false;
  const handed = kept.map((k) => handedIn(join(dir, k.at)).filter(({ file, by }) => k.typed === null || isTheirs(file, statSync(by).mtimeMs, isInside(join(dir, k.at)))));
  const lines = kept.map(async ({ at, typed, isOfNow, later }, k): Promise<string[]> => {
    const told = join(dir, at, "said.json");
    const had = readJson(told, SaidSchema) ?? {};
    const looked = (handed[k] ?? [])
      // The work may have set a document back to what it was at the request.
      .filter(({ file }) => (changed.has(file) || (typed !== null && isOfNow)) && canRead(file) && had[file]?.version !== versionAt(file))
      .slice(0, FILES)
      .map(async ({ file, left, by }): Promise<string[]> => {
        const said = had[file]?.said ?? [];
        const lostIn = async (last: string): Promise<Finding[]> => (await inTime(() => handLost(left, by, last, env, limit), limit)) ?? [];
        const isLast = readFileSync(by).equals(readFileSync(file));
        let lost = isLast ? [] : await lostIn(file);
        // One that stands there, with work written after it, is news to the next request (that of the last hand: meanwhile.ts).
        if (typed !== null && isOfNow && lost.length === 0 && !isTheirs(file, statSync(file).mtimeMs, isLast && isInside(join(dir, at)))) {
          const lines = (await inTime(() => handChanges(left, by, env, limit), limit)) ?? [];
          if (lines.length > 0) waiting.push(typedMeanwhile(file, nameOf(file), lines));
        }
        // What they changed once more, or took out again themselves, the work did not lose.
        for (const again of handed.slice(0, k).flat().filter((h) => h.file === file)) {
          if (lost.length === 0) break;
          const [before, after] = [await lostIn(again.left), await lostIn(again.by)].map((fs) => new Set(fs.map((f) => f.key)));
          lost = lost.filter((f) => after?.has(f.key) !== true || before?.has(f.key) === true);
        }
        had[file] = { version: versionAt(file), said: [...new Set([...said, ...lost.map((f) => f.key)])] };
        const untold = lost.filter((f) => !isTold(f, reply));
        of.set(file, new Set([...(of.get(file) ?? []), ...untold.flatMap((f) => f.places ?? [])]));
        const fresh = untold.filter((f) => !waits(f) && !said.includes(f.key));
        // In the turn it is found in, it waits again where the document was written once more; the next one says no word of it.
        const others = untold.filter((f) => waits(f) && (isOfNow || !said.includes(f.key)));
        if (others.length > 0)
          waiting.push({
            file,
            lines: [
              `"${nameOf(file)}": of what the person had typed there by hand, your last turn changed this:`,
              ...findingLines(others.map(asOver)),
              ...(later === null ? [] : [`The file as they left it is ${join(dir, later, file)}.`]),
            ],
          });
        const [head, named] = typed === null ? ["", fresh] : [` ${typed}`, fresh.map((f) => madeAt(typed, f))];
        return fresh.length === 0 ? [] : [`"${nameOf(file)}" against the file as the person left it${head}:`, ...findingLines(named), `The file as they left it is ${by}.`];
      });
    const out = (await Promise.all(looked)).flat();
    if (looked.length > 0) writeJson(told, had);
    return out;
  });
  return { said: (await Promise.all(lines)).flat(), changed: waiting, places: of };
}
