// Documents that changed while a turn was at work. The turn may have read them before: what it made of one in a file of
// its own lacks the change then, and is named as the turn ends, whoever made it: a turn that prints a document is one
// command from end to end, and nobody can tell who wrote to that meanwhile. A change that no command of the session can
// have made, and that nothing made from the document lacks, is told to the next request, as one made between two turns
// is (since-turn.ts).
import { existsSync, readdirSync, readFileSync, statSync } from "node:fs";
import { join } from "node:path";
import { limitOf, LIMIT_VAR } from "../limit.ts";
import { handChanges, notTaken, sinceThen, type Since } from "./by-hand.ts";
import { copiesOf, linesIn } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";
import { holdsMore, holdsNearly, isOfOld, Reader, stillAsWas } from "./made-from.ts";
import { some } from "@agentic-office/service/ao/found";
import { typedMeanwhile, type Waits } from "./since-turn.ts";
import { othersWrote } from "./tool-times.ts";
import { isInside } from "./typed-in-look.ts";

/** What the comparisons may take of a turn's end, in seconds. */
const TURN_S = 20;
/** Documents looked at so. */
const FILES = 4;

export interface Meanwhile {
  readonly said: readonly string[];
  readonly later: readonly Waits[];
}

/** What was changed so in the documents of session `id`, whose record lies at `record`. */
export async function changedMeanwhile(id: string, record: string | null, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number): Promise<Meanwhile> {
  const [dir, said, later] = [copiesOf(id, env), new Array<string>(), new Array<Meanwhile["later"][number]>()];
  if (dir === null || record === null) return { said, later };
  const isAtRequest = (file: string): boolean => existsSync(join(dir, "was", file));
  const typed = existsSync(join(dir, "typed")) ? readdirSync(join(dir, "typed")).toSorted((a, b) => Number(a) - Number(b)) : [];
  /** The file before: as the request found it, or one that this turn made as it was before the person first changed it. */
  const was = (file: string): string => [join(dir, "was", file), ...typed.map((n) => join(dir, "typed", n, "a", file))].find((f) => existsSync(f)) ?? "";
  const changed = linesIn(join(dir, "changed")).filter((f) => existsSync(f) && kindOf(f) !== null);
  const known = changed.filter((f) => was(f) !== "");
  if (known.length === 0) return { said, later };
  const isTheirs = othersWrote(record);
  /** Whether the file is as the person left it while ao looked at it. */
  const typedInLook = (file: string): boolean =>
    typed.map((n) => join(dir, "typed", n)).some((d) => isInside(d) && existsSync(join(d, "b", file)) && readFileSync(join(d, "b", file)).equals(readFileSync(file)));
  const theirs = known.filter((f) => isTheirs(f, statSync(f).mtimeMs, typedInLook(f))).slice(0, FILES);
  // What this turn made: a new file, or a print, which nobody changes by hand.
  const made = changed.filter((f) => !theirs.includes(f) && (kindOf(f) === "pdf" || !isAtRequest(f)));
  const sources = [...theirs, ...(made.length === 0 ? [] : known.filter((f) => !theirs.includes(f) && kindOf(f) !== "pdf"))].slice(0, FILES);
  if (sources.length === 0) return { said, later };
  const [limit, reader] = [limitOf({ [LIMIT_VAR]: String(TURN_S) }, start), new Reader(env)];
  /** What `other` has not of the changes in `file`; none where it was not made from it as it was. */
  const lacks = async (other: string, file: string, since: Since): Promise<readonly string[]> => {
    const [old, isPrint] = [was(file), kindOf(other) === "pdf"];
    if (isPrint && since.kind !== "workbook" && (await isOfOld(other, old, file, reader))) return since.lines;
    if (!isPrint && kindOf(other) !== kindOf(file)) return [];
    const [isOthers, isNear] = [theirs.includes(file), !isPrint && (await holdsNearly(other, old, reader))];
    // A copy of the file as it was is kept on purpose, one of a version before that too.
    if (isNear && ((await handChanges(old, other, env, limit))?.length === 0 || (!isOthers && !(await holdsMore(other, old, reader))))) return [];
    const missing = isOthers && isNear ? await notTaken(old, file, other, env, limit) : null;
    return missing ?? (await stillAsWas(other, since, reader)).map((c) => c.said);
  };
  try {
    for (const file of sources) {
      const since = await sinceThen(was(file), file, env, limit);
      if (since === null || since.lines.length === 0) continue;
      const [isOthers, name, lacking] = [theirs.includes(file), nameOf(file), new Array<string>()];
      for (const other of (isOthers ? changed.filter((f) => !theirs.includes(f)) : made).slice(0, FILES)) {
        const missing = await lacks(other, file, since);
        if (missing.length === 0) continue;
        lacking.push(
          isOthers
            ? `"${name}" was changed while you worked, by the person or a program of theirs, and "${nameOf(other)}", which holds what it said before, has not that:`
            : `"${nameOf(other)}" lacks what "${name}" says now, and holds what it said before:`,
          ...some(missing),
          isOthers || kindOf(other) !== "pdf" ? "Put it in there too, or say in your reply that it is not in it." : `Make it anew from "${name}" as it is now, or say in your reply that it is not in it.`,
        );
      }
      said.push(...lacking);
      if (isOthers && lacking.length === 0) later.push(typedMeanwhile(file, name, since.lines, `. Against the file as ${isAtRequest(file) ? "that request found it" : "you had made it"}`));
    }
  } finally {
    await reader.close();
  }
  return { said, later };
}
