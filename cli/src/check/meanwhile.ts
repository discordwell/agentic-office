// Documents that the person, or a program of theirs, wrote while a turn was at work. The turn may have read them before:
// what it then made of one in a file of its own lacks what they changed, and is named as the turn ends; else the next
// request is told of the change, as of one made between two turns (since-turn.ts).
import { existsSync, statSync } from "node:fs";
import { join } from "node:path";
import { limitOf, LIMIT_VAR } from "../limit.ts";
import { handChanges, notTaken } from "./by-hand.ts";
import { copiesOf, linesIn } from "./copy-of.ts";
import { kindOf } from "./kinds.ts";
import { holdsNearly, isOfOld, Reader } from "./made-from.ts";
import { othersWrote } from "./tool-times.ts";

/** What the comparisons may take of a turn's end, in seconds. */
const TURN_S = 20;
/** Changes of a document said one by one. */
const LINES = 6;
/** Documents looked at so. */
const FILES = 4;

export interface Meanwhile {
  readonly said: readonly string[];
  readonly later: readonly { readonly file: string; readonly lines: readonly string[] }[];
}

const some = (lines: readonly string[]): string[] => [...lines.slice(0, LINES).map((l) => `- ${l}`), ...(lines.length > LINES ? [`- and ${lines.length - LINES} more`] : [])];

/** What was changed so in the documents of session `id`, whose record lies at `record`. */
export async function changedMeanwhile(id: string, record: string | null, nameOf: (file: string) => string, env: NodeJS.ProcessEnv, start: number): Promise<Meanwhile> {
  const [dir, said, later] = [copiesOf(id, env), new Array<string>(), new Array<Meanwhile["later"][number]>()];
  if (dir === null || record === null) return { said, later };
  const was = (file: string): string => join(dir, "was", file);
  const changed = linesIn(join(dir, "changed")).filter((f) => existsSync(f) && kindOf(f) !== null);
  const known = changed.filter((f) => existsSync(was(f)));
  if (known.length === 0) return { said, later };
  const isTheirs = othersWrote(record);
  const theirs = known.filter((f) => isTheirs(f, statSync(f).mtimeMs)).slice(0, FILES);
  if (theirs.length === 0) return { said, later };
  const [limit, reader] = [limitOf({ [LIMIT_VAR]: String(TURN_S) }, start), new Reader(env)];
  /** What `other` has not of the changes from `old` to `now`, which `all` tells; none where it was not made from `old`. */
  const lacks = async (other: string, old: string, now: string, all: readonly string[]): Promise<readonly string[]> => {
    if (kindOf(other) === "pdf" && (kindOf(now) === "docx" || kindOf(now) === "pptx")) return (await isOfOld(other, old, now, reader)) ? all : [];
    // A copy of the file as it was is kept on purpose.
    if (kindOf(other) !== kindOf(now) || !(await holdsNearly(other, old, reader)) || (await handChanges(old, other, env, limit))?.length === 0) return [];
    return (await notTaken(old, now, other, env, limit)) ?? [];
  };
  try {
    for (const file of theirs) {
      const lines = (await handChanges(was(file), file, env, limit)) ?? [];
      if (lines.length === 0) continue;
      const made: string[] = [];
      for (const other of changed.filter((f) => !theirs.includes(f)).slice(0, FILES)) {
        const missing = await lacks(other, was(file), file, lines);
        if (missing.length === 0) continue;
        made.push(
          `"${nameOf(file)}" was changed while you worked, by the person or a program of theirs, and "${nameOf(other)}", which holds what it said before, has not that:`,
          ...some(missing),
          "Put it in there too, or say in your reply that it is not in it.",
        );
      }
      said.push(...made);
      if (made.length === 0) later.push({ file, lines: [`"${nameOf(file)}" was changed while you worked on the last request, by the person or a program of theirs. Against the file as that request found it:`, ...some(lines)] });
    }
  } finally {
    await reader.close();
  }
  return { said, later };
}
