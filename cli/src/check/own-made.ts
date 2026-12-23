// What a session made of a document in an earlier turn is no loss of the person's when a later one takes it out or words
// it anew: a sheet put in at one request and struck at the next, a note of its own said otherwise. So the folder of its
// copies keeps each document as the session found it, in found/, or a line in `made` for one it made from nothing. What
// the person changed since then is theirs, whoever made it: for two turns since-turn.ts looks after it, and then their
// version stands in found/ (plugin/hooks/since.sh).
import { appendFileSync, copyFileSync, existsSync, linkSync, mkdirSync } from "node:fs";
import { dirname, join } from "node:path";
import { versionAt } from "@agentic-office/host/door";
import { saysGone, signedIn, type Finding } from "@agentic-office/service/ao/check";
import type { Limit } from "../limit.ts";
import { lessPutIn } from "./by-hand.ts";
import { linesIn, type Copy } from "./copy-of.ts";

const foundAt = (dir: string, file: string): string => join(dir, "found", file);
const isMade = (dir: string, file: string): boolean => linesIn(join(dir, "made")).includes(file);

/** Keeps a document as the session found it, by the copies it is held against, where nothing says so yet. One made from
 *  another was found as that other was. */
export function keepFound(dir: string, file: string, from: readonly Copy[]): void {
  const [at, [copy, ...more]] = [foundAt(dir, file), from];
  if (existsSync(at) || isMade(dir, file) || more.length > 0) return;
  const source = copy === undefined ? null : foundAt(dir, copy.was);
  const found = copy === undefined ? null : source !== null && existsSync(source) ? source : isMade(dir, copy.was) ? null : copy.path;
  if (found === null) return appendFileSync(join(dir, "made"), `${file}\n`);
  mkdirSync(dirname(at), { recursive: true });
  try {
    linkSync(found, at);
  } catch {
    copyFileSync(found, at);
  }
}

/** Whether a finding is of something that was there and is not, or says something else now. */
const isOfWhatWas = (f: Finding): boolean => saysGone(f) || signedIn(f) !== null;

/** What was found of a document against `was`, its copy, less what is gone or worded anew that the session had made. */
export async function lessOwn(found: readonly Finding[], { dir, file, was }: { readonly dir: string; readonly file: string; readonly was: string }, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[]> {
  if (!found.some(isOfWhatWas)) return found;
  const at = foundAt(dir, file);
  if (!existsSync(at)) return isMade(dir, file) ? found.filter((f) => !isOfWhatWas(f)) : found;
  if (versionAt(at) === versionAt(was)) return found;
  return (await lessPutIn(found, at, was, env, limit).catch(() => null)) ?? found;
}
