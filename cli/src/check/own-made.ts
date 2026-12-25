// What a session made of a document in an earlier turn is no loss of the person's when a later one takes it out or words
// it anew: a sheet put in at one request and struck at the next, a note of its own said otherwise. So the folder of its
// copies keeps each document as the session found it, in found/, or a line in `made` for one it made from nothing. What
// the person changed since then is theirs, whoever made it: for two turns since-turn.ts looks after it, and then their
// version stands in found/ (plugin/hooks/since.sh). A whole sheet that the session told the person of is another matter:
// they count on it, and one that goes with no word of theirs or of the answer is a loss.
import { appendFileSync, existsSync, readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { versionAt } from "@agentic-office/host/door";
import { saysGone, signedIn, type Finding } from "@agentic-office/service/ao/check";
import type { Limit } from "../limit.ts";
import { sessionId } from "../sessions.ts";
import { lessPutIn } from "./by-hand.ts";
import { copiesOf, keptIn, linesIn, putLink, type Copy } from "./copy-of.ts";
import { askedIn } from "./left-beside.ts";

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
  putLink(found, at);
}

/** Whether a finding is of something that was there and is not, or says something else now. */
const isOfWhatWas = (f: Finding): boolean => saysGone(f) || signedIn(f) !== null;

/** What a request says that has something taken out, put together or done anew. */
const TAKES_OUT = /\b(?:remov|delet|drop|scrap|discard|replac|merg|combin|instead\b|without\b|undo\b|rather than\b|start (?:again|over|afresh)|get rid|one sheet|(?:tak|leav|cut|strik)\w* (?:\S+ ){0,6}out\b|(?:don['’]t|do not|no longer) (?:need|want))/iu;
/** Whether what was told the person names a sheet: "the Summary sheet", "a new tab, Summary", "**Summary**". */
function namesSheet(told: string, name: string): boolean {
  const it = name.trim().replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  return new RegExp(`(?<![\\p{L}\\p{N}])(?:${it}["”'’*\`]{0,3} (?:work)?(?:sheet|tab)s?\\b|(?:sheet|tab)s?\\b[^.\\n]{0,20}(?<![\\p{L}\\p{N}])${it}(?![\\p{L}\\p{N}]))|(?:\\*\\*|["“\`])${it}(?:\\*\\*|["”\`])`, "iu").test(told);
}
/** Whether a finding is of whole sheets that the person was told of by their names, and that no request takes out: they
 *  count on them, whoever made them. */
const isCountedOn = ({ gone = [] }: Finding, dir: string, told: () => string): boolean =>
  gone.length > 0 && gone.every((t) => t.kind === "sheet" && namesSheet(told(), t.same)) && !TAKES_OUT.test(askedIn(dir));

/** What was found of a document against `was`, its copy, less what is gone or worded anew that the session had made.
 *  `told`: what the session has told the person so far, with the answer it would end on. */
export async function lessOwn(all: readonly Finding[], { dir, file, was }: { readonly dir: string; readonly file: string; readonly was: string }, told: () => string, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[]> {
  const kept = new Set(all.filter((f) => isCountedOn(f, dir, told)));
  const found = all.filter((f) => !kept.has(f));
  const less = await lessMade(found, { dir, file, was }, env, limit);
  return all.filter((f) => kept.has(f) || less.includes(f));
}

/** The same for a check that a command asks for: less what this session made in an earlier turn, where the file it is held
 *  against, `old`, is the one that the request found. A whole sheet that goes is named still, as only the end of a turn
 *  knows whether the person was told of it. */
export async function lessMadeBefore(found: readonly Finding[], path: string, old: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[]> {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  const [dir, file] = [id === null ? null : copiesOf(id, env), resolve(path)];
  const was = dir === null ? undefined : keptIn(dir).get(file);
  if (dir === null || was === undefined || !found.some(isOfWhatWas) || !readFileSync(was).equals(old)) return found;
  const less = await lessMade(found, { dir, file, was }, env, limit);
  return found.filter((f) => less.includes(f) || f.gone?.some((t) => t.kind === "sheet") === true);
}

async function lessMade(found: readonly Finding[], { dir, file, was }: { readonly dir: string; readonly file: string; readonly was: string }, env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly Finding[]> {
  if (!found.some(isOfWhatWas)) return found;
  const at = foundAt(dir, file);
  if (!existsSync(at)) return isMade(dir, file) ? found.filter((f) => !isOfWhatWas(f)) : found;
  if (versionAt(at) === versionAt(was)) return found;
  return (await lessPutIn(found, at, was, env, limit).catch(() => null)) ?? found;
}
