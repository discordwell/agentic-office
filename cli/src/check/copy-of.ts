// A document as it was when a session's request came, by the copy the plugin's hooks keep of it until the session
// ends (plugin/hooks/start.sh, which says what stands where): what ao check holds it against, and ao look goes by,
// where the document has no folder.
import { appendFileSync, copyFileSync, existsSync, linkSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync } from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { z } from "zod";
import { pathsOf, readJson, type Paths } from "@agentic-office/host/state";
import { aoFolders } from "../../build/assets.ts";
import { sessionId } from "../sessions.ts";
import { kindOf } from "./kinds.ts";
import { holdsMore, madeFrom, Reader } from "./made-from.ts";
import type { FileKind } from "@agentic-office/service/ao/found";

/** The folder in a session's own that holds what a look after its last turn goes by, laid out as that one is: the next
 *  request makes its copies while the look still works (plugin/hooks/stop.sh). */
const LOOK = "look";
const LOOK_VAR = "AO_LOOK_AFTER";
/** What a look after a turn, and each check it starts, runs with. */
export const afterTurn = (env: NodeJS.ProcessEnv): NodeJS.ProcessEnv => ({ ...env, [LOOK_VAR]: "yes" });

/** The session's folder of copies, whole: none while they are made, or after a hook that was cut off. */
export function copiesOf(id: string, env: NodeJS.ProcessEnv): string | null {
  const last = env[LOOK_VAR] === undefined ? "." : LOOK;
  return aoFolders(env).map((d) => join(d, "copies", id, last)).find((d) => existsSync(join(d, "at")) && !existsSync(join(d, "busy"))) ?? null;
}

/** Puts the copy `from` at `to` as well. No copy is ever written over, so both are one file where the disk can. */
export function putLink(from: string, to: string): void {
  mkdirSync(dirname(to), { recursive: true });
  rmSync(to, { force: true });
  try {
    linkSync(from, to);
  } catch {
    copyFileSync(from, to);
  }
}

export const linesIn = (path: string): string[] => (existsSync(path) ? readFileSync(path, "utf8").split("\n").filter((l) => l !== "") : []);

/** This session's own; null where none are kept. */
export function ownCopies(env: NodeJS.ProcessEnv): string | null {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  return id === null ? null : copiesOf(id, env);
}

/** The file as it was when this session's request came; null where no copy of it is kept. */
export function copyBytes({ file }: Paths, env: NodeJS.ProcessEnv): Uint8Array | null {
  const dir = ownCopies(env);
  const at = dir === null ? undefined : [file, resolve(file)].map((f) => join(dir, "was", f)).find((f) => existsSync(f));
  return at === undefined ? null : new Uint8Array(readFileSync(at));
}

/** Whether `old` is the file as this request found it and an earlier turn of the session had changed it: what was wrong in it then, a check against it does not name. */
export function asTurnLeft(p: Paths, old: Uint8Array, env: NodeJS.ProcessEnv): boolean {
  const dir = ownCopies(env);
  if (dir === null) return false;
  const worked = linesIn(join(dir, "worked"));
  const came = [p.file, resolve(p.file)].some((f) => worked.includes(f)) ? copyBytes(p, env) : null;
  return came !== null && Buffer.from(came).equals(old);
}

/** What the end of a turn said of a document (copies.ts): at the request `at`, by the finding's key; and in the session, by its words. */
interface Told {
  readonly version: string;
  readonly at: number;
  readonly said: string[];
  readonly lines: string[];
}
/** The same of each document, by its path. */
export const SaidSchema: z.ZodType<Record<string, Told>> = z.record(z.string(), z.strictObject({ version: z.string(), at: z.number(), said: z.array(z.string()), lines: z.array(z.string()) }));

/** Whether the end of a turn of this session named anything in the file. */
export function wasTold(p: Paths, env: NodeJS.ProcessEnv): boolean {
  const dir = ownCopies(env);
  const said = dir === null ? null : readJson(join(dir, "said.json"), SaidSchema);
  return [p.file, resolve(p.file)].some((f) => (said?.[f]?.lines.length ?? 0) > 0);
}

/** Every copy in the session's folder, by the path of the document it is of; none where the request found no document. */
export function keptIn(dir: string): Map<string, string> {
  const was = join(dir, "was");
  const all = existsSync(was) ? readdirSync(was, { recursive: true, withFileTypes: true }) : [];
  return new Map(all.filter((e) => e.isFile()).map((e) => join(e.parentPath, e.name)).map((at) => [at.slice(was.length), at]));
}

/** A plain file that a person writes figures in, and the most one of them holds. */
const NOTE = /\.(?:csv|tsv|txt|md|eml|json)$/iu;
const NOTE_BYTES = 1_000_000;

/** Every document that was there when this session's request came, by its path, with the copy that is kept of it. */
export function givenHere(env: NodeJS.ProcessEnv): Map<string, string> {
  const dir = ownCopies(env);
  return dir === null ? new Map() : keptIn(dir);
}

/** The plain files of the folders a session works in that were there when its request came: no copy is kept of these. */
export function notesHere(env: NodeJS.ProcessEnv): string[] {
  const dir = ownCopies(env);
  if (dir === null) return [];
  const came = statSync(join(dir, "at")).mtimeMs;
  return linesIn(join(dir, "in")).flatMap((folder) => {
    const files = statSync(folder, { throwIfNoEntry: false })?.isDirectory() === true ? readdirSync(folder, { withFileTypes: true }) : [];
    return files.filter((e) => e.isFile() && NOTE.test(e.name)).map((e) => join(folder, e.name)).filter((at) => statSync(at).mtimeMs <= came && statSync(at).size <= NOTE_BYTES);
  });
}

export interface Copy {
  readonly path: string;
  /** The document it is of. */
  readonly was: string;
}

/** Others of its kind among which those put into a document that was there are looked for: each is read whole. */
const OTHERS = 10;

/** The documents of a kind that lay there when this session's request came, as they were, the first of many. */
export const givenLike = (kind: FileKind, env: NodeJS.ProcessEnv): readonly string[] =>
  [...givenHere(env)].flatMap(([was, at]) => (kindOf(was) === kind ? [at] : [])).slice(0, OTHERS);

/** The copies to hold a document against: its own, with those of the documents joined into it, or for a new one those of
 *  the documents it was made from, as `sources` finds them. */
export async function copiesIn(kept: ReadonlyMap<string, string>, file: string, reader: Reader, sources: typeof madeFrom = madeFrom): Promise<readonly Copy[]> {
  const own = kept.get(file);
  const like = [...kept].filter(([was]) => kindOf(was) === kindOf(file));
  const alone = own !== undefined && (like.length === 1 || like.length > OTHERS + 1 || !(await holdsMore(file, own, reader)));
  const from = alone ? [] : await sources(file, like.map(([, at]) => at), reader);
  const copies = from.map((path) => ({ path, was: like.find(([, at]) => at === path)?.[0] ?? path }));
  if (own === undefined) return copies;
  const itself = { path: own, was: file };
  return copies.some((c) => c.path === own) ? [itself, ...copies.filter((c) => c.path !== own)] : [itself];
}

/** What an answer calls a document's own copy. */
export const AS_IT_CAME = "the file as it was when this request came";

/** Those copies in this session's folder, and what an answer calls each; none too for a document that stands as it came,
 *  or that was there and not copied. */
export async function copiesFor(path: string, env: NodeJS.ProcessEnv): Promise<readonly { readonly path: string; readonly said: string; readonly source: boolean }[]> {
  const [file, dir] = [resolve(path), ownCopies(env)];
  if (dir === null || linesIn(join(dir, "left")).includes(file)) return [];
  const reader = new Reader(env);
  const copies = await copiesIn(keptIn(dir), file, reader).finally(() => reader.close());
  if (copies.some((c) => readFileSync(c.path).equals(readFileSync(file)))) return [];
  return copies.map((c) => ({ path: c.path, said: c.was === file ? AS_IT_CAME : basename(c.was), source: c.was !== file }));
}

/** The answer of a look at `file`. Pages it was first to draw beside a document with no folder, which no close takes
 *  away, are noted for the turn's end, which does (plugin/hooks/stop.sh). */
export async function besideNoted<T>(file: string, env: NodeJS.ProcessEnv, look: () => Promise<T>): Promise<T> {
  const p = pathsOf(file);
  const pages = `${p.file}.pages`;
  const dir = existsSync(pages) ? null : ownCopies(env);
  const answer = await look();
  if (dir !== null && existsSync(pages) && !existsSync(p.folder)) appendFileSync(join(dir, "drawn"), `${p.file}\n`);
  return answer;
}
