// A document as it was when a session's request came, by the copy the plugin's second form keeps of it until the session
// ends (plugin-check/hooks/start.sh, which says what stands where): what ao check holds it against, and ao look goes by,
// where the document has no folder.
import { appendFileSync, existsSync, readdirSync, readFileSync } from "node:fs";
import { basename, join, resolve } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { aoFolders } from "../../build/assets.ts";
import { sessionId } from "../sessions.ts";
import { kindOf } from "./kinds.ts";
import { madeFrom } from "./made-from.ts";

/** The session's folder of copies, whole: none while they are made, or after a hook that was cut off. */
export function copiesOf(id: string, env: NodeJS.ProcessEnv): string | null {
  return aoFolders(env).map((d) => join(d, "copies", id)).find((d) => existsSync(join(d, "at")) && !existsSync(join(d, "busy"))) ?? null;
}

export const linesIn = (path: string): string[] => (existsSync(path) ? readFileSync(path, "utf8").split("\n").filter((l) => l !== "") : []);

/** This session's own; null where none are kept. */
function ownCopies(env: NodeJS.ProcessEnv): string | null {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  return id === null ? null : copiesOf(id, env);
}

/** The file as it was when this session's request came; null where no copy of it is kept. */
export function copyBytes({ file }: Paths, env: NodeJS.ProcessEnv): Uint8Array | null {
  const dir = ownCopies(env);
  const at = dir === null ? undefined : [file, resolve(file)].map((f) => join(dir, "was", f)).find((f) => existsSync(f));
  return at === undefined ? null : new Uint8Array(readFileSync(at));
}

/** Every copy in the session's folder, by the path of the document it is of; none where the request found no document. */
export function keptIn(dir: string): Map<string, string> {
  const was = join(dir, "was");
  const all = existsSync(was) ? readdirSync(was, { recursive: true, withFileTypes: true }) : [];
  return new Map(all.filter((e) => e.isFile()).map((e) => join(e.parentPath, e.name)).map((at) => [at.slice(was.length), at]));
}

export interface Copy {
  readonly path: string;
  /** The document it is of. */
  readonly was: string;
}

/** The copy to hold a document against: its own, or for a new one that of the document it was made from; null for neither. */
export async function copyIn(kept: ReadonlyMap<string, string>, file: string, env: NodeJS.ProcessEnv): Promise<Copy | null> {
  const own = kept.get(file);
  if (own !== undefined) return { path: own, was: file };
  const like = [...kept].filter(([was]) => kindOf(was) === kindOf(file));
  const path = await madeFrom(file, like.map(([, at]) => at), env);
  return path === null ? null : { path, was: like.find(([, at]) => at === path)?.[0] ?? path };
}

/** What an answer calls a document's own copy. */
export const AS_IT_CAME = "the file as it was when this request came";

/** That copy in this session's folder, and what an answer calls it; null too for a document that stands as it came, or
 *  that was there and not copied. */
export async function copyFor(path: string, env: NodeJS.ProcessEnv): Promise<{ readonly path: string; readonly said: string } | null> {
  const [file, dir] = [resolve(path), ownCopies(env)];
  if (dir === null || linesIn(join(dir, "left")).includes(file)) return null;
  const copy = await copyIn(keptIn(dir), file, env);
  if (copy === null || readFileSync(copy.path).equals(readFileSync(file))) return null;
  return { path: copy.path, said: copy.was === file ? AS_IT_CAME : basename(copy.was) };
}

/** The answer of a look at `file`. Pages it was first to draw beside a document with no folder, which no close takes
 *  away, are noted for the turn's end, which does (plugin-check/hooks/stop.sh). */
export async function besideNoted<T>(file: string, env: NodeJS.ProcessEnv, look: () => Promise<T>): Promise<T> {
  const p = pathsOf(file);
  const pages = `${p.file}.pages`;
  const dir = existsSync(pages) ? null : ownCopies(env);
  const answer = await look();
  if (dir !== null && existsSync(pages) && !existsSync(p.folder)) appendFileSync(join(dir, "drawn"), `${p.file}\n`);
  return answer;
}
