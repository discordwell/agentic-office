// A document as it was when a session's request came, by the copy the plugin's second form keeps of it until the session
// ends (plugin-check/hooks/start.sh, which says what stands where): what ao check holds it against, and ao look goes by,
// where the document has no folder.
import { appendFileSync, existsSync, readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { aoFolders } from "../../build/assets.ts";
import { sessionId } from "../sessions.ts";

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
