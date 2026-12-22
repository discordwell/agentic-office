// The documents each Claude Code session worked on, so its Stop hook asks about those alone. Claude Code exports the
// session's id to every command as CLAUDE_CODE_SESSION_ID and gives it to the Stop hook as session_id. ao open, new,
// save and undo add their file to that session's record in ao's folder, where it stays once closed (dates-given.ts reads
// it); a command with no session (ao run by hand) records nothing, and so holds no session. The hook reads the record
// itself, a path a line, and starts no ao while none of its files has a folder (plugin/hooks/stop.sh).
import { appendFileSync, existsSync, mkdirSync, readFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { aoData, aoFolders } from "../build/assets.ts";

/** A session id as Claude Code writes one; anything else names no record. */
const ID = /^[A-Za-z0-9_-]{1,128}$/u;

/** `id` when it can name a session's record, else null. */
export const sessionId = (id: string | undefined): string | null =>
  id !== undefined && ID.test(id) ? id : null;

const recordIn = (dir: string, id: string): string => join(dir, "sessions", `${id}.txt`);

/** A file of ao's own beside session `id`'s record, by what `name` says it holds. */
export const besideRecord = (id: string, name: string, env: NodeJS.ProcessEnv): string => join(aoData(env), "sessions", `${id}.${name}`);

const filesIn = (path: string): string[] =>
  existsSync(path)
    ? readFileSync(path, "utf8")
        .split("\n")
        .filter((l) => l !== "")
    : [];

/** Adds `file` to the record of the command's session, if it has one. A record that cannot be written is passed by. */
export function noteSession(file: string, env: NodeJS.ProcessEnv): void {
  const id = sessionId(env["CLAUDE_CODE_SESSION_ID"]);
  if (id === null) return;
  try {
    const path = recordIn(aoData(env), id);
    const abs = resolve(file);
    if (filesIn(path).includes(abs)) return;
    mkdirSync(dirname(path), { recursive: true });
    appendFileSync(path, `${abs}\n`);
  } catch {
    // No folder of ao's can be written: the session's stop is not held for this file.
  }
}

/** The files session `id` worked on, from its record in each of ao's folders, since a command's choice can differ. */
export function sessionFiles(id: string, env: NodeJS.ProcessEnv): string[] {
  return [...new Set(aoFolders(env).flatMap((d) => filesIn(recordIn(d, id))))].sort();
}
