// The pages of a file a session made with ao new, shown once before its work is called done where nobody looked at
// them: a person who opens it sees its pages first, and its text files show none. ao new notes that it made the file,
// and the note goes once a drawing of its pages was read. A disk that does not note reads cannot tell: there a drawing
// an earlier command named counts as read. ao close, ao save --close and ao pending hand the drawings over
// (hand-over.ts), made then by the format's own look.
import { existsSync, readdirSync, readFileSync, rmSync, statSync, utimesSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { deckLook } from "./deck/look.ts";
import { LIMIT_VAR, limitOf, type Limit } from "./limit.ts";
import { aoLook } from "./look.ts";
import { drawnOut } from "./scratch-drawn.ts";
import { sessionId } from "./sessions.ts";
import type { Drawings } from "./verbs.ts";
import { xlsxLook } from "./xlsx/look.ts";

/** What the drawing may take of a turn's end or a close, in seconds, and the least of it one is started with. */
const DRAW_S = 25;
const LEAST_MS = 5000;

const MadeSchema = z.strictObject({
  /** The session that made it, null for a command of none. */
  by: z.nullable(z.string()),
  /** Its version while it holds nothing yet; null for one made from other files. */
  empty: z.nullable(z.string()),
});

const noteIn = (p: Paths): string => join(p.state, "made-unseen.json");

/** Notes that ao new made the file, `empty` or from other files. */
export function noteMade(p: Paths, empty: boolean, env: NodeJS.ProcessEnv): void {
  if (!/\.(?:docx|xlsx|pptx)$/iu.test(p.name) || !existsSync(p.state)) return;
  writeJson(noteIn(p), {
    by: sessionId(env["CLAUDE_CODE_SESSION_ID"]),
    empty: empty ? versionAt(p.file) : null,
  });
}

/** From now on the file counts as looked at. */
export const seen = (p: Paths): void => rmSync(noteIn(p), { force: true });

const pngsIn = (dir: string): string[] =>
  existsSync(dir)
    ? readdirSync(dir).flatMap((f) => (f.endsWith(".png") ? [join(dir, f)] : []))
    : [];

/** Whether the disk that holds the folder notes when a file was read. */
function notesReads(p: Paths): boolean {
  const path = join(p.state, "read-noted");
  writeFileSync(path, "read");
  utimesSync(path, 1, 2);
  readFileSync(path);
  const at = statSync(path).atimeMs;
  rmSync(path);
  return at > 2000;
}

const wasRead = (path: string): boolean => {
  const { atimeMs, mtimeMs } = statSync(path);
  return atimeMs > mtimeMs;
};

/** Whether a drawing the commands before named may have been read: one was, or nothing here can tell. */
function maybeRead(p: Paths): boolean {
  try {
    const drawn = [...pngsIn(`${p.file}.pages`), ...drawnOut(p).keys()];
    // One that is gone again was put where the reader keeps its own files, and used.
    return drawn.length > 0 && (drawn.some((path) => !existsSync(path) || wasRead(path)) || !notesReads(p));
  } catch {
    // Drawings ao may not list or open.
    return true;
  }
}

/** Before a command draws the pages anew: the file counts as looked at where a drawing of it was read. */
export function noteRead(p: Paths): void {
  if (existsSync(noteIn(p)) && maybeRead(p)) seen(p);
}

/** The limit of the drawings one command makes for its hand-over, the command's own where that is shorter. */
export const drawLimit = (env: NodeJS.ProcessEnv): Limit =>
  limitOf({ [LIMIT_VAR]: String(Math.min(DRAW_S, limitOf(env).seconds)) });

export interface Unseen {
  /** "pages", or a deck's "slides". */
  readonly unit: string;
  /** The look's answer. */
  readonly text: string;
  readonly drawn: Drawings;
}

/**
 * The pages of a file `session` made and nobody looked at, drawn; null where there is nothing to show: none of its
 * making, looked at, empty yet, or not drawn in time by the LibreOffice here. Once: from now on it counts as seen.
 */
export async function unseenPages(
  p: Paths,
  session: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Unseen | null> {
  const note = readJson(noteIn(p), MadeSchema);
  if (note === null || note.by !== session || versionAt(p.file) === note.empty) return null;
  // A person's own program is never opened unasked.
  if (limit.left() < LEAST_MS || aoHost().converter(env, limit) === null) return null;
  seen(p);
  const deck = /\.pptx$/iu.test(p.name);
  const look = deck
    ? await deckLook(p.file, null, env, limit)
    : /\.xlsx$/iu.test(p.name)
      ? await xlsxLook(p.file, null, env, {}, limit)
      : await aoLook(p.file, null, env, undefined, limit);
  return look.drawn === undefined || look.drawn.paths.length === 0
    ? null
    : { unit: deck ? "slides" : "pages", text: look.text, drawn: look.drawn };
}
