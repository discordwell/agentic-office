// What a command says where this user may not read or write a document, its folder, or the folder both stand in: one
// line that names it and says what to do, in place of the system's error with its stack.
import { accessSync, constants, existsSync, statSync } from "node:fs";
import { basename, dirname } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { within } from "./shell-folder.ts";
import type { Said } from "./verbs.ts";

const BARRED: ReadonlySet<unknown> = new Set(["EACCES", "EPERM"]);

/** The path a system error says this user has no right to; null for any other error. */
export function barredAt(error: unknown): string | null {
  if (!(error instanceof Error) || !("code" in error) || !BARRED.has(error.code)) return null;
  return "path" in error && typeof error.path === "string" ? error.path : null;
}

/** Whether another user owns `path`, who alone may give the right to it; Windows names no owner. */
function anothers(path: string): boolean {
  const me = process.getuid?.();
  return me !== undefined && statSync(path, { throwIfNoEntry: false })?.uid !== me;
}

/** The answer for `path`, barred to this user, in a command on `file`; null where it is nothing of the file's. */
function barred(verb: string, file: string, path: string): Said | null {
  const p = pathsOf(file);
  const said = (text: string): Said => ({ exit: 2, text: `ao: ${text}` });
  const again = `then ao ${verb} "${p.name}" again`;
  const copy = `copy ${p.name} to a folder of your own and ao open it there`;
  const own = path === p.file ? p.file : within(p.folder, path) && existsSync(p.folder) ? p.folder : null;
  if (own !== null) {
    const what = own === p.file ? own : `${own}/`;
    if (anothers(own)) return said(`${what} is another user's, and you may not read or write it. Ask them for the right to it, or ${copy}.`);
    return said(`you may not read or write ${what}. Run chmod ${own === p.file ? "u+rw" : "-R u+rwX"} "${own}", ${again}.`);
  }
  if (!within(p.folder, path) && !(dirname(path) === dirname(p.file) && basename(path).includes(p.name))) return null;
  return said(`you may not write in ${dirname(p.file)}/, the folder ${p.name} is in: ${copy}.`);
}

/** Stops a command where the file's folder, or its hidden one, may not be read: what each holds would count as none. */
function askRead(p: Paths): void {
  for (const dir of [p.folder, p.state]) if (existsSync(dir)) accessSync(dir, constants.R_OK | constants.X_OK);
}

/**
 * `work` of a command on `file`, its error answered where what stopped it is a right this user has not got. A look
 * draws the file, and does without the folder where it can.
 */
export async function withAccess(verb: string, file: string, work: () => Promise<Said>): Promise<Said> {
  try {
    if (verb !== "look") askRead(pathsOf(file));
    return await work();
  } catch (error) {
    const path = barredAt(error);
    const said = path === null ? null : barred(verb, file, path);
    if (said === null) throw error;
    return said;
  }
}
