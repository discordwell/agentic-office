// A call of ao mcp that writes a file, when a kill ends the server during it. ao mcp installs no signal handler, so a
// kill ends it at once, and a file is written by a rename, so it is whole either way. The call is marked in the file's
// state folder while it runs; the next call on the file says whether it wrote the file.
import { existsSync, rmSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { alive } from "./going.ts";
import { pathsOf, readJson, writeAtomic } from "@agentic-office/host/state";

const MarkSchema = z.strictObject({ pid: z.number().int(), call: z.string(), version: z.string() });
const markOf = (file: string): string => join(pathsOf(file).state, "call.json");

/** `work`, marked as the call `call` on `file` while it runs; unmarked when the file has no state folder yet. */
export async function marked<T>(file: string, call: string, work: () => Promise<T>): Promise<T> {
  const p = pathsOf(file);
  if (!existsSync(p.state) || !existsSync(p.file)) return work();
  const mark = markOf(file);
  const version = versionAt(p.file);
  writeAtomic(mark, `${JSON.stringify({ pid: process.pid, call, version })}\n`);
  try {
    return await work();
  } finally {
    rmSync(mark, { force: true });
  }
}

/** What became of the call a server that a kill ended left marked on `file`, said once; null when there is none. */
export function endedCall(file: string): string | null {
  const mark = markOf(file);
  const m = existsSync(mark) ? readJson(mark, MarkSchema) : null;
  if (m === null || m.pid === process.pid || alive(m.pid)) return null;
  rmSync(mark, { force: true });
  const p = pathsOf(file);
  const wrote = existsSync(p.file) && versionAt(p.file) !== m.version;
  return wrote
    ? `ao was ended during its ${m.call} of ${p.name}, after that call wrote the file: the file holds what it wrote.`
    : `ao was ended during its ${m.call} of ${p.name}, before that call wrote anything: the file is as it was.`;
}
