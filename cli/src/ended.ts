// A call that writes a file (a save or an undo, from the command line or ao mcp) is marked in the file's state folder
// while it runs, so ao pending names it while its process lives. When a kill ends ao mcp during one (it installs no
// signal handler, and a file is written by a rename, so it is whole either way), the next call says whether it wrote.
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

/** The call that writes `file` in another process now, its name and process; null when none runs. */
export function writingNow(file: string): { readonly call: string; readonly pid: number } | null {
  const mark = markOf(file);
  const m = existsSync(mark) ? readJson(mark, MarkSchema) : null;
  return m !== null && m.pid !== process.pid && alive(m.pid) ? { call: m.call, pid: m.pid } : null;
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
