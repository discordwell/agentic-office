// A call that writes a file (a save or an undo, from the command line or ao mcp) is marked in the file's state folder
// while it runs, so ao pending names it while it runs. The mark names a socket the call's process listens on: the
// kernel closes it when that process ends in any way, a kill included, so a mark proves a live call only while its
// socket answers, never by a process number another process may hold by then. A mark whose socket does not answer is
// stale: the next call on the file clears it and says whether the ended call wrote the file (it is written by a
// rename, so it is whole either way).
import { randomBytes } from "node:crypto";
import { existsSync, renameSync, rmSync } from "node:fs";
import { connect, createServer } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import { pathsOf, readJson, writeAtomic } from "@agentic-office/host/state";

// A mark written before marks named a socket has no lock: no call can prove it lives, so it is stale.
const MarkSchema = z.strictObject({
  pid: z.number().int(),
  call: z.string(),
  version: z.string(),
  lock: z.string().optional(),
});
type Mark = z.infer<typeof MarkSchema>;
const markOf = (file: string): string => join(pathsOf(file).state, "call.json");
/** A stale mark ao pending cleared, kept until a call on the file says what became of its call. */
const endedOf = (file: string): string => join(pathsOf(file).state, "ended.json");
/** How long an answer from a mark's socket is waited for: a socket that takes no more calls is held. */
const ASK_MS = 2000;

/** A socket path short enough for every system's limit (104 bytes on macOS), in the temporary folder. */
function socketPath(): string {
  const name = `ao-${process.pid}-${randomBytes(6).toString("hex")}`;
  if (process.platform === "win32") return `\\\\.\\pipe\\${name}`;
  const dir = join(tmpdir(), `${name}.sock`).length < 100 ? tmpdir() : "/tmp";
  return join(dir, `${name}.sock`);
}

/** A socket this process listens on until `close`. */
async function listening(): Promise<{ readonly path: string; close(): void }> {
  const path = socketPath();
  const server = createServer((s) => s.destroy());
  await new Promise<void>((done, fail) => {
    server.once("error", fail);
    server.listen(path, done);
  });
  server.unref();
  return {
    path,
    close: () => {
      server.close();
      if (process.platform !== "win32") rmSync(path, { force: true });
    },
  };
}

/** Whether a process listens on the mark's socket now. A connection the kernel queues answers, however busy it is. */
function held(m: Mark): Promise<boolean> {
  const lock = m.lock;
  if (lock === undefined) return Promise.resolve(false);
  return new Promise((done) => {
    const s = connect(lock);
    const end = (live: boolean): void => {
      s.destroy();
      done(live);
    };
    s.once("connect", () => end(true));
    s.once("error", (e: NodeJS.ErrnoException) => end(e.code === "EAGAIN"));
    s.setTimeout(ASK_MS, () => end(true));
  });
}

/** The mark at `path`. One that does not parse, as a crash can leave it, proves no call: it is removed. */
function markIn(path: string): Mark | null {
  try {
    return existsSync(path) ? readJson(path, MarkSchema) : null;
  } catch {
    rmSync(path, { force: true });
    return null;
  }
}

/** Whether `mark` holds the mark `m` still: a call that started since `m` was read writes its own. */
const still = (mark: string, m: Mark): boolean => {
  const again = markIn(mark);
  return again !== null && again.pid === m.pid && again.lock === m.lock;
};

/** `work`, marked as the call `call` on `file` while it runs; unmarked when the file has no state folder yet. */
export async function marked<T>(file: string, call: string, work: () => Promise<T>): Promise<T> {
  const p = pathsOf(file);
  if (!existsSync(p.state) || !existsSync(p.file)) return work();
  const mark = markOf(file);
  const version = versionAt(p.file);
  // A socket that cannot be made (a sandbox may refuse one) leaves a mark no call can prove: it holds no stop.
  const lock = await listening().catch(() => null);
  const proof = lock === null ? {} : { lock: lock.path };
  writeAtomic(mark, `${JSON.stringify({ pid: process.pid, call, version, ...proof })}\n`);
  try {
    return await work();
  } finally {
    rmSync(mark, { force: true });
    lock?.close();
  }
}

/** The call that writes `file` now, its name and process; null when none runs. A stale mark is cleared, kept ended. */
export async function writingNow(
  file: string,
): Promise<{ readonly call: string; readonly pid: number } | null> {
  const mark = markOf(file);
  const m = markIn(mark);
  if (m === null) return null;
  if (await held(m)) return { call: m.call, pid: m.pid };
  try {
    if (still(mark, m)) renameSync(mark, endedOf(file));
  } catch {
    // Another call cleared it since.
  }
  return null;
}

/**
 * The call that ended with its mark still there (a kill) and whether it wrote the file, read once: the mark is cleared.
 * null when there is none.
 */
export async function endedMark(
  file: string,
): Promise<{ readonly call: string; readonly wrote: boolean } | null> {
  const mark = markOf(file);
  const now = markIn(mark);
  const stale = now !== null && !(await held(now)) && still(mark, now) ? now : null;
  const m = stale ?? markIn(endedOf(file));
  if (m === null) return null;
  rmSync(m === stale ? mark : endedOf(file), { force: true });
  if (m.lock !== undefined && process.platform !== "win32") rmSync(m.lock, { force: true });
  const p = pathsOf(file);
  return { call: m.call, wrote: existsSync(p.file) && versionAt(p.file) !== m.version };
}

/** What became of a call that ended with its mark still there (a kill), said once; null when there is none. */
export async function endedCall(file: string): Promise<string | null> {
  const m = await endedMark(file);
  if (m === null) return null;
  const name = pathsOf(file).name;
  return m.wrote
    ? `ao was ended during its ${m.call} of ${name}, after that call wrote the file: the file holds what it wrote.`
    : `ao was ended during its ${m.call} of ${name}, before that call wrote anything: the file is as it was.`;
}
