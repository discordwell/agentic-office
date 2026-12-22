// One limit for an ao call: every call answers within AO_LIMIT_S seconds of its start, 90 unless its host sets it, so
// a client's 120 s shell never moves it to the background. A save writes its file and lays its folder out first; only
// drawing stops at the limit, and the answer names what it did not draw with the command that draws it. A LibreOffice
// that does nothing is given up long before (host/at-work.ts), and the answer says that it does not answer.
import { AsyncLocalStorage } from "node:async_hooks";
import { noAnswerIn } from "@agentic-office/host/soffice";
import type { WorkerCall, WorkerHost } from "@agentic-office/tools/worker-host";

export const LIMIT_VAR = "AO_LIMIT_S";
const DEFAULT_S = 90;

export interface Limit {
  readonly seconds: number;
  /** Whole milliseconds left, never below 0. */
  left(): number;
}

/** `start`: performance.now() when the call began; the command line passes 0, the process's own start. */
export function limitOf(env: NodeJS.ProcessEnv, start: number = performance.now()): Limit {
  const asked = Number(env[LIMIT_VAR]);
  const seconds = Number.isFinite(asked) && asked > 0 ? asked : DEFAULT_S;
  const end = start + seconds * 1000;
  return { seconds, left: () => Math.max(0, Math.floor(end - performance.now())) };
}

export const LATE: unique symbol = Symbol("past the limit");

/** The limit of the work a call races against it (beforeLimit), seen by the engine calls that work makes. */
const racing = new AsyncLocalStorage<Limit>();

/** Work a call left running when the limit cut it, until it ends. */
const behind = new Set<Promise<void>>();

/** Runs `work` as work raced against `limit`: each engine call it makes ends by the limit (limitedHost). */
export const underLimit = <T>(limit: Limit, work: () => Promise<T>): Promise<T> =>
  racing.run(limit, work);

/**
 * The work's value, or LATE when the limit comes first. Work left behind ends by the limit: its conversion is killed
 * then (look.ts), and each call of its engines has at most the time left (limitedHost). `ao mcp` answers once it ended
 * (settled), so nothing a call started runs after its answer.
 */
export async function beforeLimit<T>(
  work: () => Promise<T>,
  limit: Limit,
): Promise<T | typeof LATE> {
  let timer: NodeJS.Timeout | undefined;
  const late = new Promise<typeof LATE>((resolve) => {
    timer = setTimeout(() => resolve(LATE), limit.left());
  });
  const running = underLimit(limit, work);
  const ends = running.then(
    () => undefined,
    () => undefined,
  );
  try {
    const r = await Promise.race([running, late]);
    if (r === LATE) {
      behind.add(ends);
      void ends.then(() => behind.delete(ends));
    }
    return r;
  } finally {
    clearTimeout(timer);
  }
}

/** Waits until no work a cut call left is running. */
export async function settled(): Promise<void> {
  while (behind.size > 0) await Promise.all(behind);
}

/**
 * A worker host whose calls made by work raced against a call's limit end by it: such a call's deadline is at most
 * the time left, past which the host ends the worker, and with no time left it answers deadline and starts no worker.
 * Every other call keeps its deadline: a save's own checks are never cut.
 */
export function limitedHost<I, O>(host: WorkerHost<I, O>): WorkerHost<I, O> {
  return {
    call(input, deadlineMs) {
      const limit = racing.getStore();
      if (limit === undefined) return host.call(input, deadlineMs);
      const ms = Math.min(deadlineMs, limit.left());
      const none: WorkerCall<O> = { ok: false, why: "deadline", ms: 0 };
      return ms <= 0 ? Promise.resolve(none) : host.call(input, ms);
    },
    close: () => host.close(),
  };
}

/** Page numbers as a look's --pages takes them: 3-6,9. */
export function spans(pages: readonly number[]): string {
  const out: string[] = [];
  const sorted = [...new Set(pages)].sort((a, b) => a - b);
  for (let i = 0; i < sorted.length;) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1] === (sorted[j] ?? 0) + 1) j++;
    out.push(i === j ? String(sorted[i]) : `${sorted[i]}-${sorted[j]}`);
    i = j + 1;
  }
  return out.join(",");
}

/** Why LibreOffice did not "draw it" or "convert it" in a call: it does not answer, or the call's time was over. */
export const notDone = (limit: Limit, what: string): string =>
  noAnswerIn(limit) ?? `LibreOffice did not ${what} within ao's ${limit.seconds} s`;

/** The line of a save whose file's pages were asked for and not laid out in the call; none with time left and an answer. */
export function notLaidOut(file: string, limit: Limit): string[] {
  const why = noAnswerIn(limit);
  if (why === null && limit.left() > 0) return [];
  const look = why === null ? `AO_LIMIT_S=${limit.seconds * 5} ao look "${file}" draws them` : `ao look "${file}" draws them once it does`;
  return [`The file is saved, but its pages were not laid out, so nothing is said of them: ${notDone(limit, "lay them out")}. ${look}.`];
}

/** The first line of a look that drew nothing before its limit. */
export function noneDrawn(unit: "page" | "slide", name: string, limit: Limit): string {
  const why = noAnswerIn(limit);
  return `No ${unit} of ${name} was drawn${why === null ? ` within ao's ${limit.seconds} s` : `: ${why}`}.`;
}

/** What a look did not draw before its limit, with the one command that draws it. */
export function undrawn(
  unit: "page" | "slide",
  pages: readonly number[],
  file: string,
  limit: Limit,
  inOffice = false,
): string {
  const [late, then] = noAnswerIn(limit) === null ? [" in time", ""] : ["", " once LibreOffice answers"];
  return `Not drawn${late}: ${unit}s ${spans(pages)}. ao look "${file}"${inOffice ? " --in office" : ""} --pages ${spans(pages)} draws them${then}.`;
}
