// The one worker mechanism: a module run in a worker thread, kept warm between calls, each call under a deadline. Past
// the deadline the worker is ended, since code inside the worker, WebAssembly included, cannot be interrupted from
// within; the next call starts a fresh one. Every worker starts here: a caller hands its module's URL and the files
// it needs, and its module serves itself with serveWorker.
import { Worker } from "node:worker_threads";
import type { BootData, Reply, Request } from "./protocol.ts";

export type { WorkerModule } from "./protocol.ts";
export { serveWorker } from "./serve.ts";

export type WorkerCall<O> =
  | { readonly ok: true; readonly value: O; readonly ms: number }
  | { readonly ok: false; readonly why: "deadline" | "crashed"; readonly ms: number };
export interface WorkerHost<I, O> {
  /** Calls wait their turn; the deadline counts from the call's own start, a fresh worker's start included. */
  call(input: I, deadlineMs: number): Promise<WorkerCall<O>>;
  /** Ends the worker. A later call starts another. */
  close(): Promise<void>;
}
export interface WorkerHostOptions {
  /** false: a worker serves one call and ends. */
  readonly keepAlive: boolean;
  readonly maxOldGenerationSizeMb: number;
  /** Files read for the module before its first call and handed to its start(), in this order. */
  readonly files?: readonly URL[];
}

interface Live {
  readonly worker: Worker;
  readonly ready: Promise<boolean>;
  gone: boolean;
}

function start(moduleUrl: URL, opts: WorkerHostOptions): Live {
  const workerData: BootData = { files: (opts.files ?? []).map((f) => f.href) };
  const worker = new Worker(moduleUrl, {
    workerData,
    resourceLimits: { maxOldGenerationSizeMb: opts.maxOldGenerationSizeMb },
  });
  worker.unref();
  const live: Live = {
    worker,
    gone: false,
    ready: new Promise((resolve) => {
      const done = (ok: boolean): void => {
        worker.off("message", onMessage);
        resolve(ok);
      };
      const onMessage = (m: Reply): void => {
        if (m.kind === "ready") done(true);
      };
      worker.on("message", onMessage);
      worker.once("error", () => done(false));
      worker.once("exit", () => done(false));
    }),
  };
  worker.once("exit", () => {
    live.gone = true;
  });
  // A worker's error is answered through the call that was running; with no listener it would end the process.
  worker.on("error", () => undefined);
  return live;
}

/** The reply to request id, or how the worker ended without one. */
function replyTo<O>(live: Live, id: number): Promise<WorkerCall<O> | "threw" | "ended"> {
  return new Promise((resolve) => {
    const settle = (r: WorkerCall<O> | "threw" | "ended"): void => {
      live.worker.off("message", onMessage).off("exit", onEnd).off("error", onEnd);
      resolve(r);
    };
    const onMessage = (m: Reply): void => {
      if (m.kind === "done" && m.id === id) settle({ ok: true, value: m.value as O, ms: 0 });
      else if (m.kind === "threw" && m.id === id) settle("threw");
    };
    const onEnd = (): void => settle("ended");
    live.worker.on("message", onMessage).once("exit", onEnd).once("error", onEnd);
  });
}

export function workerHost<I, O>(moduleUrl: URL, opts: WorkerHostOptions): WorkerHost<I, O> {
  let live: Live | null = null;
  let next = 0;
  let queue: Promise<unknown> = Promise.resolve();
  const end = async (l: Live): Promise<void> => {
    if (live === l) live = null;
    l.gone = true;
    await l.worker.terminate();
  };
  const once = async (input: I, deadlineMs: number): Promise<WorkerCall<O>> => {
    const started = performance.now();
    const elapsed = (): number => Math.round(performance.now() - started);
    if (live === null || live.gone) live = start(moduleUrl, opts);
    const l = live;
    l.worker.ref();
    let timer: ReturnType<typeof setTimeout> | undefined;
    const deadline = new Promise<"deadline">((resolve) => {
      timer = setTimeout(() => resolve("deadline"), Math.max(0, deadlineMs));
    });
    try {
      const run = async (): Promise<WorkerCall<O> | "threw" | "ended"> => {
        if (!(await l.ready)) return "ended";
        const id = ++next;
        const reply = replyTo<O>(l, id);
        const request: Request = { id, input };
        l.worker.postMessage(request);
        return reply;
      };
      const r = await Promise.race([run(), deadline]);
      if (r === "deadline" || r === "threw" || r === "ended") {
        await end(l);
        return { ok: false, why: r === "deadline" ? "deadline" : "crashed", ms: elapsed() };
      }
      if (!opts.keepAlive) await end(l);
      return { ...r, ms: elapsed() };
    } finally {
      clearTimeout(timer);
      if (!l.gone) l.worker.unref();
    }
  };
  return {
    call(input, deadlineMs) {
      const answer = queue.then(() => once(input, deadlineMs));
      queue = answer.catch(() => undefined);
      return answer;
    },
    async close() {
      await queue;
      if (live !== null) await end(live);
    },
  };
}
