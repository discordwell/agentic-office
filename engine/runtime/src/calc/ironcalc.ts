// The one Calculator: IronCalc 0.9.1's WebAssembly build with its xlsx import, in one warm worker started through
// kernel/tools' worker host. A call past its deadline ends the worker and answers deadline, and the next call starts a
// fresh one: an evaluation inside WebAssembly cannot be interrupted from within.
import type {
  CalcOutcome,
  CalcPackage,
  Calculator,
  EngineValue,
} from "@agentic-office/contracts";
import { workerHost, type WorkerHost } from "@agentic-office/tools/worker-host";
import type { EngineJob, EngineReply } from "./engine.ts";

/** One run of the engine, with where its time went. Each split is null when the run did not reach it. */
export interface EngineRun {
  readonly outcome: CalcOutcome;
  readonly loadMs: number | null;
  readonly evaluateMs: number | null;
  readonly readMs: number | null;
}
export interface IronCalc extends Calculator {
  /** Starts the worker, which gets ready beside what this thread does until it has a workbook to be worked out. */
  start(): void;
  /** load: the package is loaded and not evaluated. */
  run(op: "evaluate" | "load", pkg: CalcPackage, deadlineMs: number): Promise<EngineRun>;
  /** Ends the worker; a later call starts another. */
  close(): Promise<void>;
}

const ENGINE = { name: "IronCalc", version: "0.9.1" } as const;
// The JavaScript heap of the worker: the values read back and the export's text. WebAssembly memory is apart.
const HEAP_MB = 1_024;
/** A fresh worker's start and warm-up (engine.ts warm) on a loaded machine. */
const START_MS = 60_000;

/** The worker the engine runs in, started on the first call. */
export function ironCalcHost(): WorkerHost<EngineJob, EngineReply> {
  const wasm = new URL("wasm_bg.wasm", import.meta.resolve("@ironcalc/wasm-xlsx"));
  return workerHost<EngineJob, EngineReply>(new URL("./engine.ts", import.meta.url), {
    keepAlive: true,
    maxOldGenerationSizeMb: HEAP_MB,
    files: [wasm],
  });
}

/** `host`: the worker it runs in; a host may bound each call's deadline further. */
export function ironCalc(host: WorkerHost<EngineJob, EngineReply> = ironCalcHost()): IronCalc {
  // A fresh worker's first job pays the worker's start and the engine's first run, and the host counts both inside the
  // call's deadline: after one call passes its deadline, the next starts cold and can miss too. So a fresh worker is
  // started and warmed under its own deadline, and a call's deadline counts its own work.
  let warm: Promise<unknown> | null = null;
  const warmed = (): Promise<unknown> => (warm ??= host.call({ op: "ping", bytes: new Uint8Array(0), keys: [] }, START_MS));
  const run = async (
    op: Exclude<EngineJob["op"], "ping">,
    pkg: CalcPackage,
    deadlineMs: number,
  ): Promise<EngineRun> => {
    const none = { loadMs: null, evaluateMs: null, readMs: null };
    // A small workbook is worked out before a clock set to nothing goes off.
    if (deadlineMs <= 0) return { outcome: { ok: false, why: "deadline", detail: "no time was left for the engine", ms: 0 }, ...none };
    const keys = pkg.sheets.map((s) => Number(s.key));
    // A warm-up that fails only leaves the call to start the worker itself.
    await warmed();
    const r = await host.call({ op, bytes: pkg.bytes, keys }, deadlineMs);
    if (!r.ok) warm = null;
    if (!r.ok) {
      const detail =
        r.why === "deadline"
          ? `the engine passed its deadline of ${deadlineMs} ms and its worker was ended`
          : "the engine's worker ended: a WebAssembly trap, its memory limit, or an error it threw";
      return {
        outcome: {
          ok: false,
          why: r.why === "deadline" ? "deadline" : "engine_fault",
          detail,
          ms: r.ms,
        },
        ...none,
      };
    }
    const v = r.value;
    if (!v.ok)
      return {
        outcome: { ok: false, why: "load_failed", detail: v.detail, ms: r.ms },
        ...none,
        loadMs: v.loadMs,
      };
    const values: ReadonlyMap<string, EngineValue> = v.values;
    return {
      outcome: {
        ok: true,
        ms: r.ms,
        values,
        unsupported: v.unsupported,
        circular: v.circular,
        spills: v.spills,
      },
      loadMs: v.loadMs,
      evaluateMs: v.evaluateMs,
      readMs: v.readMs,
    };
  };
  return {
    engine: ENGINE,
    // Where it cannot start, the first call says so.
    start: () => void warmed().catch(() => undefined),
    run,
    async evaluate(pkg, deadlineMs) {
      return (await run("evaluate", pkg, deadlineMs)).outcome;
    },
    close: () => host.close(),
  };
}
