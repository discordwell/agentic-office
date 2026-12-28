// IronCalc's side of the Calculator, the module the worker host runs: it compiles
// @ironcalc/wasm-xlsx's WebAssembly once per worker, loads each calculation package through the build's own xlsx
// import, evaluates it, and reads the values back from the build's own export.
import type { Area } from "@agentic-office/types";
import type { EngineValue } from "@agentic-office/contracts";
import { serveWorker } from "@agentic-office/tools/worker-host";
import { initSync, Model } from "@ironcalc/wasm-xlsx";
import { readExported } from "./exported.ts";

export interface EngineJob {
  /** load: the package is only loaded, to show that it loads; ping: a fresh worker's warm-up (warm). */
  readonly op: "evaluate" | "load" | "ping";
  readonly bytes: Uint8Array;
  /** The sheet keys in the package's tab order. */
  readonly keys: readonly number[];
}
export type EngineReply =
  | {
      readonly ok: true;
      readonly loadMs: number;
      readonly evaluateMs: number;
      readonly readMs: number;
      readonly values: ReadonlyMap<string, EngineValue>;
      readonly unsupported: ReadonlyMap<string, string>;
      readonly circular: readonly string[];
      readonly spills: ReadonlyMap<string, Area>;
    }
  | {
      readonly ok: false;
      readonly why: "load_failed";
      readonly detail: string;
      readonly loadMs: number;
    };

export function start(files: readonly Uint8Array[]): void {
  const [wasm] = files;
  if (wasm === undefined) throw new Error("the engine module needs IronCalc's WebAssembly file");
  initSync({ module: wasm });
}

const since = (t: number): number => performance.now() - t;

const NOTHING = {
  ok: true,
  loadMs: 0,
  evaluateMs: 0,
  readMs: 0,
  values: new Map(),
  unsupported: new Map(),
  circular: [],
  spills: new Map(),
} as const;

/** A small book of common functions: its rows, each a value or a formula for column A, B, C. */
const WARM_ROWS = [
  ["K1", "2", "=VLOOKUP(A1,$A$1:$B$4,2,FALSE)"],
  ["K2", "3.5", "=INDEX($B$1:$B$4,MATCH(A2,$A$1:$A$4,0))"],
  ["K1", "=B1*21", '=IF(B3>10,ROUND(B3/7,2),"")'],
  ["K3", "=SUM(B1:B3)", '=COUNTIF($A$1:$A$4,A4)+AVERAGE(B1:B4)+SUMIFS(B1:B4,A1:A4,"K1")'],
];

/**
 * A fresh worker's first workbook runs slower than its next ones, as the engine's code is compiled when first used.
 * So a fresh worker first loads, evaluates and reads back a small book of common functions, and a later call's
 * deadline counts its own work.
 */
function warm(): EngineReply {
  const first = new Model("warm", "en", "UTC", "en");
  try {
    WARM_ROWS.forEach((row, r) => row.forEach((v, c) => first.setUserInput(0, r + 1, c + 1, v)));
    first.evaluate();
    const again = Model.fromXlsx(first.toXlsx(), "warm", "en", "UTC", "en");
    try {
      again.evaluate();
      readExported(again.toXlsx(), [0]);
    } finally {
      again.free();
    }
  } finally {
    first.free();
  }
  return NOTHING;
}

export function handle(job: EngineJob): EngineReply {
  if (job.op === "ping") return warm();
  const t0 = performance.now();
  let model: Model;
  try {
    model = Model.fromXlsx(job.bytes, "calc", "en", "UTC", "en");
  } catch (error) {
    // A Rust panic is a WebAssembly trap, a RuntimeError: the instance may be broken, so the worker is ended and
    // replaced. A load the engine refuses is an Error it threw on purpose.
    if (error instanceof Error && error.name === "RuntimeError") throw error;
    return { ok: false, why: "load_failed", detail: String(error), loadMs: since(t0) };
  }
  try {
    const loadMs = since(t0);
    if (job.op === "load") return { ...NOTHING, loadMs };
    const t1 = performance.now();
    model.evaluate();
    const evaluateMs = since(t1);
    const t2 = performance.now();
    const read = readExported(model.toXlsx(), job.keys);
    return { ok: true, loadMs, evaluateMs, readMs: since(t2), ...read };
  } finally {
    model.free();
  }
}

await serveWorker<EngineJob, EngineReply>({ start, handle });
