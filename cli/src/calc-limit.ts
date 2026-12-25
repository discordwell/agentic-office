// The workbook engine under a call's limit, since each of its calls works the whole book out and a large book runs
// past a client's shell. An evaluation given no time answers deadline at once, so no cold engine starts; one still
// running at its deadline (a cold start counts apart) answers deadline then and is left behind, its worker ended by
// the limit (ports.ts). The session writes the file with those cells' values blank and the flag that has Excel work
// them out.
import type { CalcOutcome, Calculator } from "@agentic-office/contracts";
import type { IronCalc } from "@agentic-office/runtime/calc";
import { underLimit, type Limit } from "./limit.ts";

export interface LimitedCalc {
  readonly calculator: Calculator;
  /** Starts the engine, which gets ready beside the work that comes before the first evaluation. */
  start(): void;
  /** Ends the engine once an evaluation the limit left behind ended, which its worker's deadline ends by the limit. */
  close(): Promise<void>;
}

export function limitedCalc(engine: IronCalc, limit: Limit): LimitedCalc {
  let behind: Promise<unknown> | null = null;
  const late = (ms: number): CalcOutcome => ({
    ok: false,
    why: "deadline",
    detail: `ao answers within ${limit.seconds} s, and that left no more time for the engine`,
    ms,
  });
  return {
    calculator: {
      engine: engine.engine,
      async evaluate(pkg, deadlineMs) {
        const ms = Math.min(deadlineMs, limit.left());
        if (ms <= 0 || behind !== null) return late(0);
        const work = underLimit(limit, () => engine.evaluate(pkg, ms));
        let timer: NodeJS.Timeout | undefined;
        const cut = new Promise<null>((resolve) => {
          timer = setTimeout(() => resolve(null), ms);
        });
        const r = await Promise.race([work, cut]);
        clearTimeout(timer);
        if (r !== null) return r;
        behind = work.then(
          () => (behind = null),
          () => (behind = null),
        );
        return late(ms);
      },
    },
    start: () => engine.start(),
    async close() {
      await behind;
      await engine.close();
    },
  };
}
