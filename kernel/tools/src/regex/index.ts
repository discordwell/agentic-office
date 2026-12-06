// A model-supplied regular expression run on the worker host, ended at TIMEOUTS.regexEval, so a catastrophic pattern
// cannot stall a tool host. A feature hands the texts it would search and gets back whether the pattern finished on
// all of them in time.
import { TIMEOUTS } from "../deadline.ts";
import { workerHost } from "../worker-host/index.ts";
import type { Probe } from "./probe.ts";

export interface RegexRunner {
  /** The deadline the pattern runs under. */
  readonly limitMs: number;
  /** The milliseconds the pattern ran before it was stopped, or null when it finished every text in time. */
  overrun(pattern: string, texts: readonly string[]): Promise<number | null>;
}

const host = workerHost<Probe, boolean>(new URL("./probe.ts", import.meta.url), {
  keepAlive: true,
  maxOldGenerationSizeMb: 256,
});

export const regexRunner: RegexRunner = {
  limitMs: TIMEOUTS.regexEval.ms,
  async overrun(pattern, texts) {
    const r = await host.call({ pattern, texts }, TIMEOUTS.regexEval.ms);
    // An invalid pattern, or a worker that could not run it, is the search's to refuse as invalid input.
    return !r.ok && r.why === "deadline" ? r.ms : null;
  },
};
