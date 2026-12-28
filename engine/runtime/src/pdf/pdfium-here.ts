// PDFium in the caller's own thread, for a call that starts nothing and leaves nothing running: a host as the worker's
// is (pdfium.ts), whose jobs are done at once. A job cannot be cut off at its deadline here.
import { readFile } from "node:fs/promises";
import { giveWay } from "@agentic-office/contracts/turns";
import type { WorkerCall, WorkerHost } from "@agentic-office/tools/worker-host";
import type { PdfiumJob, PdfiumReply } from "./pdfium-jobs.ts";
import { PDFIUM_WASM } from "./pdfium.ts";
import { pdfiumRun } from "./pdfium-run.ts";

const started = async (): ReturnType<typeof pdfiumRun> => pdfiumRun({ wasmBinary: new Uint8Array(await readFile(PDFIUM_WASM)).buffer });

export function pdfiumHere(): WorkerHost<PdfiumJob, PdfiumReply> {
  let run: ReturnType<typeof started> | null = null;
  return {
    async call(job): Promise<WorkerCall<PdfiumReply>> {
      await giveWay();
      const from = performance.now();
      const ms = (): number => Math.round(performance.now() - from);
      try {
        const value = (await (run ??= started()))(job);
        return { ok: true, value, ms: ms() };
      } catch {
        // What a job left in PDFium's memory when it failed is not to be trusted: the next one starts anew.
        run = null;
        return { ok: false, why: "crashed", ms: ms() };
      }
    },
    close: () => {
      run = null;
      return Promise.resolve();
    },
  };
}
