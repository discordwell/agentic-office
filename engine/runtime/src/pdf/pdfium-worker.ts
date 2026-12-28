// PDFium in a worker of kernel/tools' worker host: the module the one loader (pdfium.ts) starts. The host ends the worker
// past a call's deadline, and every document it has open goes with it.
import { serveWorker } from "@agentic-office/tools/worker-host";
import type { PdfiumJob, PdfiumReply } from "./pdfium-jobs.ts";
import { pdfiumRun } from "./pdfium-run.ts";

let run: ((job: PdfiumJob) => PdfiumReply) | null = null;

export async function start([wasm]: readonly Uint8Array[]): Promise<void> {
  if (wasm === undefined) throw new Error("PDFium's worker needs its WebAssembly file");
  run = await pdfiumRun({ wasmBinary: wasm.slice().buffer });
}

export function handle(job: PdfiumJob): PdfiumReply {
  if (run === null) throw new Error("PDFium was not started");
  return run(job);
}

await serveWorker<PdfiumJob, PdfiumReply>({ start, handle });
