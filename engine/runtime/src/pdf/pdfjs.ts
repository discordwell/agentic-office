// The second reader: PDF.js in a warm worker of kernel/tools' worker host, under a deadline per read. It reads
// the bytes the core wrote, never a file the object layer refused at open.
import type { SecondReader } from "@agentic-office/contracts";
import { workerHost, type WorkerHost } from "@agentic-office/tools/worker-host";
import type { PdfjsJob, PdfjsReply } from "./pdfjs-jobs.ts";

// PDF.js holds a parsed document and its annotations in the JavaScript heap.
const HEAP_MB = 1024;

/** A read that did not answer: PDF.js passed the deadline or its worker ended. */
export class SecondReadFailed extends Error {
  readonly why: "deadline" | "crashed";

  constructor(why: "deadline" | "crashed", deadlineMs: number) {
    super(
      why === "deadline"
        ? `PDF.js passed its deadline of ${deadlineMs} ms`
        : "PDF.js's worker ended while reading",
    );
    this.why = why;
  }
}

export interface PdfjsReader extends SecondReader {
  /** Ends the worker; a later read starts another. */
  close(): Promise<void>;
}

/** The worker PDF.js reads in, started on the first read. */
export function pdfjsHost(): WorkerHost<PdfjsJob, PdfjsReply> {
  return workerHost<PdfjsJob, PdfjsReply>(new URL("./pdfjs-worker.ts", import.meta.url), {
    keepAlive: true,
    maxOldGenerationSizeMb: HEAP_MB,
  });
}

/** `host`: the worker it reads in; a host may bound each read's deadline further. */
export function pdfjsReader(host: WorkerHost<PdfjsJob, PdfjsReply> = pdfjsHost()): PdfjsReader {
  const ask = async <K extends PdfjsJob["kind"]>(
    job: Extract<PdfjsJob, { kind: K }>,
    deadlineMs: number,
  ): Promise<Extract<PdfjsReply, { kind: K }>> => {
    const r = await host.call(job, deadlineMs);
    if (!r.ok) throw new SecondReadFailed(r.why, deadlineMs);
    return r.value as Extract<PdfjsReply, { kind: K }>;
  };
  return {
    read: async (pdf, deadlineMs) => (await ask<"facts">({ kind: "facts", pdf }, deadlineMs)).read,
    letters: async (pdf, pages, deadlineMs) => (await ask<"letters">({ kind: "letters", pdf, pages }, deadlineMs)).pages,
    close: () => host.close(),
  };
}
