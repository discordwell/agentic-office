// The one PDFium loader: PDFium's WebAssembly build in a warm worker of kernel/tools' worker host, which the
// deck renderer and the PDF core's PdfEngine share. Every call carries a deadline; past it the worker is ended,
// and a document it held is opened again on its next call. What it reads of a page depends on the file's bytes alone,
// so the same bytes opened again, as a save opens a version several times, are not read again.
import { createHash } from "node:crypto";
import type { EngineDoc, PdfEngine } from "@agentic-office/contracts";
import { workerHost, type WorkerHost } from "@agentic-office/tools/worker-host";
import { pagesAhead } from "./pdfium-ahead.ts";
import type { PdfiumJob, PdfiumReply } from "./pdfium-jobs.ts";

export type { DrawJob, DrawReply, PdfiumJob, PdfiumReply } from "./pdfium-jobs.ts";

// The worker's JavaScript heap: a document's bytes and one page's pixels at a time. WebAssembly memory is apart.
const HEAP_MB = 512;

export const PDFIUM_WASM: URL = new URL("pdfium.wasm", import.meta.resolve("@embedpdf/pdfium"));

/** Starts nothing until the first call: the worker, its WebAssembly file read by the host, kept warm after. */
export function pdfiumHost(): WorkerHost<PdfiumJob, PdfiumReply> {
  return workerHost<PdfiumJob, PdfiumReply>(new URL("./pdfium-worker.ts", import.meta.url), {
    keepAlive: true,
    maxOldGenerationSizeMb: HEAP_MB,
    files: [PDFIUM_WASM],
  });
}

/** A call that did not answer: the worker passed the deadline or ended. EngineDoc's calls throw it. */
export class PdfiumCallFailed extends Error {
  readonly why: "deadline" | "crashed";

  constructor(job: string, why: "deadline" | "crashed", deadlineMs: number) {
    super(
      why === "deadline"
        ? `PDFium's ${job} passed its deadline of ${deadlineMs} ms`
        : `PDFium's worker ended during ${job}`,
    );
    this.why = why;
  }
}

export interface PdfiumEngine extends PdfEngine {
  /** Starts the worker for a file still to come, which its first call would else wait for. */
  start(): void;
  /** Ends the worker; a later call starts another. */
  close(): Promise<void>;
}

/** The pages of one file's bytes as PDFium read them, by their index. */
interface Reads {
  readonly chars: Map<number, ReturnType<EngineDoc["chars"]>>;
  readonly objects: Map<number, ReturnType<EngineDoc["objects"]>>;
}
/** The files whose reads are kept: the versions one save reads, before it, with its words and with its pages. */
const KEPT = 4;

/** How long a worker may take to start: past it the first call starts another. */
const START_MS = 10_000;
/** No document's. */
const NO_ID = 0;

/** `read` asked once for each page; one that failed is asked again. */
function once<T>(kept: Map<number, Promise<T>>, read: (page: number) => Promise<T>): (page: number) => Promise<T> {
  return (page) => {
    const had = kept.get(page);
    if (had !== undefined) return had;
    const now = read(page);
    kept.set(page, now);
    now.catch(() => kept.delete(page));
    return now;
  };
}

export function pdfiumEngine(
  host: WorkerHost<PdfiumJob, PdfiumReply> = pdfiumHost(),
): PdfiumEngine {
  let ids = 0;
  const files = new Map<string, Reads>();
  const readsOf = (bytes: Uint8Array): Reads => {
    const key = createHash("sha256").update(bytes).digest("hex");
    const reads = files.get(key) ?? { chars: new Map(), objects: new Map() };
    files.delete(key);
    files.set(key, reads);
    for (const old of [...files.keys()].slice(0, -KEPT)) files.delete(old);
    return reads;
  };
  return {
    // One that cannot start is told of by the first call, which starts another.
    start: () => void host.call({ kind: "close", id: NO_ID }, START_MS).catch(() => undefined),
    async open(bytes, deadlineMs) {
      const id = ++ids;
      const r = await host.call({ kind: "open", id, pdf: bytes }, deadlineMs);
      if (!r.ok) return { refused: r.why === "deadline" ? "deadline" : "engine_fault" };
      if (r.value.kind !== "opened") return { refused: "malformed" };
      const doc = engineDoc(host, id, bytes, r.value.pageCount, deadlineMs);
      const reads = readsOf(bytes);
      return { ...doc, chars: once(reads.chars, doc.chars), objects: once(reads.objects, doc.objects) };
    },
    async unlocked(bytes, deadlineMs) {
      const r = await host.call({ kind: "unlock", pdf: bytes }, deadlineMs);
      return r.ok && r.value.kind === "unlocked" ? r.value.pdf : null;
    },
    async lend(faces, deadlineMs) {
      const r = await host.call({ kind: "lend", faces }, deadlineMs);
      if (!r.ok) throw new PdfiumCallFailed("lend", r.why, deadlineMs);
      // What was read of a file was read with the fonts it was drawn with then.
      files.clear();
    },
    close: () => host.close(),
  };
}

/** How long a page's drawings may take that tell what still shows of its letters: a reader goes on without them. */
const SHOWN_MS = 8_000;

type Asked = Exclude<PdfiumJob, { readonly kind: "draw" | "open" | "unlock" | "lend" | "exports" }>;

function engineDoc(
  host: WorkerHost<PdfiumJob, PdfiumReply>,
  id: number,
  bytes: Uint8Array,
  pageCount: number,
  deadlineMs: number,
): EngineDoc {
  const ask = async (job: Asked, within: number = deadlineMs): Promise<PdfiumReply> => {
    for (let attempt = 0; ; attempt++) {
      const r = await host.call(job, within);
      if (!r.ok) throw new PdfiumCallFailed(job.kind, r.why, within);
      if (r.value.kind !== "gone" || attempt > 0) return r.value;
      const reopened = await host.call({ kind: "open", id, pdf: bytes }, deadlineMs);
      if (!reopened.ok) throw new PdfiumCallFailed("open", reopened.why, deadlineMs);
    }
  };
  const expect = <K extends PdfiumReply["kind"]>(
    reply: PdfiumReply,
    kind: K,
  ): Extract<PdfiumReply, { kind: K }> => {
    if (reply.kind === kind) return reply as Extract<PdfiumReply, { kind: K }>;
    if (reply.kind === "no_page")
      throw new RangeError(
        `the document has no page index ${reply.page}; it has ${reply.pageCount}`,
      );
    throw new Error(`PDFium answered ${reply.kind} where ${kind} was asked`);
  };
  const ahead = pagesAhead(async (pages) => expect(await ask({ kind: "pages", id, pages }), "pages").pages);
  return {
    pageCount,
    chars: async (page) =>
      (await ahead.of(page))?.chars ?? expect(await ask({ kind: "chars", id, page }), "chars").chars,
    objects: async (page) =>
      (await ahead.of(page))?.objects ?? expect(await ask({ kind: "objects", id, page }), "objects").objects,
    ahead: (pages) => ahead.read(pages),
    lined: async (page, shown) => expect(await ask({ kind: "lined", id, page, shown }), "lined").lines,
    formFields: async (pages) => expect(await ask({ kind: "fields", id, ...(pages === undefined ? {} : { pages }) }), "fields").fields,
    annots: async (page) => expect(await ask({ kind: "annots", id, page }), "annots").annots,
    render: async (page, o) =>
      expect(
        await ask({
          kind: "render",
          id,
          page,
          longSidePx: o.longSidePx,
          clip: o.clip,
          withForms: o.withForms,
          bare: o.bare ?? false,
          loose: o.loose ?? false,
        }),
        "png",
      ).png,
    stillShown: async (page, letters) => expect(await ask({ kind: "still_shown", id, page, letters }, Math.min(SHOWN_MS, deadlineMs)), "shares").shares,
    undrawn: async (page) => expect(await ask({ kind: "undrawn", id, page }), "undrawn").letters,
    close: () => {
      ahead.stop();
      void host.call({ kind: "close", id }, deadlineMs);
    },
  };
}

/** The names of the functions PDFium's build exports, read in its worker. */
export async function pdfiumExports(
  host: WorkerHost<PdfiumJob, PdfiumReply>,
  deadlineMs: number,
): Promise<readonly string[]> {
  const r = await host.call({ kind: "exports" }, deadlineMs);
  if (!r.ok) throw new PdfiumCallFailed("exports", r.why, deadlineMs);
  if (r.value.kind !== "exports")
    throw new Error(`PDFium answered ${r.value.kind} where exports was asked`);
  return r.value.names;
}
