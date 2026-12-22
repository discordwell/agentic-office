// A PDF's pages are read by PDFium's worker while ao works on the pages before them: asked for one at a time, each of the
// two waits while the other works, half the time of a long file. The worker is given the pages that come next, and
// what is read of each is what it answers for the page alone.
import { afterEach, expect, it } from "vitest";
import {
  pdfiumEngine,
  pdfiumHost,
  type PdfiumEngine,
  type PdfiumJob,
  type PdfiumReply,
} from "@agentic-office/runtime/pdf";
import type { WorkerHost } from "@agentic-office/tools/worker-host";
import { openPdf, readPdf } from "../../engine/service/src/core/pdf/read/index.ts";
import type { PdfModel } from "../../engine/service/src/core/pdf/read/model.ts";
import { countingAnchors, noForm } from "../../engine/service/src/core/pdf/read/testing/index.ts";
import { textPdf } from "./testing/toc.ts";

const PAGES = 24;
const weirs = textPdf(
  Array.from({ length: PAGES }, (_, k) => [`Weir ${k + 1}`, `The gate was raised ${k * 3} mm.`, "No leak was seen."]),
);

const engines: PdfiumEngine[] = [];
afterEach(async () => {
  await Promise.all(engines.splice(0).map((e) => e.close()));
});

/** The file read with PDFium, `cut` a kind of call its worker never answers; and the kinds of its calls. */
async function read(cut?: PdfiumJob["kind"]): Promise<{ readonly model: PdfModel; readonly asked: string[] }> {
  const host = pdfiumHost();
  const asked: string[] = [];
  const counted: WorkerHost<PdfiumJob, PdfiumReply> = {
    call: (job, deadlineMs) => {
      asked.push(job.kind);
      return job.kind === cut ? Promise.resolve({ ok: false, why: "crashed", ms: 0 }) : host.call(job, deadlineMs);
    },
    close: () => host.close(),
  };
  const engine = pdfiumEngine(counted);
  engines.push(engine);
  const opened = await openPdf(weirs, engine);
  if (!opened.ok) throw new Error("not opened");
  const model = await readPdf(opened, { anchors: countingAnchors(), form: noForm });
  opened.engine.close();
  return { model, asked };
}

const linesOf = (m: PdfModel): string[][] => m.pages.map((p) => p.lines.map((l) => l.text));

it("a file's pages are asked for ahead of their reading, none by itself", async () => {
  const { model, asked } = await read();
  expect(asked.filter((kind) => kind === "chars" || kind === "objects")).toEqual([]);
  expect(asked.filter((kind) => kind === "pages").length).toBeLessThanOrEqual(PAGES);
  expect(linesOf(model)[23]).toEqual(["Weir 24", "The gate was raised 69 mm.", "No leak was seen."]);
});

it("pages that cannot be read ahead are read one by one, and read the same", async () => {
  const { model, asked } = await read("pages");
  expect(asked.filter((kind) => kind === "chars")).toHaveLength(PAGES);
  expect(model).toEqual((await read()).model);
});
