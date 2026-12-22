// PDF.js 6.5.438's legacy build in a worker of kernel/tools' worker host: the second reader. It shares no code with
// PDFium, and reads what a viewer reads: each field's value, each page's annotations, the page count, each page's
// rotation, and the letters a page shows.
import type { SecondLetters } from "@agentic-office/contracts";
import { serveWorker } from "@agentic-office/tools/worker-host";
import { getDocument, type PDFDocumentProxy } from "pdfjs-dist/legacy/build/pdf.mjs";
import type { PdfjsJob, PdfjsReply, SecondRead } from "./pdfjs-jobs.ts";
import { lettersOn } from "./pdfjs-letters.ts";

interface FieldObject {
  readonly type?: string;
  readonly value?: unknown;
}
interface Annotation {
  readonly subtype?: string;
  readonly contentsObj?: { readonly str?: string };
}

/** A field's value as text: a choice's first selected value, a button's state name, "" for none. */
function text(value: unknown): string {
  if (Array.isArray(value)) return text(value[0]);
  if (typeof value === "string") return value;
  return typeof value === "number" || typeof value === "boolean" ? `${value}` : "";
}

async function factsOf(doc: PDFDocumentProxy): Promise<SecondRead> {
  // A field's entries are its widgets' and, for a field with kids, its own with an empty type.
  const objects = (await doc.getFieldObjects()) ?? new Map<string, object[]>();
  const fields = [...objects].flatMap(([fullName, widgets]) => {
    const typed = (widgets as readonly FieldObject[]).filter(
      (w) => w.type !== undefined && w.type !== "",
    );
    const own = typed[0];
    // A push button (type "button") holds no value; PDF.js gives every button without /V "Off".
    if (own === undefined) return [];
    if (own.type === "button") return [{ fullName, value: "" }];
    // PDF.js gives a checkbox widget "Off" for a /V it has no state of: boxes of one field that turn on under
    // different names ("Yes", "No") hold the field's value in the one widget that has it.
    const held =
      own.type === "checkbox"
        ? typed.map((w) => text(w.value)).find((v) => v !== "Off")
        : undefined;
    return [{ fullName, value: held ?? text(own.value) }];
  });
  const annots: { page: number; kind: string; contents: string | null }[] = [];
  const rotations: number[] = [];
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    rotations.push(page.rotate);
    for (const a of (await page.getAnnotations()) as readonly Annotation[])
      annots.push({
        page: p - 1,
        kind: a.subtype ?? "Unknown",
        contents:
          a.contentsObj?.str === undefined || a.contentsObj.str === "" ? null : a.contentsObj.str,
      });
  }
  return { fields, annots, pageCount: doc.numPages, rotations };
}

export async function handle(job: PdfjsJob): Promise<PdfjsReply> {
  // PDF.js takes the buffer it is given; the worker host's copy is its own. A page's letters need no picture of it.
  const task = getDocument({
    data: job.pdf,
    disableFontFace: true,
    useSystemFonts: false,
    verbosity: 0,
    ...(job.kind === "letters" ? { maxImageSize: 1 } : {}),
  });
  try {
    const doc = await task.promise;
    if (job.kind === "facts") return { kind: "facts", read: await factsOf(doc) };
    const pages: SecondLetters[] = [];
    for (const n of job.pages) pages.push(await lettersOn(await doc.getPage(n + 1)));
    return { kind: "letters", pages };
  } finally {
    await task.destroy();
  }
}

await serveWorker<PdfjsJob, PdfjsReply>({ handle });
