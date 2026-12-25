// The engines ao's typed sessions run on, one of each a process, each started when the first file that needs it opens:
// IronCalc for workbooks, PDFium and PDF.js for PDFs, the font metrics for decks. Where the host has a converter
// (host.ts), it converts too: PDFium draws its pages and a deck's slides, and doc.render is served.
import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import {
  NO_ATTACHMENTS,
  NO_CALCULATOR,
  NO_FONTS,
  NO_PDFIUM,
  NO_PDFJS,
  NO_RENDERER,
  type DocSessionDeps,
  type SessionAttachments,
} from "@agentic-office/contracts";
import type { FileId } from "@agentic-office/types";
import { ironCalc, ironCalcHost } from "@agentic-office/runtime/calc";
import { slideRenderer } from "@agentic-office/runtime/deck";
import {
  pdfiumEngine,
  pdfiumHost,
  pdfjsHost,
  pdfjsReader,
  type PdfiumEngine,
  type PdfjsReader,
} from "@agentic-office/runtime/pdf";
import { packMetrics } from "@agentic-office/service/core/fit";
import { printKind } from "@agentic-office/service/print";
import type { OfficeConverter } from "@agentic-office/contracts/render";
import type { WorkerHost } from "@agentic-office/tools/worker-host";
import { limitedCalc, type LimitedCalc } from "./calc-limit.ts";
import { aoHost } from "@agentic-office/host/host";
import type { Paths } from "@agentic-office/host/state";
import { libreOffice } from "./drawer.ts";
import { limitedHost, type Limit } from "./limit.ts";
import { fileNamed, nameFrom, nearest } from "./named-file.ts";

export type TypedFormat = "xlsx" | "pptx" | "pdf";
type Engines = Pick<
  DocSessionDeps,
  "calculator" | "fonts" | "renderer" | "attachments" | "pdfium" | "pdfjs" | "converter"
>;

export interface Ports {
  /** The engines a session of this format is given. */
  of(format: TypedFormat): Engines;
  /** Starts the workbooks' engine before there is anything to work out: to get ready takes it half a second. */
  startCalc(): void;
  /** Ends every worker started. */
  close(): Promise<void>;
}

const IMAGE = /\.(?:png|jpe?g|gif|bmp|tiff?|svg|emf|wmf)$/iu;
/** A page list brings in a PDF's pages, or a Word file's, workbook's, deck's or picture's drawn as pages. */
export const bringsPages = (name: string): boolean => /\.pdf$/iu.test(name) || printKind(name) !== null;

/**
 * The files of a kind a line can name (named-file.ts): the image files a deck's picture can be made from, or the files
 * a page list can bring pages in from. Those in the first of `places`, the document's own folder, are its list.
 */
function filesFrom(places: readonly string[], kind: "image" | "pdf"): SessionAttachments {
  const own = places[0] ?? "";
  const fits = (n: string): boolean => (kind === "pdf" ? bringsPages(n) : IMAGE.test(n));
  const fileAt = (path: string): FileId => `${kind}:${path}` as FileId;
  return {
    list: () => readdirSync(own).filter(fits).map((name) => ({ name, file: fileAt(join(own, name)) })),
    find: (name) => {
      const path = fileNamed(places, name);
      return path === null ? { nearest: nearest(places, name, fits) } : { name: nameFrom(places, path), file: fileAt(path) };
    },
    read: (file) => {
      const path = file.slice(kind.length + 1);
      return Promise.resolve({ name: nameFrom(places, path), bytes: new Uint8Array(readFileSync(path)) });
    },
  };
}

/**
 * `places`: the folders from which a line names the image files a deck's new pictures are made from, and the files a
 * PDF's page list brings pages in from; null for none. `limit`: the call's, by
 * which every conversion ends, and every engine call of work raced against it: none works on after the call's
 * answer. `given`: a converter the caller made and shares, else one is made from the host's; `p`: the file it draws.
 */
export function aoPorts(
  env: NodeJS.ProcessEnv,
  places: readonly string[] | null = null,
  limit: Limit | null = null,
  given?: OfficeConverter | null,
  p: Paths | null = null,
): Ports {
  const transport = given === undefined ? aoHost().converter(env, limit) : null;
  const converter: OfficeConverter | null =
    given !== undefined ? given : transport === null ? null : libreOffice(transport, p === null ? null : { p, env });
  const bounded = <I, O>(host: WorkerHost<I, O>): WorkerHost<I, O> =>
    limit === null ? host : limitedHost(host);
  let calc: LimitedCalc | null = null;
  const calculator = (): LimitedCalc => {
    if (calc !== null) return calc;
    const engine = ironCalc(bounded(ironCalcHost()));
    calc =
      limit === null
        ? { calculator: engine, start: () => engine.start(), close: () => engine.close() }
        : limitedCalc(engine, limit);
    return calc;
  };
  let pdfium: PdfiumEngine | null = null;
  let pdfjs: PdfjsReader | null = null;
  // The deck renderer's own PDFium worker, ended with the ports.
  let slides: ReturnType<typeof pdfiumHost> | null = null;
  const drawer = (): PdfiumEngine => (pdfium ??= pdfiumEngine(bounded(pdfiumHost())));
  const base: Engines = {
    calculator: NO_CALCULATOR,
    fonts: NO_FONTS,
    renderer: NO_RENDERER,
    attachments: NO_ATTACHMENTS,
    pdfium: converter === null ? NO_PDFIUM : drawer(),
    pdfjs: NO_PDFJS,
    ...(converter === null ? {} : { converter }),
  };
  return {
    of(format) {
      if (format === "xlsx") return { ...base, calculator: calculator().calculator };
      if (format === "pdf")
        return {
          ...base,
          pdfium: drawer(),
          pdfjs: (pdfjs ??= pdfjsReader(bounded(pdfjsHost()))),
          attachments: places === null ? NO_ATTACHMENTS : filesFrom(places, "pdf"),
        };
      const fonts = packMetrics();
      const host = (slides ??= bounded(pdfiumHost()));
      const renderer = converter === null ? NO_RENDERER : slideRenderer({ converter, fonts, host });
      const attachments = places === null ? NO_ATTACHMENTS : filesFrom(places, "image");
      return { ...base, fonts, renderer, attachments };
    },
    startCalc: () => calculator().start(),
    async close() {
      await calc?.close();
      await pdfium?.close();
      await pdfjs?.close();
      await slides?.close();
    },
  };
}
