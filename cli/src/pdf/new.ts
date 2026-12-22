// ao new for a PDF: a new PDF made of other files' pages, every page of each in the order given, by the page engine
// of the service (core/pdf/pages), then laid out as ao open lays out any PDF. A Word file, workbook or deck is drawn
// as pages first (service/print: LibreOffice draws, ao places a handout), with the print settings written after its
// name: `--from "talk.pptx · 3 slides a page, lines for notes"`. The sources are read, never changed, and need no
// folder of their own. The receipt starts with the page count, then says where each run of pages came from, what
// was drawn and by what, and what came with the pages or could not.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import type { PrintSettings } from "@agentic-office/types";
import type { Brought } from "@agentic-office/service/ao/pdf";
import { pastLimit, pdfFrom } from "@agentic-office/service/core/pdf/pages";
import { drawSource, printKind, readPrint, type Drawn } from "@agentic-office/service/print";
import { officeConverter } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { limitOf, type Limit } from "../limit.ts";
import { MADE, makeLine, oldFile } from "../old-forms.ts";
import { aoPorts } from "../ports.ts";
import type { Asked, Said } from "../verbs.ts";
import { drawnFrom, drawnLines, drawnWhat, paperOf } from "./drawn-receipt.ts";
import { countLine, madeLines } from "./pages-receipt.ts";
import { pdfOpen } from "./verbs.ts";

const LEGACY: Readonly<Record<string, string>> = {
  ".ppt": "a PowerPoint 97 deck",
};
const PROGRAM = { deck: "PowerPoint", workbook: "Excel", word: "Word" } as const;

const isPdfBytes = (bytes: Uint8Array): boolean =>
  Buffer.from(bytes.subarray(0, 1024)).toString("latin1").includes("%PDF-");

/** One --from: the file, and for a Word file, workbook or deck the print settings written after it. */
interface Source {
  readonly path: string;
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly print: PrintSettings | null;
}

/** "talk.pptx · 3 slides a page": the file's path and the words after it; a file of that whole name is the file. */
function splitFrom(arg: string): { readonly path: string; readonly words: string } {
  const at = arg.indexOf("·");
  return existsSync(arg) || at < 0
    ? { path: arg, words: "" }
    : { path: arg.slice(0, at).trim(), words: arg.slice(at + 1) };
}

/** Why a source cannot give its pages, or the source. */
function sourceOf(arg: string): Source | string {
  const { path, words } = splitFrom(arg);
  const name = basename(path);
  if (!existsSync(path)) return `ao: no file ${path}: nothing was made`;
  const old = oldFile(path);
  if (old !== null)
    return `ao: ${name} is ${old.what}, which ao does not draw as pages: nothing was made. Make ${MADE[old.to]} from it first, ${makeLine(path, old)}, and give that file.`;
  const legacy = LEGACY[extname(path).toLowerCase()];
  if (legacy !== undefined)
    return `ao: ${name} is ${legacy}, which ao does not draw: nothing was made. Save it as .docx, .xlsx or .pptx, or as a PDF, and give that file.`;
  const bytes = new Uint8Array(readFileSync(path));
  const kind = printKind(name);
  if (kind !== null) {
    const read = readPrint(kind, words);
    return read.ok ? { path, name, bytes, print: read.settings } : `ao: ${name}: ${read.why}. Nothing was made.`;
  }
  if (words.trim() !== "")
    return `ao: print settings are for a Word file, workbook or deck, and ${name} is not one: nothing was made. Give a PDF by its name alone.`;
  return isPdfBytes(bytes)
    ? { path, name, bytes, print: null }
    : `ao: ${name} is not a PDF, Word file, workbook or deck: nothing was made. Give the files whose pages the new file takes.`;
}

/** Each source's PDF: a PDF as it is, any other drawn; or why one cannot be drawn, with nothing made. */
async function drawnAll(
  sources: readonly Source[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<(Drawn | null)[] | string> {
  const out: (Drawn | null)[] = [];
  for (const s of sources) {
    if (s.print === null) {
      out.push(null);
      continue;
    }
    const transport = aoHost().converter(env, limit);
    if (transport === null)
      return `ao: drawing ${s.name} as pages needs LibreOffice (soffice), which is not installed here. Nothing was made. Install it, or export a PDF from ${PROGRAM[s.print.kind]} and give that PDF.`;
    const converter = officeConverter(transport);
    const ports = aoPorts(env, null, limit, converter);
    const engine = ports.of("pdf").pdfium;
    const r = await drawSource(s, s.print, converter, limit.left(), engine).finally(() => ports.close());
    if (!r.ok && r.why === "asked") return `ao: ${s.name} was not drawn as pages: ${r.detail}. Nothing was made.`;
    if (!r.ok) {
      const why =
        r.why === "late"
          ? `LibreOffice did not draw it within ao's ${limit.seconds} s`
          : r.why === "no_pages"
            ? `its drawing has no page (${r.detail})`
            : r.detail;
      return `ao: ${s.name} was not drawn as pages: ${why}. Nothing was made. Export a PDF from ${PROGRAM[s.print.kind]} and give that PDF.`;
    }
    out.push(r.drawn);
  }
  return out;
}

export async function pdfNew(
  file: string,
  from: readonly string[],
  asked: Asked,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  if (!/\.pdf$/iu.test(file))
    return {
      exit: 2,
      text: `ao: --from makes a new PDF of other files' pages: give ${file} a name that ends in .pdf`,
    };
  if (from.length === 0)
    return {
      exit: 2,
      text: `ao: a new PDF is made of other PDFs' pages, in the order given: ao new "${file}" --from "<first>.pdf" "<second>.pdf"`,
    };
  if (existsSync(file)) return { exit: 2, text: `ao: ${file} is there already: ao open opens it` };
  const sources: Source[] = [];
  for (const arg of from) {
    const s = sourceOf(arg);
    if (typeof s === "string") return { exit: 2, text: s };
    sources.push(s);
  }
  const limit = limitOf(env);
  const drawn = await drawnAll(sources, env, limit);
  if (typeof drawn === "string") return { exit: 2, text: drawn };
  const only = drawn.length === 1 ? drawn[0] : null;
  if (only !== null && only !== undefined)
    return madeDrawn(file, sources[0]?.name ?? "", only, asked, env, limit);
  const pdfs = sources.map((s, i) => ({ name: s.name, bytes: drawn[i]?.pdf ?? s.bytes }));
  const made = await pdfFrom(pdfs);
  if (!made.ok) {
    const why =
      made.why === "encrypted"
        ? "is encrypted, and ao does not read or change an encrypted PDF's pages"
        : made.why === "no_pages"
          ? "has no pages"
          : `cannot be read as a PDF (${made.detail})`;
    return {
      exit: 2,
      text: `ao: ${made.file} ${why}: nothing was made.${made.why === "encrypted" ? ` Give a copy of ${made.file} saved without its password.` : ""}`,
    };
  }
  const brought = sources.flatMap((s, i) => {
    const d = drawn[i];
    if (d !== null && d !== undefined) return drawnFrom(s.name, d);
    return Array.from({ length: made.counts[i] ?? 0 }, (_, k) => ({ file: s.name, page: k + 1 }));
  });
  const opened = await written(file, made.bytes, brought, asked, env, limitOf(env));
  const runs = sources.map((s, i) => {
    const d = drawn[i];
    const what = d === null || d === undefined ? {} : { what: drawnWhat(s.name, d) };
    return { name: s.name, pages: made.counts[i] ?? 0, ...what };
  });
  const told = new Set(
    sources.flatMap((s, i) => {
      const d = drawn[i];
      return d === null || d === undefined ? [] : drawnLines(s.name, d);
    }),
  );
  return {
    exit: opened.exit,
    text: [...madeLines(basename(file), made.facts, runs), ...told, "", opened.text].join("\n"),
  };
}

/**
 * The new file written, and opened as ao opens any PDF. One past the size ao opens is written all the same, as it is
 * what was asked for, and the receipt says ao has not seen it.
 */
async function written(
  file: string,
  bytes: Uint8Array,
  brought: readonly (Brought | null)[],
  asked: Asked,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  writeFileSync(file, bytes, { flag: "wx" });
  const past = pastLimit({ bytes: bytes.length, pages: brought.length });
  if (past === null) return pdfOpen(file, asked.author, false, env, limit, brought);
  return {
    exit: 0,
    text: `${basename(file)} is written whole, but ao cannot open it: ${past}. It has no folder, and ao has not drawn it or read it back: look through it in a viewer before it goes out.`,
  };
}

/** One file drawn and nothing else: the drawing is the new file, as LibreOffice drew it or ao placed it. */
async function madeDrawn(
  file: string,
  name: string,
  d: Drawn,
  asked: Asked,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  const opened = await written(file, d.pdf, drawnFrom(name, d), asked, env, limit);
  const paper = paperOf(d);
  const head = countLine(basename(file), d.pages).replace(/\.$/u, paper === null ? "" : `, ${paper}`);
  return {
    exit: opened.exit,
    text: [
      `${head}: ${drawnWhat(name, d)}. ${name} is as it was.`,
      ...drawnLines(name, d),
      "",
      opened.text,
    ].join("\n"),
  };
}
