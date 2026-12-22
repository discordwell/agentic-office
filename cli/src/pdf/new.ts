// ao new for a PDF: a new PDF made of other files' pages, every page of each in the order given, by the page engine
// of the service (core/pdf/pages), then laid out as ao open lays out any PDF. A Word file, workbook or deck is drawn
// as pages first (service/print: LibreOffice draws, ao places a handout), with the print settings written after its
// name: `--from "talk.pptx · 3 slides a page, lines for notes"`. A picture is a page of its own, with no LibreOffice.
// The sources are read, never changed, and need no
// folder of their own. The receipt starts with the page count, then says where each run of pages came from, what
// was drawn and by what, and what came with the pages or could not.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import type { HandoutPaper, PrintSettings } from "@agentic-office/types";
import type { Brought } from "@agentic-office/service/ao/pdf";
import { pastLimit, pdfFrom } from "@agentic-office/service/core/pdf/pages";
import {
  drawSource,
  paperOfPdf,
  paperOfPicture,
  placePicture,
  printKind,
  readPicture,
  readPrint,
  type Drawn,
  type ReadPicture,
} from "@agentic-office/service/print";
import { officeConverter } from "@agentic-office/service/render";
import { aoHost } from "@agentic-office/host/host";
import { limitOf, type Limit } from "../limit.ts";
import { MADE, makeLine, oldFile } from "../old-forms.ts";
import { aoPorts } from "../ports.ts";
import type { Asked, Said } from "../verbs.ts";
import { drawnFrom, drawnLines, drawnWhat, paperOf } from "./drawn-receipt.ts";
import { countLine, madeLines } from "./pages-receipt.ts";
import { heavyLine, notRead, pictureLines, picturesOf, picturesWhat, sizeSaid } from "./picture-receipt.ts";
import { pdfOpen } from "./verbs.ts";

const PROGRAM = { deck: "PowerPoint", workbook: "Excel", word: "Word" } as const;

const isPdfBytes = (bytes: Uint8Array): boolean =>
  Buffer.from(bytes.subarray(0, 1024)).toString("latin1").includes("%PDF-");

/** One --from: the file, and for a Word file, workbook, deck or picture the print settings written after it. */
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
    : `ao: ${name} is not a PDF, Word file, workbook, deck or picture: nothing was made. Give the files whose pages the new file takes.`;
}

/** Each picture among the sources, read; null for any other file; or why some cannot be, with nothing made. */
function picturesIn(sources: readonly Source[]): (ReadPicture | null)[] | string {
  const reads = sources.map((s) => (s.print?.kind === "picture" ? readPicture(s.bytes) : null));
  const bad = reads.flatMap((r, i) => (r === null || r.ok ? [] : [{ name: sources[i]?.name ?? "", why: r.why, kind: r.kind }]));
  return bad.length > 0 ? notRead(bad) : reads.map((r) => (r?.ok === true ? r : null));
}

/** The paper of the first source whose pages have one of the two, which a picture that is no scan takes. */
async function paperAmong(
  sources: readonly Source[],
  pictures: readonly (ReadPicture | null)[],
  drawn: readonly (Drawn | null)[],
): Promise<HandoutPaper | null> {
  for (const [i, s] of sources.entries()) {
    const picture = pictures[i];
    const paper =
      picture != null && s.print?.kind === "picture"
        ? paperOfPicture(picture, s.print)
        : await paperOfPdf(drawn[i]?.pdf ?? s.bytes);
    if (paper !== null) return paper;
  }
  return null;
}

/** Each source's drawing by LibreOffice; null for a PDF or a picture; or why one cannot be drawn, with nothing made. */
async function drawnAll(
  sources: readonly Source[],
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<(Drawn | null)[] | string> {
  const out: (Drawn | null)[] = [];
  for (const s of sources) {
    if (s.print === null || s.print.kind === "picture") {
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
  const pictures = picturesIn(sources);
  if (typeof pictures === "string") return { exit: 2, text: pictures };
  const limit = limitOf(env);
  const office = await drawnAll(sources, env, limit);
  if (typeof office === "string") return { exit: 2, text: office };
  const beside = pictures.some((p) => p !== null) ? await paperAmong(sources, pictures, office) : null;
  const drawn = sources.map(({ print }, i) => {
    const picture = pictures[i];
    return picture != null && print?.kind === "picture" ? placePicture(picture, print, beside) : (office[i] ?? null);
  });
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
  const shown = shownIn(sources, drawn, made.counts);
  const told = new Set(
    sources.flatMap((s, i) => {
      const d = drawn[i];
      return d === null || d === undefined ? [] : drawnLines(s.name, d);
    }),
  );
  return {
    exit: opened.exit,
    text: [
      ...madeLines(basename(file), made.facts, shown.runs, shown.pictures.length === 0 ? null : sizeSaid(made.bytes.length)),
      ...pictureLines(shown.pictures),
      ...(shown.pictures.length === 0 ? [] : heavyLine(made.bytes.length)),
      ...told,
      "",
      opened.text,
    ].join("\n"),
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

/** What each run of the new file's pages is, pictures one after another as one run, and every picture by its page. */
function shownIn(sources: readonly Source[], drawn: readonly (Drawn | null)[], counts: readonly number[]) {
  const runs: { readonly files: { name: string; pages: number }[]; readonly d: Drawn | null }[] = [];
  let before = 0;
  const pictures = sources.flatMap((s, i) => {
    const d = drawn[i] ?? null;
    const file = { name: s.name, pages: counts[i] ?? 0 };
    const last = runs.at(-1);
    if (d?.facts.kind === "picture" && last?.d?.facts.kind === "picture") last.files.push(file);
    else runs.push({ files: [file], d });
    const from = before;
    before += file.pages;
    return d === null ? [] : picturesOf(s.name, d, (page) => [from + page]);
  });
  const said = runs.map(({ files, d }) => {
    const name = files[0]?.name ?? "";
    const what = d === null ? {} : { what: d.facts.kind === "picture" ? picturesWhat(files) : drawnWhat(name, d) };
    return { name, pages: files.reduce((n, f) => n + f.pages, 0), ...what };
  });
  return { runs: said, pictures };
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
  const pictures = picturesOf(name, d, (page) => [page]);
  const size = pictures.length === 0 ? null : sizeSaid(d.pdf.length);
  const head = countLine(basename(file), d.pages, size).replace(/\.$/u, paper === null ? "" : `, ${paper}`);
  return {
    exit: opened.exit,
    text: [
      `${head}: ${drawnWhat(name, d)}. ${name} is as it was.`,
      ...pictureLines(pictures),
      ...(pictures.length === 0 ? [] : heavyLine(d.pdf.length)),
      ...drawnLines(name, d),
      "",
      opened.text,
    ].join("\n"),
  };
}
