// ao new for a PDF: a new PDF made of other PDFs' pages, every page of each in the order given, by the page engine
// of the service (core/pdf/pages), then laid out as ao open lays out any PDF. The sources are read, never changed,
// and need no folder of their own. The receipt starts with the page count, then says where each run of pages came
// from and what came with them or could not.
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename, extname } from "node:path";
import { pdfFrom } from "@agentic-office/service/core/pdf/pages";
import { limitOf } from "../limit.ts";
import type { Asked, Said } from "../verbs.ts";
import { madeLines } from "./pages-receipt.ts";
import { pdfOpen } from "./verbs.ts";

const OFFICE: Readonly<Record<string, string>> = {
  ".docx": "a Word file",
  ".doc": "a Word file",
  ".xlsx": "a workbook",
  ".xls": "a workbook",
  ".pptx": "a deck",
  ".ppt": "a deck",
};

const isPdfBytes = (bytes: Uint8Array): boolean =>
  Buffer.from(bytes.subarray(0, 1024)).toString("latin1").includes("%PDF-");

/** Why a source cannot give its pages, or null with its bytes. */
function sourceOf(path: string): { readonly bytes: Uint8Array } | string {
  if (!existsSync(path)) return `ao: no file ${path}: nothing was made`;
  const office = OFFICE[extname(path).toLowerCase()];
  if (office !== undefined)
    return `ao: --from takes PDFs, and ${basename(path)} is ${office}: nothing was made. Save it as a PDF from the program that made it, and give that PDF.`;
  const bytes = new Uint8Array(readFileSync(path));
  return isPdfBytes(bytes)
    ? { bytes }
    : `ao: ${basename(path)} is not a PDF: nothing was made. Give the PDF files whose pages the new file takes.`;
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
      text: `ao: --from makes a new PDF of other PDFs' pages: give ${file} a name that ends in .pdf`,
    };
  if (from.length === 0)
    return {
      exit: 2,
      text: `ao: a new PDF is made of other PDFs' pages, in the order given: ao new "${file}" --from "<first>.pdf" "<second>.pdf"`,
    };
  if (existsSync(file)) return { exit: 2, text: `ao: ${file} is there already: ao open opens it` };
  const sources: { name: string; bytes: Uint8Array }[] = [];
  for (const path of from) {
    const s = sourceOf(path);
    if (typeof s === "string") return { exit: 2, text: s };
    sources.push({ name: basename(path), bytes: s.bytes });
  }
  const made = await pdfFrom(sources);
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
  writeFileSync(file, made.bytes, { flag: "wx" });
  const brought = sources.flatMap((s, i) =>
    Array.from({ length: made.counts[i] ?? 0 }, (_, k) => ({ file: s.name, page: k + 1 })),
  );
  const opened = await pdfOpen(file, asked.author, false, env, limitOf(env), brought);
  return {
    exit: opened.exit,
    text: [
      ...madeLines(
        basename(file),
        made.facts,
        sources.map((s, i) => ({ name: s.name, pages: made.counts[i] ?? 0 })),
      ),
      "",
      opened.text,
    ].join("\n"),
  };
}
