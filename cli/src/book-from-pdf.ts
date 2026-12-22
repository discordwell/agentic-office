// ao new <file.xlsx> --from <file.pdf>: a workbook made from a PDF's tables, a sheet each (service ao/book-from-pdf),
// laid out as ao open lays out any workbook. The PDF is not changed. The tables' words are counted against the finished
// file's: one that is in neither the file nor the receipt is named, and the command ends as a fault does.
import { randomBytes } from "node:crypto";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { basename } from "node:path";
import { pdfiumEngine } from "@agentic-office/runtime/pdf";
import { bookFromPdfBytes } from "@agentic-office/service/ao/book-from-pdf";
import { splitFrom } from "./from-arg.ts";
import { above } from "./open-print.ts";
import type { Asked, Said } from "./verbs.ts";
import { xlsxOpen } from "./xlsx/verbs.ts";

/** Why `file` cannot be made from `from`, or null when it can. */
function cannotMake(file: string, from: readonly string[], like: string | null): string | null {
  const [source = ""] = from;
  if (from.length !== 1) return "--from takes one PDF for a workbook of its tables: make one workbook a PDF";
  if (!existsSync(source) && splitFrom(source).words !== "") return `--from takes the PDF alone for a workbook, nothing after its name: every table of ${splitFrom(source).path} becomes a sheet`;
  if (like !== null) return "--from and --like do not go together: a workbook made from a PDF has its tables' own look";
  if (existsSync(file)) return `${file} is there already: ao open opens it`;
  return existsSync(source) ? null : `no file ${source}`;
}

export async function newBookFromPdf(
  file: string,
  from: readonly string[],
  like: string | null,
  asked: Asked,
  env: NodeJS.ProcessEnv,
): Promise<Said> {
  const why = cannotMake(file, from, like);
  if (why !== null) return { exit: 2, text: `ao: ${why}` };
  const source = from[0] ?? "";
  const engine = pdfiumEngine();
  const read = await bookFromPdfBytes(
    new Uint8Array(readFileSync(source)),
    engine,
    { bytes: (n) => new Uint8Array(randomBytes(n)) },
    { file: basename(file), source: basename(source) },
  ).finally(() => engine.close());
  if (!read.ok) return { exit: 2, text: `ao: ${read.why}` };
  writeFileSync(file, read.file, { flag: "wx" });
  const opened = await xlsxOpen(file, asked, false, env);
  return above([...read.said, ""], opened, opened.exit === 0 && !read.whole ? 1 : opened.exit);
}
