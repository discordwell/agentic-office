// Pages for the stamp tests, as other tools write them, and what a test reads back: notes.md's stamp lines, a page's
// text file, and each pagination section a saved file holds uncompressed. Test code only.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { pdfBytes, stream } from "./pdf-bytes.ts";

export type Box = readonly [number, number, number, number];

export const HELVETICA =
  "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";

/**
 * Pages of Letter, each drawing its own content stream with `font` as /F1, Helvetica unless given; `page` adds keys to
 * each page.
 */
export function pages(
  contents: readonly string[],
  page = "",
  font: string = HELVETICA,
): Uint8Array {
  const n = contents.length;
  const kids = contents.map((_, k) => `${3 + k} 0 R`).join(" ");
  return pdfBytes([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${kids}] /Count ${n} >>`,
    ...contents.map(
      (_, k) =>
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${3 + n + k} 0 R /Resources << /Font << /F1 ${3 + 2 * n} 0 R >> >>${page} >>`,
    ),
    ...contents.map((c) => stream("", c)),
    font,
  ]);
}

export function addLines(file: string, lines: readonly string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${readFileSync(path, "utf8").trimEnd()}\n${lines.join("\n")}\n`);
}

export function editNotes(file: string, edit: (lines: string[]) => string[]): void {
  const path = join(`${file}.ao`, "notes.md");
  writeFileSync(path, `${edit(readFileSync(path, "utf8").trimEnd().split("\n")).join("\n")}\n`);
}

export const stampLinesOf = (file: string): string[] =>
  readFileSync(join(`${file}.ao`, "notes.md"), "utf8")
    .split("\n")
    .filter((l) => l.startsWith("stamp "));

export const pageText = (file: string, n: number): string =>
  readFileSync(join(`${file}.ao`, "pages", `${String(n).padStart(2, "0")}.md`), "utf8");

/** Each one-line pagination section the saved file holds uncompressed: its properties, /BBox, drawing line and text. */
export function sections(file: string): { props: string; box: Box; line: string; text: string }[] {
  const bytes = readFileSync(file, "latin1");
  return [...bytes.matchAll(/\/Artifact <<([^>]*)>> BDC\n([^\n]*)\nEMC/gu)].map((m) => {
    const props = m[1] ?? "";
    const b = (/\/BBox \[([^\]]*)\]/u.exec(props)?.[1] ?? "").split(" ").map(Number);
    const line = m[2] ?? "";
    return {
      props,
      box: [b[0] ?? 0, b[1] ?? 0, b[2] ?? 0, b[3] ?? 0],
      line,
      text: /\((.*)\) Tj/u.exec(line)?.[1] ?? "",
    };
  });
}
