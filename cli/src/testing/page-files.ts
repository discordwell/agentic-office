// PDFs for the page list's tests, written side by side in one folder as a person's files sit, and what a test reads
// back: a page's text file and the page count and sizes the written file's own page tree gives. Test code only.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pdfBytes, stream } from "./pdf-bytes.ts";
import { HELVETICA } from "./stamp-pages.ts";

const made: string[] = [];

/** Removes every folder `besides` made. */
export function removeFolders(): void {
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
}

/** The files written into one new folder, each path by its name. */
export function besides(files: Readonly<Record<string, Uint8Array>>): Record<string, string> {
  const dir = mkdtempSync(join(tmpdir(), "ao-pages-"));
  made.push(dir);
  return Object.fromEntries(
    Object.entries(files).map(([name, bytes]) => {
      const path = join(dir, name);
      writeFileSync(path, bytes);
      return [name, path];
    }),
  );
}

/**
 * One page: its size in points and the lines it prints, top down; `keys` adds to its dictionary, `draw` to its content
 * before the lines, and `resources` to its resources.
 */
export interface TextPage {
  readonly lines: readonly string[];
  readonly size?: readonly [number, number];
  readonly keys?: string;
  readonly draw?: string;
  readonly resources?: string;
}

const drawn = (lines: readonly string[], h: number): string =>
  lines.map((l, i) => `BT /F1 12 Tf 72 ${h - 72 - i * 18} Td (${l}) Tj ET`).join("\n");

/**
 * Pages that print their lines in Helvetica; `catalog` adds to the catalog, and `more` are bodies of objects after the
 * font, the first numbered 4 + 2 × the page count.
 */
export function textPdf(
  pages: readonly TextPage[],
  catalog = "",
  more: readonly string[] = [],
): Uint8Array {
  const n = pages.length;
  const kids = pages.map((_, k) => `${3 + k} 0 R`).join(" ");
  const font = 3 + 2 * n;
  return pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R${catalog} >>`,
    `<< /Type /Pages /Kids [${kids}] /Count ${n} >>`,
    ...pages.map(
      (p, k) =>
        `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${(p.size ?? [612, 792]).join(" ")}] /Contents ${3 + n + k} 0 R /Resources << /Font << /F1 ${font} 0 R >>${p.resources ?? ""} >>${p.keys ?? ""} >>`,
    ),
    ...pages.map((p) =>
      stream("", `${p.draw === undefined ? "" : `${p.draw}\n`}${drawn(p.lines, (p.size ?? [612, 792])[1])}`),
    ),
    HELVETICA,
    ...more,
  ]);
}

/**
 * A scanned page's image: `side` pixels square of grey paper, dark in the first `dark` pixels of each of its first
 * `dark` rows; drawn over the whole page by `scanDraw`.
 */
export const scanImage = (side: number, dark: number): string =>
  stream(
    `/Type /XObject /Subtype /Image /Width ${side} /Height ${side} /ColorSpace /DeviceGray /BitsPerComponent 8`,
    Array.from({ length: side * side }, (_, i) =>
      String.fromCharCode(i % side < dark && Math.floor(i / side) < dark ? 20 : 236),
    ).join(""),
  );

/** The content that draws the image named /Scan over a page of `w` by `h` points. */
export const scanDraw = (w: number, h: number): string => `q ${w} 0 0 ${h} 0 0 cm /Scan Do Q`;

/** A page's text file in the folder. */
export const pageMd = (file: string, n: number): string =>
  readFileSync(join(`${file}.ao`, "pages", `${String(n).padStart(2, "0")}.md`), "utf8");

/** A file of the folder, line by line, its trailing newline dropped. */
export const folderLines = (file: string, name: string): string[] =>
  readFileSync(join(`${file}.ao`, name), "utf8").trimEnd().split("\n");
