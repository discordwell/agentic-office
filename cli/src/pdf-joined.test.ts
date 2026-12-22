// What a PDF made of other files' pages keeps of them, beside what the pages show: each source's own version of the
// format, its links to places in it, and its form's look; and what it cannot keep, named.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { pdfBytes, stream } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

const FONT = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>";
const words = (...lines: string[]): string =>
  stream("", lines.map((l, k) => `BT /F1 12 Tf 72 ${700 - 40 * k} Td (${l}) Tj ET`).join("\n"));

interface Source {
  /** More keys of the catalog. */
  readonly catalog?: string;
  /** Each page's lines, and more keys of its dictionary. */
  readonly pages: readonly { readonly lines: readonly string[]; readonly more?: string }[];
  /** Objects from `4 + 2 * pages.length` on: a page is object 4, 6, ... and its content the one after. */
  readonly more?: readonly string[];
}

const pdf = ({ catalog = "", pages, more = [] }: Source): Uint8Array =>
  pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R ${catalog} >>`,
    `<< /Type /Pages /Kids [${pages.map((_, i) => `${4 + 2 * i} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    FONT,
    ...pages.flatMap((p, i) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${5 + 2 * i} 0 R /Resources << /Font << /F1 3 0 R >> >> ${p.more ?? ""} >>`,
      words(...p.lines),
    ]),
    ...more,
  ]);

const PLAIN: Source = { pages: [{ lines: ["Landing stages"] }] };

/** A new PDF of these files' pages in turn: what ao says of it, and its bytes as text, blanks squeezed. */
async function joined(...sources: readonly Source[]): Promise<{ file: string; said: string; text: string }> {
  const [first = "", ...rest] = sources.map((s, i) => written(`part ${i + 1}.pdf`, pdf(s)));
  const file = join(dirname(first), "whole.pdf");
  const said = await runAo(["new", file, "--from", first, ...rest], {});
  expect(said.exit).toBe(0);
  return { file, said: said.text, text: readFileSync(file, "latin1").replace(/\s+/gu, " ") };
}

it("says the latest version any of its sources says, one a catalog gives too", async () => {
  expect((await joined(PLAIN, { ...PLAIN, catalog: "/Version /2.0" })).text.slice(0, 8)).toBe("%PDF-2.0");
  expect((await joined({ ...PLAIN, catalog: "/Version /1.4" }, PLAIN)).text.slice(0, 8)).toBe("%PDF-1.7");
});

it("sends each link to its place, one written straight into its page's list too", async () => {
  const link = (y: number, to: string): string =>
    `<< /Type /Annot /Subtype /Link /Rect [72 ${y - 4} 200 ${y + 12}] ${to} >>`;
  const { text } = await joined(PLAIN, {
    catalog: "/Names << /Dests << /Names [(tolls) [6 0 R /Fit]] >> >>",
    pages: [
      {
        lines: ["See the tolls", "The tolls again", "And again"],
        more: `/Annots [${link(700, "/Dest (tolls)")} 8 0 R ${link(620, "/A << /S /GoTo /D (tolls) >>")}]`,
      },
      { lines: ["Tolls"] },
    ],
    more: [link(660, "/Dest (tolls)")],
  });
  const page = /\/Kids \[ \d+ 0 R \d+ 0 R (\d+) 0 R \]/u.exec(text)?.[1];
  expect(page).toBeDefined();
  expect([...text.matchAll(/\/Dest \[ (\d+) 0 R \/Fit \]/gu)].map((m) => m[1])).toEqual([page, page, page]);
  expect(text).not.toContain("(tolls)");
});
