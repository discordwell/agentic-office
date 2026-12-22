// What a PDF made of other files' pages keeps of them, beside what the pages show: each source's own version of the
// format, its links to places in it, and its form's look; and what it cannot keep, named.
import { readFileSync, writeFileSync } from "node:fs";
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
  /** The pages as its page tree lists them, from 0; each once unless given. */
  readonly listed?: readonly number[];
  /** Objects from `4 + 2 * pages.length` on: a page is object 4, 6, ... and its content the one after. */
  readonly more?: readonly string[];
}

const pdf = ({ catalog = "", pages, listed = pages.map((_, i) => i), more = [] }: Source): Uint8Array =>
  pdfBytes([
    `<< /Type /Catalog /Pages 2 0 R ${catalog} >>`,
    `<< /Type /Pages /Kids [${listed.map((i) => `${4 + 2 * i} 0 R`).join(" ")}] /Count ${listed.length} >>`,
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

/** A form with one field, `name` its /T: its default look, and the font its own list of fonts has as /Helv. */
const form = (name: string, da: string, font: string): Source => ({
  catalog: `/AcroForm << /Fields [6 0 R] /DA (${da}) /DR << /Font << /Helv 7 0 R >> >> >>`,
  pages: [{ lines: [`${name}:`], more: "/Annots [6 0 R]" }],
  more: [
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /Rect [200 692 400 712] /P 4 0 R /F 4 >>`,
    `<< /Type /Font /Subtype /Type1 /BaseFont /${font} /Encoding /WinAnsiEncoding >>`,
  ],
});

it("draws a later form's value as that form sets it, in its own font of a name the first form has too", async () => {
  const { file, text } = await joined(
    form("Berth", "/Helv 12 Tf 0 g", "Helvetica"),
    form("Litres", "/Helv 9 Tf 1 0 0 rg", "Courier"),
  );
  // Its own list of fonts holds both under two names, and the later form's field names its own.
  const da = /\/T \(Litres\)[^>]*?\/DA \(\/(\w+) 9 Tf 1 0 0 rg\)/u.exec(text)?.[1] ?? "";
  expect(da).not.toBe("Helv");
  expect(text).not.toMatch(/\/T \(Berth\)[^>]*?\/DA/u);
  const font = new RegExp(String.raw`/${da} (\d+) 0 R`, "u").exec(text)?.[1];
  expect(text).toMatch(new RegExp(String.raw`\s${font} 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Courier`, "u"));

  const fields = join(`${file}.ao`, "fields.md");
  writeFileSync(fields, readFileSync(fields, "utf8").replace(/^(\{.*Litres.*:) *$/mu, "$1 40"));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(readFileSync(file, "latin1")).toMatch(new RegExp(String.raw`/${da} 9 Tf[^E]*?\(40\) Tj`, "u"));
});

it("keeps one font for forms that set the same one, and writes no look they share on a field", async () => {
  const { text } = await joined(
    form("Berth", "/Helv 12 Tf 0 g", "Helvetica"),
    form("Litres", "/Helv 12 Tf 0 g", "Helvetica"),
  );
  expect(text.match(/\/DA/gu)).toHaveLength(1);
  expect(text.match(/\/Helv\b/gu)).toHaveLength(2);
});

it("names each bookmark that runs a script or opens a file, and no other", async () => {
  const mark = (n: number, title: string, to: string): string =>
    `<< /Title (${title}) /Parent 6 0 R ${n > 7 ? `/Prev ${n - 1} 0 R` : ""} ${n < 11 ? `/Next ${n + 1} 0 R` : ""} ${to} >>`;
  const tides: Source = {
    catalog: "/Outlines 6 0 R",
    pages: [{ lines: ["Tide tables"] }],
    more: [
      "<< /Type /Outlines /First 7 0 R /Last 11 0 R /Count 5 >>",
      mark(7, "Tides", "/Dest [4 0 R /Fit]"),
      mark(8, "Print this table", "/A << /S /JavaScript /JS (this.print\\(\\);) >>"),
      mark(9, "Open the chart", "/A << /S /Launch /F (chart.xlsx) >>"),
      mark(10, "Last year", "/A << /S /GoToR /F << /Type /Filespec /F (old.pdf) /UF (old.pdf) >> /D [0 /Fit] >>"),
      mark(11, "Harbour site", "/A << /S /URI /URI (https://example.org) >>"),
    ],
  };
  const { said } = await joined(tides, PLAIN);
  expect(said).toContain('With the pages: from "part 1.pdf", 5 bookmarks.');
  expect(said).toContain(
    'Bookmarks of "part 1.pdf" that open no page: "Print this table" runs a script, "Open the chart" opens the file "chart.xlsx" and "Last year" opens the file "old.pdf". They came as they were; a file they open did not come.',
  );
  expect((await joined(PLAIN, PLAIN)).said).not.toContain("Bookmarks");
});

it("says of a renamed field which file's field has its name", async () => {
  const helv = "/Helv 12 Tf 0 g";
  const renamed = (said: string): string => said.split("\n").find((l) => l.startsWith("Renamed: ")) ?? "";
  const { file, said } = await joined(form("Berth", helv, "Helvetica"), form("Berth", helv, "Helvetica"));
  expect(renamed(said)).toBe(
    'Renamed: the field "Berth" of "part 2.pdf" is now "Berth 2", as "part 1.pdf" has a field of that name too.',
  );

  // Pages brought into a file that has the name itself.
  const order = join(`${file}.ao`, "page-order.md");
  writeFileSync(order, `${readFileSync(order, "utf8").trimEnd()}\npage 1 of "part 1.pdf"\n`);
  expect(renamed((await runAo(["save", file], {})).text)).toBe(
    'Renamed: the field "Berth" of "part 1.pdf" is now "Berth 3", as whole.pdf has a field of that name itself.',
  );
});

it("says of a renamed field that another one is computed from a field of its name that did not come", async () => {
  const box = (name: string, y: number, more = ""): string =>
    `<< /Type /Annot /Subtype /Widget /FT /Tx /T (${name}) /Rect [200 ${y} 400 ${y + 20}] /P 4 0 R /F 4 ${more} >>`;
  const sum = '/AA << /C << /S /JavaScript /JS (AFSimple_Calculate\\("SUM", new Array\\("Litres"\\)\\);) >> >>';
  // `on`: the page's boxes; the first form's "Litres" has none on a page.
  const slip = (on: string): Source => ({
    catalog: "/AcroForm << /Fields [6 0 R 7 0 R] /CO [6 0 R] >>",
    pages: [{ lines: ["Fuel slip"], more: `/Annots [${on}]` }],
    more: [box("Sum", 600, sum), box("Litres", 640)],
  });
  const { said } = await joined(slip("6 0 R"), slip("6 0 R 7 0 R"));
  expect(said).toContain(
    'Renamed: the field "Litres" of "part 2.pdf" is now "Litres 2", as the field "Sum" is computed from a field of its name that is not in whole.pdf.',
  );
  expect(said).toContain('the field "Sum" of "part 2.pdf" is now "Sum 2", as "part 1.pdf" has a field of that name too.');
});

it("names the page labels a file's pages lose, and none that only number them as a viewer does", async () => {
  const labelled = (ranges: string): Source => ({
    catalog: `/PageLabels << /Nums [${ranges}] >>`,
    pages: ["Foreword", "Moorings", "Fees"].map((l) => ({ lines: [l] })),
  });
  const lost = (said: string): string => said.split("\n").find((l) => l.startsWith("Not carried: ")) ?? "";
  const { file, said } = await joined(labelled("0 << /S /r >> 1 << /S /D /St 7 /P (A-) >>"), PLAIN);
  expect(lost(said)).toBe(
    'Not carried: the page labels of "part 1.pdf", by which a viewer called its pages here "i" to "A-8": a viewer numbers the pages of whole.pdf from 1.',
  );
  expect(lost((await joined(labelled("0 << /S /D >>"), PLAIN)).said)).toBe("");

  // A file's own, once its pages change.
  const own = join(dirname(file), "own.pdf");
  writeFileSync(own, pdf(labelled("0 << /S /r >>")));
  await runAo(["open", own], {});
  const order = join(`${own}.ao`, "page-order.md");
  const lines = readFileSync(order, "utf8").split("\n");
  writeFileSync(order, lines.filter((l) => !l.includes('"Foreword"')).join("\n"));
  expect(lost((await runAo(["save", own], {})).text)).toBe(
    'Not carried: the page labels of own.pdf, by which a viewer called its pages here "ii" to "iii": a viewer numbers the pages of own.pdf from 1.',
  );
});

it("reads, marks and joins the pages after one its file lists twice by their own words", async () => {
  const pages = [{ lines: ["Harbour logo"] }, { lines: ["Moorings"] }];
  const file = written("logo.pdf", pdf({ pages, listed: [0, 0, 1] }));
  await runAo(["open", file], {});
  const text = (f: string, name: string): string => readFileSync(join(`${f}.ao`, name), "utf8");
  expect(text(file, "pages/02.md")).toContain("Moorings");
  expect(text(file, "README.md")).toContain(
    "page 1 listed again, so a viewer counts 3 pages, and each is counted once here",
  );
  writeFileSync(join(`${file}.ao`, "notes.md"), `${text(file, "notes.md")}on page 2 "Moorings": Which?\n`);
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const saved = readFileSync(file, "latin1");
  expect(saved.slice(saved.lastIndexOf("6 0 obj"))).toMatch(/^6 0 obj[^>]*\/Type \/Page[\s\S]*?\/Annots/u);

  const made = join(dirname(file), "whole.pdf");
  const said = (await runAo(["new", made, "--from", file], {})).text;
  expect(said).toContain('Not carried: page 1 of "logo.pdf" the second time that file lists it.');
  expect(text(made, "pages/02.md")).toContain("Moorings");
});

