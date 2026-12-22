// A save writes the same into a workbook whatever its parts call their namespaces: a library may write ns0 for a sheet's
// own, may declare a prefix on the one element that uses it, or may give a namespace the prefix Office has for another.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { packageParts, replaceParts, savePackage } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { packageOf, textOf, unread } from "./testing/parts-read.ts";
import { officePrefixes, renamePrefixes, type Naming } from "./testing/prefixes.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const CHART = "/xl/charts/chart1.xml";
const NOTES = "/xl/drawings/vmlDrawing1.vml";
type Edits = Readonly<Record<string, (text: string) => string>>;

function store(): string {
  const s = new XSheet("Store");
  s.line(1, 1, ["Crop", "Bales"].map((v) => ({ v })));
  ["Oats", "Rye", "Corn", "Hay"].forEach((v, k) => s.line(k + 2, 1, [{ v }, { v: k + 3 }]));
  return bookFile("Store.xlsx", [s]);
}

async function saved(file: string, edits: Edits): Promise<string> {
  await runAo(["open", file, "--fresh"], NO_RENDERER);
  for (const [path, edit] of Object.entries(edits)) {
    const at = join(`${file}.ao`, path);
    const was = readFileSync(at, "utf8");
    expect(edit(was)).not.toBe(was);
    writeFileSync(at, edit(was));
  }
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  expect(unread(file)).toEqual([]);
  return file;
}

const adds =
  (...lines: readonly string[]) =>
  (text: string): string =>
    `${text.trimEnd().replace(/\n\(no charts\)$/u, "\n## Store")}\n${lines.join("\n")}\n`;
const FIRST: Edits = {
  "sheets/Store.md": adds("D1: Weigh them", "  note on B3: Said twice"),
  "charts.md": adds('chart: column "Bales" · at F2:L12 · categories A2:A5 · series B2:B5 named B1'),
};
const SECOND: Edits = {
  "sheets/Store.md": adds("D2: =SUM(B2:B5)", "  note on D2: Of the four", "insert 1 row after 2"),
  "charts.md": (text) => text.replace('"Bales"', '"Bales in store"'),
  "format.md": adds("A1:B5: table Bales", "D1:D2: bold · fill DDEEFF"),
  "book.md": adds("Yard"),
};

/** The file's parts with `edit` on the text of those `named`. */
function rewritten(file: string, named: string, edit: (xml: string) => string): string {
  const doc = packageOf(file);
  const part = packageParts(doc).find((p) => p.name === named)?.name;
  if (part === undefined) throw new Error(`no ${named}`);
  const now = edit(textOf(doc, named));
  expect(now).not.toBe(textOf(doc, named));
  const r = replaceParts(doc, [{ part, bytes: new TextEncoder().encode(now) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
  return file;
}

const partsOf = (file: string): Readonly<Record<string, string>> => {
  const doc = packageOf(file);
  const read = (name: string): string => (name.endsWith(".vml") ? textOf(doc, name) : officePrefixes(textOf(doc, name)));
  return Object.fromEntries(
    packageParts(doc)
      .filter((p) => /\.(?:xml|rels|vml)$/u.test(p.name))
      .map((p) => [p.name, read(p.name)]),
  );
};

describe("a save on a workbook", () => {
  it.each<Naming>(["numbered on the root", "on each element", "with no prefix for the root's"])(
    "writes the same with its prefixes %s",
    async (naming) => {
      const plain = await saved(store(), FIRST);
      const twin = copied(plain, "Store.xlsx");
      renamePrefixes(twin, naming, "spreadsheet");
      expect(partsOf(await saved(twin, SECOND))).toEqual(partsOf(await saved(plain, SECOND)));
    },
  );
});

it("a sheet whose own prefix is r takes a drawing, notes and a table of its own", async () => {
  const file = rewritten(store(), "/xl/worksheets/sheet1.xml", (xml) =>
    xml
      .replace(/ xmlns:r="[^"]*"/u, "")
      .replace(`xmlns="${MAIN}"`, `xmlns:r="${MAIN}"`)
      .replace(/<(\/?)(?=\w)/gu, "<$1r:"),
  );
  await saved(file, { ...FIRST, "format.md": adds("A1:B5: table Bales") });
  const sheet = officePrefixes(textOf(packageOf(file), "/xl/worksheets/sheet1.xml"));
  const own = /<(\w+):worksheet/u.exec(sheet)?.[1] ?? "";
  for (const name of ["drawing", "legacyDrawing", "tablePart"]) expect(sheet).toContain(`<${own}:${name} r:id="`);
});

describe("a chart's new title", () => {
  const TITLE = /<c:title>.*?<\/c:title>/su;
  const titled: Edits = { "charts.md": (text) => text.replace(/^chart 1: column(?: "[^"]*"| untitled)?/mu, 'chart 1: column "In store"') };

  it("goes in a chart whose own prefix is a", async () => {
    const plain = rewritten(await saved(store(), FIRST), CHART, (xml) => xml.replace(TITLE, ""));
    const twin = rewritten(copied(plain, "Store.xlsx"), CHART, (xml) =>
      xml.replace(/(<\/?|xmlns:)([ac])(?=[:=])/gu, (_, at: string, p: string) => `${at}${p === "a" ? "c" : "a"}`),
    );
    expect(partsOf(await saved(twin, titled))[CHART]).toBe(partsOf(await saved(plain, titled))[CHART]);
  });

  it("keeps the look of a title the chart words itself, whose namespace is declared there alone", async () => {
    const file = await saved(store(), FIRST);
    const look = '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1600" b="1"/></a:pPr></a:p></c:txPr>';
    rewritten(file, CHART, (xml) => xml.replace(TITLE, `<c:title><c:overlay val="0"/>${look}</c:title>`));
    renamePrefixes(file, "on each element", "spreadsheet");
    await saved(file, titled);
    expect(officePrefixes(textOf(packageOf(file), CHART))).toMatch(/<a:rPr sz="1600" b="1"\/><a:t>In store<\/a:t>/u);
  });
});

it("a look made from one that holds markup of another namespace, as a check box's does, holds it too", async () => {
  const box = '<ext uri="{C7286773-470A-42A8-94C5-96B5CB345126}" xmlns:b="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><b:xfComplement i="0"/></ext>';
  const styles = "/xl/styles.xml";
  const file = rewritten(store(), styles, (xml) =>
    xml.replace(/(<cellXfs [^>]*><xf\b[^>]*?)(?:\/>|>.*?<\/xf>)/su, `$1><extLst>${box}</extLst></xf>`),
  );
  await saved(file, { "format.md": adds("B2:B5: bold") });
  expect(textOf(packageOf(file), styles).split(box)).toHaveLength(3);
});

describe("a note whose drawing declares its prefixes on each element", () => {
  const apart = (file: string): string =>
    rewritten(file, NOTES, (xml) => xml.replace(/<x:(Row|Column|Anchor)>/gu, '<x:$1 xmlns:x="urn:schemas-microsoft-com:office:excel">'));
  const rowsOf = (file: string): (string | undefined)[] =>
    [...textOf(packageOf(file), NOTES).matchAll(/<x:Row\b[^>]*>(\d+)</gu)].map((m) => m[1]);

  it("moves with its cell", async () => {
    const file = apart(await saved(store(), FIRST));
    expect(rowsOf(file)).toEqual(["2"]);
    await saved(file, { "sheets/Store.md": adds("insert 2 rows after 2") });
    expect(rowsOf(file)).toEqual(["4"]);
  });

  it("goes with its line", async () => {
    const file = apart(await saved(store(), FIRST));
    await saved(file, { "sheets/Store.md": (text) => text.replace(/^ {2}note on B3 .*\n/mu, "") });
    expect(rowsOf(file)).toEqual([]);
  });
});
