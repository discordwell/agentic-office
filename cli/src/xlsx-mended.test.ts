// Three things earlier versions of ao left in workbooks: a second list of a sheet's tables and a table whose headings are
// numbers, which Excel repairs, and notes drawn under prefixes their part does not declare, which no parser reads. The next save of such a file, whatever it
// changes, writes them right and says so once.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { repairedLists, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { packageOf, textOf, unread } from "./testing/parts-read.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const SHEET = "/xl/worksheets/sheet1.xml" as PartName;
const VML = "/xl/drawings/commentsDrawing1.vml" as PartName;
/** A note's shape as earlier versions wrote it into any drawing. */
const SHAPE =
  '<v:shape id="_x0000_s1027" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>2, 15, 0, 2, 4, 15, 4, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>';

/** The file with one of its parts through `edit`. */
function rewritten(file: string, part: PartName, edit: (xml: string) => string): void {
  const was = textOf(packageOf(file), part);
  const now = edit(was);
  expect(now).not.toBe(was);
  const r = replaceParts(packageOf(file), [{ part, bytes: new TextEncoder().encode(now) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}

/** The receipt of a save after `edit` of the folder's file `path`. */
async function saved(file: string, path: string, edit: (text: string) => string): Promise<string> {
  await runAo(["open", file, "--fresh"], NO_RENDERER);
  const at = join(`${file}.ao`, path);
  const was = readFileSync(at, "utf8");
  writeFileSync(at, edit(was));
  expect(readFileSync(at, "utf8")).not.toBe(was);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
  return r.text;
}

/** The lines of a receipt that say what was put right in the file. */
const putRight = (receipt: string): string[] => receipt.split("\n").filter((line) => line.includes("Put right in the file"));

/** A sheet Store with two tables, each in a list of its own. */
async function twoLists(): Promise<string> {
  const s = new XSheet("Store");
  s.line(1, 1, ["Crop", "Bales"].map((v) => ({ v })));
  s.line(2, 1, [{ v: "Oats" }, { v: 7 }]);
  s.line(3, 1, [{ v: "Rye" }, { v: 2 }]);
  s.line(1, 5, ["Name", "Hours"].map((v) => ({ v })));
  s.line(2, 5, [{ v: "Quince" }, { v: 4 }]);
  s.line(3, 5, [{ v: "Medlar" }, { v: 6 }]);
  const file = bookFile("Store.xlsx", [s]);
  await saved(file, "format.md", (text) => `${text.trimEnd()}\nA1:B3: table Bales\nE1:F3: table Hours\n`);
  rewritten(file, SHEET, (xml) =>
    xml.replace(/<tableParts count="2">(<tablePart [^>]*>)/u, '<tableParts count="1">$1</tableParts><tableParts count="1">'),
  );
  return file;
}

const listsOf = (file: string): string[] => textOf(packageOf(file), SHEET).match(/<tableParts\b.*?<\/tableParts>/gu) ?? [];

describe("a sheet with two lists of its tables", () => {
  it("has one with both after the next save, which says so once", async () => {
    const file = await twoLists();
    expect(repairedLists(packageOf(file))).toEqual([{ name: SHEET.slice(1), detail: "it holds <tableParts> twice" }]);
    const receipt = await saved(file, "sheets/Store.md", (text) => text.replace("Oats", "Barley"));
    expect(putRight(receipt)).toEqual([expect.stringContaining('"Store" held two lists of its tables')]);
    expect(listsOf(file)).toEqual([expect.stringMatching(/^<tableParts count="2">(?:<tablePart [^>]*r:id="rId\d+"\/>){2}<\/tableParts>$/u)]);
    expect(repairedLists(packageOf(file))).toEqual([]);
    expect(putRight(await saved(file, "sheets/Store.md", (text) => text.replace("Barley", "Oats")))).toEqual([]);
  });

  it("takes a third table into it", async () => {
    const file = await twoLists();
    await saved(file, "sheets/Store.md", (text) => text.replace(/\n*$/u, "\n\n6 | Shed | Doors\n7 | North | 2\n8 | South | 3\n"));
    const receipt = await saved(file, "format.md", (text) => `${text.trimEnd()}\nA6:B8: table Sheds\n`);
    expect(putRight(receipt)).toEqual([]);
    expect(listsOf(file)).toEqual([expect.stringMatching(/^<tableParts count="3">/u)]);
  });
});

describe("a table whose headings are numbers", () => {
  const rowOf = (file: string): unknown[] => {
    const m = modelOf(new Uint8Array(readFileSync(file)));
    if (typeof m === "string") throw new Error(m);
    return [1, 2, 3, 4].map((col) => m.model.sheets[0]?.cells.get(1, col)).map((c) => (c?.formula == null ? c?.input : [c.input, c.cached]));
  };

  /** A sheet Rain with the table Falls over A1:C3, headed Month, the number 2025 and =B1+1, of which D1 asks B1's kind. */
  async function years(): Promise<string> {
    const s = new XSheet("Rain");
    s.line(1, 1, [{ v: "Month" }, { v: "2025" }, { v: "2026" }]);
    s.line(2, 1, [{ v: "May" }, { v: 7 }, { v: 8 }]);
    s.line(3, 1, [{ v: "June" }, { v: 2 }, { v: 3 }]);
    s.put(1, 4, { f: "IF(B1=2025,1,0)", v: 1 });
    const file = bookFile("Rain.xlsx", [s]);
    await saved(file, "format.md", (text) => `${text.trimEnd()}\nA1:C3: table Falls\n`);
    rewritten(file, SHEET, (xml) =>
      xml
        .replace(/<c r="B1"[^>]*>.*?<\/c>/u, '<c r="B1"><v>2025</v></c>')
        .replace(/<c r="C1"[^>]*>.*?<\/c>/u, '<c r="C1"><f>B1+1</f><v>2026</v></c>')
        .replace(/(<c r="D1"[^>]*>.*?<v>)0/u, "$11"),
    );
    return file;
  }

  it("has them as text after the next save, which says so once and works out again what reads them", async () => {
    const file = await years();
    const receipt = await saved(file, "sheets/Rain.md", (text) => text.replace("June", "July"));
    expect(putRight(receipt)).toEqual([expect.stringContaining("the headings of the table Falls are its columns' names as text now: B1, C1 (was =B1+1)")]);
    const text = (s: string) => ({ kind: "text", s });
    const reads = [{ kind: "formula", text: "=IF(B1=2025,1,0)" }, { kind: "number", n: 0 }];
    expect(rowOf(file)).toEqual([text("Month"), text("2025"), text("2026"), reads]);
    expect(putRight(await saved(file, "sheets/Rain.md", (was) => was.replace("July", "June")))).toEqual([]);
  });

  it("is left as it is by an open alone", async () => {
    const file = await years();
    const was = readFileSync(file);
    await runAo(["open", file, "--fresh"], NO_RENDERER);
    expect(readFileSync(file).equals(was)).toBe(true);
  });
});

describe("notes drawn under prefixes their part does not declare", () => {
  const broken = (): string => {
    const file = copied(join(import.meta.dirname, "testing", "openpyxl-note.xlsx"), "Crates.xlsx");
    rewritten(file, VML, (vml) => vml.replace("</xml>", `${SHAPE}</xml>`));
    expect(unread(file)).toEqual([expect.stringContaining("prefix v is not bound")]);
    return file;
  };

  it("are read again after the next save, which says so once", async () => {
    const file = broken();
    const receipt = await saved(file, "sheets/Crates.md", (text) => text.replace("Upper", "Middle"));
    expect(putRight(receipt)).toEqual([expect.stringContaining('the notes of "Crates"')]);
    expect(unread(file)).toEqual([]);
    expect(textOf(packageOf(file), VML)).toContain(SHAPE);
    expect(putRight(await saved(file, "sheets/Crates.md", (text) => text.replace("Middle", "Upper")))).toEqual([]);
  });

  it("are as they were after an undo of that save", async () => {
    const file = broken();
    const was = readFileSync(file);
    await saved(file, "sheets/Crates.md", (text) => text.replace("Upper", "Middle"));
    const r = await runAo(["undo", file], NO_RENDERER);
    expect(r.exit, r.text).toBe(0);
    expect(readFileSync(file).equals(was)).toBe(true);
  });

  it("take another note in the save that mends them", async () => {
    const file = broken();
    const receipt = await saved(file, "sheets/Crates.md", (text) =>
      text.replace(/^( {2}note on A2.*)$/mu, "$1\n  note on B3 by Store desk: Weigh them"),
    );
    expect(putRight(receipt)).toHaveLength(1);
    expect(unread(file)).toEqual([]);
  });
});
