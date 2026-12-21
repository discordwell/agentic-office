// A word typed into an empty cell whose mark sets no font or size is set as its row's words are, else as its
// column's, else as most of the table's: in a table of two fonts it took the table's, and the receipt said it was as
// the cells around it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const face = (font: string, size: number): string =>
  `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="${size * 2}"/></w:rPr>`;
const ARIAL = face("Arial", 9);
const GEORGIA = face("Georgia", 12);
const cell = (words = "", props = ""): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p>${words === "" ? "" : `<w:r>${props}<w:t xml:space="preserve">${words}</w:t></w:r>`}</w:p></w:tc>`;
const table = (...rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${(rows[0] ?? []).map(() => '<w:gridCol w:w="2600"/>').join("")}</w:tblGrid>${rows.map((r) => `<w:tr>${r.join("")}</w:tr>`).join("")}</w:tbl><w:p/>`;

/** The file's row line that starts with `lead` changed to `now`, saved: its receipt. */
async function typed(file: string, lead: string, now: string): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  const lines = readFileSync(md, "utf8").split("\n");
  const at = lines.findIndex((l) => l.slice(9).startsWith(lead));
  expect(at, lines.join("\n")).toBeGreaterThan(0);
  writeFileSync(md, lines.map((l, k) => (k === at ? `${l.slice(0, 9)}${now}` : l)).join("\n"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
/** The font and size, in points, the run of these words sets; "none" for one it does not set. */
function setOf(file: string, words: string): string {
  const runs = mainXml(file).match(/<w:r>(?:(?!<\/w:r>)[\s\S])*<\/w:r>/gu) ?? [];
  const r = runs.find((x) => x.includes(`>${words}</w:t>`)) ?? "";
  const half = /<w:sz w:val="(\d+)"/u.exec(r)?.[1];
  return `${/w:ascii="([^"]+)"/u.exec(r)?.[1] ?? "none"} ${half === undefined ? "none" : Number(half) / 2}`;
}

it("takes its row's font and size where the table's other rows have another", async () => {
  const file = wordFile(
    "sheds.docx",
    table(
      [cell("Tool", ARIAL), cell("Shelf", ARIAL), cell("Count", ARIAL)],
      [cell("Rakes and hoes", ARIAL), cell("north wall", ARIAL), cell("12", ARIAL)],
      [cell("Ladders", GEORGIA), cell("by the door", GEORGIA), cell()],
    ),
  );
  const text = await typed(
    file,
    "| [Ladders]",
    "| [Ladders]{Georgia 12 pt} | [by the door]{Georgia 12 pt} | 7 |",
  );
  expect(setOf(file, "7")).toBe("Georgia 12");
  expect(text).toContain('"7" made Georgia, 12 pt, as the cells around it');
});

it("takes its column's in a row with no words, or whose words differ", async () => {
  const rows = [
    [cell("Tool", ARIAL), cell("Count", GEORGIA), cell("Spare", GEORGIA)],
    [cell("Rakes and long hoes", ARIAL), cell("12", GEORGIA), cell("2", GEORGIA)],
  ];
  const bare = wordFile("sheds.docx", table(...rows, [cell(), cell(), cell()]));
  await typed(bare, "|  |  |", "| Ladders | 7 | 1 |");
  expect(["Ladders", "7", "1"].map((w) => setOf(bare, w))).toEqual([
    "Arial 9",
    "Georgia 12",
    "Georgia 12",
  ]);
  const mixed = wordFile(
    "sheds.docx",
    table(...rows, [cell("Ladders of every length", ARIAL), cell("7", GEORGIA), cell()]),
  );
  await typed(
    mixed,
    "| Ladders of",
    "| Ladders of every length | [7]{Georgia 12 pt} | 1 |",
  );
  expect(setOf(mixed, "1")).toBe("Georgia 12");
});

it("sets nothing by hand in a row whose words set nothing", async () => {
  const file = wordFile(
    "sheds.docx",
    table(
      [cell("Tool", ARIAL), cell("Count", ARIAL)],
      [cell("Rakes and hoes", ARIAL), cell("12", ARIAL)],
      [cell("Ladders"), cell()],
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const md = join(`${file}.ao`, "body.md");
  const had = readFileSync(md, "utf8");
  writeFileSync(md, had.replace(/^(.*Ladders.*\|) {2}\|$/mu, "$1 7 |"));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(setOf(file, "7")).toBe("none none");
  expect(saved.text).not.toContain("as the cells around it");
});

it("takes the table's most common face where neither its row nor its column has one", async () => {
  const file = wordFile(
    "sheds.docx",
    table(
      [cell("Tool", ARIAL), cell("Shelf", ARIAL)],
      [cell("Rakes and hoes", ARIAL), cell()],
      [cell("Ladders of every length", ARIAL), cell("by the door", GEORGIA)],
      [cell("Twine", ARIAL), cell("top shelf", ARIAL)],
      [cell(), cell()],
    ),
  );
  await typed(file, "|  |  |", "|  | crate |");
  expect(setOf(file, "crate")).toBe("Arial 9");
});

it("a new row like one with an empty cell sets that cell's words as the row's", async () => {
  const file = wordFile(
    "sheds.docx",
    table(
      [cell("Tool", ARIAL), cell("Shelf", ARIAL), cell("Count", ARIAL)],
      [cell("Rakes and hoes", ARIAL), cell("north wall", ARIAL), cell("12", ARIAL)],
      [cell("Ladders", GEORGIA), cell("by the door", GEORGIA), cell()],
    ),
  );
  const row = "| [Ladders]{Georgia 12 pt} | [by the door]{Georgia 12 pt} |  |";
  await typed(file, "| [Ladders]", `${row}\n| Twine | cellar | 4 |`);
  expect(["Twine", "cellar", "4"].map((w) => setOf(file, w))).toEqual([
    "Georgia 12",
    "Georgia 12",
    "Georgia 12",
  ]);
});
