// The colours on a table's line are those of the rows as they stand once the save is done, and rows filled by turns
// stay so.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import {
  banded,
  bands,
  byRow,
  DEEP,
  edited,
  fills,
  HEAD,
  NEW,
  PALE,
  ROW,
} from "./testing/banded-table.ts";
import { ao, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bodyRows } from "./testing/state-table.ts";

afterEach(removeCopies);

describe("rows put in or taken out beside them", () => {
  describe("a row's number on a table's line", () => {
    it("names the row the same save adds at the end", async () => {
      const file = await banded();
      const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, DEEP, NEW)), (r) => [...r, ROW]);
      expect(said).not.toMatch(/not written/iu);
      expect(said).toMatch(/row added: "Lock side \| 18", filled C7D9B0$/mu);
      expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Weir steps ${PALE}`, `Slip foot ${DEEP}`, `Lock side ${NEW}`]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("gives the new row alone its colour where the other entries stay as they stood", async () => {
      const file = await banded(`cell fills ${byRow(HEAD, PALE)}, row 4 ${DEEP}, row 5 ${DEEP}`);
      const said = await edited(file, fills(`${byRow(HEAD, PALE, NEW)}, row 4 ${DEEP}, row 5 ${DEEP}`), (r) => [...r.slice(0, 2), ROW, ...r.slice(2)]);
      expect(said).not.toMatch(/not written/iu);
      expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Lock side ${NEW}`, "Mole end", `Weir steps ${DEEP}`, `Slip foot ${DEEP}`]);
    });

    it("sets the words of the new row alone, where the line names no other's", async () => {
      const file = await banded();
      const said = await edited(file, (l) => `${l} · cell text row 6 0B5345`, (r) => [...r, ROW]);
      expect(said).not.toMatch(/not written/iu);
      expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}(?= |$)(?<! on [0-9A-F]{6})/gu, ""))).toEqual([
        "Tarn quay | 12",
        "Mole end | 7",
        "Weir steps | 31",
        "Slip foot | 5",
        "Lock side on 0B5345 | 18 on 0B5345",
      ]);
    });

    it("past the rows the lines hold is refused with how many they are", async () => {
      const file = await banded();
      const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, DEEP, PALE, DEEP)), (r) => [...r, ROW]);
      expect(said).toMatch(/not written: row 7 is no row of \{[a-z0-9]+\}, which has 6 by the lines under it$/mu);
      expect(bands(file).at(-1)).toBe(`Lock side ${PALE}`);
    });
  });

  it("a new row's cell of a column whose words have colours takes its word's, and the rest of the row the line's", async () => {
    const file = await banded(`cell fills ${byRow(HEAD, PALE, DEEP, PALE, DEEP)}`, ["Quay | Rope", "Tarn quay | frayed", "Mole end | sound", "Weir steps | sound", "Slip foot | frayed"]);
    const own = readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => [...l.matchAll(/\{([a-z0-9]+)\} (frayed|sound) \|/gu)]);
    const chips = own.map((m) => `{${m[1] ?? ""}} ${m[2] === "sound" ? "93C47D" : "E06666"}`).join(", ");
    expect(await edited(file, (l) => fills(`${byRow(HEAD, PALE, DEEP, PALE, DEEP)}, ${chips}`)(l), (r) => r)).not.toMatch(/not written/iu);
    const said = await edited(file, (l) => fills(`${/cell fills ([^·]*?)(?= ·|$)/u.exec(l)?.[1] ?? ""}, row 6 ${PALE}`)(l), (r) => [...r, "  | Lock side | sound |"]);
    expect(said).toMatch(/row added: "Lock side \| sound", filled F4EFE6; "sound" filled 93C47D, as in the row of "Mole end"$/mu);
    expect(bodyRows(file, 2).at(-1)).toBe(`Lock side ${PALE} | sound 93C47D`);
  });
});

describe("rows filled by turns", () => {
  const same = <T>(x: T): T => x;

  it("a row added after the last takes the next of the two fills, and one after it the other", async () => {
    const file = await banded();
    const said = await edited(file, same, (r) => [...r, ROW, "  | Lamp stage | 23 |"]);
    expect(said).toMatch(/row added: "Lock side \| 18", filled F4EFE6, the next of the two fills its rows take by turns$/mu);
    expect(bands(file).slice(-3)).toEqual([`Slip foot ${DEEP}`, `Lock side ${PALE}`, `Lamp stage ${DEEP}`]);
    expect(said).not.toMatch(/no longer go by turns/u);
  });

  it("a row put among the others keeps every fill, and the line the receipt gives fills them by turns", async () => {
    const file = await banded();
    const said = await edited(file, same, (r) => [...r.slice(0, 3), ROW, ...r.slice(3)]);
    expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Lock side ${DEEP}`, `Weir steps ${PALE}`, `Slip foot ${DEEP}`]);
    const line = /to fill its rows by turns again, write `cell fills ([^`]+)` on the table's line/u.exec(said)?.[1] ?? "";
    expect(line).toBe(byRow(HEAD, PALE, DEEP, PALE, DEEP, PALE));
    const again = await edited(file, fills(line), same);
    expect(again).not.toMatch(/not written|by turns/iu);
    expect(bands(file).map((r) => r.slice(-6))).toEqual([PALE, DEEP, PALE, DEEP, PALE]);
  });
});

describe("a coloured row deleted", () => {
  const FILLS: Readonly<Record<string, string>> = { clear: "93C47D", silted: "E06666" };

  /** A deck whose slide 2 holds a table of ditches, each state cell filled by its word, saved twice. */
  async function ditches(): Promise<string> {
    const file = written("Ditches.pptx", new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
    const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
    const rows = ["| north ditch | clear |", "| mill cut | silted |", "| back drain | clear |"];
    writeFileSync(
      join(`${file}.ao`, "slides/01a.md"),
      [`# slide · layout "${layout}"`, "title: ditch checks", "content:", "  | ditch | state |"]
        .concat(rows.map((r) => `  ${r}`), "")
        .join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const marks = [...text.matchAll(/\{([a-z0-9]+)\} (clear|silted) \|$/gmu)];
    const fills = marks.map((m) => `{${m[1] ?? ""}} ${FILLS[m[2] ?? ""] ?? ""}`).join(", ");
    writeFileSync(path, text.replace(/^(\{[a-z0-9]+\} content · table [^\n]*)$/mu, `$1 · cell fills ${fills}`));
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  it("deletes a row whose cell colour the same edit takes off the table line, naming no cell as staying", async () => {
    const file = await ditches();
    const path = slidePath(file, 2);
    const text = readFileSync(path, "utf8");
    const gone = /\{([a-z0-9]+)\} silted \|$/mu.exec(text)?.[1] ?? "";
    expect(text).toContain(`{${gone}} E06666`);
    const edited = text
      .split("\n")
      .filter((l) => !l.includes(" mill cut |"))
      .map((l) => l.replace(`, {${gone}} E06666`, ""))
      .join("\n");
    writeFileSync(path, edited);
    const s = await ao("save", file);
    const refused = s.text.split("\n").filter((l) => l.includes("not written"));
    expect({ exit: s.exit, refused, deleted: s.text.includes("row deleted") }).toEqual({
      exit: 0,
      refused: [],
      deleted: true,
    });
    const after = readFileSync(path, "utf8");
    expect({ row: after.includes("mill cut"), fills: (after.match(/93C47D/gu) ?? []).length }).toEqual({
      row: false,
      fills: 2,
    });
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });
});

describe("a new table's", () => {
  const ROWS = "  | Leaf mould | Wood chip |\n  | Turned | Raked |\n  | Damp | Dry |";

  /** A new deck whose second slide is added with these lines, what the save said, and that slide as the file holds it. */
  async function second(name: string, ...lines: string[]): Promise<{ exit: number; said: string; held: string }> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const path = join(`${file}.ao`, "slides", "02.md");
    writeFileSync(path, [...lines, ""].join("\n"));
    const s = await ao("save", file);
    return { exit: s.exit, said: s.text, held: s.exit === 0 ? await reread(file, 2) : "" };
  }

  const HEAD = '# slide · layout "Title Only"\ntitle: Comfrey bed';

  const TABLE = "table · x 1.00 y 2.50 w 6.00 h 1.80";

  /** The table's line and each row's anchors. */
  const tableOf = (held: string): string => /^\{[a-z0-9]+\} .*table 3 × 2 .*$/mu.exec(held)?.[0] ?? "";

  const cellsOf = (held: string, words: string): string[] =>
    [...(new RegExp(`^ {2}\\| .*${words}.*$`, "mu").exec(held)?.[0] ?? "").matchAll(/\{([a-z0-9]+)\}/gu)].map((m) => m[1] ?? "");

  it("gives a new slide's table in its placeholder the fills its line names, and no header where it says so", async () => {
    const { exit, said, held } = await second(
      "Comfrey place.pptx",
      '# slide · layout "Title and Content"\ntitle: Comfrey bed',
      "content: table · no header row marked · cell fills row 3 FFE0E0",
      ROWS,
    );
    expect(exit).toBe(0);
    expect(said).toContain("content row 3 filled with FFE0E0");
    expect(tableOf(held)).toContain(" · no header row marked");
    expect(tableOf(held)).toMatch(/ · cell fills row 3 FFE0E0$/u);
  });

  it("puts a table's line copied without its own anchor in the colours of the cells it names", async () => {
    const rows = "  | {aaa111} Leaf mould | {aaa222} Wood chip |\n  | {aaa333} Turned | {aaa444} Raked |\n  | {aaa555} Damp | {aaa666} Dry |";
    const { held } = await second("Comfrey named.pptx", HEAD, `${TABLE} · cell fills row 2 E0FFE0, {aaa444} FFE0E0`, rows);
    const [turned, raked] = cellsOf(held, "Turned");
    expect(tableOf(held)).toContain(` · cell fills row 2 E0FFE0, {${raked ?? ""}} FFE0E0`);
    expect(turned).not.toBe(raked);
  });

  it("names a row, a colour or a fact a new table does not take, and writes no part of the table", async () => {
    const cases = [
      ["cell fills row 7 accent2", "row 7 is no cell of this new table, which has 3 rows"],
      ["cell fills row 2 reddish", '"reddish" is no colour'],
      ["words FFFFFF on 14304A", "\"words FFFFFF on 14304A\" is no fact a new table's line takes"],
    ];
    for (const [fact, why] of cases) {
      const { exit, said } = await second("Comfrey none.pptx", HEAD, `${TABLE} · ${fact ?? ""}`, ROWS);
      expect(exit).toBe(1);
      expect(said).toContain(why);
      expect(said).not.toContain("a table of 3 rows added");
    }
  });
});
