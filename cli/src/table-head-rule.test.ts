// A table typed in body.md as Markdown has it, a rule of dashes under its first row (`|---|:-:|`), is one table of its
// rows alone: the rule is no row, and its colons set their columns' alignment. It is read so with or without a space
// beside a bar or a bar at the ends, and under the first row of a table that stands. A row of single dashes, which says
// there is nothing there, stays.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, inserted, removeCopies } from "./testing/files.ts";
import { flowOf } from "./testing/flow.ts";
import { aoMade } from "./testing/lists.ts";
import { cell, decided, par, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const row = (...cells: string[]): string => `<w:tr>${cells.map((c) => cell(par(run(c)))).join("")}</w:tr>`;
const PARTS =
  '<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  `${row("Part", "Finish")}${row("Rail", "Galvanised")}</w:tbl>`;
const yard = (): string => wordFile("Yard.docx", par(run("Berths")) + PARTS + par(run("Closed at dusk.")));

const HEAD = "| Berth | Width | Notes |";
const ROWS = ["| North | 4 m | Electricity |", "| Total | 9 m | Two berths |"];
const TABLE = "[Berth | Width | Notes / North | 4 m | Electricity / Total | 9 m | Two berths]";
const STANDS = "[Part | Finish / Rail | Galvanised]";

/** The file with these lines typed after the line that holds `after`, saved, and what the save said. */
async function typed(file: string, after: string, lines: readonly string[], ...flags: string[]): Promise<string> {
  await runAo(["open", file], {});
  editBody(file, inserted(after, ...lines));
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  expect((await runAo(["save", file], {})).text).toMatch(/^Nothing to save/u);
  return out.text;
}

/** The alignment of the paragraph that holds these words, "" for none of its own. */
function side(file: string, words: string): string {
  const p = (mainXml(file).match(/<w:p>.*?<\/w:p>|<w:p .*?<\/w:p>/gsu) ?? []).filter((x) => wordsOf(x) === words);
  expect(p, words).toHaveLength(1);
  return /<w:jc w:val="(\w+)"/u.exec(p[0] ?? "")?.[1] ?? "";
}

describe("a table typed with a rule under its first row", () => {
  it.each([
    ["dashes alone", [HEAD, "|---|---|---|", ...ROWS]],
    ["spaces beside the bars", [HEAD, "| --- | ----- | --- |", ...ROWS]],
    ["no space beside a bar", ["|Berth|Width|Notes|", "|---|---|---|", "|North|4 m|Electricity|", ROWS[1] ?? ""]],
    ["no bar at the ends", [HEAD, "--- | --- | ---", ...ROWS].map((l) => l.replace(/^\| | \|$/gu, ""))],
    ["its ⟦table⟧ line above", ["⟦table · 3 columns⟧", HEAD, "|---|---|---|", ...ROWS]],
    ["{+} on each line", [HEAD, "|---|---|---|", ...ROWS].map((l) => `{+} ${l}`)],
  ])("is one table of its rows alone: %s", async (_, lines) => {
    const file = yard();
    await typed(file, "Closed at dusk", lines);
    expect(flowOf(mainXml(file))).toEqual(["Berths", STANDS, "Closed at dusk.", TABLE, ""]);
  });

  it("is one table tracked, and leaves nothing once rejected", async () => {
    const file = yard();
    await typed(file, "Berths", [HEAD, "|---|---|---|", ...ROWS, "", "The parts:"], "--track");
    expect(flowOf(decided(file, "accept"))).toEqual(["Berths", TABLE, "The parts:", STANDS, "Closed at dusk."]);
    expect(flowOf(decided(file, "reject"))).toEqual(["Berths", STANDS, "Closed at dusk."]);
  });

  it("is one table with its first row as its header in a new document", async () => {
    const file = await aoMade("New.docx", ["# Berths", "", HEAD, "|---|---|---|", ...ROWS, "", "Closed at dusk."]);
    expect(flowOf(mainXml(file))).toEqual(["Berths", TABLE, "Closed at dusk."]);
    expect(mainXml(file).match(/<w:tblHeader/gu)).toHaveLength(1);
  });

  it.each([[[]], [["--track"]]])("sets each column as the rule's colons say %j", async (flags) => {
    const file = yard();
    await typed(file, "Closed at dusk", [HEAD, "|:---|:---:|---:|", ...ROWS], ...flags);
    expect(["Berth", "North"].map((w) => side(file, w))).toEqual(["", ""]);
    expect(["Width", "4 m", "9 m"].map((w) => side(file, w))).toEqual(["center", "center", "center"]);
    expect(["Notes", "Electricity"].map((w) => side(file, w))).toEqual(["right", "right"]);
  });

  it("keeps a column of figures on the left where the rule says so", async () => {
    const file = await aoMade("New.docx", [HEAD, "|---|:---|---|", ...ROWS]);
    expect(["Width", "4 m", "9 m"].map((w) => side(file, w))).not.toContain("right");
  });

  it("lets a cell's own alignment stand over its column's", async () => {
    const file = yard();
    await typed(file, "Closed at dusk", [HEAD, "|---|:-:|---|", "| North | [right-aligned] 4 m | Electricity |"]);
    expect(["Width", "4 m"].map((w) => side(file, w))).toEqual(["center", "right"]);
  });
});

describe("a rule typed under the first row of a table that stands", () => {
  it("is no row and changes nothing", async () => {
    const file = yard();
    const was = mainXml(file);
    await typed(file, "| Part |", ["|---|---|"]);
    expect(mainXml(file)).toBe(was);
  });

  it("sets the columns its colons name", async () => {
    const file = yard();
    await typed(file, "| Part |", ["|---|---:|"]);
    expect(flowOf(mainXml(file))).toEqual(["Berths", STANDS, "Closed at dusk."]);
    expect(["Part", "Rail", "Finish", "Galvanised"].map((w) => side(file, w))).toEqual(["", "", "right", "right"]);
  });
});

it.each(["| - | - | - |", "| – | – | – |", "| -- | -- | -- |"])("keeps the row %s", async (dashes) => {
  const file = yard();
  await typed(file, "Closed at dusk", [HEAD, dashes, ...ROWS]);
  const cells = dashes.slice(2, -2);
  expect(flowOf(mainXml(file))[3]).toBe(TABLE.replace(" / ", ` / ${cells} / `));
});

it("keeps a line of dashes under a line that is no row", async () => {
  const file = yard();
  await typed(file, "Closed at dusk", ["North | South", "---", "Both are dredged."]);
  expect(flowOf(mainXml(file)).slice(3)).toEqual(["North | South", "---", "Both are dredged."]);
});
