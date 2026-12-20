// No lines on a table whose rows draw lines of their own, in each row's table property exceptions (w:tblPrEx, as Word
// writes borders that differ by row), takes the rows' lines off too, so no row draws a line as the receipt says.
// Tracked, each such row keeps its exceptions as they were in a w:tblPrExChange (ECMA-376 17.13.5.35) of the table's
// one change, which rejecting gives back.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { decided, heldBy, tableChanges, tableProps } from "./testing/table-change.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (s: string): string => `<w:p><w:r><w:t>${s}</w:t></w:r></w:p>`;
const SIDES = ["top", "left", "bottom", "right", "insideH", "insideV"];
/** A row's exceptions that draw single lines on every side, as Word writes a row's own borders. */
const EXCEPTIONS = `<w:tblPrEx><w:tblBorders>${SIDES.map(
  (s) => `<w:${s} w:val="single" w:sz="8" w:space="0" w:color="auto"/>`,
).join("")}</w:tblBorders></w:tblPrEx>`;
const cell = (x: string): string =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(x)}</w:tc>`;
const row = (ex: string, ...words: string[]): string =>
  `<w:tr>${ex}${words.map(cell).join("")}</w:tr>`;
const BODY =
  p("Jetty dues") +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>` +
  row("", "Berth", "Tide", "Fee") +
  row(EXCEPTIONS, "Kelmar", "4", "12") +
  row(EXCEPTIONS, "Ostrey", "7", "9") +
  `</w:tbl>${p("Paid at the gate.")}`;

const LINE = /w:val="single"/u;
const unlined = (ls: string[]): string[] =>
  ls.map((l) => l.replace(/\[(widths [^\]]*)\] ⟦table/u, "[no lines · $1] ⟦table"));
/** Each row's w:tblPrEx, as markup. */
const exceptions = (xml: string): string[] =>
  [...xml.matchAll(/<w:tblPrEx>[\s\S]*?<\/w:tblPrEx>(?=<w:(?:trPr|tc)[ >])/gu)].map((m) => m[0]);

describe("no lines on a table whose rows draw lines of their own", () => {
  it("takes the rows' lines off too", async () => {
    const file = wordFile("Tolls.docx", BODY);
    await runAo(["open", file], {});
    editBody(file, unlined);
    expect((await runAo(["save", file], {})).text).toContain("table set: no lines");
    expect(mainXml(file)).not.toMatch(LINE);
  });

  it("tracked, keeps each row's lines as they were in its w:tblPrExChange, in the table's one change", async () => {
    const file = wordFile("Tolls.docx", BODY);
    const before = tableProps(mainXml(file));
    await runAo(["open", file], {});
    editBody(file, unlined);
    expect((await runAo(["save", file, "--track"], {})).text).toContain("table set: no lines");
    const [stamp] = tableChanges(mainXml(file));
    expect(stamp).toMatchObject({ author: "Agent", missing: [] });
    const change = `<w:tblPrExChange w:id="\\d+" w:author="Agent" w:date="${stamp?.date}">`;
    const recorded = `${change}${EXCEPTIONS}</w:tblPrExChange></w:tblPrEx>$`;
    expect(exceptions(mainXml(file))).toEqual([
      expect.stringMatching(new RegExp(recorded, "u")),
      expect.stringMatching(new RegExp(recorded, "u")),
    ]);
    expect(tableProps(mainXml(file)).join("")).not.toMatch(LINE);
    expect(await heldBy(file)).toBe("1 pending change (Agent 1)");
    expect(tableProps(decided(file, "accept")).join("")).not.toMatch(LINE);
    expect(tableProps(decided(file, "reject"))).toEqual(before);
  });
});
