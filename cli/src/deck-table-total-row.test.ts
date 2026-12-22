// A new slide table whose last row is the total of the rows above it has that row set apart by the table's style, bold
// under a rule, by its label or by its sums in any language; the last row of any other table is a row like the others,
// after a table with a total too.
import { afterEach, describe, expect, it } from "vitest";
import { ao, pieceAdded } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { newDeck, slideOf } from "./testing/new-deck.ts";

afterEach(removeCopies);

const table = (...rows: readonly string[]): string => `content: table\n${rows.map((r) => `  | ${r} |`).join("\n")}`;
const slide = (...rows: readonly string[]): string => `# slide · layout "Title and Content"\ntitle: Hay by field\n${table(...rows)}`;

/** Whether the last row of slide n's table is set apart as its total. */
const apart = (file: string, n: number): boolean =>
  slideOf(file, n).slide.pieces.find((p) => p.table != null)?.table?.flags.lastRow === true;

describe("the last row of a new table", () => {
  it.each([
    ["labelled a total", ["Field | Bales", "Long acre | about 40", "Mill field | 60", "**Total** | about 100"]],
    ["that sums the amounts above it", ["Feld | Ballen", "Langacker | 1.250", "Mühlfeld | 940", "Anger | 310", "Zusammen | 2.500"]],
    ["whose sums hold in two columns", ["Field | Bales | Cost", "Long acre | 40 | £120.50", "Mill field | 60 | £180", "Both | 100 | £300.50"]],
    ["whose shares make a hundred", ["Field | Share", "Long acre | 33%", "Mill field | 33%", "The rest | 33%", "The farm | 100%"]],
  ])("%s is set apart", async (_, rows) => {
    const { file } = await newDeck(slide(...rows));
    expect(apart(file, 2)).toBe(true);
  });

  it.each([
    ["of figures of its own", ["Field | Bales", "Long acre | 40", "Mill field | 60", "Low meadow | 80"]],
    ["that counts on", ["Step | Day", "Cut | 1", "Turn | 2", "Bale | 3"]],
    ["named by a year", ["Year | Bales", "2029 | 40", "2030 | 60", "2031 | 100"]],
    ["of words", ["Field | Who", "Long acre | Oda", "Mill field | Piet", "Low meadow | Oda"]],
  ])("%s is a row like the others", async (_, rows) => {
    const { file } = await newDeck(slide(...rows));
    expect(apart(file, 2)).toBe(false);
  });

  it("is judged for each table by itself, not by the deck's other tables", async () => {
    const { file } = await newDeck(slide("Field | Bales", "Long acre | 40", "Mill field | 60", "Total | 100"), '# slide · layout "Title and Content"\ntitle: Who cuts');
    pieceAdded(file, 3, table("Field | Who", "Long acre | Oda", "Mill field | Piet"));
    expect((await ao("save", file)).exit).toBe(0);
    expect([apart(file, 2), apart(file, 3)]).toEqual([true, false]);
  });
});
