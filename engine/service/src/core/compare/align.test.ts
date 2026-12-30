// Block alignment through compareDocs, on versions written by hand.
import { describe, expect, test } from "vitest";
import { body, lines, listOf, versions } from "./compare.fixture.ts";

const H = "Section 4. Reporting deadlines";
const T = "Questions go to the duty officer at the county office.";
const P2 = "Laboratories shall report positive results by the next business day.";

describe("block alignment", () => {
  test("the rest of a gap pairs by similarity: an edited block pairs with its edit, not the new block beside it", () => {
    const edited = P2.replace("positive results", "every positive result");
    const added = "Pharmacies are exempt from these rules.";
    const { a, b } = versions(body([H, P2, T]), body([H, added, edited, T]));
    expect(lines(listOf(a, b))).toEqual([
      `inserted ${JSON.stringify(added)}`,
      `changed ${JSON.stringify(P2)} → ${JSON.stringify(edited)}`,
    ]);
  });

  test("two identical paragraphs with one edited give one changed block, not two", () => {
    const d = "See the attached schedule.";
    const { a, b } = versions(body([H, d, d, T]), body([H, d, "See the revised schedule.", T]));
    expect(lines(listOf(a, b))).toEqual([
      `changed ${JSON.stringify(d)} → "See the revised schedule."`,
    ]);
  });
});

// A pair is edited in place only while its diff keeps about an eighth of the longer block's text. Each side below
// has 32 visible characters; the kept word "keep" is 4 of them, an eighth exactly.
describe("rewrites", () => {
  const before = "keep aaaa bbbb cccc dddd eeee ffff gggg";

  test("a pair that keeps less than an eighth is rewritten: one deletion and one insertion", () => {
    const after = "keep hhhh iiii jjjj kkkk llll mmmm nnnnn";
    const { a, b } = versions(body([H, before, T]), body([H, after, T]));
    const [change] = listOf(a, b).changes;
    expect(change?.kind).toBe("rewritten");
    expect([change?.deleted, change?.inserted]).toEqual([[before], [after]]);
    expect([change?.wordsDeleted, change?.wordsInserted]).toEqual([8, 8]);
  });
});

// A row whose other cells were rewritten still pairs with its row, so a cell that did not change is not listed as
// deleted and inserted.
describe("a table row whose cells were rewritten", () => {
  const row = (...cells: string[]): string =>
    `<w:tr>${cells.map((c) => `<w:tc>${body([c])}</w:tc>`).join("")}</w:tr>`;
  test("pairs with its row, and the cell that did not change is no change", () => {
    const before = `${body([H])}<w:tbl>${row("Fee", "$4.95")}${row("Repeat visit", "$80.00", "Flat fee")}</w:tbl>${body([T])}`;
    const after = `${body([H])}<w:tbl>${row("Fee", "$4.95")}${row("Review of the board", "$80.00", "Due in March")}</w:tbl>${body([T])}`;
    const { a, b } = versions(before, after);
    expect(lines(listOf(a, b))).toEqual([
      'rewritten "Repeat visit" → "Review of the board"',
      'rewritten "Flat fee" → "Due in March"',
    ]);
  });
});
