// Block alignment through compareDocs, on versions written by hand.
import { describe, expect, test } from "vitest";
import { applied, anchorOf } from "../ops/ops.fixture.ts";
import { body, lines, listOf, version, versions } from "./compare.fixture.ts";

const H = "Section 4. Reporting deadlines";
const T = "Questions go to the duty officer at the county office.";
const P1 = "Clinics shall report Class A conditions within 24 hours.";
const P2 = "Laboratories shall report positive results by the next business day.";
const P3 = "Schools shall report clusters of three or more cases each week.";
const P4 = "The board reviews these deadlines every second year.";

describe("block alignment", () => {
  test("unique blocks pair in order, and only the edited one is a change", () => {
    const { a, b } = versions(
      body([P1, P2, P3, P4]),
      body([P1, P2.replace("next", "first"), P3, P4]),
    );
    expect(lines(listOf(a, b))).toEqual([
      `changed ${JSON.stringify(P2)} → ${JSON.stringify(P2.replace("next", "first"))}`,
    ]);
  });

  test("a unique block moved out of order is a deletion and an insertion", () => {
    const { a, b } = versions(body([P1, P2, P3, P4]), body([P1, P3, P4, P2]));
    expect(lines(listOf(a, b))).toEqual([
      `deleted ${JSON.stringify(P2)}`,
      `inserted ${JSON.stringify(P2)}`,
    ]);
  });

  test("the rest of a gap pairs by similarity: an edited block pairs with its edit, not the new block beside it", () => {
    const edited = P2.replace("positive results", "every positive result");
    const added = "Pharmacies are exempt from these rules.";
    const { a, b } = versions(body([H, P2, T]), body([H, added, edited, T]));
    expect(lines(listOf(a, b))).toEqual([
      `inserted ${JSON.stringify(added)}`,
      `changed ${JSON.stringify(P2)} → ${JSON.stringify(edited)}`,
    ]);
  });

  test("two blocks of a gap pair each with its own edit, in order", () => {
    const e1 = P1.replace("24 hours", "12 hours");
    const e3 = P3.replace("three", "five");
    const { a, b } = versions(body([H, P1, P3, T]), body([H, e1, e3, T]));
    expect(lines(listOf(a, b))).toEqual([
      `changed ${JSON.stringify(P1)} → ${JSON.stringify(e1)}`,
      `changed ${JSON.stringify(P3)} → ${JSON.stringify(e3)}`,
    ]);
  });

  test("two identical paragraphs with one edited give one changed block, not two", () => {
    const d = "See the attached schedule.";
    const { a, b } = versions(body([H, d, d, T]), body([H, d, "See the revised schedule.", T]));
    expect(lines(listOf(a, b))).toEqual([
      `changed ${JSON.stringify(d)} → "See the revised schedule."`,
    ]);
  });

  test("a shared anchor pairs its blocks first, wherever their content went", () => {
    const [x, y] = ["Fees fall due each March.", "Meetings occur on Tuesdays."];
    const a = version(body([H, x, y, T]), 7);
    const b = applied(
      a,
      [
        { op: "replace_text", anchor: anchorOf(a, "Fees"), expect: x, replace: y },
        { op: "replace_text", anchor: anchorOf(a, "Meetings"), expect: y, replace: x },
      ],
      "direct",
    ).next;
    expect(lines(listOf(a, b))).toEqual([
      `rewritten ${JSON.stringify(x)} → ${JSON.stringify(y)}`,
      `rewritten ${JSON.stringify(y)} → ${JSON.stringify(x)}`,
    ]);
    const changes = listOf(a, b).changes;
    expect(changes.map((c) => c.before?.anchor === c.after?.anchor)).toEqual([true, true]);
    // The same two versions with no anchor map: the content pairs, and one block reads as moved.
    expect(lines(listOf({ doc: a.doc, anchors: null }, { doc: b.doc, anchors: null }))).toEqual([
      `deleted ${JSON.stringify(x)}`,
      `inserted ${JSON.stringify(x)}`,
    ]);
  });
});

// A pair is edited in place only while its diff keeps about an eighth of the longer block's text. Each side below
// has 32 visible characters; the kept word "keep" is 4 of them, an eighth exactly.
describe("rewrites", () => {
  const before = "keep aaaa bbbb cccc dddd eeee ffff gggg";

  test("a pair that keeps an eighth of the longer block is changed in place", () => {
    const { a, b } = versions(
      body([H, before, T]),
      body([H, "keep hhhh iiii jjjj kkkk llll mmmm nnnn", T]),
    );
    expect(listOf(a, b).changes.map((c) => c.kind)).toEqual(["changed"]);
  });

  test("a pair that keeps less than an eighth is rewritten: one deletion and one insertion", () => {
    const after = "keep hhhh iiii jjjj kkkk llll mmmm nnnnn";
    const { a, b } = versions(body([H, before, T]), body([H, after, T]));
    const [change] = listOf(a, b).changes;
    expect(change?.kind).toBe("rewritten");
    expect([change?.deleted, change?.inserted]).toEqual([[before], [after]]);
    expect([change?.wordsDeleted, change?.wordsInserted]).toEqual([8, 8]);
  });

  test("a changed pair names only the words that differ, and the totals add them up", () => {
    const { a, b } = versions(
      body([H, P1, T]),
      body([H, P1.replace("Class A conditions", "Class B diseases"), T]),
    );
    const list = listOf(a, b);
    expect(list.changes[0]).toMatchObject({
      deleted: ["A conditions"],
      inserted: ["B diseases"],
      wordsDeleted: 2,
      wordsInserted: 2,
    });
    expect(list.totals).toMatchObject({ changed: 1, wordsInserted: 2, wordsDeleted: 2 });
  });
});

// Two anchor maps minted apart can share one anchor by chance. Pairing two unrelated blocks by it would list a
// deletion and an insertion for a document compared with itself.
describe("an anchor two unrelated maps share by chance", () => {
  test("pairs nothing: a document compared with itself lists no change", () => {
    const a = version(body([H, P1, P2, P3, T]), 31);
    const b = version(body([H, P1, P2, P3, T]), 32);
    const first = a.anchors.entries[1];
    const chance = {
      entries: b.anchors.entries.map((e, i) =>
        i === 3 && first !== undefined ? { ...e, anchor: first.anchor } : e,
      ),
      retired: [],
    };
    expect(lines(listOf(a, { doc: b.doc, anchors: chance }))).toEqual([]);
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
