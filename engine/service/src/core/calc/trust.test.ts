import { describe, expect, test } from "vitest";
import { TRUST_ORDER } from "@agentic-office/contracts";
import { checkAtOpen, trustCounts } from "./index.ts";
import { failing, num, row, scripted, sheet, text } from "./fixtures/calc.fixture.ts";

// One formula per row of column B, each fitting the two trusts its name gives; A1 holds 1.
const OVERLAPS = sheet([
  row(1, [["A1", "<v>1</v>"]]),
  // external and unsupported: another workbook, and a function IronCalc lacks
  row(2, [["B2", "<f>[1]R!B2&amp;BAHTTEXT(1)</f><v>x</v>", 't="str"']]),
  // unsupported and risky_feature
  row(3, [["B3", '<f>BAHTTEXT(1)&amp;TEXT(A1,"[$-409]mmmm")</f><v>x</v>', 't="str"']]),
  // risky_feature and volatile_env
  row(4, [["B4", '<f>TEXT(TODAY(),"[$-409]mmmm")</f><v>May</v>', 't="str"']]),
  // volatile_env and no_cache
  row(5, [["B5", "<f>TODAY()</f>"]]),
  // no_cache and a value the engine would dispute
  row(6, [["B6", "<f>A1+1</f>"]]),
  // disagrees: the engine says 2, the file 3
  row(7, [["B7", "<f>A1+1</f><v>3</v>"]]),
  // agrees
  row(8, [["B8", "<f>A1+1</f><v>2</v>"]]),
]);
const ENGINE = scripted({
  "1!B2": text("x"),
  "1!B3": text("x"),
  "1!B4": text("May"),
  "1!B5": num(46000),
  "1!B6": num(2),
  "1!B7": num(2),
  "1!B8": num(2),
});

describe("the trust map at open", () => {
  test("a cell that fits several trusts takes the first in TRUST_ORDER", async () => {
    const t = (await checkAtOpen(OVERLAPS.doc, OVERLAPS.model, ENGINE)).trust;
    expect(["B2", "B3", "B4", "B5", "B6", "B7", "B8"].map((a) => t.get(`1!${a}`))).toEqual([
      "external",
      "unsupported",
      "risky_feature",
      "volatile_env",
      "no_cache",
      "disagrees",
      "agrees",
    ]);
  });

  test("an evaluation that failed leaves every formula cell not_checked, whatever else it fits", async () => {
    const r = await checkAtOpen(OVERLAPS.doc, OVERLAPS.model, failing("deadline"));
    expect([r.ran, r.counts.not_checked, r.trust.size]).toEqual(["deadline", 7, 7]);
  });

  test("the counts cover every trust, in its order", async () => {
    const r = await checkAtOpen(OVERLAPS.doc, OVERLAPS.model, ENGINE);
    expect(Object.keys(trustCounts(r.trust))).toEqual([...TRUST_ORDER]);
  });

  test("a #NAME? the file did not store is a name the engine lacks: unsupported", async () => {
    const b = sheet([
      row(1, [
        ["A1", "<f>MYADDIN(1)</f><v>4</v>"],
        ["B1", "<f>SUM(Rate)</f><v>5</v>"],
      ]),
    ]);
    const engine = scripted({
      "1!A1": { kind: "error", e: "#NAME?" },
      "1!B1": { kind: "error", e: "#NAME?" },
    });
    const t = (await checkAtOpen(b.doc, b.model, engine)).trust;
    expect([t.get("1!A1"), t.get("1!B1")]).toEqual(["unsupported", "unsupported"]);
  });

  test("a circular cell is risky in a workbook that calculates iteratively, and disagrees otherwise", async () => {
    const cells = [row(1, [["A1", "<f>A1+1</f><v>100</v>"]])];
    const engine = scripted({}, { circular: ["1!A1"] });
    const iterative = sheet(cells, { calcPr: 'iterate="1"' });
    const plain = sheet(cells);
    const one = (await checkAtOpen(iterative.doc, iterative.model, engine)).trust.get("1!A1");
    const two = (await checkAtOpen(plain.doc, plain.model, engine)).trust.get("1!A1");
    expect([one, two]).toEqual(["risky_feature", "disagrees"]);
  });

  test("a spill whose anchor agrees and whose member does not makes the anchor disagree", async () => {
    const b = sheet([
      row(1, [
        ["A1", '<f t="array" ref="A1:A2">B1:B2*2</f><v>2</v>', 'cm="1"'],
        ["B1", "<v>1</v>"],
      ]),
      row(2, [
        ["A2", "<v>99</v>"],
        ["B2", "<v>2</v>"],
      ]),
    ]);
    const t = (await checkAtOpen(b.doc, b.model, scripted({ "1!A1": num(2), "1!A2": num(4) })))
      .trust;
    expect(t.get("1!A1")).toBe("disagrees");
  });

  test("every formula of a workbook that calculates with values as displayed is risky", async () => {
    const b = sheet(
      [
        row(1, [
          ["A1", "<v>1</v>"],
          ["B1", "<f>A1+1</f><v>2</v>"],
        ]),
      ],
      {
        calcPr: 'fullPrecision="0"',
      },
    );
    const t = (await checkAtOpen(b.doc, b.model, scripted({ "1!B1": num(2) }))).trust;
    expect(t.get("1!B1")).toBe("risky_feature");
  });
});
