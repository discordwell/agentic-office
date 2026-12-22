// One save that accepts or rejects a reviewer's tracked changes of a line and edits other words of the same line writes
// both: the decision is taken and the new words stand in the line, tracked in the saver's name where the save tracks.
// The reviewer's other changes of the line stay pending. A rejected deletion's words typed back stand once. Where the
// edit types others in their place, that line alone is left out, and the save's other lines are written.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { cell, decided, par, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"';
const put = (id: number, words: string): string => `<w:ins w:id="${id}" ${BY}>${run(words)}</w:ins>`;
const struck = (id: number, words: string): string =>
  `<w:del w:id="${id}" ${BY}>${run(words).replaceAll("w:t", "w:delText")}</w:del>`;
const LOOK = `<w:rPr><w:b/><w:rPrChange w:id="92" ${BY}><w:rPr/></w:rPrChange></w:rPr>`;

/** The dock's line: one insertion, one deletion, a word made bold, and a month typed over, all Odo Pelt's. */
const FUEL = par(
  run("The dock sells diesel "),
  put(90, "and petrol "),
  struck(91, "or paraffin "),
  run("to every "),
  run("visiting", LOOK),
  run(" boat from "),
  struck(93, "April"),
  put(94, "May"),
  run("."),
);
type Change = "and petrol" | "or paraffin" | "format change" | "April" | "May";
type Choice = "accept" | "reject";
const PARTS: readonly (readonly [string, (Change | null)?, ("in" | "out")?])[] = [
  ["The dock sells diesel "],
  ["and petrol ", "and petrol", "in"],
  ["or paraffin ", "or paraffin", "out"],
  ["to every visiting boat from "],
  ["April", "April", "out"],
  ["May", "May", "in"],
  ["."],
];
/** The line with the changes decided so, and the undecided ones read as `rest` reads them. */
const reads = (decisions: Partial<Record<Change, Choice>>, rest: Choice): string =>
  PARTS.map(([words, change = null, way]) =>
    change === null || ((decisions[change] ?? rest) === "accept") === (way === "in") ? words : "",
  ).join("");

const fuelFile = (block = FUEL): string =>
  wordFile("Fuel dock.docx", par(run("Open all year.")) + block + par(run("Water is free.")));

/** The same with the line in the second cell of a table's first row, over a row of its own. */
const fuelTable = (): string => {
  const grid = '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>';
  const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
  const fuel = row(par(run("Fuel")), FUEL);
  const water = row(par(run("Water")), par(run("Free")));
  return fuelFile(`<w:tbl><w:tblPr/>${grid}${row(par(run("Item")), par(run("Terms")))}${fuel}${water}</w:tbl>`);
};

/** The ↳ lines of the changes named, with the choice in place of "pending". */
const deciding = (lines: readonly string[], decisions: Partial<Record<string, Choice>>): string[] =>
  lines.map((l) => {
    const hit = Object.entries(decisions).find(([words]) => l.includes("↳") && l.includes(words));
    return hit === undefined ? l : l.replace("pending", hit[1] ?? "pending");
  });
type Pairs = readonly (readonly [string, string])[];
const typed = (words: string, pairs: Pairs): string => pairs.reduce((s, [was, now]) => s.replace(was, now), words);

/** The file saved with these decisions, and its line that holds `mark` typed over, `more` new lines under it. */
async function saved(
  file: string,
  flags: readonly string[],
  decisions: Partial<Record<string, Choice>>,
  pairs: Pairs,
  mark = "dock",
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file], {});
  editBody(file, (lines) =>
    deciding(lines, decisions).map((l) => (l.includes(mark) && !l.includes("↳") ? typed(l, pairs) : l)),
  );
  return runAo(["save", file, ...flags, "--author", "Bea Lunt"], {});
}

/** The table's row of the dock with its ↳ lines, decided so, put under the row of water, and saved. */
async function movedRow(
  file: string,
  flags: readonly string[],
  decisions: Partial<Record<string, Choice>>,
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file], {});
  editBody(file, (lines) => {
    const all = deciding(lines, decisions);
    const from = all.findIndex((l) => l.includes("| Fuel |"));
    const to = all.findIndex((l) => l.includes("| Water |"));
    return [...all.slice(0, from), all[to] ?? "", ...all.slice(from, to), ...all.slice(to + 1)];
  });
  return runAo(["save", file, ...flags], {});
}

const EDITS: readonly (readonly [string, Pairs])[] = [
  ["a word before it", [["The dock", "The north dock"]]],
  ["the word right before it", [["diesel", "kerosene"]]],
  ["the word right after it", [["to every", "for every"]]],
  ["a word after it", [[" boat from", " vessel from"]]],
  ["words before and after it", [["The dock", "Our dock"], ["every", "each"], ["boat", "vessel"]]],
];
const ALL_ACCEPTED: Partial<Record<Change, Choice>> = {
  "and petrol": "accept",
  "or paraffin": "accept",
  "format change": "accept",
  April: "accept",
  May: "accept",
};
const DECISIONS: readonly (readonly [string, Partial<Record<Change, Choice>>])[] = [
  ["an insertion rejected", { "and petrol": "reject" }],
  ["a deletion rejected", { "or paraffin": "reject" }],
  ["a changed look rejected", { "format change": "reject" }],
  ["a word typed over rejected", { April: "reject", May: "reject" }],
  ["one accepted, one rejected", { "and petrol": "accept", "or paraffin": "reject" }],
  [
    "every change rejected",
    { "and petrol": "reject", "or paraffin": "reject", "format change": "reject", April: "reject", May: "reject" },
  ],
  ["every change accepted", ALL_ACCEPTED],
];

describe.each(SAVES)("saved $how", ({ flags, how }) => {
  describe.each(DECISIONS)("%s", (_, decisions) => {
    it.each(EDITS)("and %s typed over: both are written", async (_name, pairs) => {
      const file = fuelFile();
      const out = await saved(file, flags, decisions, pairs);
      expect(out.exit, out.text).toBe(0);
      expect(wordsOf(decided(file, "accept"))).toContain(typed(reads(decisions, "accept"), pairs));
      const before = reads(decisions, "reject");
      expect(wordsOf(decided(file, "reject"))).toContain(how === "tracked" ? before : typed(before, pairs));
      const pending = bodyLines(file).filter((l) => l.includes("↳") && l.includes("by Odo Pelt"));
      expect(pending.length).toBe(5 - Object.keys(decisions).length);
      const theirs = [...mainXml(file).matchAll(/<w:(?:ins|del) [^>]*w:author="([^"]*)"/gu)].map((m) => m[1]);
      expect(theirs.includes("Bea Lunt")).toBe(how === "tracked");
    });
  });

  it("in a table's cell both are written", async () => {
    const file = fuelTable();
    const out = await saved(file, flags, { "or paraffin": "reject", "format change": "reject" }, [["every", "each"]]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(
      "The dock sells diesel and petrol or paraffin to each visiting boat from May.",
    );
    expect(mainXml(file)).not.toContain("<w:rPrChange");
  });

  it("a rejected deletion's words typed back in a table's cell stand there once", async () => {
    const file = fuelTable();
    const out = await saved(file, flags, { "or paraffin": "reject" }, [["petrol to", "petrol or paraffin to"]]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(
      "The dock sells diesel and petrol or paraffin to every visiting boat from May.",
    );
  });

  it.each<[string, Partial<Record<Change, Choice>>]>([
    ["insertion", { "and petrol": "reject" }],
    ["deletion", { "or paraffin": "reject" }],
    ["changed look", { "format change": "reject" }],
  ])("a table's row moved with the reject of the %s in it: both are written, and Reject All gives the old order", async (_, one) => {
    const file = fuelTable();
    const out = await movedRow(file, flags, one);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(`ItemTermsWaterFreeFuel${reads(one, "accept")}`);
    const old = reads(one, "reject");
    expect(wordsOf(decided(file, "reject"))).toContain(how === "tracked" ? `Fuel${old}WaterFree` : `WaterFreeFuel${old}`);
  });

  it("a table's row moved with every change in it accepted reads as the accepts leave it", async () => {
    const file = fuelTable();
    const out = await movedRow(file, flags, ALL_ACCEPTED);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(
      "WaterFreeFuelThe dock sells diesel and petrol to every visiting boat from May.",
    );
  });

  it("a new line typed under the line is written with the rejects", async () => {
    const file = fuelFile();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      deciding(lines, { "or paraffin": "reject", "and petrol": "reject" }).flatMap((l) =>
        l.includes("Water is free") ? ["Pay at the hut.", l] : [l],
      ),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(
      "The dock sells diesel or paraffin to every visiting boat from May.Pay at the hut.Water is free.",
    );
  });

  it("a rejected insertion's words taken out of the line too, and another word typed over: both are written", async () => {
    const file = fuelFile();
    const out = await saved(file, flags, { "and petrol": "reject" }, [["and petrol ", ""], ["boat", "vessel"]]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("The dock sells diesel to every visiting vessel from May.");
  });

  it("a rejected insertion's words taken out of the line, and nothing else: the reject is written", async () => {
    const file = fuelFile();
    const out = await saved(file, flags, { "and petrol": "reject" }, [["and petrol ", ""]]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("The dock sells diesel to every visiting boat from May.");
    expect(wordsOf(decided(file, "reject"))).toContain(reads({ "and petrol": "reject" }, "reject"));
  });

  it("other words typed where a rejected deletion's come back leave that line out, and the rest is saved", async () => {
    const file = fuelFile();
    await runAo(["open", file], {});
    editBody(file, (lines) =>
      deciding(lines, { "or paraffin": "reject" }).map((l) =>
        l.includes("↳") ? l : l.replace("petrol to", "petrol or kerosene to").replace("Water is", "Water and ice are"),
      ),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect(out.text).toContain('The reject puts "or paraffin" back in this line itself');
    expect(out.text).toContain('write accept on that ↳ line, which leaves "or paraffin" out');
    expect(wordsOf(decided(file, "accept"))).toContain("Water and ice are free.");
    expect(wordsOf(decided(file, "accept"))).not.toContain("kerosene");
  });

  describe("a run the reviewer moved in the line", () => {
    const half = (kind: "From" | "To", id: number): string =>
      `<w:move${kind}RangeStart w:id="${id}" ${BY} w:name="move1"/><w:move${kind} w:id="${id + 1}" ${BY}>${run("gladly ")}</w:move${kind}><w:move${kind}RangeEnd w:id="${id}"/>`;
    const MOVED = par(run("The dock "), half("From", 80), run("sells diesel "), half("To", 84), run("to every boat."));

    it.each<[Choice, Pairs, string]>([
      ["reject", [["diesel", "kerosene"]], "The dock gladly sells kerosene to every boat."],
      ["reject", [["every boat", "each vessel"]], "The dock gladly sells diesel to each vessel."],
      ["accept", [["diesel", "kerosene"]], "The dock sells kerosene gladly to every boat."],
      ["accept", [["gladly", "kindly"]], "The dock sells diesel kindly to every boat."],
    ])("%s with %j: both are written", async (choice, pairs, line) => {
      const file = fuelFile(MOVED);
      const out = await saved(file, flags, { "pending move": choice }, pairs);
      expect(out.exit, out.text).toBe(0);
      expect(wordsOf(decided(file, "accept"))).toContain(line);
      expect(mainXml(file)).not.toContain("<w:move");
    });
  });
});
