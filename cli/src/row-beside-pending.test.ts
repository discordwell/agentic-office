// A row typed in a table beside a row that holds a reviewer's pending change: the new row takes the looks of that row
// and none of its words or marks, so it is written, directly or tracked, and the reviewer's change stays pending as it
// was. Rejecting a tracked save's changes and the reviewer's gives the table as the file had it. A row the reviewer put
// in can be deleted too, which holds both marks then, and a column can cross it.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { cell, decided, par, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const by = (id: number): string => `w:id="${id}" w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"`;
const put = (words: string, id = 90): string => `<w:ins ${by(id)}>${run(words)}</w:ins>`;
const struck = (words: string): string => `<w:del ${by(90)}>${run(words).replaceAll("w:t", "w:delText")}</w:del>`;
const BOLDED = `<w:rPr><w:b/><w:rPrChange ${by(90)}><w:rPr/></w:rPrChange></w:rPr>`;
const TALLER = `<w:trPr><w:trHeight w:val="700"/><w:trPrChange ${by(90)}><w:trPr/></w:trPrChange></w:trPr>`;
const PUT_IN = `<w:trPr><w:ins ${by(91)}/></w:trPr>`;

const row = (a: string, b: string, trPr = ""): string => `<w:tr>${trPr}${cell(par(a))}${cell(par(b))}</w:tr>`;
const grid = '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>';
const WATER = row(run("Water"), run("Free"));
/** The dock's price list, whose row on fuel is `fuel`, with the row on water under it. */
const prices = (fuel: string, under = WATER): string => {
  const table = `<w:tbl><w:tblPr/>${grid}${row(run("Item"), run("Terms"))}${fuel}${under}</w:tbl>`;
  return wordFile("Fuel dock.docx", par(run("Open all year.")) + table + par(run("Closed at dusk.")));
};
const change = (xml: string): number => (xml.match(/w:author="Odo Pelt"/gu) ?? []).length;

const CENTRED = `<w:pPr><w:jc w:val="center"/><w:pPrChange ${by(90)}><w:pPr/></w:pPrChange></w:pPr>`;

const FUELS: readonly (readonly [string, string])[] = [
  ["inserted words", row(run("Fuel"), run("Sells ") + put("diesel"))],
  ["inserted words alone in a cell", row(run("Fuel"), put("Sells diesel"))],
  ["struck words", row(run("Fuel"), run("Sells ") + struck("much ") + run("diesel"))],
  ["a word made bold", row(run("Fuel"), run("Sells ") + run("diesel", BOLDED))],
  ["another height", row(run("Fuel"), run("Sells diesel"), TALLER)],
  ["its own insertion", row(put("Fuel"), run("Sells diesel"), PUT_IN)],
  ["a paragraph centred", row(run("Fuel"), CENTRED + run("Sells diesel"))],
];

it("a reviewer's new row deleted in a tracked save is gone, and still theirs where the deletion is rejected", async () => {
  const file = prices(row(put("Fuel"), run("Sells diesel"), PUT_IN));
  const was = wordsOf(decided(file, "reject"));
  const changes = change(mainXml(file));
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.filter((l) => !l.includes("| Fuel |") && !l.includes("by Odo Pelt")));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(bodyLines(file).some((l) => l.includes("| Fuel |"))).toBe(false);
  expect(wordsOf(decided(file, "accept"))).not.toContain("Fuel");
  expect(wordsOf(decided(file, "reject"))).toBe(was);
  expect(change(mainXml(file))).toBe(changes);
});

it.each([
  ["a column added", (l: string) => `${l} Unit |`, "ItemTermsUnitFuelSells dieselUnitWaterFreeUnit"],
  ["a column deleted", (l: string) => l.replace(/ [^|]* \|$/u, ""), "ItemFuelWater"],
] as const)("%s across a reviewer's new row is written, and theirs stays pending", async (_, edit, words) => {
  const file = prices(row(put("Fuel"), put("Sells diesel", 92), PUT_IN));
  const was = wordsOf(decided(file, "reject"));
  const changes = change(mainXml(file));
  await runAo(["open", file], {});
  editBody(file, (ls) => ls.map((l) => (/^\{\w+\} \| /u.test(l) ? edit(l) : l)));
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(wordsOf(decided(file, "accept"))).toContain(words);
  expect(wordsOf(decided(file, "reject"))).toBe(was);
  expect(change(mainXml(file))).toBe(changes);
});

describe.each(SAVES)("saved $how", ({ flags, how }) => {
  it.each(FUELS)("under a row with %s a new row is written, and the change stays pending", async (_, fuel) => {
    const file = prices(fuel);
    const was = { accept: wordsOf(decided(file, "accept")), reject: wordsOf(decided(file, "reject")) };
    const changes = change(mainXml(file));
    await runAo(["open", file], {});
    const pending = bodyLines(file).filter((l) => l.includes("by Odo Pelt"));
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("| Water |") ? ["| Ice | By the bag |", l] : [l])));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const added = (words: string): string => words.replace("WaterFree", "IceBy the bagWaterFree");
    expect(wordsOf(decided(file, "accept"))).toBe(added(was.accept));
    expect(wordsOf(decided(file, "reject"))).toBe(how === "tracked" ? was.reject : added(was.reject));
    expect(change(mainXml(file))).toBe(changes);
    expect(bodyLines(file).filter((l) => l.includes("by Odo Pelt"))).toEqual(pending);
  });

  it.each(FUELS)("under a table's last row with %s a new row is written", async (_, fuel) => {
    const file = prices(fuel, "");
    await runAo(["open", file], {});
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("Closed at dusk") ? ["| Ice | By the bag |", l] : [l])));
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("IceBy the bagClosed at dusk.");
    expect(mainXml(file)).toContain('w:id="90" w:author="Odo Pelt"');
  });

  it("the change decided in the same save is decided, and the new row is written", async () => {
    const file = prices(FUELS[0]?.[1] ?? "");
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls.flatMap((l) => (l.includes("| Water |") ? ["| Ice | By the bag |", l] : [l.replace("↳ pending", "↳ reject")])),
    );
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("FuelSells IceBy the bagWaterFree");
    expect(mainXml(file)).not.toContain("Odo Pelt");
  });
});
