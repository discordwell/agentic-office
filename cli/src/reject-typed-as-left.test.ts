// A reject of a reviewer's change under a line typed as it should read afterwards: a deletion's words back at their
// place, an insertion's words gone, all of it or a part, with other words of the line edited too. The line is written as
// typed, once, and the receipt tells only the words the save edited itself. Other words typed where a rejected
// deletion's words come back read two ways, so that line is left out, and the refusal says how to write each.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { cell, decided, par, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BY = 'w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"';
const put = (id: number, words: string): string => `<w:ins w:id="${id}" ${BY}>${run(words)}</w:ins>`;
const struck = (id: number, words: string, look = ""): string =>
  `<w:del w:id="${id}" ${BY}>${run(words, look).replaceAll("w:t", "w:delText")}</w:del>`;

const LOCK = [run("Boats wait "), struck(90, "ten "), put(91, "fifteen "), run("minutes at the lower gate.")].join("");
const FUEL = [run("The dock sells diesel "), struck(90, "or paraffin "), run("to boats.")].join("");
const HOURS = [run("Open from "), struck(90, "April"), put(91, "May"), run(" to June.")].join("");
const NOTICE = [
  run("Pay at the hut. "),
  struck(90, "The keeper rings the bell twice at dusk. "),
  run("Then leave."),
].join("");
const BOAT = [run("The boat"), struck(90, "s"), run(" wait at the gate.")].join("");
const BOLD = [run("Boats wait "), struck(90, "ten ", "<w:rPr><w:b/></w:rPr>"), run("minutes.")].join("");
const TWO = [run("Wait "), struck(90, "ten "), run("minutes and "), struck(91, "then "), run("knock.")].join("");
const SAME = [run("Wait "), struck(90, "ten "), put(91, "ten long "), run("minutes.")].join("");

const inBody = (inner: string): string =>
  wordFile("Lock.docx", par(run("Open all year.")) + par(inner) + par(run("Water is free.")));
const inCell = (inner: string): string => {
  const grid = '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>';
  const row = `<w:tr>${cell(par(run("Lock")))}${cell(par(inner))}</w:tr>`;
  return wordFile("Lock.docx", `<w:tbl><w:tblPr/>${grid}${row}</w:tbl>${par(run("Water is free."))}`);
};
type Typed = readonly [shown: string, typed: string];

/** The file saved with `word` on each ↳ line `on` takes, and the line that shows `shown` typed over. */
async function saved(
  file: string,
  flags: readonly string[],
  [shown, typed]: Typed,
  word = "reject",
  on: (line: string) => boolean = () => true,
): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file], {});
  expect(bodyLines(file).some((l) => l.includes(shown))).toBe(true);
  editBody(file, (lines) =>
    lines.map((l) => {
      if (!l.includes("↳")) return l.replace(shown, typed);
      return on(l) ? l.replace("pending", word) : l;
    }),
  );
  return runAo(["save", file, ...flags, "--author", "Bea Lunt"], {});
}
const pendingOf = (file: string): string[] => bodyLines(file).filter((l) => l.includes("↳"));

const WAITS = "Boats wait fifteen minutes at the lower gate.";
const SELLS = "The dock sells diesel to boats.";
/** What the line is, how the document shows it, how it is typed, and what it read before the reviewer changed it. */
const AS_LEFT: readonly (readonly [string, string, Typed, string])[] = [
  ["both changes undone in it", LOCK, [WAITS, "Boats wait ten minutes at the lower gate."], "Boats wait ten minutes at the lower gate."],
  ["both undone and other words edited", LOCK, [WAITS, "Small boats wait ten minutes at the upper gate."], "Boats wait ten minutes at the lower gate."],
  ["both undone and a word typed right after them", LOCK, [WAITS, "Boats wait ten full minutes at the lower gate."], "Boats wait ten minutes at the lower gate."],
  ["the deleted words back", FUEL, [SELLS, "The dock sells diesel or paraffin to boats."], "The dock sells diesel or paraffin to boats."],
  ["the deleted words back, with new ones on both sides", FUEL, [SELLS, "The dock sells diesel oil or paraffin only to yachts."], "The dock sells diesel or paraffin to boats."],
  ["a month typed over with no space between, undone", HOURS, ["Open from May to June.", "Open from April to July."], "Open from April to June."],
  ["a deleted sentence back with one word changed", NOTICE, ["Pay at the hut. Then leave.", "Pay at the hut. The keeper rings the bell once at dusk. Then leave."], "Pay at the hut. The keeper rings the bell twice at dusk. Then leave."],
  ["the deleted end of a word back", BOAT, ["The boat wait at the gate.", "The boats wait at the lower gate."], "The boats wait at the gate."],
  ["deleted bold words back", BOLD, ["Boats wait minutes.", "Boats wait ten minutes there."], "Boats wait ten minutes."],
  ["words both changes hold undone", SAME, ["Wait ten long minutes.", "Wait ten minutes there."], "Wait ten minutes."],
];

describe.each(SAVES)("rejected and saved $how", ({ flags, how }) => {
  it.each(AS_LEFT)("a line typed with %s reads as typed", async (_, inner, typed, before) => {
    const file = inBody(inner);
    const out = await saved(file, flags, typed);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toBe(`Open all year.${typed[1]}Water is free.`);
    expect(wordsOf(decided(file, "reject"))).toContain(how === "tracked" ? before : typed[1]);
    expect(mainXml(file)).not.toContain('w:author="Odo Pelt"');
    expect((await runAo(["save", file], {})).text).toContain("Nothing to save");
  });

  it("in a table's cell too", async () => {
    const file = inCell(LOCK);
    const out = await saved(file, flags, [WAITS, "Boats wait ten minutes at the upper gate."]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("Boats wait ten minutes at the upper gate.");
  });

  it("a line typed with one of two deletions back has both back", async () => {
    const file = inBody(TWO);
    const out = await saved(file, flags, ["Wait minutes and knock.", "Wait ten minutes and knock hard."]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("Wait ten minutes and then knock hard.");
  });

  it("a line typed with the deleted words back beside new ones left pending keeps those pending", async () => {
    const file = inBody(LOCK);
    const typed: Typed = [WAITS, "Boats wait ten fifteen minutes at the upper gate."];
    const out = await saved(file, flags, typed, "reject", (l) => l.includes("deletion"));
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(typed[1]);
    expect(pendingOf(file).filter((l) => l.includes("insertion by Odo Pelt"))).toHaveLength(1);
  });

  it("bold words typed back plain are bold again, as the reject leaves them", async () => {
    const file = inBody(BOLD);
    await saved(file, flags, ["Boats wait minutes.", "Boats wait ten minutes there."]);
    expect(bodyLines(file).find((l) => l.includes("Boats"))).toContain("Boats wait **ten** minutes there.");
  });

  it.each<[string, string, Typed, string, string]>([
    ["another number", LOCK, [WAITS, "Boats wait eleven minutes at the lower gate."], "ten", "eleven"],
    ["a part of them", FUEL, [SELLS, "The dock sells diesel or kerosene to boats."], "or paraffin", "or kerosene"],
  ])("%s typed where the deleted words come back is left out, with how to write each reading", async (_, inner, typed, theirs, mine) => {
    const file = inBody(inner);
    const before = mainXml(file);
    const out = await saved(file, flags, typed);
    expect(out.exit).toBe(1);
    expect(out.text).toContain(`The reject puts "${theirs}" back in this line itself, where your line has "${mine}"`);
    expect(out.text).toContain(`write accept on that ↳ line, which leaves "${theirs}" out`);
    expect(mainXml(file)).toBe(before);
    editBody(file, (lines) => lines.map((l) => (l.includes("deletion") ? l.replace("reject", "accept") : l)));
    const again = await runAo(["save", file, ...flags, "--author", "Bea Lunt"], {});
    expect(again.exit, again.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain(typed[1]);
  });

  it("a word that holds a rejected deletion's letter is typed elsewhere in the line", async () => {
    const file = inBody(BOAT);
    const out = await saved(file, flags, ["The boat wait at the gate.", "The boat wait at the gate as usual."]);
    expect(out.exit, out.text).toBe(0);
    expect(wordsOf(decided(file, "accept"))).toContain("The boats wait at the gate as usual.");
  });
});

it("the receipt tells the rejects alone where the save edits no word itself", async () => {
  const out = await saved(inBody(LOCK), [], [WAITS, "Boats wait ten minutes at the lower gate."]);
  expect(out.text).toContain("2 changes, made directly");
  expect(out.text).toContain("rejected rev:90, deletion by Odo Pelt · now: Boats wait ten minutes at the lower gate.");
  expect(out.text).not.toContain("→");
});
