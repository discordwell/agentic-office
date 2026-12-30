// What a save that tracks its changes writes: each kind of change in Word's own form, which accepts to what the same
// save writes without tracking and rejects to the file before it, beside what the file had pending already.
import { describe, expect, it, test } from "vitest";
import { each } from "../testing/each.ts";
import { body, marks, reviewed, turned } from "../testing/word-marks.ts";
import { file, laidOut, lines, p, saved, under, written } from "../testing/word-folder.ts";
import { HEADING, para, partOf, run, SECTION_END, table, tracked, word } from "../testing/word.ts";

type Lines = (lines: string[]) => readonly string[];
const without = (...words: string[]): Lines => (all) => all.filter((l) => !words.some((w) => l.includes(w)));
const isTable = (l: string): boolean => /^\{\w{6}\} (?:\[[^\]]*\] )?(?:⟦table|\|)/u.test(l);

/** A body whose simple fields are in runs, the one form a field has that was struck. */
const inRuns = (xml: string): string => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  return xml.replace(/<w:fldSimple w:instr="([^"]*)">(.*?)<\/w:fldSimple>/gu, (_, code: string, shown: string) => `${char("begin")}<w:r><w:instrText xml:space="preserve">${code}</w:instrText></w:r>${char("separate")}${shown}${char("end")}`);
};

const SHED = file(
  para(run("Pump shed"), { props: HEADING }),
  p("The pump runs at night."),
  p("Check the strainer weekly."),
  table([["Part", "Size"], ["Strainer", "20 cm"], ["Inlet pipe", "3 m"]]),
  para(`${run("Its plan is on page ")}<w:fldSimple w:instr=" PAGEREF plan ">${run("4")}</w:fldSimple>${run(".")}`),
  p("Kept by the warden."),
);

describe("a tracked save writes Word's own marks, which accept to the direct save and reject to the file before", () => {
  const cells = ["¶ ins", "ins", "¶ ins", "ins"];
  const gone = ["¶ del", "del", "¶ del", "del"];
  const forms: readonly (readonly [string, readonly string[], Lines])[] = [
    ["words put in", ["ins"], written(["runs at", "runs quietly at"])],
    ["words taken out", ["del"], written([" at night", ""])],
    ["words changed", ["del", "ins"], written(["at night", "at dawn"])],
    ["words in another look", ["rPrChange"], written(["The pump", "The **pump**"])],
    ["a line in another style", ["pPrChange"], written(["Check the", "## Check the"])],
    ["a line made an item", ["pPrChange"], written([/\} Check the/u, "} - Check the"])],
    ["a new line", ["¶ ins", "ins"], under("at night", "Prime it first.")],
    ["a new last line in another look", ["¶ ins", "pPrChange", "ins"], under("Kept by", "# Sump")],
    ["a line taken out", ["¶ del", "del"], without("Check the")],
    ["a line with a field taken out", ["¶ del", "del", "del", "del"], without("Its plan")],
    ["a line cut in two", ["del", "¶ ins", "ins"], (all) => all.flatMap((l) => (l.includes("Check the") ? [l.replace(" weekly.", ""), "weekly."] : [l]))],
    ["a line moved", ["¶ moveFrom", "moveFrom", "¶ moveTo", "moveTo"], (all) => [all[0] ?? "", all[2] ?? "", all[1] ?? "", ...all.slice(3)]],
    ["a new row", ["row ins", ...cells], under("| Strainer", "| Seal kit | 4 cm |")],
    ["a row taken out", ["row del", ...gone], without("| Strainer")],
    ["a new table", ["row ins", ...cells, "row ins", ...cells], under("at night", "| Tool | Task |", "| Wrench | Nuts |")],
    ["a table taken out", ["row del", ...gone, "row del", ...gone, "row del", ...gone], (all) => all.filter((l) => !isTable(l))],
    ["a cell's words", ["del", "ins"], written(["| 3 m |", "| 4 m |"])],
    ["a new column", ["tblGridChange", ...Array.from({ length: 3 }, () => ["tcPrChange", "tcPrChange", "cellIns", "¶ ins", "ins"]).flat()], written(["Size |", "Size | Lot |"], ["cm |", "cm | A |"], ["3 m |", "3 m | B |"])],
    ["a column taken out", ["tblGridChange", ...Array.from({ length: 3 }, () => ["tcPrChange", "cellDel", "¶ del", "del"]).flat()], written(["Part | Size |", "Part |"], ["| 20 cm |", "|"], ["| 3 m |", "|"])],
    ["a row's height", ["row trPrChange"], written(["} | Strainer", "} [height 30 pt] | Strainer"])],
    ["a cell's shading", ["tcPrChange"], written(["| Strainer", "| [shaded FFEE00] Strainer"])],
    ["columns in other widths", ["tblGridChange", ...Array<string>(6).fill("tcPrChange")], written(["150 pt, 150 pt", "100 pt, 200 pt"])],
    ["margins of the page", ["sectPrChange"], written(["margins 72 pt", "margins 54 pt"])],
  ];
  it("has the marks that Word gives it, is the direct save once accepted, and the file as it was once rejected", () =>
    each(forms, async (_, form, typed) => {
      const direct = await saved(SHED, typed);
      const { pending, accepted, rejected } = await reviewed(SHED, typed);
      expect([pending.problems, marks(pending.xml())]).toEqual([[], form]);
      expect(pending.xml().match(/w:author="(?!Ann Teal")/gu)).toBeNull();
      expect(body(accepted.file)).toBe(body(direct.file));
      // A page whose size alone says that it stands upright says so in words where its change is recorded.
      expect(inRuns(body(rejected.file)).replace(' w:orient="portrait"', "")).toBe(inRuns(body(SHED)));
    }));
});

test("another author's pending changes stay byte for byte through a tracked save beside them and either decision of it", async () => {
  const hers = tracked("ins", 73, "quietly ");
  const line = '<w:p><w:pPr><w:rPr><w:ins w:id="71" w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"/></w:rPr></w:pPr>';
  const made = file(p("Pump shed"), `${line}${tracked("ins", 72, "Drain it in spring.")}</w:p>`, para(run("The pump runs ") + hers + run("at night.")), p("Check the strainer."));
  const done = await reviewed(made, (all) => under("Check the inlet", "Prime it first.")(written(["at night", "at dawn"], ["the strainer", "the inlet strainer"])(all) as string[]));
  for (const { file: now } of Object.values(done)) for (const held of [line, tracked("ins", 72, "Drain it in spring."), hers]) expect(partOf(now)).toContain(held);
});

describe("a tracked save marks the fewest words that differ", () => {
  const cut = async (was: string, now: string): Promise<string> => {
    const { pending } = await reviewed(file(p(was)), written([was, now]));
    const words = pending.xml().replace(/<w:(?:del|ins) [^>]*>/gu, (m) => (m.startsWith("<w:del") ? "[-" : "[+")).replace(/<\/w:(?:del|ins)>/gu, "]");
    return words.replace(/<[^>]*>/gu, "").replace(/^\s*/u, "");
  };
  it("and keeps those that stay between them", () =>
    each([
      ["a kept word between two changed ones stays", "Oats and rye.", "Barley and spelt.", "[-Oats][+Barley] and [-rye][+spelt]."],
      ["a list that grows round its words keeps them", "The ropes and oars are dried.", "The sails, ropes, oars and buckets are dried.", "The [+sails, ]ropes[- and][+,] oars [+and buckets ]are dried."],
      ["words added in one place are one insertion", "The gate is shut.", "The gate by the slip is shut.", "The gate [+by the slip ]is shut."],
      ["a sentence written anew is struck whole and typed whole", "The keys hang in the porch by the door.", "Ask a warden, who has one set.", "[-The keys hang in the porch by the door][+Ask a warden, who has one set]."],
      ["a sentence between two rewritten ones stays", "The keys hang in the porch by the door. Stop. The skiff is dried every spring.", "Ask the warden, who carries a set. Stop. Nobody rows after dusk or in fog.", "[-The keys hang in the porch by the door][+Ask the warden, who carries a set]. Stop. [-The skiff is dried every spring][+Nobody rows after dusk or in fog]."],
    ], async (_, was, now, marked) => {
      expect(await cut(was, now)).toBe(marked);
    }));
});

describe("one's own pending changes and a later save", () => {
  const later = async (typed: Lines, then: Lines): Promise<string> => {
    const first = await saved(SHED, typed, { tracked: true });
    return body((await saved(first.file, then, { tracked: true })).file);
  };
  it("words written over in one's own insertion leave one insertion", async () => {
    const xml = await later(under("at night", "Prime it before a start."), written(["before a start", "before each dry start"]));
    expect([marks(xml), xml.includes("Prime it before each dry start.")]).toEqual([["¶ ins", "ins"], true]);
  });
  it("a deletion taken back and a line taken out again leave no change", async () => {
    for (const [typed, then] of [
      [written([" at night", ""]), written(["runs.", "runs at night."])],
      [under("at night", "Prime it first."), without("Prime it")],
    ] as const)
      expect(marks(await later(typed, then))).toEqual([]);
  });
  it("a direct save keeps what they record of the file before them", async () => {
    const first = await saved(SHED, written(["Check the strainer", "**Check** the strainer"], [/\} The pump/u, "} ## The pump"], ["margins 72 pt", "margins 54 pt"]), { tracked: true });
    const second = await saved(first.file, written(["**Check**", "***Check***"], ["## The", "### The"], ["margins 54 pt", "margins 60 pt"]));
    expect(marks(second.xml())).toEqual(["pPrChange", "rPrChange", "sectPrChange"]);
    expect(body((await saved(second.file, turned("reject"))).file).replace(' w:orient="portrait"', "")).toBe(body(SHED));
  });
});
