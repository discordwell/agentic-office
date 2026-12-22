// Words changed inside a run that another person's pending format change is on: the save writes them, and that change
// stays pending on every word it was on and that stays, each piece of the run under an id of its own. The whole save
// was refused, saying its changes broke the file's own structure.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { SAVES } from "./testing/lists.ts";
import { decided, run, wordsOf } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LINE = "The ferry leaves at noon and docks again before supper.";
const BOLDED =
  '<w:rPr><w:b/><w:rPrChange w:id="90" w:author="Odo Pelt" w:date="2026-03-02T08:00:00Z"><w:rPr/></w:rPrChange></w:rPr>';

/** A timetable with a line one long run of which Odo Pelt made bold, still to be decided. */
const timetable = (): string =>
  wordFile(
    "Ferry times.docx",
    `<w:p>${run("Until autumn: ")}${run(LINE, BOLDED)}${run(" Fares as before.")}</w:p><w:p>${run("Bring a coat.")}</w:p>`,
  );

type Pairs = readonly (readonly [string, string])[];
const swapped = (words: string, pairs: Pairs): string =>
  pairs.reduce((s, [was, now]) => s.replace(was, now), words);

/** The timetable saved with the words of its first line changed, and `more` lines put under it. */
async function saved(flags: readonly string[], pairs: Pairs, more: string[] = []): Promise<string> {
  const file = timetable();
  await runAo(["open", file], {});
  editBody(file, ([first = "", ...rest]) => [swapped(first, pairs), ...more, ...rest]);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return file;
}

/** The words of the runs whose markup holds `mark`, struck ones too. */
const wordsWith = (xml: string, mark: string): string[] =>
  [...xml.matchAll(/<w:r(?: [^>]*)?>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/gu)]
    .filter((m) => m[0].includes(mark))
    .map((m) => wordsOf(m[0].replaceAll("w:delText", "w:t")));
const changeIds = (xml: string): string[] =>
  [...xml.matchAll(/<w:rPrChange w:id="(\d+)" w:author="Odo Pelt"/gu)].map((m) => m[1] ?? "");

it("a page number under their change is taken out as a tracked change", async () => {
  const field = `<w:fldSimple w:instr=" PAGE ">${run("7", BOLDED)}</w:fldSimple>`;
  const file = wordFile("Ferry times.docx", `<w:p>${run("Sheet ")}${field}${run(" of the times.")}</w:p>`);
  await runAo(["open", file], {});
  editBody(file, ([first = "", ...rest]) => [first.replace(/⟦field[^⟧]*⟧ /u, ""), ...rest]);
  const out = await runAo(["save", file, "--track"], {});
  expect(out.exit, out.text).toBe(0);
  expect(wordsOf(decided(file, "accept"))).toBe("Sheet of the times.");
  expect(wordsOf(decided(file, "reject"))).toBe("Sheet 7 of the times.");
});

describe.each(SAVES)("saved $how", ({ flags, how }) => {
  it.each<[string, Pairs, string[]]>([
    ["one word", [["noon", "dusk"]], ["The ferry leaves at ", " and docks again before supper."]],
    [
      "two words",
      [["noon", "dusk"], ["supper", "tea"]],
      ["The ferry leaves at ", " and docks again before ", "."],
    ],
    ["the first word", [["The", "Our"]], [" ferry leaves at noon and docks again before supper."]],
    ["the last words", [["before supper.", "by tea."]], ["The ferry leaves at noon and docks again ", "."]],
    ["a word left out", [["again ", ""]], ["The ferry leaves at noon and docks ", "before supper."]],
    ["a word put in", [["leaves at", "leaves daily at"]], ["The ferry leaves ", "at noon and docks again before supper."]],
  ])("%s changed: their change stays on the words that stay", async (_, pairs, pieces) => {
    const file = await saved(flags, pairs);
    const xml = mainXml(file);
    if (how === "direct") expect(wordsWith(xml, "Odo Pelt")).toEqual(pieces);
    else expect(wordsWith(xml, "Odo Pelt").join("")).toBe(LINE);
    expect(changeIds(xml)).toContain("90");
    expect(new Set(changeIds(xml)).size).toBe(changeIds(xml).length);
    const accepted = decided(file, "accept");
    expect(wordsWith(accepted, "<w:b/>").join("")).toBe(swapped(LINE, pairs));
    expect(wordsOf(accepted)).toBe(`Until autumn: ${swapped(LINE, pairs)} Fares as before.Bring a coat.`);
  });

  it("a reject takes their look off every piece of the run", async () => {
    const xml = decided(await saved(flags, [["noon", "dusk"], ["supper", "tea"]]), "reject");
    expect(wordsWith(xml, "<w:b/>")).toEqual(how === "direct" ? ["dusk", "tea"] : []);
    if (how === "tracked") expect(wordsOf(xml)).toContain(`Until autumn: ${LINE} Fares`);
  });

  it("a comment on a word of it is written", async () => {
    const file = await saved(flags, [], ['↳ comment on "again": Ask the harbour.']);
    const xml = mainXml(file);
    expect(wordsWith(xml, "Odo Pelt")).toEqual(["The ferry leaves at noon and docks ", "again", " before supper."]);
    expect(new Set(changeIds(xml)).size).toBe(3);
    expect(bodyLines(file).join("\n")).toMatch(/comment #1 .*Ask the harbour\./u);
  });
});
