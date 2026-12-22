// Words changed inside a run that another person's pending format change is on: the save writes them, and that change
// stays pending on the whole phrase as it reads now, the new words in it too, so its reject leaves none of them in the
// look it gave. Directly the run stays one; tracked, each piece of it has the change under an id of its own.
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
  it.each<[string, Pairs]>([
    ["one word", [["noon", "dusk"]]],
    ["two words", [["noon", "dusk"], ["supper", "tea"]]],
    ["the first word", [["The", "Our"]]],
    ["the last words", [["before supper.", "by tea."]]],
    ["every word", [[LINE, "None today!"]]],
    ["a word left out", [["again ", ""]]],
    ["a word put in", [["leaves at", "leaves daily at"]]],
  ])("%s changed: their change is on the phrase as it reads now", async (_, pairs) => {
    const file = await saved(flags, pairs);
    const xml = mainXml(file);
    const standing = xml.replaceAll(/<w:del .*?<\/w:del>/gsu, "");
    const now = wordsWith(standing, "Odo Pelt");
    if (how === "direct") expect(now).toEqual([swapped(LINE, pairs)]);
    else expect(now.join("")).toBe(swapped(LINE, pairs));
    expect(changeIds(xml)).toContain("90");
    expect(new Set(changeIds(xml)).size).toBe(changeIds(xml).length);
    const quote = bodyLines(file).filter((l) => l.includes("format change by Odo Pelt"));
    expect(quote).toEqual([expect.stringContaining(swapped(LINE, pairs).slice(0, 10))]);
    const accepted = decided(file, "accept");
    expect(wordsWith(accepted, "<w:b/>").join("")).toBe(swapped(LINE, pairs));
    expect(wordsOf(accepted)).toBe(`Until autumn: ${swapped(LINE, pairs)} Fares as before.Bring a coat.`);
  });

  it("a reject takes their look off the whole phrase", async () => {
    const xml = decided(await saved(flags, [["noon", "dusk"], ["supper", "tea"]]), "reject");
    expect(wordsWith(xml, "<w:b/>")).toEqual([]);
    const words = how === "direct" ? LINE.replace("noon", "dusk").replace("supper", "tea") : LINE;
    expect(wordsOf(xml)).toContain(`Until autumn: ${words} Fares`);
  });

  it.each([
    ["The", "Our", "Your"],
    ["noon", "dusk", ""],
  ])("%j typed over as %j goes to %j in the next save, still under their change", async (was, now, then) => {
    const file = await saved(flags, [[was, now]]);
    editBody(file, ([first = "", ...rest]) => [first.replace(`${now} `, then === "" ? "" : `${then} `), ...rest]);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const words = LINE.replace(`${was} `, then === "" ? "" : `${then} `);
    const standing = mainXml(file).replaceAll(/<w:del .*?<\/w:del>/gsu, "");
    expect(wordsWith(standing, "Odo Pelt").join("")).toBe(words);
    expect(changeIds(mainXml(file))).toContain("90");
    expect(wordsWith(decided(file, "reject"), "<w:b/>")).toEqual([]);
  });

  it("a word typed right after the phrase is not under their change", async () => {
    const file = await saved(flags, [["supper.**", "supper.** All"]]);
    expect(wordsWith(mainXml(file), "Odo Pelt")).toEqual([LINE]);
    expect(wordsOf(decided(file, "accept"))).toContain(`${LINE} All Fares`);
  });

  it("a word of a link under their change is changed", async () => {
    const link = `<w:hyperlink w:anchor="times">${run(LINE, BOLDED)}</w:hyperlink>`;
    const file = wordFile("Ferry times.docx", `<w:p>${run("See: ")}${link}${run(" Fares as before.")}</w:p>`);
    await runAo(["open", file], {});
    editBody(file, ([first = "", ...rest]) => [first.replace("noon", "dusk"), ...rest]);
    const out = await runAo(["save", file, ...flags], {});
    expect(out.exit, out.text).toBe(0);
    const standing = mainXml(file).replaceAll(/<w:del .*?<\/w:del>/gsu, "");
    expect(wordsWith(standing, "Odo Pelt").join("")).toBe(LINE.replace("noon", "dusk"));
  });

  it("a comment on a word of it is written", async () => {
    const file = await saved(flags, [], ['↳ comment on "again": Ask the harbour.']);
    const xml = mainXml(file);
    expect(wordsWith(xml, "Odo Pelt")).toEqual(["The ferry leaves at noon and docks ", "again", " before supper."]);
    expect(new Set(changeIds(xml)).size).toBe(3);
    expect(bodyLines(file).join("\n")).toMatch(/comment #1 .*Ask the harbour\./u);
  });
});
