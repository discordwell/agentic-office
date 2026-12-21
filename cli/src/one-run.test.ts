// A sentence reworded in a direct save is one run again where its words share one look, as one typed: the save joins the
// pieces its own changes parted. A word of another look keeps its run, two runs the file held side by side stay two,
// and a tracked save keeps each change its own.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;

/** A one-paragraph file of `runs` whose line is changed by `edit` and saved: the paragraph's runs, by their words. */
async function saved(
  runs: readonly string[],
  edit: (line: string) => string,
  track: readonly string[] = [],
): Promise<string[]> {
  const file = wordFile("Groyne.docx", `<w:p>${runs.join("")}</w:p>`);
  await runAo(["open", file, ...track], {});
  editBody(file, (ls) => ls.map((l) => (/^\{\w+\} (?!⟦)/u.test(l) ? edit(l) : l)));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  return (mainXml(file).match(/<w:r>[\s\S]*?<\/w:r>/gu) ?? []).map((r) =>
    r.replace(/<[^>]+>/gu, "").replaceAll("&amp;", "&"),
  );
}

const WAS = "The groyne is a low wall of stone laid across the beck.";
const NOW = "The groyne means any bank of stone or turf that stands across the beck, less its gate.";

describe("a reworded sentence", () => {
  it("is one run in a direct save where its words share one look", async () => {
    expect(await saved([run(WAS)], (l) => l.replace(WAS, NOW))).toEqual([NOW]);
    const bold = "<w:b/>";
    expect(await saved([run(WAS, bold)], (l) => l.replace(WAS, NOW))).toEqual([NOW]);
  });

  it("keeps the run of a word in another look, and the runs beside words it left alone", async () => {
    const parts = [run("The "), run("groyne", "<w:i/>"), run(" is a low wall. "), run("Heed the tide.")];
    const now = await saved(parts, (l) => l.replace("is a low wall", "means any low bank"));
    expect(now).toEqual(["The ", "groyne", " means any low bank. ", "Heed the tide."]);
  });

  it("keeps each change its own in a tracked save", async () => {
    const now = await saved([run(WAS)], (l) => l.replace(WAS, NOW), ["--track"]);
    expect(now.length).toBeGreaterThan(3);
  });
});
