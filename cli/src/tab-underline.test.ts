// A tab's own underline, a form's fill-in line, as Word draws it: it shows as <u>⇥</u>, a save writes it on a line's
// tab and on a new line's, and a new line [like {anchor}] takes the tabs' look of the line it copies.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, reopenedLines, removeCopies } from "./testing/files.ts";
import { mainXml, withStyles, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const BLANK =
  '<w:style w:type="character" w:customStyle="1" w:styleId="Blank"><w:name w:val="Blank"/><w:rPr><w:u w:val="single"/></w:rPr></w:style>';
const run = (inner: string, rPr = ""): string =>
  `<w:r>${rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`}${inner}</w:r>`;
const t = (s: string): string => `<w:t xml:space="preserve">${s}</w:t>`;
const TAB = "<w:tab/>";
const para = (...runs: string[]): string =>
  `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="5000"/><w:tab w:val="left" w:pos="9000"/></w:tabs></w:pPr>${runs.join("")}</w:p>`;
const BODY = [
  para(
    run(t("Owner:")),
    run(TAB, '<w:rStyle w:val="Blank"/>'),
    run(t("Phone:")),
    run(TAB, '<w:u w:val="single"/>'),
  ),
  para(run(t("Plain")), run(TAB), run(t("tab"))),
  para(run(t("Lead"), '<w:u w:val="single"/>'), run(TAB), run(t("Note"), '<w:u w:val="single"/>')),
].join("");

/** Each run of the main part. */
const RUNS = /<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>).)*?<\/w:r>/gu;
/** Whether each run that holds a tab in the paragraph holding `words` is underlined, directly or by its style. */
function tabsLined(file: string, words: string): boolean[] {
  const p = new RegExp(`<w:p\\b(?:(?!</w:p>).)*${words}(?:(?!</w:p>).)*</w:p>`, "u").exec(
    mainXml(file),
  );
  return [...(p?.[0] ?? "").matchAll(RUNS)]
    .filter((m) => m[0].includes("<w:tab/>"))
    .map((m) => /<w:u w:val="(?!none")|<w:rStyle w:val="Blank"\/>/u.test(m[0]));
}

async function opened(): Promise<string> {
  const file = wordFile("Form.docx", BODY);
  withStyles(file, BLANK);
  await runAo(["open", file], {});
  return file;
}

const anchorOf = (lines: readonly string[], words: string): string =>
  /^\{([0-9a-z]{6})\}/u.exec(lines.find((l) => l.includes(words)) ?? "")?.[1] ?? "";

describe("a tab's underline", () => {
  it("shows on an underlined tab, by its style or its own, and not on a plain tab between underlined words", async () => {
    const lines = bodyLines(await opened());
    expect(lines.find((l) => l.includes("Owner"))).toMatch(/Owner:<u>⇥<\/u>Phone:<u>⇥<\/u>$/u);
    expect(lines.find((l) => l.includes("Plain"))).toMatch(/Plain⇥tab$/u);
    expect(lines.find((l) => l.includes("Lead"))).toMatch(/<u>Lead<\/u>⇥<u>Note<\/u>$/u);
  });

  it("is written where a line now shows it, and taken off where it no longer does", async () => {
    const file = await opened();
    editBody(file, (ls) =>
      ls.map((l) =>
        l.replace("Plain⇥tab", "Plain<u>⇥</u>tab").replace("Phone:<u>⇥</u>", "Phone:⇥"),
      ),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(tabsLined(file, "Plain")).toEqual([true]);
    expect(tabsLined(file, "Owner")).toEqual([true, false]);
    const again = await reopenedLines(file);
    expect(again.find((l) => l.includes("Plain"))).toMatch(/Plain<u>⇥<\/u>tab$/u);
  });

  it("is written on a new line's tab that shows it", async () => {
    const file = await opened();
    editBody(file, (ls) => [...ls.filter((l) => l !== ""), "Signed:<u>⇥</u>Date:⇥", ""]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(tabsLined(file, "Signed")).toEqual([true, false]);
  });

  it("comes with a new line like a line whose tabs are underlined", async () => {
    const file = await opened();
    const owner = anchorOf(bodyLines(file), "Owner");
    editBody(file, (ls) => [
      ...ls.filter((l) => l !== ""),
      `[like {${owner}}] Holder:⇥Mobile:⇥`,
      "",
    ]);
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(tabsLined(file, "Holder")).toEqual([true, true]);
  });
});
