// Where a section ends stands its page, and the header and footer it shows: each word there is the section's own to
// change, a new break splits one section in two, and what a page shows changes only where a line says so.
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { bare, file, itemOf, laidOut, listed, p, saved, under, written } from "../testing/word-folder.ts";
import { ends, PAGE, refers, sectioned, sectionsOf, shown } from "../testing/word-sections.ts";
import { reviewed, words } from "../testing/word-marks.ts";

const LANDSCAPE = PAGE.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"');
const BREAK = "⟦section break · next page⟧";
const onBreak = (now: (line: string) => string) => (lines: string[]) => lines.map((l) => (l.includes("⟦section break") ? now(l) : l));
/** Three sections: the first with its own header and footer, the second with its own header, the third with its own footer. */
const survey = (): Uint8Array =>
  sectioned(p("Soil survey") + ends("", refers("header", "H1") + refers("footer", "F1")) + p("Clay lies deep.") + ends("", refers("header", "H2")) + p("Pits dug."), refers("footer", "F3"), {
    H1: p("Cover"),
    F1: p("Draft 4"),
    H2: p("Survey"),
    F3: p("Annex 2"),
  });
const SHOWN = [["Cover", "Draft 4"], ["Survey", "Draft 4"], ["Survey", "Annex 2"]];
/** Every line of the text without its name, the document's last one too. */
const all = async (f: Uint8Array): Promise<string[]> => ((await laidOut(f)).get("body.md") ?? "").trimEnd().split("\n").map(bare);
/** Two sections of one page set-up, the first with these properties beside its page. */
const two = (more: string): Uint8Array => file(p("The hall opens at nine.") + ends("", "", more) + p("Bring a cup."));

describe("a section's page", () => {
  it("stands on the line where the section ends", async () => {
    const lines = await all(sectioned(p("Plan.") + ends("", "", LANDSCAPE) + p("List."), "", {}));
    expect(lines).toEqual(["Plan.", `[A4 landscape · margins 72 pt] ${BREAK}`, "List.", "[A4 portrait · margins 72 pt] ⟦end of the document⟧"]);
  });
  it("ended by an empty item of a list takes no number, and by an item with words the item's own", async () => {
    const numbers = async (words: string): Promise<(string | undefined)[]> => {
      const last = p(words, `${itemOf(7)}<w:sectPr>${PAGE}</w:sectPr>`);
      return (await all(listed(file(p("Oars.", itemOf(7)), last, p("Keys.", itemOf(7))), { 7: [["decimal", "%1."]] }))).flatMap((l) => /⟨(\d+)\.⟩/u.exec(l)?.[1] ?? []);
    };
    expect([await numbers(""), await numbers("Skiffs.")]).toEqual([["1", "2"], ["1", "2", "3"]]);
  });
  it("turned to landscape swaps its sides and turns its margins with the paper", async () => {
    const sides = PAGE.replace('w:top="1440" w:right="1440"', 'w:top="1000" w:right="1200"');
    const now = sectionsOf((await saved(two(sides), onBreak((l) => l.replace("portrait", "landscape")))).file)[0];
    expect(now).toMatch(/<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"\/>/u);
    expect(now).toMatch(/w:top="1440" w:right="1000" w:bottom="1200" w:left="1440"/u);
  });
  it("changed keeps what the line does not say", () =>
    each([
      ["the line between its columns and the start it writes", '<w:type w:val="nextPage"/>', '<w:cols w:num="2" w:sep="1" w:space="600"/>', ["portrait", "landscape"], undefined],
      ["the line between them as it gets another column", "", '<w:cols w:num="2" w:sep="1" w:space="600"/>', ["2 columns", "3 columns"], '<w:cols w:num="3" w:sep="1" w:space="600"/>'],
      ["columns of their own widths where its text stays as wide", "", '<w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="6000" w:space="426"/><w:col w:w="2600"/></w:cols>', ["margins 72 pt", "margins 60 pt top, 72 pt right, 72 pt bottom, 72 pt left"], undefined],
      ["each column's share of a text that gets wider", "", '<w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="6000" w:space="426"/><w:col w:w="2600"/></w:cols>', ["margins 72 pt", "margins 60 pt"], '<w:col w:w="6319" w:space="449"/><w:col w:w="2738"/>'],
    ], async (_, start, cols, [was = "", now = ""], columns = cols) => {
      const after = sectionsOf((await saved(two(start + PAGE + cols), onBreak((l) => l.replace(was, now)))).file)[0];
      expect(after).toContain(columns);
      expect(after).toContain(start);
    }));
  it("is the one its own line gives where a paragraph with a break ends the file, and the section before keeps its own", async () => {
    const s = await saved(file(p("Plan.") + ends("Last words.")), (lines) => lines.map((l) => l.replace("[A4 portrait · margins 72 pt] ⟦end", "[A5 landscape · margins 72 pt] ⟦end")));
    expect(sectionsOf(s.file).map((x) => /<w:pgSz [^>]*>/u.exec(x)?.[0])).toEqual(['<w:pgSz w:w="11906" w:h="16838"/>', '<w:pgSz w:w="11906" w:h="8391" w:orient="landscape"/>']);
  });
});

describe("page numbers of a section", () => {
  const COUNTED = `${PAGE}<w:pgNumType w:fmt="lowerRoman" w:start="3"/>`;
  it("say on its line where they start, take another start, and go on where the words are taken off, in the format they had", async () => {
    expect(await words(two(COUNTED))).toContain(`[A4 portrait · margins 72 pt · page numbers from 3] ${BREAK}`);
    const at = async (now: string) => /<w:pgNumType[^>]*>/u.exec(sectionsOf((await saved(two(COUNTED), onBreak((l) => l.replace(" · page numbers from 3", now)))).file)[0] ?? "")?.[0];
    expect(await at(" · page numbers from 1")).toBe('<w:pgNumType w:fmt="lowerRoman" w:start="1"/>');
    expect(await at("")).toBe('<w:pgNumType w:fmt="lowerRoman"/>');
  });
  it("change directly in a tracked save, which says so, while its margins wait", async () => {
    const s = await saved(two(COUNTED), onBreak((l) => l.replace("margins 72 pt · page numbers from 3", "margins 60 pt · page numbers from 1")), { tracked: true });
    const was = /<w:sectPrChange.*?<\/w:sectPrChange>/su.exec(s.xml())?.[0] ?? "";
    expect([was.includes('w:top="1440"'), was.includes('w:start="1"')]).toEqual([true, true]);
    expect(s.told).toMatch(/page number/u);
  });
});

describe("how a section starts", () => {
  it("is said by the break before it", () =>
    each([
      ["continuous", "continuous"],
      ["odd page", "oddPage"],
      ["even page", "evenPage"],
    ], async (word, type) => {
      const s = await saved(two(PAGE), written([BREAK, `⟦section break · ${word}⟧`]));
      expect(sectionsOf(s.file).map((x) => /<w:type w:val="(\w+)"/u.exec(x)?.[1])).toEqual([undefined, type]);
      expect(sectionsOf((await saved(s.file, written([`⟦section break · ${word}⟧`, BREAK]))).file)[1]).not.toContain("w:type");
    }));
  it("has four words, and another one is refused with them", async () => {
    const s = await saved(two(PAGE), written([BREAK, "⟦section break · left page⟧"]));
    expect(s.problems[0]?.said).toMatch(/next page.*continuous.*even page.*odd page/u);
  });
});

describe("a new section break", () => {
  it("splits a section: each part has its page, columns, header and footer, and the others stay as they were", async () => {
    const f = sectioned(p("Soil survey") + p("Clay lies deep.") + ends("", refers("header", "H1"), `${PAGE}<w:cols w:num="2" w:space="500"/>`) + p("Pits dug."), "", { H1: p("Cover") });
    const s = await saved(f, under("Soil survey", BREAK));
    const now = sectionsOf(s.file);
    expect(now).toHaveLength(3);
    expect(now.map((x) => x.includes('w:num="2"'))).toEqual([true, true, false]);
    expect(shown(s.file)).toEqual([["Cover", ""], ["Cover", ""], ["Cover", ""]]);
  });
  it("leaves a first page of its own and the numbers' start with the first part", async () => {
    const s = await saved(file(p("Cover.") + p("Body.") + ends("", "", `${PAGE}<w:pgNumType w:fmt="decimal" w:start="1"/><w:titlePg/>`) + p("End.")), under("Cover.", BREAK));
    expect(sectionsOf(s.file).map((x) => [x.includes("w:titlePg"), x.includes("w:start")])).toEqual([[true, true], [false, false], [false, false]]);
  });
  it("takes a page of its own typed before it", async () => {
    const s = await saved(file(p("Plan.") + p("Wide list.") + p("End.")), under("Wide list.", "[landscape] ⟦section break · next page⟧"));
    expect(sectionsOf(s.file).map((x) => x.includes("landscape"))).toEqual([true, false]);
  });
  it("where a section has its own footer: the one that says own footer has it", () =>
    each([
      ["the part before it", (l: string[]) => under("Pits dug.", `[own footer] ${BREAK}`, "More pits.")(l), [...SHOWN, ["Survey", "Annex 2"]], 2],
      ["the last part", (l: string[]) => under("Pits dug.", BREAK, "More pits.")(l), [...SHOWN, ["Survey", "Annex 2"]], 3],
    ], async (_, typed, now, own) => {
      const s = await saved(survey(), typed);
      expect(shown(s.file)).toEqual(now);
      expect(sectionsOf(s.file)[own]).toContain("w:footerReference");
    }));
  it("is refused right before another break, which would leave a section with nothing in it", async () => {
    const s = await saved(survey(), under("Clay lies deep.", BREAK));
    expect(s.problems.map((x) => x.at)).toEqual([{ file: "body.md", line: 4 }]);
  });
  it("waits in a tracked save: accepted it is there, rejected the file is as it was, both with every page's own footer", async () => {
    const f = survey();
    const r = await reviewed(f, under("Pits dug.", BREAK, "More pits."));
    expect(shown(r.accepted.file)).toEqual([...SHOWN, ["Survey", "Annex 2"]]);
    expect(shown(r.rejected.file)).toEqual(SHOWN);
    expect(await words(r.rejected.file)).toEqual(await words(f));
  });
});

describe("a break taken out", () => {
  /** Lines without the section break that ends after `text`, and without `text`. */
  const gone = (text: string, words = true) => (lines: string[]) => {
    const k = lines.findIndex((l) => l.includes(text));
    return lines.filter((_, i) => i !== k + 1 && !(words && i === k));
  };
  it("with all its section's words leaves the other pages what they show", async () => {
    expect(shown((await saved(survey(), gone("Clay lies deep."))).file)).toEqual([SHOWN[0], SHOWN[2]]);
  });
  it("in a tracked save waits with the words, and is refused where the next pages show its header", async () => {
    const own = sectioned(p("Soil survey") + ends("", refers("header", "H1")) + p("Clay lies deep.") + ends("", refers("header", "H2")) + p("Pits dug."), refers("header", "H3"), { H1: p("Cover"), H2: p("Survey"), H3: p("Annex") });
    const r = await reviewed(own, gone("Clay lies deep."));
    expect([shown(r.accepted.file), shown(r.rejected.file)]).toEqual([[["Cover", ""], ["Annex", ""]], shown(own)]);
    const s = await saved(survey(), gone("Clay lies deep."), { tracked: true });
    expect([shown(s.file), s.problems.map((x) => x.at)]).toEqual([SHOWN, [{ file: "body.md", line: 4 }]]);
  });
  it("of a section with words is refused with what its pages would lose", async () => {
    const s = await saved(survey(), gone("Soil survey", false));
    expect(s.problems[0]?.said).toMatch(/header/u);
  });
  it("of a section that shows what the next one shows goes, and the words join it", async () => {
    const f = file(p("One.") + ends("") + p("Two."));
    expect(await words((await saved(f, (lines) => lines.filter((l) => !l.includes("⟦section break")))).file)).toEqual(["One.", "Two."]);
  });
});
