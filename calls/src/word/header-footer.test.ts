// A line of header-footer.md is a paragraph of the header or footer that the sections named in its [ ] show: a new one
// makes the header, own header or own footer on a section's line copies the one shown, and words take the text back.
import { DEFAULT_LIMITS, offStops, openPackage, readDocument } from "@agentic-office/service/core";
import { describe, expect, it } from "vitest";
import { each } from "../testing/each.ts";
import { bare, cell, file, grid, laidOut, p, saved, type WordSaved } from "../testing/word-folder.ts";
import { ends, PAGE, refers, sectioned, sectionsOf, shown, storyPart } from "../testing/word-sections.ts";
import { marks } from "../testing/word-marks.ts";
import { field, para, partOf, run } from "../testing/word.ts";

const hf = "header-footer.md";
/** The header and footer lines of the file as they read, without their names. */
const stories = async (f: Uint8Array): Promise<string[]> => ((await laidOut(f)).get(hf) ?? "").trimEnd().split("\n").map(bare);
/** The folder saved with these lines after the header's and footer's own. */
const typed = (f: Uint8Array, ...now: string[]): Promise<WordSaved> => saved(f, { [hf]: (lines) => [...lines, ...now] });
/** The line where section `at` ends (0 is the last) with `was` as `now`. */
const setup = (was: string, now: string) => (lines: string[]) => lines.map((l) => (l.includes("⟦end of the document⟧") ? l.replace(was, now) : l));
const plain = file(p("Boats are tied at both ends."));
const PAGES = "Page ⟦field PAGE⟧ of ⟦field NUMPAGES⟧";
/** Two letters, the first with a footer that the second shows too. */
const letters = (footer = p("Ref 0412")): Uint8Array => sectioned(p("Letter one.") + ends("", refers("footer", "F1")) + p("Letter two."), "", { F1: footer });

describe("a header or footer the file lacks", () => {
  it("is made by its line, in Word's own style with the page fields that count", async () => {
    const s = await typed(plain, `[section 1 · header · right-aligned] ${PAGES}`, "[section 1 · footer] Ferry times⇥⇥⟦field PAGE⟧");
    expect(await stories(s.file)).toEqual(['[section 1 · header · right-aligned] Page ⟦field PAGE: "1"⟧ of ⟦field NUMPAGES: "1"⟧', '[section 1 · footer] Ferry times⇥⇥⟦field PAGE: "1"⟧']);
    expect([partOf(s.file, storyPart(s.file, 0, "header")), partOf(s.file, storyPart(s.file, 0, "footer"))]).toEqual([
      expect.stringMatching(/<w:pStyle w:val="Header"\/>/u),
      expect.stringMatching(/<w:pStyle w:val="Footer"\/>/u),
    ]);
    expect(partOf(s.file, "/word/styles.xml")).toMatch(/w:styleId="Footer".*?<w:tab w:val="center" w:pos="4513"\/><w:tab w:val="right" w:pos="9026"\/>/su);
  });
  it("takes the file's own header style, whatever its name in the file", async () => {
    const own = sectioned(p("Tides."), "", {}, { styles: '<w:style w:type="paragraph" w:styleId="Kopfzeile"><w:name w:val="header"/></w:style>' });
    const s = await typed(own, "[section 1 · header] Ferry times");
    expect(partOf(s.file, storyPart(s.file, 0, "header"))).toContain('<w:pStyle w:val="Kopfzeile"/>');
  });
  it("made for the first section shows on the second, and one made for the second leaves the first without", async () => {
    const both = file(p("One.") + ends("") + p("Two."));
    expect(shown((await typed(both, "[section 1 · header] Hall")).file)).toEqual([["Hall", ""], ["Hall", ""]]);
    expect(shown((await typed(both, "[section 2 · header] Hall")).file)).toEqual([["", ""], ["Hall", ""]]);
  });
  it("is typed with what a body line is typed with", () =>
    each([
      ["the kind alone on its line, each line under it a paragraph", ["[header · right-aligned]", "Kiln log", "firing book two", "[footer]", "kept dry"], ["[section 1 · header · right-aligned] Kiln log", "[section 1 · header · right-aligned] firing book two", "[section 1 · footer] kept dry"]],
      ["its style said too", ["[section 1 · header] [Header] Kiln log"], ["[section 1 · header] Kiln log"]],
      ["look words after its place", ["[section 1 · header] [right-aligned] Kiln log"], ["[section 1 · header · right-aligned] Kiln log"]],
      ["a sign that is text", ["[section 1 · header] \\[Draft] Kiln log"], ["[section 1 · header] \\[Draft] Kiln log"]],
      ["the kind and a colon", ["header: Kiln log", "footer: [centered] kept dry"], ["[section 1 · header] Kiln log", "[section 1 · footer · centered] kept dry"]],
    ], async (_, lines, now) => {
      expect(await stories((await typed(plain, ...lines)).file)).toEqual(now);
    }));
  it("is refused with what it cannot hold, with a line that saves", () =>
    each([
      ["a word that is no look", "[section 1 · footer · page numbers from 2] Kiln log"],
      ["another style's name", "[section 1 · footer · Heading 1] Kiln log"],
      ["no kind at all", "Kiln log"],
    ], async (_, line) => {
      const s = await typed(plain, line);
      expect(s.outcome).not.toBe("saved");
      const again = await typed(plain, s.problems[0]?.instead ?? "");
      expect((await stories(again.file))[0]).toMatch(/Kiln log$/u);
    }));
});

describe("a first page of its own", () => {
  it("is made by its line, or by the section's words, which leave it empty", async () => {
    const s = await typed(plain, "[section 1 · first-page header · centered] Cover", "[section 1 · header] Every page");
    expect([sectionsOf(s.file)[0]?.includes("<w:titlePg/>"), partOf(s.file, storyPart(s.file, 0, "header", "first")).includes("Cover")]).toEqual([true, true]);
    const t = await saved(s.file, { "body.md": setup(" · different first page", "") });
    expect(sectionsOf(t.file)[0]).not.toContain("<w:titlePg/>");
    const u = await saved(plain, { "body.md": setup("] ⟦end", " · different first page] ⟦end"), [hf]: () => ["[section 1 · header] Every page"] });
    expect(await stories(u.file)).toEqual(["[section 1 · first-page header]", "[section 1 · header] Every page"]);
  });
  it("and even pages are shown where the file draws them, and left out where it only names them", async () => {
    const own = refers("footer", "F1") + refers("footer", "F2", "first") + refers("footer", "F3", "even");
    const parts = { F1: p("Every"), F2: p("First"), F3: p("Even") };
    expect(await stories(sectioned(p("Tides."), own, parts))).toEqual(["[section 1 · footer] Every"]);
    const all = sectioned(p("Tides."), own, parts, { more: `${PAGE}<w:titlePg/>`, settings: "<w:evenAndOddHeaders/>" });
    expect((await stories(all)).sort()).toEqual(["[section 1 · even-page footer] Even", "[section 1 · first-page footer] First", "[section 1 · footer] Every"]);
  });
});

describe("a section's own footer", () => {
  const OWN = setup("footer as the section before", "own footer");
  it("asked for on the section's line is a copy of the one it showed, with its links, and later saves change it alone", async () => {
    const s = await saved(letters(), { "body.md": OWN });
    expect(await stories(s.file)).toEqual(["[section 1 · footer] Ref 0412", "[section 2 · footer] Ref 0412"]);
    const t = await saved(s.file, { [hf]: (l) => l.map((x) => x.replace("section 2 · footer] Ref 0412", "section 2 · footer] Ref 0415")) });
    expect(shown(t.file)).toEqual([["", "Ref 0412"], ["", "Ref 0415"]]);
  });
  it("takes its words in the save that asks for it", async () => {
    const s = await saved(letters(), { "body.md": OWN, [hf]: (l) => [...l, "[section 2 · footer] Ref 0415", "[section 2 · footer] Two pages"] });
    expect(shown(s.file)).toEqual([["", "Ref 0412"], ["", "Ref 0415Two pages"]]);
  });
  it("is refused as a line alone, which says how to ask for it", async () => {
    const s = await typed(letters(), "[section 2 · footer] Ref 0415");
    expect(s.problems[0]?.said).toMatch(/own footer/u);
  });
  it("turned back shows the one before again, and its lines go", async () => {
    const two = sectioned(p("Letter one.") + ends("", refers("footer", "F1")) + p("Letter two."), refers("footer", "F2"), { F1: p("Ref 0412"), F2: p("Ref 0415") });
    const s = await saved(two, { "body.md": setup("own footer", "footer as the section before") });
    expect([shown(s.file), await stories(s.file)]).toEqual([[["", "Ref 0412"], ["", "Ref 0412"]], ["[sections 1, 2 · footer] Ref 0412"]]);
  });
  it("has shapes and permissions with names of their own", async () => {
    const held = '<w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" id="Box100" o:spid="_x0000_s2049" style="width:20pt;height:10pt"/></w:pict></w:r><w:permEnd w:id="7"/></w:p>';
    const s = await saved(letters(held), { "body.md": OWN });
    const names = (k: number): (string | undefined)[] => [/<v:rect[^>]* id="([^"]+)"/u, /o:spid="([^"]+)"/u, /permStart w:id="([^"]+)"/u, /permEnd w:id="([^"]+)"/u].map((re) => re.exec(partOf(s.file, storyPart(s.file, k, "footer")))?.[1]);
    const [was, now] = [names(0), names(1)];
    expect([was, now.length, was.filter((x, i) => x === now[i]), now[2] === now[3]]).toEqual([["Box100", "_x0000_s2049", "7", "7"], 4, [], true]);
  });
  it("in a tracked save is made, and only what is written in it waits", async () => {
    const s = await saved(letters(), { "body.md": OWN, [hf]: (l) => [...l, "[section 2 · footer] Ref 0415"] }, { tracked: true });
    expect(marks(partOf(s.file, storyPart(s.file, 1, "footer")))).toContain("ins");
    expect(partOf(s.file, storyPart(s.file, 0, "footer"))).not.toMatch(/<w:(?:ins|del) /u);
  });
});

describe("the lines of a header", () => {
  it("change by the word in a table, another table's and a joined cell's too, and only that word waits", async () => {
    const inner = cell("").replace(para(""), grid("", cell("Ref 0412")) + p(""));
    const head = grid("", cell("Hall", { tc: '<w:vMerge w:val="restart"/>' }) + cell("Boats dry"), cell("", { tc: "<w:vMerge/>" }) + inner) + p("");
    const f = sectioned(p("Tides."), refers("header", "H1"), { H1: head });
    const s = await saved(f, { [hf]: (l) => l.map((x) => x.replace("dry", "wet").replace("0412", "0415")) }, { tracked: true });
    const xml = partOf(s.file, "/word/H1.xml");
    expect(xml.match(/<w:(?:ins|del) .*?<\/w:(?:ins|del)>/gsu)?.map((x) => x.replace(/<[^>]*>/gu, ""))).toEqual(["dry", "wet", "0412", "0415"]);
    expect(xml.match(/<w:vMerge/gu)).toHaveLength(2);
  });
  it("move with the fields they hold", async () => {
    const f = sectioned(p("Tides."), refers("header", "H1"), { H1: p("Hall") + para(run("Seen ") + field('DATE \\@ "d MMMM"', "3 May")) + p("Boats") + p("Dry") });
    const s = await saved(f, { [hf]: ([a = "", held = "", ...rest]) => [a, ...rest, held] });
    expect((await stories(s.file)).map((l) => l.replace(/^\[[^\]]*\] /u, "").slice(0, 5))).toEqual(["Hall", "Boats", "Dry", "Seen "]);
    expect(partOf(s.file, "/word/H1.xml")).toContain('DATE \\@ "d MMMM"');
  });
});

describe("a header or footer line that ends at a right tab stop", () => {
  it("is told on the section whose text it falls short of, with the stops that fit there", () => {
    const line = para(run("Kiln log") + "<w:r><w:tab/></w:r>" + run("1904") + "<w:r><w:tab/></w:r>" + run("Page"), {
      props: '<w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs>',
    });
    const wide = PAGE.replace('w:w="11906" w:h="16838"', 'w:w="16838" w:h="11906" w:orient="landscape"');
    const opened = openPackage(sectioned(p("Plan.") + ends("", refers("footer", "F1")) + p("Chart."), "", { F1: line }, { more: wide }), DEFAULT_LIMITS);
    expect(opened.ok && offStops(readDocument(opened.doc))).toMatchObject([
      { which: "footer", section: 2, fitsElsewhere: true, stop: 451.3, text: 697.9, fit: [{ pos: 349, align: "center" }, { pos: 697.9, align: "right" }] },
    ]);
  });
});
