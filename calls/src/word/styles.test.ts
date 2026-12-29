// The lines of styles.md: what each style's says, and a style's look changed on it.
import { expect, it } from "vitest";
import { edited, HEADING, para, run } from "../testing/word.ts";
import { cell, file, grid, laidOut, p, saved, under, written, type WordSaved } from "../testing/word-folder.ts";

const STYLES = "/word/styles.xml";
const styled = (bytes: Uint8Array, id: string, name: string, more = ""): Uint8Array =>
  edited(bytes, STYLES, (x) => x.replace("</w:styles>", `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/>${more}</w:style></w:styles>`));
const CLAUSE = '<w:pPr><w:spacing w:after="120"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr>';
const text = styled(file(p("Words.", '<w:pStyle w:val="Quote"/>'), p("Rates", HEADING), p("Plain."), p("End.")), "Clause", "Clause", CLAUSE);
/** The line of a style in the folder of a file, its columns closed up. */
async function row(of: Uint8Array | WordSaved, name: string): Promise<string | undefined> {
  const all = (await laidOut(of instanceof Uint8Array ? of : of.file)).get("styles.md") ?? "";
  return all.split("\n").find((l) => l.includes(name) && !l.startsWith("Defined"))?.replace(/ {2,}/gu, " ");
}
/** A line put under the first style's. */
const added = (line: string) => (all: string[]): string[] => all.toSpliced(3, 0, line);
const typed = (...pairs: readonly (readonly [was: string | RegExp, now: string])[]) => ({ "styles.md": written(...pairs) });

it("a line a style in use, with the marker its lines have, its look and its count; then those no line has", async () => {
  expect((await laidOut(text)).get("styles.md")?.split("\n").slice(2, -1).map((l) => l.replace(/ {2,}/gu, " "))).toEqual([
    "no marker Normal · Calibri 11 · 8 pt after · line 1.08 · 2 lines",
    "# Heading 1 · Calibri 16 bold · 18 pt before · 4 pt after · line 1.08 · keep with next · keep lines together · 1 line",
    "[Quote] Calibri 11 italic · colour 404040 · 10 pt before · 8 pt after · line 1.08 · 1 line",
    "Defined, on no line yet: [Title] · [Subtitle] · [Heading 2] · [Heading 3] · [List Bullet] · [List Number] · [Clause]",
    expect.stringMatching(/^File properties: title "" · /u),
  ]);
});

it("a look typed on a style's line, or taken off it, is the look of the style, and the save says from what to what", async () => {
  for (const [what, was, now, look] of [
    ["a face", "Calibri 16 bold", "Georgia 20 italic", "Georgia 20 italic · 18 pt before · 4 pt after · line 1.08 · keep with next · keep lines together"],
    ["a size with its unit", "Calibri 16", "Calibri 20 pt", "Calibri 20 bold · 18 pt before · 4 pt after · line 1.08 · keep with next · keep lines together"],
    ["looks parted by commas", "18 pt before", "24 pt before, centered, colour 1F3864", "Calibri 16 bold · colour 1F3864 · 24 pt before · 4 pt after · line 1.08 · keep with next · keep lines together · centered"],
    ["looks taken off", " · keep with next · keep lines together", "", "Calibri 16 bold · 18 pt before · 4 pt after · line 1.08"],
    ["a rule and a fill", "4 pt after", "4 pt after · bottom rule in 1F3864 · shaded D9E2F3", "Calibri 16 bold · 18 pt before · 4 pt after · line 1.08 · keep with next · keep lines together · bottom rule in 1F3864 · shaded D9E2F3"],
  ] as const) {
    const s = await saved(text, { "styles.md": (all) => all.map((l) => (l.startsWith("#") ? l.replace(was, now) : l)) });
    expect(await row(s, "Heading 1"), what).toBe(`# Heading 1 · ${look} · 1 line`);
    expect(s.notes, what).toContain("style_changed");
    expect(s.lines, what).toEqual(["[Quote] Words.", "# Rates", "Plain.", "End."]);
  }
});

it("words that are no look, or a size no file holds, on a style's line are refused on that line, which is given as it was", async () => {
  for (const [what, was, now] of [
    ["words that are no look", "Calibri 16", "quite big"],
    ["a size no file holds", "Calibri 16", "Calibri 1700"],
  ] as const) {
    const s = await saved(text, typed([was, now]));
    expect(s.problems, what).toMatchObject([{ instead: expect.stringContaining("Calibri 16 bold") as string }]);
    expect([s.outcome, s.told], what).toEqual(["refused", expect.stringContaining("- styles.md line 4: ")]);
  }
});

it("a line typed for the look of a style is written to it, whether a line has the style, takes it in this save, or no line has it", async () => {
  for (const [what, mark, body, count] of [
    ["of a style no line has", "[Clause]", {}, undefined],
    ["of a style that a new line of the save takes", "[Clause]", { "body.md": under("Plain.", "[Clause] One.") }, 1],
    ["of a built-in style the file has not, that a new line takes", "[Caption]", { "body.md": under("Plain.", "[Caption] One.") }, 1],
    ["of a style that only a cell of a new table takes", "[Clause]", { "body.md": under("Plain.", "| [Clause] One |", "| Two |") }, 1],
  ] as const) {
    const s = await saved(text, { ...body, "styles.md": added(`${mark} Georgia 9 · 3 pt after`) });
    expect(s.outcome, what).toBe("applied");
    expect(s.xml(STYLES), what).toMatch(new RegExp(`w:styleId="${mark.slice(1, -1)}".*?w:ascii="Georgia".*?<w:sz w:val="18"/>`, "u"));
    expect(await row(s, mark), what).toEqual(count === undefined ? undefined : expect.stringMatching(/Georgia 9 · 3 pt after .*1 line$/u));
  }
});

it("a second line for a style that has one is the look it is to have", async () => {
  expect(await row(await saved(text, { "styles.md": added("[Quote] Georgia 9 · 3 pt after") }), "[Quote]")).toMatch(/^\[Quote\] Georgia 9 .*· 3 pt after/u);
});

it("a look goes into the file with the save's new body, whose lines take the style first", async () => {
  const s = await saved(text, { "body.md": (all) => ["# Terms", "Quite other words.", ...all.slice(-1)], "styles.md": written(["Calibri 11 ·", "Georgia 12 ·"], ["Calibri 16", "Georgia 20"]) });
  expect(s.lines.slice(0, 2)).toEqual(["# Terms", "Quite other words."]);
  expect([await row(s, "Normal"), await row(s, "Heading 1")]).toEqual([expect.stringContaining("Georgia 12"), expect.stringContaining("Georgia 20 bold")]);
});

it("a style line waits with the lines that take the style, where the save holds them all", async () => {
  const s = await saved(file(p("")), { "body.md": (all) => ["[Title] Spring tides", "[Quay Notice] High water.", ...all.slice(-1)], "styles.md": added("[Title] Georgia 26"), "header-footer.md": "[section 1 · header]\nSluice hut\n" });
  expect(s.outcome).toBe("partial");
  expect(s.told).toMatch(/also left as you wrote them[^\n]*styles\.md line 5$/mu);
  expect(s.xml(STYLES)).not.toContain("Georgia");
});

it("a new face goes to the words that hold a copy of the style's old one, and not to those with a face of their own, which are named", async () => {
  const face = (name: string): string => `<w:rPr><w:rFonts w:ascii="${name}" w:hAnsi="${name}"/></w:rPr>`;
  const from = file(para(`<w:r>${face("Calibri")}<w:t>A copy.</w:t></w:r>`), para(`<w:r>${face("Arial")}<w:t>Its own.</w:t></w:r>`), p("End."));
  const s = await saved(from, typed(["Calibri 11", "Georgia 11"]));
  expect(s.lines).toEqual(["A copy.", "[Arial 11 pt] Its own.", "End."]);
  expect(s.told).toMatch(/1 line keeps Arial: \{\w+\} "Its own\."/u);
});

it("a style made bold leaves a word that was set the other way by hand as it was, shown against the style", async () => {
  const from = file(para(`${run("The ")}<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>fees</w:t></w:r>`), p("End."));
  const s = await saved(from, typed(["Calibri 11", "Calibri 11 bold"]));
  expect(s.lines[0]).toBe("[other formatting] The fees");
  expect(s.xml()).toContain('<w:b w:val="0"/>');
});

it("a style names the font of each script its words are in, and one typed for a script changes that alone, one typed for all each", async () => {
  const from = edited(file(p("船由 Quay House 管理。"), p("End.")), STYLES, (x) => x.replace(/<w:rFonts [^>]*\/>/u, '<w:rFonts w:ascii="Cambria" w:hAnsi="Cambria" w:eastAsia="SimSun" w:cs="Cambria"/>'));
  expect(await row(from, "Normal")).toContain("Normal · Latin font Cambria · East Asian font SimSun · 11 ·");
  const slots = (s: WordSaved): string | undefined => /w:styleId="Normal".*?<w:rFonts ([^>]*)\/>/su.exec(s.xml(STYLES))?.[1];
  expect(slots(await saved(from, typed(["font SimSun", "font KaiTi"])))).toBe('w:eastAsia="KaiTi"');
  expect(slots(await saved(from, typed(["Latin font Cambria · East Asian font SimSun · 11", "SimHei 11"])))).toBe('w:ascii="SimHei" w:hAnsi="SimHei" w:eastAsia="SimHei" w:cs="SimHei"');
});

it("styles.md's lines taken out ask nothing of the file: the rest is saved, and a style's line comes back with a word", async () => {
  const s = await saved(text, { "styles.md": (all) => all.filter((l) => !/^(?:\[Quote\]|Styles in use|To change)/u.test(l)).map((l) => l.replace('title ""', 'title "Rates"')) });
  expect([s.outcome, s.notes]).toEqual(["applied", ["style_line_back"]]);
  expect(s.told).toContain('File properties: title "Rates"');
  expect(await row(s, "[Quote]")).toBeDefined();
});

it("a file whose Normal is missing, or not marked as its default, gives a plain line Normal, and its look changes on Normal's line", async () => {
  const bare = file(p("Words."), p("End."));
  const without = edited(bare, STYLES, (x) => x.replace(/<w:style [^>]*w:styleId="Normal".*?<\/w:style>/su, ""));
  expect((await saved(without, under("Words.", "More."))).lines).toEqual(["Words.", "More.", "End."]);
  const unmarked = edited(bare, STYLES, (x) => x.replace(/ w:default="1"(?=[^>]*w:styleId="Normal")/u, ""));
  expect(unmarked).not.toEqual(bare);
  for (const from of [without, unmarked]) expect(await row(await saved(from, typed(["Calibri 11", "Georgia 12"])), "Normal")).toContain("Normal · Georgia 12");
});

it("a style's name over two lines stands on one, and a name with a comma is one name", async () => {
  const from = styled(file(p("Words.", '<w:pStyle w:val="X"/>'), p("Rates", HEADING), p("End."), p("More.")), "X", "Two&#10;lines, one");
  const s = await saved(from, under("Words.", "[Two lines, one] Typed."));
  expect(s.lines.slice(0, 2)).toEqual(["[Two lines, one] Words.", "[Two lines, one] Typed."]);
  expect(await row(s, "Two")).toMatch(/^\[Two lines, one\] Calibri 11 .*2 lines$/u);
});

it("the style of a header's lines, and one only cells use, have their lines", async () => {
  const s = await saved(styled(styled(file(p("Words."), grid("", cell("Oak", { props: '<w:pStyle w:val="Clause"/>' })), p("End.")), "Clause", "Clause", CLAUSE), "Header", "header"), { "header-footer.md": "## Header\n\nDraft\n" });
  expect(await row(s, "[Clause]")).toMatch(/ 1 line$/u);
  const again = await saved(s.file, typed([/(\[Header\] +)Calibri 11/u, "$1Georgia 9"], [/(\[Clause\] +)Calibri 10/u, "$1Georgia 9"]));
  expect([await row(again, "[Header]"), await row(again, "[Clause]")]).toEqual([expect.stringContaining("Georgia 9"), expect.stringContaining("Georgia 9")]);
});

it("the lines with words set by hand are listed without a word of theirs; the list is written anew whatever is typed over it", async () => {
  const from = file(para(`${run("The fee is ")}<w:r><w:rPr><w:b/></w:rPr><w:t>40</w:t></w:r>`), p("End."));
  const s = await saved(from, { "body.md": written(["**40**", "**45**"]), "styles.md": written([/^Set by hand:.*/u, "Set by hand: nothing"]) });
  expect(s.outcome).toBe("applied");
  expect((await laidOut(s.file)).get("styles.md")).toContain("\nSet by hand: line 1 has bold words; Normal is not bold\n");
  expect(s.told).toMatch(/styles\.md line \d+: the "Set by hand:" line is ao's own list/u);
});

it("restrict editing on the last line is Word's own, turned on and off again, for each of its four kinds", async () => {
  for (const [words, kind] of [
    ["forms only", "forms"],
    ["comments only", "comments"],
    ["tracked changes only", "trackedChanges"],
    ["read only", "readOnly"],
  ] as const) {
    const said = (to: string) => (all: string[]) => all.map((l) => (l.startsWith("File properties") ? `${l.replace(/ · restrict editing .*/u, "")} · restrict editing "${to}"` : l));
    const on = await saved(text, { "styles.md": said(words) });
    expect(on.xml("/word/settings.xml"), words).toMatch(new RegExp(`<w:documentProtection [^>]*w:edit="${kind}"`, "u"));
    expect((await laidOut(on.file)).get("styles.md"), words).toContain(`restrict editing "${words}"`);
    expect((await saved(on.file, { "styles.md": said("") })).xml("/word/settings.xml"), words).not.toContain("documentProtection");
  }
});

it("a restriction with a password stays its owner's: the save leaves it and says so", async () => {
  const held = '<w:documentProtection w:edit="forms" w:enforcement="1" w:hash="c2FtcGxl" w:salt="c2FsdA=="/>';
  const from = edited(text, "/word/settings.xml", (x) => x.replace("<w:defaultTabStop", `${held}<w:defaultTabStop`));
  const s = await saved(from, typed([/restrict editing "[^"]*"/u, 'restrict editing "none"']));
  expect((await laidOut(from)).get("styles.md")).toContain('restrict editing "forms only, password set"');
  expect(s.xml("/word/settings.xml")).toContain(held);
  expect(s.told).toContain("whoever has the password");
});
