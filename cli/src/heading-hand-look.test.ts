// A heading style new to the document, given to lines a person set apart by hand, keeps their look: the style takes
// the colour and weight those lines had and the body's font, whether the file defines the style or the save adds
// Word's built-in; its size stays the style's. Where the document already has headings of another level, the new
// level follows those. The receipt says the look the lines had before the save.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, props: string): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (text: string, props = "", own = ""): string =>
  `<w:p>${own === "" ? "" : `<w:pPr>${own}</w:pPr>`}${run(text, props)}</w:p>`;
const styled = (text: string, style: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${run(text, "")}</w:p>`;
const ARIAL = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>';
const BOLD = "<w:b/>";
const size = (half: number): string => `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/>`;

/** The file's w:style of `id` as saved: its run properties. */
function rPrOf(file: string, id: string): string {
  const styles = mainXml(file, "/word/styles.xml");
  const def =
    new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(styles)?.[0] ?? "";
  return /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(def)?.[1] ?? "";
}

/** A style's face as the rule reads it: bold, its colour (null: the body's), its own typeface, its size. */
const faceOf = (rPr: string) => ({
  bold: /<w:b\/>/u.test(rPr),
  colour: /<w:color w:val="(?!auto|000000)([0-9A-F]{6})"/u.exec(rPr)?.[1] ?? null,
  font: /<w:rFonts [^>]*w:ascii="([^"]*)"/u.exec(rPr)?.[1] ?? null,
  half: /<w:sz w:val="(\d+)"/u.exec(rPr)?.[1] ?? null,
});

/** The lines holding these words given the tag, their own look taken off, as a model tidying by hand writes them. */
const retagged = (tags: readonly (readonly [string, string])[]) => (lines: string[]) =>
  lines.map((l) => {
    const hit = tags.find(([, words]) => l.includes(words));
    const anchor = /^\{[0-9a-z]{6}\}/u.exec(l)?.[0];
    return hit === undefined || anchor === undefined ? l : `${anchor} [${hit[0]}] ${hit[1]}`;
  });

/** Heading 1 as a generator writes it, no paragraph of it yet: a light face, 16 pt, blue, not bold. */
const GENERATED_H1 =
  '<w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="2E74B5"/><w:sz w:val="32"/><w:szCs w:val="32"/>';

it("a heading style the file defines but no line uses takes the bold black look of the lines it heads, in the body's font", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      para("Quarry Pond Rowing Club", `${ARIAL}${BOLD}${size(40)}`, '<w:jc w:val="center"/>'),
      para("Joining", `${BOLD}${size(32)}`),
      para("New members sign the safety sheet before their first outing."),
      para("Boats", `${ARIAL}${BOLD}${size(28)}`),
      para("Each boat goes out with a cox and a full crew."),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(
      /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
      `$1${GENERATED_H1}$2`,
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(
    file,
    retagged([
      ["Title", "Quarry Pond Rowing Club"],
      ["Heading 1", "Joining"],
      ["Heading 1", "Boats"],
    ]),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // The lines were bold and black; the body is Calibri; Heading 1 is 16 pt and Title 28 pt, as the file defines them.
  expect(faceOf(rPrOf(file, "Heading1"))).toEqual({
    bold: true,
    colour: null,
    font: "Calibri",
    half: "32",
  });
  expect(faceOf(rPrOf(file, "Title"))).toEqual({
    bold: true,
    colour: null,
    font: null,
    half: "56",
  });
  // The receipt says the look the line had before the save, not the cleared one.
  expect(saved.text).toMatch(
    /Heading 1 is new to this document: [^;]*; \{\w+\} was [^;]*16 pt bold/u,
  );
});

it("a heading style the save adds takes the colour and weight of the line it heads, its size Word's", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      para("Boats"),
      para("Each boat goes out with a cox and a full crew."),
      para("Moorings", `${BOLD}<w:color w:val="7B3F00"/>${size(28)}`),
      para("Boats moor at the east pontoon."),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(/<w:style [^>]*w:styleId="Heading2"[\s\S]*?<\/w:style>/u, ""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, retagged([["Heading 2", "Moorings"]]));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // Word's Heading 2 is 13 pt.
  expect(faceOf(rPrOf(file, "Heading2"))).toEqual({
    bold: true,
    colour: "7B3F00",
    font: null,
    half: "26",
  });
});

/** Whether the paragraph holding `words` draws bold: its run's own bold, else its style's. */
function drawsBold(file: string, words: string): boolean {
  const p = [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].find((m) =>
    m[0].includes(`>${words}<`),
  )?.[0];
  const own = /<w:r\b[^>]*>[\s\S]*?<w:b( w:val="(?:0|false)")?\/>/u.exec(p ?? "");
  if (own !== null) return own[1] === undefined;
  const style = /<w:pStyle w:val="([^"]*)"/u.exec(p ?? "")?.[1] ?? "Normal";
  return faceOf(rPrOf(file, style)).bold;
}

/** Heading 1 as a template gives it, bold and no paragraph of it yet: a serif face, 18 pt, a dark green. */
const TEMPLATE_BOLD_H1 =
  '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:b/><w:color w:val="1E5631"/><w:sz w:val="36"/><w:szCs w:val="36"/>';

for (const [look, rPr] of [
  ["Word's look", GENERATED_H1],
  ["a template's bold look", TEMPLATE_BOLD_H1],
] as const)
  for (const marks of [false, true])
    it(`bold lines given an unused Heading 1 in ${look} save ${marks ? "with" : "without"} their ** and draw bold`, async () => {
      const file = wordFile(
        "Allotment rules.docx",
        [
          para("Sheds", BOLD),
          para("A shed stands at the back of a plot, no taller than the hedge."),
          para("Paths", BOLD),
          para("Keep the paths clear of tools and barrows."),
        ].join(""),
      );
      editStyles(file, (xml) =>
        xml.replace(
          /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
          `$1${rPr}$2`,
        ),
      );
      expect((await runAo(["open", file], {})).exit).toBe(0);
      editBody(file, (lines) =>
        lines.map((l) => {
          const m = /^(\{[0-9a-z]{6}\}) \*\*(Sheds|Paths)\*\*$/u.exec(l);
          return m === null ? l : `${m[1]} [Heading 1] ${marks ? `**${m[2]}**` : m[2]}`;
        }),
      );
      const saved = await runAo(["save", file], {});
      // The save reads each line back as written, or refuses it.
      expect(saved.exit, saved.text).toBe(0);
      expect([drawsBold(file, "Sheds"), drawsBold(file, "Paths")]).toEqual([true, true]);
    });

/** Heading 1 as a template gives it, not bold: a serif face, 18 pt, a dark red. */
const TEMPLATE_H1 =
  '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:color w:val="7B1F1F"/><w:sz w:val="36"/><w:szCs w:val="36"/>';

for (const marks of [false, true])
  it(`a template's own Heading 1 keeps its look, and bold lines it is given ${marks ? "with" : "without"} their ** take it`, async () => {
    const file = wordFile(
      "Allotment rules.docx",
      [
        para("Sheds", BOLD),
        para("A shed stands at the back of a plot, no taller than the hedge."),
        para("Paths", BOLD),
        para("Keep the paths clear of tools and barrows."),
      ].join(""),
    );
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
        `$1${TEMPLATE_H1}$2`,
      ),
    );
    const before = rPrOf(file, "Heading1");
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      lines.map((l) => {
        const m = /^(\{[0-9a-z]{6}\}) \*\*(Sheds|Paths)\*\*$/u.exec(l);
        return m === null ? l : `${m[1]} [Heading 1] ${marks ? `**${m[2]}**` : m[2]}`;
      }),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(rPrOf(file, "Heading1")).toBe(before);
    // Written plain, the words take the style's weight; with **, they keep their own.
    expect([drawsBold(file, "Sheds"), drawsBold(file, "Paths")]).toEqual([marks, marks]);
    // The receipt says the style is the file's own, and the look the line had before.
    expect(saved.text).toMatch(
      /Heading 1 is new to this document: Georgia 18 pt colour 7B1F1F, as the file defines it; \{\w+\} was Calibri 11 pt bold black/u,
    );
  });

it("a heading style the file defines as Word draws it is given the lines' look, and the receipt says what it was", async () => {
  const file = wordFile(
    "Allotment rules.docx",
    [para("Sheds", `${BOLD}${size(28)}`), para("A shed stands at the back of a plot.")].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(
      /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
      `$1${GENERATED_H1}$2`,
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, retagged([["Heading 1", "Sheds"]]));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(saved.text).toMatch(
    /Heading 1 is new to this document: Calibri 16 pt bold black, in place of the file's Calibri Light 16 pt colour 2E74B5;/u,
  );
});

it("a bold heading style the file defines with no colour keeps its look under lines set apart in other ways", async () => {
  const file = wordFile(
    "Notice.docx",
    [
      para("Gamma", size(28)),
      para("The first part of the notice."),
      para("Alpha", BOLD),
      para("The second part of the notice."),
      para("Beta", '<w:color w:val="C00000"/>'),
      para("The third part of the notice."),
    ].join(""),
  );
  const before = rPrOf(file, "Heading2");
  expect(faceOf(before).bold).toBe(true);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(
    file,
    retagged([
      ["Heading 2", "Gamma"],
      ["Heading 2", "Alpha"],
      ["Heading 2", "Beta"],
    ]),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(rPrOf(file, "Heading2")).toBe(before);
});

/** The colour the paragraph holding `words` draws in: its run's own, else its style's; null for black. */
function drawnColour(file: string, words: string): string | null {
  const p = [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].find((m) =>
    m[0].includes(`>${words}<`),
  )?.[0];
  const own = /<w:r\b[^>]*>[\s\S]*?<w:color w:val="([0-9A-Fa-f]{6}|auto)"/u.exec(p ?? "")?.[1];
  if (own !== undefined) return own === "auto" || own === "000000" ? null : own;
  return faceOf(rPrOf(file, /<w:pStyle w:val="([^"]*)"/u.exec(p ?? "")?.[1] ?? "Normal")).colour;
}

const RED = '<w:color w:val="C00000"/>';

it("an unused heading style takes the colour and weight most of its new lines share, whatever the save's batches", async () => {
  // Two lines bold, written with their ** kept; one red, its colour taken off as the line is retagged.
  const file = wordFile(
    "Rota notes.docx",
    [
      para("Mornings", BOLD),
      para("The early shift opens the hall at seven."),
      para("Evenings", BOLD),
      para("The late shift locks up after the last class."),
      para("Weekends", RED),
      para("Weekend shifts are shared by the whole team."),
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml.replace(
      /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
      `$1${GENERATED_H1}$2`,
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => {
      const anchor = /^\{[0-9a-z]{6}\}/u.exec(l)?.[0];
      if (anchor === undefined) return l;
      if (/\*\*(Mornings|Evenings)\*\*/u.test(l))
        return `${anchor} [Heading 1] ${l.slice(anchor.length + 1)}`;
      return l.includes("Weekends") ? `${anchor} [Heading 1] Weekends` : l;
    }),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(faceOf(rPrOf(file, "Heading1"))).toMatchObject({ bold: true, colour: null });
  expect(drawnColour(file, "Weekends")).toBeNull();
  // The red line is the one whose look changes, and the receipt names it.
  expect(saved.text).toMatch(/\{\w+\} was Calibri 11 pt colour C00000/u);
});

for (const redFirst of [true, false])
  it(`a tie between an unused heading's new lines goes to the first in the document (${redFirst ? "red" : "bold"} first)`, async () => {
    const red = [para("Weekends", RED), para("Weekend shifts are shared by the whole team.")];
    const bold = [para("Mornings", BOLD), para("The early shift opens the hall at seven.")];
    const file = wordFile(
      "Rota notes.docx",
      (redFirst ? [...red, ...bold] : [...bold, ...red]).join(""),
    );
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
        `$1${GENERATED_H1}$2`,
      ),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(
      file,
      retagged([
        ["Heading 1", "Weekends"],
        ["Heading 1", "Mornings"],
      ]),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(faceOf(rPrOf(file, "Heading1"))).toMatchObject(
      redFirst ? { bold: false, colour: "C00000" } : { bold: true, colour: null },
    );
  });

it("lines set apart in mixed ways each draw as the new heading style, and the receipt names the ones it changes", async () => {
  const file = wordFile(
    "Notice.docx",
    [
      para("Alpha", BOLD),
      para("The first part of the notice."),
      para("Beta", RED),
      para("The second part of the notice."),
      para("Gamma", size(28)),
      para("The third part of the notice."),
    ].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(
    file,
    retagged([
      ["Heading 4", "Alpha"],
      ["Heading 4", "Beta"],
      ["Heading 4", "Gamma"],
    ]),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  // Two of the three lines are black and not bold, the body's look, so the style is bold: each line draws so.
  for (const words of ["Alpha", "Beta", "Gamma"]) {
    expect([words, drawnColour(file, words), drawsBold(file, words)]).toEqual([words, null, true]);
  }
  expect(saved.text).toMatch(
    /\{\w+\} was Calibri 11 pt bold black.*; \{\w+\} was Calibri 11 pt colour C00000;/u,
  );
});

for (const marks of [false, true])
  it(`a bold line given a bold heading style the document uses saves ${marks ? "with" : "without"} its ** and draws bold`, async () => {
    // The starter's Heading 1 is bold, and one paragraph has it already.
    const file = wordFile(
      "Pond rules.docx",
      [
        styled("Feeding", "Heading1"),
        para("Feed the ducks oats, never bread."),
        para("Fishing", BOLD),
        para("No fishing from the jetty."),
      ].join(""),
    );
    expect(faceOf(rPrOf(file, "Heading1")).bold).toBe(true);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (lines) =>
      lines.map((l) => {
        const m = /^(\{[0-9a-z]{6}\}) \*\*Fishing\*\*$/u.exec(l);
        return m === null ? l : `${m[1]} [Heading 1] ${marks ? "**Fishing**" : "Fishing"}`;
      }),
    );
    const saved = await runAo(["save", file], {});
    // The save reads the line back as written, or refuses it.
    expect(saved.exit, saved.text).toBe(0);
    expect(drawsBold(file, "Fishing")).toBe(true);
  });

it("a new heading style whose lines' shared look is the body's is made bold, and the receipt says so", async () => {
  // One line bold, one larger, one red: most are not bold, black and not italic, and Heading 4 is the body's size.
  const file = wordFile(
    "Visitor notes.docx",
    [
      para("Arrivals", BOLD),
      para("Sign the book at the gate."),
      para("Kites", size(28)),
      para("Fly them from the north field."),
      para("Cloakroom", RED),
      para("The cloakroom takes a coin."),
    ].join(""),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(
    file,
    retagged([
      ["Heading 4", "Arrivals"],
      ["Heading 4", "Kites"],
      ["Heading 4", "Cloakroom"],
    ]),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  for (const words of ["Arrivals", "Kites", "Cloakroom"])
    expect([words, drawnColour(file, words), drawsBold(file, words)]).toEqual([words, null, true]);
  expect(saved.text).toMatch(
    /Heading 4 is new to this document: [^;]*bold[^;]*stands apart from the body/u,
  );
});

for (const style of ["Heading 1", "Heading 4"])
  it(`a ${style} new to the document takes its lines' theme colour as the theme's, with its shade`, async () => {
    const themed = '<w:color w:val="2F5496" w:themeColor="accent1" w:themeShade="BF"/>';
    const file = wordFile(
      "Club guide.docx",
      [
        para("Fees", `${BOLD}${themed}`),
        para("Members pay at the start of each season."),
        para("Kit", `${BOLD}${themed}`),
        para("Bring a bottle of water and a warm layer."),
      ].join(""),
    );
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="Heading1"[\s\S]*?<w:rPr>)[\s\S]*?(<\/w:rPr>)/u,
        `$1${GENERATED_H1}$2`,
      ),
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(
      file,
      retagged([
        [style, "Fees"],
        [style, "Kit"],
      ]),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit, saved.text).toBe(0);
    const colour = /<w:color [^>]*\/>/u.exec(rPrOf(file, style.replace(" ", "")))?.[0] ?? "";
    expect({
      val: /w:val="(\w+)"/u.exec(colour)?.[1],
      theme: /w:themeColor="(\w+)"/u.exec(colour)?.[1],
      shade: /w:themeShade="(\w+)"/u.exec(colour)?.[1],
    }).toEqual({ val: "2F5496", theme: "accent1", shade: "BF" });
  });

it("a heading level new to a document whose headings use another level follows those, not the line's look", async () => {
  const file = wordFile(
    "Club guide.docx",
    [
      styled("Boats", "Heading1"),
      para("Each boat goes out with a cox and a full crew."),
      para("Moorings", `${BOLD}${size(28)}`),
      para("Boats moor at the east pontoon."),
    ].join(""),
  );
  const blue = '<w:color w:val="2F5496"/>';
  editStyles(file, (xml) =>
    xml.replace(/(<w:style [^>]*w:styleId="Heading[12]"[\s\S]*?<w:rPr>)/gu, `$1${blue}`),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, retagged([["Heading 2", "Moorings"]]));
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(faceOf(rPrOf(file, "Heading2")).colour).toBe("2F5496");
});
