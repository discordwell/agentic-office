// A look word taken off a line means "as the line's style gives". Where the same save gives the line another style, or
// changes that look on a line of styles.md, the paragraph's own value goes, and none is written by hand in its place,
// so the paragraph draws as its style does; the receipt says what was taken off and the style it follows. A line that
// keeps its style, whose look no line of styles.md changes, takes its style's value as it always did. An alignment a
// paragraph sets by hand shows on its line whatever its style's is: left under a centred style too.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { aoMade, para } from "./testing/lists.ts";
import { mainXml, wordFile, withStyles } from "./testing/word.ts";

afterEach(removeCopies);

/** The properties of the paragraph that holds `words`, as the file has them. */
function pPrOf(file: string, words: string): string {
  const all = [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
  const p = all.find((x) => x.includes(words)) ?? "";
  return /<w:pPr>([\s\S]*?)<\/w:pPr>/u.exec(p)?.[1] ?? "";
}
const lineOf = (file: string, words: string): string =>
  (bodyLines(file).find((l) => l.includes(words)) ?? "").replace(/^\{\w{6}\} /u, "");

/** styles.md's lines through `edit`. */
function styleLines(file: string, edit: (lines: string[]) => string[]): void {
  const path = `${file}.ao/styles.md`;
  writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
}
const rewrite = (file: string, words: string, line: string): void =>
  editBody(file, (ls) =>
    ls.map((l) => (l.includes(words) ? `${l.slice(0, 8)} ${line}`.trimEnd() : l)),
  );
async function save(file: string, ...flags: string[]): Promise<string> {
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** `name` with this body, its styles part holding this w:style too. */
function styledFile(name: string, body: string, style: string): string {
  const file = wordFile(name, body);
  withStyles(file, style);
  return file;
}
async function opened(file: string): Promise<string> {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

/** A new file whose first line is centred and bold by hand, then given the Title style, which the save centres. */
async function titled(...flags: string[]): Promise<{ file: string; said: string }> {
  const file = await aoMade("Allotments.docx", [
    "[centered] **Quarry Fen Allotments**",
    "Plots are let from the first of March.",
  ]);
  rewrite(file, "Quarry Fen", "[Title] Quarry Fen Allotments");
  styleLines(file, (ls) =>
    ls.flatMap((l) => (l.startsWith("Defined,") ? ["[Title]     Calibri 24 bold · centered", l] : [l])),
  );
  return { file, said: await save(file, ...flags) };
}

describe("a centred line given a style the same save centres", () => {
  it("holds no alignment of its own, and its line and its style's say so", async () => {
    const { file, said } = await titled();
    expect(pPrOf(file, "Quarry Fen")).toBe('<w:pStyle w:val="Title"/>');
    expect(lineOf(file, "Quarry Fen")).toBe("[Title] Quarry Fen Allotments");
    expect(readFileSync(`${file}.ao/styles.md`, "utf8")).toMatch(/^\[Title\] .* · centered/mu);
    expect(said).toContain(
      "body.md line 1: spaced: its own alignment taken off, so it follows the Title style",
    );
    expect(said).not.toContain("aligned left");
  });

  it("holds none in a tracked save, whose change records the alignment it had", async () => {
    const { file } = await titled("--track");
    const [now, was] = pPrOf(file, "Quarry Fen").split("<w:pPrChange");
    expect(now).toContain('<w:pStyle w:val="Title"/>');
    expect(now).not.toContain("<w:jc");
    expect(was).toContain('<w:jc w:val="center"/>');
  });
});

/** Each look word a line can show, the property it is, and that property as the paragraph holds it by hand. */
const WORDS = [
  ["centered", '<w:jc w:val="center"/>', "alignment"],
  ["12 pt before", '<w:spacing w:before="240"/>', "space before"],
  ["18 pt after", '<w:spacing w:after="360"/>', "space after"],
  ["line 2", '<w:spacing w:line="480" w:lineRule="auto"/>', "line spacing"],
  ["keep with next", "<w:keepNext/>", "keep with next"],
  ["keep lines together", "<w:keepLines/>", "keep lines together"],
  ["page break before", "<w:pageBreakBefore/>", "page break before"],
  [
    "top rule",
    '<w:pBdr><w:top w:val="single" w:sz="6" w:space="4" w:color="auto"/></w:pBdr>',
    "border",
  ],
  ["shaded EAF0F9", '<w:shd w:val="clear" w:color="auto" w:fill="EAF0F9"/>', "shading"],
] as const;

/** A style that gives none of the values Normal does, nor those above. */
const NOTICE =
  '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Notice"><w:name w:val="Notice"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:pageBreakBefore/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="auto"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/><w:spacing w:before="100" w:after="60" w:line="360" w:lineRule="auto"/><w:jc w:val="right"/></w:pPr></w:style>';

describe("a look word a line drops as it takes another style", () => {
  it.each(WORDS)("%s: the paragraph's own goes, none by hand", async (word, own, name) => {
    const file = await opened(
      styledFile(
        "Hut rules.docx",
        `${para("Boots off at the door.", own)}${para("Last one out bars the shutters.")}${para("Sweep the grate.")}${para("Notices", '<w:pStyle w:val="Notice"/>')}`,
        NOTICE,
      ),
    );
    expect(lineOf(file, "Boots off")).toBe(`[${word}] Boots off at the door.`);
    rewrite(file, "Boots off", "[Notice] Boots off at the door.");
    const said = await save(file);
    expect(pPrOf(file, "Boots off")).toBe('<w:pStyle w:val="Notice"/>');
    expect(lineOf(file, "Boots off")).toBe("[Notice] Boots off at the door.");
    expect(said).toContain(`its own ${name} taken off, so it follows the Notice style`);
  });
});

describe("a cell's paragraph that drops its alignment as it takes another style", () => {
  it("holds none of its own", async () => {
    const cell = (inner: string): string =>
      `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
    const row = (a: string, b: string): string => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${row(para("Bunk"), para("Fee", '<w:jc w:val="center"/>'))}${row(para("Loft"), para("Six pounds"))}</w:tbl>`;
    const file = await opened(
      styledFile(
        "Hut fees.docx",
        `${para("What a night costs.")}${table}${para("Notices", '<w:pStyle w:val="Notice"/>')}`,
        NOTICE,
      ),
    );
    editBody(file, (ls) => ls.map((l) => l.replace("| [centered] Fee |", "| [Notice] Fee |")));
    const said = await save(file);
    expect(pPrOf(file, "Fee")).toBe('<w:pStyle w:val="Notice"/>');
    expect(said).toContain("its own alignment taken off, so it follows the Notice style");
  });
});

describe("a look word moved from a line to its style's line in one save", () => {
  it("leaves the paragraph none of its own", async () => {
    const file = await opened(
      wordFile(
        "Hut log.docx",
        `${para("Arrivals", '<w:pStyle w:val="Heading1"/><w:spacing w:after="360"/><w:jc w:val="center"/>')}${para("Two parties came in.")}${para("Departures", '<w:pStyle w:val="Heading1"/>')}`,
      ),
    );
    rewrite(file, "Arrivals", "# Arrivals");
    styleLines(file, (ls) =>
      ls.map((l) => (l.startsWith("# ") && l.includes("bold") ? `${l} · centered · 18 pt after` : l)),
    );
    await save(file);
    expect(pPrOf(file, "Arrivals")).toBe('<w:pStyle w:val="Heading1"/>');
    expect(lineOf(file, "Arrivals")).toBe("# Arrivals");
  });
});

describe("a look word taken off a line that keeps its style, whose look no styles.md line changes", () => {
  it("takes the style's value, as before", async () => {
    const file = await opened(
      wordFile(
        "Hut stores.docx",
        `${para("Lamp oil is in the lean-to.", '<w:spacing w:after="360"/><w:jc w:val="center"/>')}${para("Matches are in the tin.")}`,
      ),
    );
    rewrite(file, "Lamp oil", "Lamp oil is in the lean-to.");
    const said = await save(file);
    expect(pPrOf(file, "Lamp oil")).toBe('<w:spacing w:after="160"/><w:jc w:val="left"/>');
    expect(said).toContain("spaced: 8 pt after, aligned left");
  });
});

describe("an alignment set by hand under a style of another", () => {
  const CENTRED =
    '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Banner"><w:name w:val="Banner"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style>';
  /** More lines in Normal than in Banner, so that a Banner line shows its style. */
  const PLAIN = ["Bunks for six.", "Water from the beck.", "Coal in the bin."]
    .map((l) => para(l))
    .join("");
  const banner = (own: string): string => `<w:pStyle w:val="Banner"/>${own}`;

  it("shows on its line where it is left, and stays with an edit of the words", async () => {
    const file = await opened(
      styledFile(
        "Hut banner.docx",
        `${para("Open all winter.", banner('<w:jc w:val="left"/>'))}${para("Ring for the warden.", banner(""))}${PLAIN}`,
        CENTRED,
      ),
    );
    expect(lineOf(file, "Open all winter")).toMatch(/^\[Banner · left-aligned\] /u);
    expect(lineOf(file, "Ring for")).toBe("[Banner] Ring for the warden.");
    editBody(file, (ls) => ls.map((l) => l.replace("winter", "year")));
    await save(file);
    expect(pPrOf(file, "Open all")).toBe(banner('<w:jc w:val="left"/>'));
  });

  it("is written where its line says left-aligned", async () => {
    const file = await opened(
      styledFile(
        "Hut banner.docx",
        `${para("Open all winter.", banner(""))}${para("Ring for the warden.", banner(""))}${PLAIN}`,
        CENTRED,
      ),
    );
    rewrite(file, "Open all winter", "[Banner · left-aligned] Open all winter.");
    await save(file);
    expect(pPrOf(file, "Open all winter")).toBe(banner('<w:jc w:val="left"/>'));
    expect(lineOf(file, "Open all winter")).toBe("[Banner · left-aligned] Open all winter.");
  });
});
