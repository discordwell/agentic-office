// What a save says of a Word file's pages: a heading at a page's foot with its text over the page, a table's row cut in
// two, the lines to sign alone, a one-page file grown onto a second, a table's rows under no header, each only where
// the file did not have it as it was opened, with its place, its words and what puts it right; the rest counted, and
// kept for the end of the work. A stand-in soffice draws the pages: the saved file's first, then the opened one's.
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { para, run, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

const made: string[] = [];
afterEach(() => {
  removeCopies();
  removeCanned();
  for (const d of made.splice(0)) rmSync(d, { recursive: true, force: true });
});

/** Twenty-six short lines, each in words of its own. */
const TIDES = [
  "The sluice opens an hour after high water.",
  "Barley is weighed before it reaches the hopper.",
  "Stones are dressed twice in a dry winter.",
  "Sacks are tied with tarred twine.",
  "The wheel is stopped by hand at dusk.",
  "Grease for the pinion hangs by the stair.",
  "Swallows nest above the grain loft.",
  "The causeway floods at spring tides.",
  "Visitors cross by the upper footbridge.",
  "Flour is sifted through three meshes.",
  "Bran goes to the farm across the creek.",
  "The bell rings when the hopper runs low.",
  "Eels are taken from the pond in autumn.",
  "New cogs are cut from apple wood.",
  "The ledger lies on the oak desk.",
  "Rats are kept down by two cats.",
  "The skiff is tarred each April.",
  "Lamps stay outside the dusty rooms.",
  "A spare paddle leans by the race.",
  "The gate post was set again in lime.",
  "Weed is raked from the pond weekly.",
  "The loft ladder has a missing rung.",
  "Rye is ground on the smaller pair.",
  "Dust is swept towards the river door.",
  "The clock runs four minutes fast.",
  "Boots are left under the bench.",
];
const NEW = "The mill is shut on the first Sunday in March.";
/** A heading that does not keep with the next, as some programs write theirs. */
const heading = (text: string, level = 1): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/><w:keepNext w:val="0"/></w:pPr>${run(text)}</w:p>`;
const paras = (texts: readonly string[]): string => texts.map((t) => para(t)).join("");
const rowOf = (cells: readonly string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr>`;
const tableOf = (rows: readonly (readonly string[])[]): string =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.map(rowOf).join("")}</w:tbl>`;

const drawn = (...layouts: string[][][]) => cannedSoffice(layouts.map(textPdf));
const anchorOf = (file: string, words: string): string =>
  /^\{(\w{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";
/** The save's lines on what is new on the pages, without their head. */
const news = (text: string): string[] => {
  const lines = text.split("\n");
  const at = lines.findIndex((l) => l.startsWith("New on its pages since ao open"));
  const rest = at < 0 ? [] : lines.slice(at + 1);
  const end = rest.findIndex((l) => !l.startsWith("- "));
  return (end < 0 ? rest : rest.slice(0, end)).map((l) => l.slice(2));
};

/** The file opened, NEW put in under its second line and saved, drawn as `now`, and as `was` for the file it opened. */
async function told(file: string, now: string[][], was: string[][], env: NodeJS.ProcessEnv = {}) {
  await runAo(["open", file], env);
  editBody(file, inserted(TIDES[1] ?? "", NEW));
  const soffice = drawn(now, was);
  const saved = await runAo(["save", file], { ...env, ...soffice.env });
  expect(saved.text).toContain("1 change");
  return { text: saved.text, news: news(saved.text), drawings: soffice.sent().length };
}

const [A, B, C] = [TIDES.slice(0, 8), TIDES.slice(8, 14), TIDES.slice(14, 20)];
const withNew = (lines: readonly string[]): string[] => [...lines.slice(0, 2), NEW, ...lines.slice(2)];
const report = (): string =>
  wordFile("Mill.docx", paras(A) + heading("Upkeep of the race") + paras(B) + heading("Stores") + paras(C));
/** The report as it came: each heading over its text; and with the first or both left at a page's foot. */
const SOUND = [A, ["Upkeep of the race", ...B], ["Stores", ...C]];
const ONE_LEFT = [[...withNew(A), "Upkeep of the race"], B, ["Stores", ...C]];

describe("a heading left at a page's foot", () => {
  it("is named by the save that left it there, with its words, its text's page and the word that moves it", async () => {
    const file = report();
    const said = await told(file, ONE_LEFT, SOUND);
    expect(said.news).toEqual([
      `page 1: its last line is the heading {${anchorOf(file, "Upkeep of the race")}} "Upkeep of the race", and the text under it starts page 2. [keep with next] on {${anchorOf(file, "Upkeep of the race")}} takes the heading there with its text.`,
    ]);
  });

  it("is named with the one short line under it, a date or a name, where its text is on the next page", async () => {
    const reviewed = "Last reviewed 3 May";
    const file = wordFile("Mill.docx", paras(A) + heading("Upkeep of the race") + paras([reviewed, ...B]));
    const was = [A, ["Upkeep of the race", reviewed, ...B]];
    const said = await told(file, [[...withNew(A), "Upkeep of the race", reviewed], B], was);
    expect(said.news).toEqual([
      `page 1: its last lines are the heading {${anchorOf(file, "Upkeep of the race")}} "Upkeep of the race" and the one short line under it, {${anchorOf(file, reviewed)}} "${reviewed}", and the text under them starts page 2. [keep with next] on {${anchorOf(file, "Upkeep of the race")}}, {${anchorOf(file, reviewed)}} takes them there with their text.`,
    ]);
    // A sentence of the text itself, one line of it, is the text under the heading.
    const text = wordFile("Mill.docx", paras(A) + heading("Upkeep of the race") + paras(B));
    expect((await told(text, [[...withNew(A), "Upkeep of the race", B[0] ?? ""], B.slice(1)], [A, ["Upkeep of the race", ...B]])).news).toEqual([]);
  });

  it("is named with a short line or two under it where the next page starts with a subheading", async () => {
    const [top, read, kept] = ["Upkeep of the race", "Last read 3 May", "Kept by the lock house"];
    for (const under of [[read], [read, kept]]) {
      const file = wordFile("Mill.docx", paras(A) + heading(top) + paras(under) + heading("Wheel", 2) + paras(B));
      const was = [A, [top, ...under, "Wheel", ...B]];
      const said = await told(file, [[...withNew(A), top, ...under], ["Wheel", ...B]], was);
      const line = (words: string): string => `{${anchorOf(file, words)}} "${words}"`;
      expect(said.news).toEqual([
        `page 1: its last lines are the heading ${line(top)} and the ${under.length === 1 ? "one short line" : "two short lines"} under it, ${under.map(line).join(" and ")}, and the next heading, {${anchorOf(file, "## Wheel")}} "Wheel", starts page 2. [keep with next] on ${[top, ...under].map((w) => `{${anchorOf(file, w)}}`).join(", ")} takes them there with it.`,
      ]);
    }
  });

  it("is named with the empty line under it that parts it from its text, without which it keeps with that text", async () => {
    // Out goes the empty line, and the page may have the room for the heading and its first lines: none is sent over.
    for (const [head, fix] of [
      [para("Upkeep of the race", "Heading1"), "Without the empty line {empty} under it, the heading keeps with its text."],
      [heading("Upkeep of the race"), "[keep with next] on {head}, without the empty line {empty} under it, keeps the heading with its text."],
    ] as const) {
      const file = wordFile("Mill.docx", `${paras(A)}${head}<w:p/>${paras(B)}`);
      const said = await told(file, [[...withNew(A), "Upkeep of the race"], B], [A, ["Upkeep of the race", ...B]]);
      const own = anchorOf(file, "Upkeep of the race");
      const lines = bodyLines(file);
      const empty = lines[lines.findIndex((l) => l.includes(own)) + 1]?.slice(1, 7) ?? "";
      expect(said.news).toEqual([
        `page 1: its last line is the heading {${own}} "Upkeep of the race", and the text under it starts page 2. ${fix.replace("{head}", `{${own}}`).replace("{empty}", `{${empty}}`)}`,
      ]);
    }
  });

  it("is not named where an empty box to fill in stands between it and the next heading", async () => {
    const file = wordFile("Mill.docx", paras(A) + heading("Upkeep of the race") + tableOf([["", ""]]) + heading("Stores") + paras(C));
    const said = await told(file, [[...withNew(A), "Upkeep of the race"], ["Stores", ...C]], [[...A, "Upkeep of the race", "Stores", ...C]]);
    expect(said.news).toEqual([]);
  });

  it("is not named where the one short line under it is all its text, before the next heading", async () => {
    const parts = [1, 2, 3, 4, 5, 6].map((k) => [`Place ${k}`, `Loft ${10 * k}`]);
    const file = wordFile("Mill.docx", paras(A) + parts.map(([h = "", t = ""]) => heading(h) + paras([t])).join(""));
    const [now, was] = [3, 4].map((n) => [parts.slice(0, n).flat(), parts.slice(n).flat()]);
    const said = await told(file, [[...withNew(A), ...(now?.[0] ?? [])], now?.[1] ?? []], [[...A, ...(was?.[0] ?? [])], was?.[1] ?? []]);
    expect(said.news).toEqual([]);
  });

  it("is named with the heading over it, and both are kept with the text", async () => {
    const file = wordFile("Mill.docx", paras(A) + heading("Upkeep") + heading("The race") + paras(B));
    const said = await told(file, [[...withNew(A), "Upkeep", "The race"], B], [A, ["Upkeep", "The race", ...B]]);
    const [over, own] = [anchorOf(file, "Upkeep"), anchorOf(file, "The race")];
    expect(said.news).toEqual([
      `page 1: its last lines are the headings {${over}} "Upkeep" and {${own}} "The race", and the text under them starts page 2. [keep with next] on {${over}}, {${own}} takes them there with their text.`,
    ]);
  });

  it("is not named where the file had it as it was opened, on whatever page", async () => {
    const was = [["Upkeep before"], [...A, "Upkeep of the race"], B, ["Stores", ...C]];
    expect((await told(report(), ONE_LEFT, was)).news).toEqual([]);
  });

  it("is not named again once a save has mended it, and the opened file is laid out once", async () => {
    const file = report();
    await told(file, ONE_LEFT, SOUND);
    editBody(file, (lines) => lines.map((l) => l.replace(NEW, `${NEW} Bring a coat.`)));
    const soffice = drawn([[...withNew(A), "Upkeep of the race"], B, ["Stores", ...C]].map((p) => p.map((l) => l.replace(NEW, `${NEW} Bring a coat.`))));
    const again = await runAo(["save", file], soffice.env);
    expect({ named: news(again.text).length, drawings: soffice.sent().length }).toEqual({ named: 1, drawings: 1 });
    editBody(file, (lines) => lines.map((l) => l.replace(" Bring a coat.", "")));
    const mended = await runAo(["save", file], drawn([withNew(A), ["Upkeep of the race", ...B], ["Stores", ...C]]).env);
    expect(news(mended.text)).toEqual([]);
  });
});

describe("a save that leaves the pages sound", () => {
  it("says nothing of them, and does not lay out the file it opened", async () => {
    const { env } = drawn(SOUND);
    const said = await told(report(), [withNew(A), ["Upkeep of the race", ...B], ["Stores", ...C]], SOUND, env);
    expect({ news: said.news, pages: /\bpage \d/u.test(said.text), drawings: said.drawings }).toEqual({
      news: [],
      pages: false,
      drawings: 1,
    });
  });
});

describe("a table over a page's end", () => {
  const ROWS = [
    ["Pair", "Grain"],
    ["French burr", "Wheat for the baker"],
    ["Derby peak", "Oats and beans, coarse, for the stable"],
    ["Cullen", "Rye"],
  ];
  const file = (): string => wordFile("Mill.docx", paras(TIDES) + tableOf(ROWS) + paras(["Counted in May."]));
  const cells = ROWS.map((r) => r.join("\t"));
  const whole = [TIDES.slice(0, 20), [...TIDES.slice(20), ...cells, "Counted in May."]];

  it("is named where it cuts a row in two, with the row and the word that keeps rows whole", async () => {
    const f = file();
    const first = [...withNew(TIDES), cells[0] ?? "", cells[1] ?? "", "Derby peak\tOats and beans,"];
    const said = await told(f, [first, ["coarse, for the stable", cells[3] ?? "", "Counted in May."]], whole);
    const table = /^\{(\w{6})\}/u.exec(bodyLines(f).find((l) => l.includes("⟦table")) ?? "")?.[1] ?? "";
    expect(said.news[0]).toBe(
      `page 1: it ends inside a row of the table {${table}}, {${anchorOf(f, "Derby peak")}} "Derby peak Oats and beans,", whose other lines are on page 2. [rows not split] on the table's ⟦table⟧ line keeps each row on one page.`,
    );
  });

  it("is not named for the same rows whole on either side under a header that repeats", async () => {
    const f = wordFile(
      "Mill.docx",
      (paras(TIDES) + tableOf(ROWS) + paras(["Counted in May."])).replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>"),
    );
    const now = [[...withNew(TIDES), ...cells.slice(0, 2)], [cells[0] ?? "", ...cells.slice(2), "Counted in May."]];
    expect((await told(f, now, whole)).news).toEqual([]);
  });
});

describe("the end of the text over a page", () => {
  const SIGNED = ["Miller: ________________", "Date: ________________"];
  const lease = (): string => wordFile("Mill.docx", paras([...A, ...SIGNED]));

  it("is named where only the lines to sign stand there, with the text to keep with them", async () => {
    const file = lease();
    const said = await told(file, [withNew(A), SIGNED], [[...A, ...SIGNED]]);
    expect(said.news).toEqual([
      `page 2: it holds only the lines to sign, {${anchorOf(file, "Miller:")}} to {${anchorOf(file, "Date:")}}, apart from the text they sign. [keep with next] on {${anchorOf(file, A[7] ?? "")}}, the line before them, takes that text along to page 2.`,
    ]);
  });

  it("is named where the lines to sign had their text over them on that page as the file was opened", async () => {
    const file = wordFile("Mill.docx", paras([...A, ...B, ...SIGNED]));
    const was = [[...A, ...B.slice(0, 5)], [...B.slice(5), ...SIGNED]];
    const said = await told(file, [withNew([...A, ...B]), SIGNED], was);
    expect(said.news).toHaveLength(1);
    expect(said.news[0]).toContain("page 2: it holds only the lines to sign, ");
  });

  it("is named where it cuts the lines to sign in two, and takes all of them and the text along", async () => {
    const all = ["Miller: ________________", "Date: ________________", "Farmer: ________________", "On: ________________"];
    const file = wordFile("Mill.docx", paras([...A, ...all]));
    const said = await told(file, [[...withNew(A), ...all.slice(0, 2)], all.slice(2)], [[...A, ...all]]);
    expect(said.news).toEqual([
      `page 2: it holds only the last of the lines to sign, {${anchorOf(file, "Farmer:")}} to {${anchorOf(file, "On:")}}, apart from the others and the text they sign. [keep with next] on {${anchorOf(file, A[7] ?? "")}}, {${anchorOf(file, "Miller:")}}, {${anchorOf(file, "Date:")}}, the lines before them, takes that text and all of them to page 2.`,
    ]);
  });

  it("is named where a few lines of the text do, with how many less bring them back", async () => {
    const file = wordFile("Mill.docx", paras([...A, ...B]));
    const said = await told(file, [withNew([...A, ...B.slice(0, 4)]), B.slice(4)], [[...A, ...B]]);
    expect(said.news).toHaveLength(1);
    expect(said.news[0]).toContain(
      `page 2, the last: it holds only 2 lines, from {${anchorOf(file, B[4] ?? "")}} "Eels are taken from the pond …". Where the words are yours to cut, about 2 lines less before them bring them back to page 1`,
    );
    expect(said.text).toContain("since ao open (1 then, 2 now)");
  });

  it("is named before a page break too, in a list whose every line ends in a number, with up to five lines", async () => {
    const jars = (shelf: string, n: number): string[] =>
      Array.from({ length: n }, (_, k) => [`${shelf} jar ${k + 1}`, `Plum jam, 2 lids, tray ${k + 1}`]).flat();
    const chapter = (h: string): string =>
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr>${run(h)}</w:p>`;
    const [upper, lower, cellar] = [jars("Upper", 4), jars("Lower", 7), jars("Cellar", 4)];
    const file = wordFile(
      "Pantry.docx",
      paras(TIDES.slice(0, 3)) + chapter("Upper shelf") + paras(upper) + chapter("Lower shelf") + paras(lower) + chapter("Cellar") + paras(cellar),
    );
    const first = withNew(TIDES.slice(0, 3));
    const [up, down] = [["Upper shelf", ...upper], ["Cellar", ...cellar]];
    const said = await told(
      file,
      [first, up, ["Lower shelf", ...lower.slice(0, 10)], lower.slice(10), down],
      [TIDES.slice(0, 3), up, ["Lower shelf", ...lower], down],
    );
    expect(said.news).toHaveLength(1);
    expect(said.news[0]).toContain(
      `page 4: it holds only 4 lines, from {${anchorOf(file, "Lower jar 6")}} "Lower jar 6", and is empty under them, as {${anchorOf(file, "# Cellar")}} starts a new page. Where`,
    );
  });

  it("is named where a file of one page now runs onto a second with more, and not where it had two", async () => {
    const text = [...TIDES.slice(0, 20)];
    const file = (): string => wordFile("Mill.docx", paras(text));
    const now = [withNew(text.slice(0, 15)), text.slice(15)];
    const grown = file();
    expect((await told(grown, now, [text])).news).toEqual([
      `page 2: the file was one page when it was opened, and its last 5 lines, from {${anchorOf(grown, text[15] ?? "")}} on, now stand on a second. Where the words are yours to cut, about 5 lines less before them bring them back to page 1.`,
    ]);
    expect((await told(file(), now, [text.slice(0, 16), text.slice(16)])).news).toEqual([]);
  });
});

describe("the page faults a save leaves", () => {
  it("are said in full once for each kind, with the pages and lines where the same is so again", async () => {
    const parts = ["Race", "Loft", "Pond", "Yard", "Barn"].map((h, k) => ({ h, texts: TIDES.slice(4 * k, 4 * k + 4) }));
    const file = wordFile("Mill.docx", paras(B) + parts.map(({ h, texts }) => heading(h) + paras(texts)).join(""));
    const feet = parts.map(({ texts }, k) => [...(k === 0 ? withNew(texts) : texts), ...parts.slice(k + 1, k + 2).map((x) => x.h)]);
    const was = [B, ...parts.map(({ h, texts }) => [h, ...texts])];
    const said = await told(file, [[...B, "Race"], ...feet], was);
    const at = ({ h }: { readonly h: string }): string => `{${anchorOf(file, `# ${h}`)}}`;
    expect(said.news).toHaveLength(2);
    expect(said.news[0]).toContain(`page 1: its last line is the heading ${parts.slice(0, 1).map(at).join("")} "Race"`);
    expect(said.news[1]).toBe(`the same on ${parts.slice(1).map((x, k) => `page ${k + 2} ${at(x)}`).join(", ")}`);
  });

  it("are handed over once more before the work ends, while they stand", async () => {
    const dir = mkdtempSync(join(tmpdir(), "ao-page-news-"));
    made.push(dir);
    const env = { CLAUDE_CODE_SESSION_ID: "mill", AO_DATA: join(dir, "data") };
    await told(report(), ONE_LEFT, SOUND, env);
    const ask = () => runAo(["pending", "--session", "mill"], { PATH: "", ...env });
    const [first, second] = [await ask(), await ask()];
    expect(first.text).toMatch(
      /Mill\.docx still has 1 fault that saves of this work left in it:\n- page 1: its last line is the heading \{\w{6}\} "Upkeep of the race", and the text under it starts page 2\. \[keep with next\] on \{\w{6}\} takes /u,
    );
    expect({ first: first.exit, second: second.exit }).toEqual({ first: 1, second: 0 });
  });

  it("say that the pages are drawn with the tracked changes accepted, where the file holds some", async () => {
    const dir = mkdtempSync(join(tmpdir(), "ao-page-news-"));
    made.push(dir);
    const env = { CLAUDE_CODE_SESSION_ID: "mill", AO_DATA: join(dir, "data") };
    const file = report();
    await runAo(["open", file, "--track"], env);
    editBody(file, inserted(TIDES[1] ?? "", NEW));
    const saved = await runAo(["save", file], { ...env, ...drawn(ONE_LEFT, SOUND).env });
    expect(saved.text).toContain("New on its pages since ao open, as LibreOffice lays the pages out with its tracked changes accepted (Word can end a page a line or two elsewhere):\n- page 1: its last line is the heading");
    expect((await runAo(["pending", "--session", "mill"], { PATH: "", ...env })).text).toContain("- page 1, with its tracked changes accepted: its last line is the heading");
  });
});
