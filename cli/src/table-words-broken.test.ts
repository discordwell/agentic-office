// A Word table's column left narrower than a word in it, which Word then breaks inside the word: the save that left it
// so names the word, its letters on each line and the widths that keep every word whole, and the end of the work names
// it once more where it still stands. A word that came broken, one Word gives room, hyphenates or squeezes to fit, and
// an address, which breaks anywhere, are not named.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, beforeAll, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { wordFile } from "./testing/word.ts";

let dir = "";
beforeAll(() => {
  dir = mkdtempSync(join(tmpdir(), "ao-table-words-"));
  return () => rmSync(dir, { recursive: true, force: true });
});
afterEach(removeCopies);

const ao = (...args: string[]): Promise<{ exit: number; text: string }> =>
  runAo(args, { PATH: "", CLAUDE_CODE_SESSION_ID: "honey", AO_DATA: join(dir, "data") });
const pending = () => ao("pending", "--session", "honey");

const HEADED = "Words a narrow column breaks, as saved:";
const run = (t: string, props = ""): string =>
  `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>${props}<w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string, props = ""): string => `<w:p>${run(t, props)}</w:p>`;
const END = para("Count again after the frost.");
/** A table style of no cell margins. */
const BARE =
  '<w:style w:type="table" w:customStyle="1" w:styleId="Bare"><w:name w:val="Bare"/><w:tblPr><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>';
/** A part of the file as `change` leaves it. */
function changed(file: string, name: string, change: (xml: string) => string): void {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = name as PartName;
  const read = partXml(opened.doc, part);
  if (read?.ok !== true) throw new Error(`the file has no ${name}`);
  const r = replaceParts(opened.doc, [{ part, text: change(read.xml.text) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  writeFileSync(file, savePackage(r.doc));
}
interface Look {
  readonly style?: string;
  readonly layout?: string;
  readonly cell?: string;
  readonly words?: string;
}
/** A table with these columns' widths in points: a header row, and one row more. */
const table = (widths: readonly number[], rows: readonly (readonly string[])[], look: Look = {}): string =>
  `<w:tbl><w:tblPr>${look.style === undefined ? "" : `<w:tblStyle w:val="${look.style}"/>`}<w:tblW w:w="${widths.reduce((a, b) => a + b, 0) * 20}" w:type="dxa"/>${look.layout ?? '<w:tblLayout w:type="fixed"/>'}</w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w * 20}"/>`).join("")}</w:tblGrid>${rows
    .map(
      (r) =>
        `<w:tr>${r.map((c, k) => `<w:tc><w:tcPr><w:tcW w:w="${(widths[k] ?? 0) * 20}" w:type="dxa"/>${look.cell ?? ""}</w:tcPr>${para(c, look.words)}</w:tc>`).join("")}</w:tr>`,
    )
    .join("")}</w:tbl>`;
const HIVES = [["Hive", "Honey taken in kg", "September"], ["By the lane", "12", "4"]];
const WIDE = [150, 150, 150];

const widths = (...to: readonly number[]) => (l: string): string =>
  l.replace(/widths [^\]·]*pt(?=[\] ])/u, `widths ${to.map((w) => `${w} pt`).join(", ")}`);
const later = (l: string): string => l.replace("after the frost", "after the first frost");
async function saved(file: string, change: (line: string) => string): Promise<string> {
  editBody(file, (ls) => ls.map(change));
  const out = await ao("save", file);
  expect({ exit: out.exit, text: out.text }).toMatchObject({ exit: 0 });
  return out.text;
}
const tableLine = (file: string): number => bodyLines(file).findIndex((l) => l.includes("⟦table")) + 1;
const named = (text: string): string[] => {
  const lines = text.split("\n");
  const at = lines.indexOf(HEADED);
  return at < 0 ? [] : lines.slice(at + 1).filter((l, k, all) => all.slice(0, k + 1).every((x) => x.startsWith("- ")));
};

describe("a word its column breaks", () => {
  it("is named by the save that narrowed the column, with widths that keep it whole, which then say nothing", async () => {
    const file = wordFile("Hives.docx", table(WIDE, HIVES) + END);
    await ao("open", file);
    const [line, ...more] = named(await saved(file, widths(200, 200, 50)));
    expect(more).toEqual([]);
    expect(line).toMatch(
      new RegExp(
        `^- body\\.md line ${tableLine(file)}: the table's column 3, 50 pt wide, is narrower than "September", which Word breaks into "Septem" and "ber": \\[widths \\d+ pt, \\d+ pt, \\d+ pt\\] in place of its line's widths keeps every word whole\\.$`,
        "u",
      ),
    );
    const fit = [...(line ?? "").matchAll(/(\d+) pt(?=[,\]])/gu)].map((m) => Number(m[1])).slice(-3);
    expect(fit.reduce((a, b) => a + b, 0)).toBe(450);
    expect(fit[2]).toBeGreaterThan(60);
    expect(fit[2]).toBeLessThan(70);
    expect(named(await saved(file, widths(...fit)))).toEqual([]);
    expect((await pending()).exit).toBe(0);
  });

  it("is handed over once at the end of the work, though a later save touched other words", async () => {
    const file = wordFile("Hives.docx", table(WIDE, HIVES) + END);
    await ao("open", file);
    await saved(file, widths(200, 200, 50));
    expect(named(await saved(file, later))).toEqual([]);
    const [first, second] = [await pending(), await pending()];
    expect(first.exit).toBe(1);
    expect(first.text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      expect.stringMatching(
        /^- body\.md line \d+, the table: its column 3, 50 pt wide, is narrower than "September", which Word breaks into "Septem" and "ber"\. \[widths [^\]]+\] in place of its line's widths keeps every word whole\.$/u,
      ),
    ]);
    expect(second.exit).toBe(0);
  });

  it("is said with the others of its table, each once with its column", async () => {
    const rows = [["Hive", "March", "April", "Total"], ["By the lane", "4", "6", "10"], ["By the wall", "March", "7", "11"]];
    const file = wordFile("Hives.docx", table([150, 100, 100, 100], rows) + END);
    await ao("open", file);
    const [line] = named(await saved(file, widths(332, 32, 26, 60)));
    expect(line).toContain(
      `column 2, 32 pt wide, is narrower than "March", which Word breaks into "Mar" and "ch"; so too "April" in column 3: [widths `,
    );
  });

  it("is said with the room the words need where the page has less", async () => {
    const long = ["Pollination", "Swarmcatcher", "Wintercluster", "Queenexcluder", "Honeysupers", "Propolisscraper", "Beekeepership"];
    const short = long.map((w) => w.slice(0, 3));
    const file = wordFile("Hives.docx", table(long.map(() => 64), [short, long.map((_, k) => String(k))]) + END);
    await ao("open", file);
    const text = await saved(file, (l) => (l.includes("Pol") ? `| ${long.join(" | ")} |` : l));
    expect(named(text)[0]).toMatch(
      /: its longest words need \d+ pt side by side and the page's text is 451 pt: fewer columns, smaller words or shorter ones keep them whole\.$/u,
    );
  });
});

describe("no word is named", () => {
  const untold = async (blocks: string, change: (l: string) => string, dressed?: (file: string) => void): Promise<void> => {
    const file = wordFile("Hives.docx", blocks + END);
    dressed?.(file);
    await ao("open", file);
    expect(named(await saved(file, change))).toEqual([]);
    expect((await pending()).exit).toBe(0);
  };
  const narrow = widths(200, 200, 50);

  it("where the file came with it broken", () => untold(table([200, 200, 50], HIVES), later));
  it("where the column holds it", () => untold(table(WIDE, HIVES), widths(195, 193, 62)));
  it("where Word widens the columns to their words", () =>
    untold(table([200, 200, 50], [["Hive", "Honey", "Sept"], ["By the lane", "12", "4"]], { layout: '<w:tblLayout w:type="autofit"/>' }), (l) => l.replace("Sept", "September")));
  it("where it is an address", () =>
    untold(table(WIDE, [["Hive", "Keeper", "Write to"], ["By the lane", "12", "hives@lane.example"]]), narrow));
  it("where its cell squeezes its words to fit", () => untold(table(WIDE, HIVES, { cell: "<w:tcFitText/>" }), narrow));
  it("where its letters are set closer or narrower", () => untold(table(WIDE, HIVES, { words: '<w:w w:val="66"/>' }), narrow));
  it("where Word hyphenates the file", () =>
    untold(table(WIDE, HIVES), narrow, (file) =>
      changed(file, "/word/settings.xml", (xml) => xml.replace(/(<w:settings\b[^>]*>)/u, "$1<w:autoHyphenation/>"))));
  it("where the table's style leaves its cells no margins, so the column holds it", () =>
    untold(table(WIDE, HIVES, { style: "Bare" }), narrow, (file) =>
      changed(file, "/word/styles.xml", (xml) => xml.replace("</w:styles>", `${BARE}</w:styles>`))));
});
