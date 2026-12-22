// A page that a save fills to within a line of its foot, on a file of a page or two or between page breaks, is named once
// with its last line and what gives a line back, since Word may carry that line onto a page more. Not a page the file had
// so, one with a line to spare, or the end of a longer run. A stand-in soffice draws the pages.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { para, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const KINDS = ["Oats", "Rye", "Barley", "Spelt", "Millet", "Maize", "Linseed", "Buckwheat"];
/** Lines each in words of its own: "Oats, bin 1, by cart." */
const shelves = (from: number, count: number): string[] =>
  Array.from({ length: count }, (_, k) => `${KINDS[(from + k) % KINDS.length] ?? ""}, bin ${from + k + 1}, by cart.`);
/** The stand-in draws a line each 20 pt from 72 pt down an A4 page: 34 leave room for one more over its margin, 35 do not. */
const ROOMY = 34;
const NEW = "The scales are tested each quarter.";
const paras = (texts: readonly string[]): string => texts.map((t) => para(t)).join("");
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';

const anchorOf = (file: string, words: string): string =>
  /^\{(\w{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";
const hairs = (text: string): string[] => text.split("\n").filter((l) => l.includes("full by a hair"));
/** The file edited and saved, drawn as `now`, and as `was` for the file as opened. */
async function saved(file: string, edit: (lines: string[]) => string[], now: string[][], was: string[][]): Promise<string[]> {
  editBody(file, edit);
  const r = await runAo(["save", file], cannedSoffice([now, was].map(textPdf)).env);
  expect(r.exit, r.text).toBe(0);
  return hairs(r.text);
}
const under = (l: string | undefined): ((lines: string[]) => string[]) => inserted(l ?? "", NEW);
const swapped = (lines: string[]): string[] => lines.map((l) => l.replace("by cart", "by boat"));
async function opened(body: string): Promise<string> {
  const file = wordFile("Feed store.docx", body);
  await runAo(["open", file], {});
  return file;
}

describe("a page full to within a line", () => {
  it("is named once, by the save that filled it, with its last line and a line that gives room", async () => {
    const text = shelves(0, ROOMY);
    const file = await opened(paras(text));
    const now = [...text.slice(0, 3), NEW, ...text.slice(3)];
    const last = text.at(-1) ?? "";
    expect(await saved(file, under(text[2]), [now], [text])).toEqual([
      `- page 1: it is full by a hair, and Word may carry its last line, {${anchorOf(file, last)}} "${last}", onto a page more. Where the words are yours to cut, a line less on page 1 leaves it room.`,
    ]);
    expect(await saved(file, swapped, [now.map((l) => l.replace("by cart", "by boat"))], [text])).toEqual([]);
  });

  it("is named with an empty line that can go, which takes a line's room too", async () => {
    const text = shelves(0, ROOMY - 2);
    const file = await opened(paras(text) + para(""));
    const now = [...text.slice(0, 3), NEW, ...text.slice(3)];
    const said = await saved(file, under(text[2]), [now], [text]);
    expect(said).toEqual([]);
    const more = [...now.slice(0, 3), "Two new sieves hang there.", ...now.slice(3)];
    const again = await saved(file, inserted(text[2] ?? "", "Two new sieves hang there."), [more], [text]);
    expect(again).toHaveLength(1);
  });

  it("is named before a page break, for the page alone", async () => {
    const [cover, store, end] = [shelves(0, 4), shelves(4, ROOMY), shelves(60, 5)];
    const file = await opened(paras(cover) + BREAK + paras(store) + BREAK + paras(end));
    const now = [...store.slice(0, 3), NEW, ...store.slice(3)];
    const said = await saved(file, under(store[2]), [cover, now, end], [cover, store, end]);
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(/^- page 2: it is full by a hair/u);
  });

  it("is not named where the file had it so, or with a line to spare, or at the end of a longer run", async () => {
    const full = shelves(0, ROOMY + 1);
    expect(await saved(await opened(paras(full)), swapped, [full.map((l) => l.replace("by cart", "by boat"))], [full])).toEqual([]);
    const spare = shelves(0, ROOMY - 1);
    const now = [...spare.slice(0, 3), NEW, ...spare.slice(3)];
    expect(await saved(await opened(paras(spare)), under(spare[2]), [now], [spare])).toEqual([]);
    const long = shelves(0, 4 * 35 - 1);
    const all = [...long.slice(0, 3), NEW, ...long.slice(3)];
    const pages = (lines: readonly string[]): string[][] => [0, 35, 70, 105].map((k) => lines.slice(k, k + 35));
    expect(await saved(await opened(paras(long)), under(long[2]), pages(all), pages(long))).toEqual([]);
  });
});
