// A page put into a PDF as a new section: ao check names the headings, the numbers and the pages its contents page
// disagrees on with the pages behind it, and says nothing where both were carried on, or where they never agreed.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";
import { appended } from "./testing/pdf-bytes.ts";

afterEach(removeCopies);

/** A contents page of `listed`, each a line and the page it gives, and a page for each of `heads`. */
const guide = (listed: readonly (readonly [string, number])[], heads: readonly string[]): Uint8Array =>
  drawnPdf([
    [words(72, 60, "Contents", "B 16"), ...listed.flatMap(([t, n], k) => [words(72, 100 + 20 * k, `${t} ${".".repeat(60)} ${n}`)]), words(500, 760, "Page 1")],
    ...heads.map((h, k) => [
      words(72, 60, h, "B 16"),
      ...[0, 1, 2, 3].map((n) => words(72, 90 + 14 * n, "The gate is shut at dusk, and the last one out hangs the key on its hook.")),
      words(500, 760, `Page ${k + 2}`),
    ]),
  ]);
const OLD = ["1. The gate", "2. The store", "3. The hoist", "4. The keys"];
const NEW = ["1. The gate", "2. The store", "3. A fire", "4. The hoist", "5. The keys"];
const inTurn = (heads: readonly string[]): [string, number][] => heads.map((h, k) => [h, k + 2]);

async function said(now: Uint8Array, was = guide(inTurn(OLD), OLD)): Promise<string[]> {
  const { text } = await runAo(["check", written("Yard guide.pdf", now), "--against", written("Yard guide, as it was.pdf", was)], {});
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the headings that keep their old numbers under a contents page written anew", async () => {
  const heads = ["1. The gate", "2. The store", "3. A fire", "3. The hoist", "4. The keys"];
  expect(await said(guide(inTurn(NEW), heads))).toEqual([
    '- page 1: the contents say "4. The hoist" and "5. The keys", where the headings read "3. The hoist" (page 5) and "4. The keys" (page 6), so two sections are 3. Write the new numbers at the headings too.',
  ]);
});

it("names two sections of one number, and the entries whose pages moved on", async () => {
  const heads = ["1. The gate", "2. The store", "2. A fire", "3. The hoist", "4. The keys"];
  expect(await said(guide(inTurn(OLD), heads))).toEqual([
    '- page 1: the contents have "The hoist" on page 4, not 5 and "The keys" on page 5, not 6. Write the pages their headings stand on now.',
    expect.stringMatching(/^- page 4: the heading "2\. A fire" has the number of "2\. The store" on page 3/u),
    '- page 4: the contents on page 1 do not list "2. A fire", where every other section is there. Write its line in the contents, with page 4.',
  ]);
});

it("says nothing where each section stands once more beside its like, in another language, under one number", async () => {
  const both = OLD.flatMap((h, k) => [h, `${k + 1}. ${["Porten", "Lageret", "Heisen", "Nøklene"][k] ?? ""}`]);
  const listed = OLD.map((h, k): [string, number] => [h, 2 * k + 2]);
  expect(await said(guide(listed, both))).toEqual([]);
  expect((await said(guide(listed, both.filter((h) => !/Porten|Heisen|kl/u.test(h))))).filter((l) => l.includes("has the number of"))).toEqual([
    expect.stringMatching(/the heading "2\. Lageret" has the number of "2\. The store"/u),
  ]);
});

it("says nothing where the numbers and pages were carried on, or did not agree before", async () => {
  expect(await said(guide(inTurn(NEW), NEW))).toEqual([]);
  const astray = OLD.map((h, k): [string, number] => [h.replace(/^\d/u, String(k + 4)), k + 9]);
  expect(await said(guide(astray, NEW), guide(astray, OLD))).toEqual([]);
});

it("says nothing of contents that give the pages by their place in a file that prints no numbers, and names those that a page put in left behind", async () => {
  const bare = (listed: readonly (readonly [string, number])[], heads: readonly string[]): Uint8Array =>
    drawnPdf([
      [words(72, 60, "Contents", "B 16"), ...listed.map(([t, n], k) => words(72, 100 + 20 * k, `${t} ${".".repeat(60)} ${n}`))],
      ...heads.map((h) => [words(72, 60, h, "B 16"), ...[0, 1, 2, 3].map((n) => words(72, 90 + 14 * n, `What is said of ${h.slice(3).toLowerCase()} is read out on the first day.`))]),
    ]);
  const early = inTurn(OLD).map(([h, n]): [string, number] => [h, n - 1]);
  expect(await said(bare(inTurn(OLD), OLD), bare(early, OLD))).toEqual([]);
  expect(await said(bare(early, ["A foreword", ...OLD]), bare(early, OLD))).toEqual([expect.stringMatching(/^- page 1: the contents have "The gate" on page 1, not 2/u)]);
});

it("says nothing of a step of a list that is read as a heading only since the lines under it moved", async () => {
  const lines = [0, 1, 2, 3].map((n) => words(72, 90 + 14 * n, "The gate is shut at dusk, and the last one out hangs the key on its hook."));
  const step = (gap: number): string[] => [words(90, 300, "3. Count the lamps in the store, and write the number", "B 10"), words(90, 300 + gap, "beside the day, so that a lamp that is lent is missed.")];
  const steps = (gap: number): Uint8Array => drawnPdf(OLD.map((h, k) => [words(72, 60, h, "B 10"), ...lines, ...(k === 1 ? step(gap) : [])]));
  expect(await said(steps(40), steps(14))).toEqual([]);
});

it("names the entries of pages that were taken out, but not in a few pages of the file, nor where the heading stands elsewhere", async () => {
  const listed = inTurn(OLD);
  const page = ([head, n]: readonly [string, number], also = ""): string[] => [
    words(72, 60, head, "B 16"),
    ...[0, 1, 2, 3].map((k) => words(72, 90 + 14 * k, `What is said of ${head.slice(3).toLowerCase()} is read out on the first day of the month.`)),
    ...(also === "" ? [] : [words(72, 200, also)]),
    words(500, 760, `Page ${n}`),
  ];
  const contents = [words(72, 60, "Contents", "B 16"), ...listed.map(([t, n], k) => words(72, 100 + 20 * k, `${t} ${".".repeat(60)} ${n}`)), words(500, 760, "Page 1")];
  const of = (heads: readonly number[], also = ""): Uint8Array => drawnPdf([contents, ...heads.map((k, at) => page(listed[k] ?? ["", 0], at === 0 ? also : ""))]);
  const was = of([0, 1, 2, 3]);
  expect(await said(of([0, 1, 3]), was)).toEqual([
    '- page 1: the contents still list "The hoist" on page 4, and that page is not in the file any more. Take that line out of the contents, or tell the person that it stands there.',
  ]);
  expect(await said(of([3]), was)).toEqual([]);
  expect(await said(of([0, 1, 3], "3. The hoist"), was)).toEqual([]);
});

it("names an entry whose page was taken out also where the contents run on in a paragraph", async () => {
  const heads = ["The gate", "The long shed roof", "The hoist", "Two notes", "The keys"];
  const contents = [words(72, 60, "Yard news | June"), words(72, 90, "Contents", "B 16"), words(72, 110, "The gate, 2 | The long"), words(72, 124, "shed roof, 3 | The hoist, 4 | Two notes, 5 | The keys, 6"), words(72, 150, "From the yard"), words(72, 164, "Send what you have by 8"), words(500, 760, "1")];
  const page = (k: number): string[] => [words(72, 60, heads[k] ?? "", "B 16"), ...[0, 1, 2].map((n) => words(72, 90 + 14 * n, `What is said of ${heads[k]?.toLowerCase()} is read out on the first of the month.`)), words(500, 760, String(k + 2))];
  const of = (...kept: readonly number[]): Uint8Array => drawnPdf([contents, ...kept.map(page)]);
  const was = of(0, 1, 2, 3, 4);
  const said1 = (what: string): string => `- page 1: the contents still list ${what}, and that page is not in the file any more. Take that entry out of the contents, or tell the person that it stands there.`;
  expect(await said(of(0, 2, 3, 4), was)).toEqual([said1('"The long shed roof" on page 3')]);
  expect(await said(of(0, 1, 2, 3), was)).toEqual([said1('"The keys" on page 6')]);
  expect(await said(was, was)).toEqual([]);
});

/** `pdf` with a bookmark for each of its pages, each of which it opens by a name the file gives the page. */
const bookmarked = (pdf: Uint8Array, titles: readonly string[]): Uint8Array =>
  appended(pdf, [
    [1, `<< /Type /Catalog /Pages 2 0 R /Outlines 90 0 R /D#65sts << ${titles.map((_, k) => `/part${k} [${3 + k} 0 R /Fit]`).join(" ")} >> >>`],
    [90, `<< /Type /Outlines /First 91 0 R /Last ${90 + titles.length} 0 R /Count ${titles.length} >>`],
    ...titles.map((t, k): [number, string] => [91 + k, `<< /Title (${t}) /Parent 90 0 R /D#65st /part${k} ${k === titles.length - 1 ? "" : `/Next ${92 + k} 0 R`} >>`]),
  ]);

it("says nothing of bookmarks that went with their pages, and names one gone whose page stands", async () => {
  const pages = OLD.map((h) => [words(72, 60, h, "B 16"), words(72, 90, `All that is said of ${h.slice(3).toLowerCase()} stands here.`)]);
  const was = bookmarked(drawnPdf(pages), OLD);
  expect(await said(bookmarked(drawnPdf(pages.slice(0, 2)), OLD.slice(0, 2)), was)).toEqual([]);
  expect(await said(bookmarked(drawnPdf(pages), OLD.slice(0, 3)), was)).toEqual(['- the file: the bookmark "4. The keys" is gone.']);
});

it("names bookmarks left behind by a page that was taken out", async () => {
  const pages = OLD.map((h) => [words(72, 60, h, "B 16"), words(72, 90, `All that is said of ${h.slice(3).toLowerCase()} stands here.`)]);
  const was = bookmarked(drawnPdf(pages), OLD);
  expect(await said(bookmarked(drawnPdf(pages.slice(0, 3)), OLD), was)).toEqual([
    '- the bookmarks: "4. The keys" opens no page any more, as its page is not in the file. Take it out (PyMuPDF: `doc.set_toc([t for t in doc.get_toc(False) if t[2] > 0])`).',
  ]);
  expect(await said(bookmarked(drawnPdf(pages.slice(0, 2)), OLD), was)).toEqual([expect.stringMatching(/^- the bookmarks: "3\. The hoist" and "4\. The keys" open no page any more, as their pages are not in the file\. Take them out /u)]);
  expect(await said(bookmarked(drawnPdf(pages.slice(0, 3)), OLD), bookmarked(drawnPdf(pages.slice(0, 3)), OLD))).toEqual([]);
});
