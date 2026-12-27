// A footer that read alike all through a Word file or a deck, and was given new words in some places only: ao check
// names the places left behind. A footer that every place got, one that is another line now, and a source under three
// charts of a longer deck are no slip.
import { afterEach, expect, it } from "vitest";
import type { GPiece, GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFileWithParts } from "./testing/word.ts";

afterEach(removeCopies);

const said = async (now: string, was: string): Promise<string[]> =>
  (await runAo(["check", now, "--against", was], { PATH: "" })).text.split("\n").filter((l) => l.startsWith("- ") && l.includes("still read"));

const SECT = '<w:footerReference w:type="default" r:id="rIdF1"/><w:footerReference w:type="first" r:id="rIdF2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="720" w:footer="720" w:gutter="0"/>';
/** The rules of a ferry: the footer of its pages, and that of its first page, drawn there where it has one of its own. */
const rules = (name: string, others: string, first: string, own = true): string =>
  wordFileWithParts(
    name,
    `${para("The ferry runs from April to October, and stays in its shed for the rest of the year.")}<w:sectPr>${SECT}${own ? "<w:titlePg/>" : ""}</w:sectPr>`,
    [others, first].map((words, k) => ({ id: `rIdF${k + 1}`, file: `footer${k + 1}.xml`, kind: "footer" as const, blocks: para(words) })),
  );

it("names the first page's footer that a script did not know of", async () => {
  const [old, now] = ["Weir ferry - issue 2 - March 2026", "Weir ferry - issue 3 - June 2026"];
  const was = rules("Ferry.docx", old, old);
  expect(await said(rules("Ferry-3.docx", now, old), was)).toEqual([
    '- the footer of the first page: still reads "Weir ferry - issue 2 - March 2026", where the footer of the other pages reads "Weir ferry - issue 3 - June 2026" now, and they were the same before. Write it alike in each.',
  ]);
  expect(await said(rules("Ferry-all.docx", now, now), was)).toEqual([]);
  expect(await said(rules("Ferry-title.docx", old, "Printed on the paper of the lower mill"), was)).toEqual([]);
  expect(await said(rules("Ferry-unshown.docx", now, old, false), rules("Ferry-one.docx", old, old, false))).toEqual([]);
});

it("names a footer that holds the old words and more, where they were reworded in another", async () => {
  const [old, now, longer] = ["Weir ferry - issue 2 - March 2026", "Weir ferry - issue 3 - June 2026", "Weir ferry - issue 2 - March 2026, fares"];
  const was = rules("Ferry.docx", old, longer);
  expect(await said(rules("Ferry-3.docx", now, longer), was)).toEqual([
    '- the footer of the first page: still reads "Weir ferry - issue 2 - March 2026", where the footer of the other pages reads "Weir ferry - issue 3 - June 2026" now, and all of them held the same words before. Write those words alike in each.',
  ]);
  expect(await said(rules("Ferry-all.docx", now, "Weir ferry - issue 3 - June 2026, fares"), was)).toEqual([]);
  expect(await said(rules("Ferry-more.docx", "Weir ferry - issue 2 - March 2026, rules", longer), was)).toEqual([]);
  // Two words stand at the start of many a line.
  expect(await said(rules("Ferry-short.docx", "Mill ferry", "Weir ferry, fares"), rules("Ferry-two.docx", "Weir ferry", "Weir ferry, fares"))).toEqual([]);
});

const foot = (text: string): GPiece => ({ kind: "shape", name: "foot words", ph: { type: "ftr", idx: 11 }, body: { paras: [{ runs: [{ text }] }] } });
const deck = (name: string, feet: readonly string[]): string =>
  written(name, smallDeck("Orchard", feet.map((words, k): GSlide => ({ layout: "Title and Content", pieces: [titleOf(["Apples", "Pears", "Plums", "Quinces"][k] ?? ""), contentOf([`Picked in week ${30 + k} of the year`]), foot(words)] }))));

it("names the slides whose footer kept the old words", async () => {
  const [old, now] = ["Orchard review, spring 2026", "Orchard review, autumn 2026"];
  const was = deck("Orchard.pptx", [old, old, old, old]);
  expect(await said(deck("Orchard-2.pptx", [now, old, now, old]), was)).toEqual([
    '- slides 2 and 4: the line at the foot still reads "Orchard review, spring 2026", where on slides 1 and 3 it reads "Orchard review, autumn 2026" now, and it was the same on all of them. Write it alike on every slide.',
  ]);
  expect(await said(deck("Orchard-all.pptx", [now, now, now, now]), was)).toEqual([]);
});

it("says nothing of the last slides whose footer names their part, and names them where it gives another date", async () => {
  const [old, annex, now] = ["Orchard review, spring 2026", "Orchard review, annex", "Orchard review, autumn 2026"];
  const was = deck("Orchard.pptx", [old, old, old, old]);
  expect(await said(deck("Orchard-annex.pptx", [old, old, annex, annex]), was)).toEqual([]);
  expect(await said(deck("Orchard-2.pptx", [old, old, now, now]), was)).toEqual([expect.stringContaining('slides 1 and 2: the line at the foot still reads "Orchard review, spring 2026"')]);
  expect(await said(deck("Orchard-3.pptx", [old, annex, old, annex]), was)).toHaveLength(1);
});
