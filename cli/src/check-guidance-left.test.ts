// ao check on a document made from a template: the template's own words to whoever fills it in, "Delete this note before
// the talk", are named where they still stand in the filled file, and not in one that is still a template or in work.
import { afterEach, describe, expect, it } from "vitest";
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

async function lines(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

describe("a template's own words to whoever fills it in", () => {
  const ASIDE = "Fill in every bracket. Delete this note before the talk.";
  const slide = (title: string, line: string, aside?: string): GSlide => ({ layout: "Title and Content", pieces: [titleOf(title), contentOf([line])], ...(aside === undefined ? {} : { notes: [aside] }) });
  const deck = (name: string, aside: string | undefined, ...said: readonly [string, string, string]): string =>
    written(name, smallDeck("Harvest talk", [slide("Which orchard", said[0], aside), slide("Who picks", said[1], aside), slide("When the gate opens", said[2], aside)]));
  const blank = deck("Harvest talk template.pptx", ASIDE, "[orchard]", "[pickers]", "[opening hour]");

  it("are named with the slides whose notes still hold them, once the deck is filled in", async () => {
    const said = ["The orchard by the mill", "Nine pickers from the village", "At seven, before the dew is off"] as const;
    expect(await lines(deck("Harvest talk.pptx", ASIDE, ...said), blank)).toEqual([
      `- slide 1, slide 2 and slide 3: the template's own words to whoever fills it in still stand there: "Delete this note before the talk". Take them out, with the rest of that guidance.`,
    ]);
    expect(await lines(deck("Harvest talk.pptx", undefined, ...said), blank)).toEqual([]);
  });

  it("are not named in a file that is still a template, or whose brackets are still open", async () => {
    expect(await lines(deck("Harvest talk template, short.pptx", ASIDE, "The orchard by the mill", "Nine pickers", "At seven"), blank)).toEqual([]);
    expect(await lines(deck("Harvest talk.pptx", ASIDE, "The orchard by the mill", "[pickers]", "[opening hour]"), blank)).toEqual([]);
  });

  it("are named in a Word file, and not where the work wrote such words itself", async () => {
    const letter = (guide: string, name: string, day: string): string => wordFile("Let.docx", para(guide) + para(`Dear ${name}, your plot is let from ${day}.`) + para("The gate is locked at dusk."));
    const guide = "Guidance: use one letter for each plot. Remove this paragraph before you send it.";
    const form = letter(guide, "[grower]", "[first day]");
    expect(await lines(letter(guide, "Mr Fell", "3 May"), form)).toEqual([expect.stringContaining('the template\'s own words to whoever fills it in still stand there: "Remove this paragraph before you send it"')]);
    expect(await lines(letter("Keep this letter with your key.", "Mr Fell", "3 May"), form)).toEqual([]);
    expect(await lines(letter("Remove this page and send it back to us.", "Mr Fell", "3 May"), form)).toEqual([]);
  });
});
