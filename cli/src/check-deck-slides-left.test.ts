// A slide struck from a deck's list by a script, whose part stays in the file for anybody to read: ao check names it
// with the call that takes it out, and says nothing where the part went too or the deck came so.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { withPart } from "./testing/chart-xml.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const deck = (): string =>
  written("Harbour plan.pptx", smallDeck("Harbour plan", ["The crane", "Raised by Wendrell Uppark", "The slip"].map((t) => ({ layout: "Title and Content", pieces: [titleOf(t), boxOf("Note", 3, `${t}, in short.`)] }))));

/** A copy of the deck without its second slide in the list; `whole`: nor what leads to the slide's part. */
function struck(file: string, whole: boolean): string {
  const to = copied(file, "Harbour plan.pptx");
  let id = "";
  const edit = (name: string, change: (xml: string) => string): void => writeFileSync(to, withPart(new Uint8Array(readFileSync(to)), name, change));
  edit("ppt/presentation.xml", (x) => {
    const second = [...x.matchAll(/<p:sldId [^>]*r:id="([^"]+)"[^>]*\/>/gu)][1];
    id = second?.[1] ?? "";
    return x.replace(second?.[0] ?? "", "");
  });
  if (whole) edit("ppt/_rels/presentation.xml.rels", (x) => x.replace(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*/>`, "u"), ""));
  return to;
}
const said = async (now: string, was: string): Promise<string[]> => (await runAo(["check", now, "--against", was], {})).text.split("\n").filter((l) => l.includes("still in the file"));

it("names a slide that is off the list and still in the file", async () => {
  const was = deck();
  expect(await said(struck(was, false), was)).toEqual([
    '- the file: slide 2 "Raised by Wendrell Uppark" of the old deck is off the list of slides and still in the file: PowerPoint does not show it, but anybody who gets the file can read it with a simple program. Take out the parts too (python-pptx: `prs.part.drop_rel(rId)` for each relationship of `prs.part.rels` that leads to a slide and whose id no entry of `prs.slides._sldIdLst` has, then save).',
  ]);
  expect(await said(struck(was, true), was)).toEqual([]);
  expect(await said(struck(was, false), struck(was, false))).toEqual([]);
  expect(await said(was, was)).toEqual([]);
});
