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
  written("Quay plan.pptx", smallDeck("Quay plan", ["The crane", "Raised by Wendrell Uppark", "The slip"].map((t) => ({ layout: "Title and Content", pieces: [titleOf(t), boxOf("Note", 3, `${t}, in short.`)] }))));

/** A copy of the deck without its second slide in the list; `whole`: nor what leads to the slide's part. */
function struck(file: string, whole: boolean): string {
  const to = copied(file, "Quay plan.pptx");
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
/** A copy of the deck whose first slide leads to its second, as a link in the show does. */
function linked(file: string): string {
  const to = copied(file, "Quay plan.pptx");
  writeFileSync(to, withPart(new Uint8Array(readFileSync(to)), "ppt/slides/_rels/slide1.xml.rels", (x) => x.replace("</Relationships>", '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/></Relationships>')));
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

it("names one that went whole and that a link of another slide still leads to", async () => {
  const was = linked(deck());
  const seen = 'slide 2 "Raised by Wendrell Uppark" of the old deck is off the list of slides and still in the file, where a link on slide 1 still leads to it';
  const link = "Take that link off, or lead it to a slide of the deck (python-pptx: `shape.click_action.target_slide`, None for no link)";
  expect(await said(struck(was, true), was)).toEqual([`- the file: ${seen}: PowerPoint does not show it, but anybody who gets the file can read it with a simple program. ${link}.`]);
  expect(await said(struck(was, false), was)).toEqual([expect.stringContaining(`${link}, and take out the parts too (python-pptx: `)]);
  expect(await said(was, was)).toEqual([]);
});
