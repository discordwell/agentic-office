// A client who has another name all through a Word file's text now, and whom the file's title still calls by the old one:
// ao check names it. An author whose name in the text gave way to another's stays the author.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { editMain, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const TEXT = ["Offer for the workshop roof", "We offer Quillfern Sails the work on the roof for 4,200 pounds.", "The key to the yard goes back to Quillfern Sails on the last day."];
const body = TEXT.map((t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`).join("");

/** What ao check says of the file with these words changed, against the file as it was. */
async function said(old: string, edit: (xml: string) => string): Promise<string[]> {
  const now = copied(old, "now.docx");
  editMain(now, edit);
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names a title that still has the name every sentence gave up for one other, and no author", async () => {
  const renamed = (xml: string): string => xml.replaceAll("Quillfern Sails", "Sandoe Cabinets");
  const titled = wordFile("Offer.docx", body, undefined, "Offer for Quillfern Sails");
  expect(await said(titled, renamed)).toEqual([
    '- the file: its title (File, Info) still says "Quillfern Sails", where its text now says "Sandoe Cabinets" each time. Write the new name there too (python-docx: `doc.core_properties.title = "Offer for Sandoe Cabinets"`, then save).',
  ]);
  expect(await said(titled, (xml) => xml.replace("Quillfern Sails", "Sandoe Cabinets"))).toEqual([]);
  expect(await said(titled, (xml) => xml.replace("Quillfern Sails", "Sandoe Cabinets").replace("Quillfern Sails", "Trask Roofing"))).toEqual([]);
  expect(await said(wordFile("Offer.docx", body, undefined, "Offer", { author: "Quillfern Sails" }), renamed)).toEqual([]);
});
