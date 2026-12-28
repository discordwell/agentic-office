// A new heading with "- " lines under it: they go on with the numbered list that runs through the parts on both sides.
import { expect, test } from "vitest";
import { changed, named, texts } from "./testing/calls.ts";
import { HEADING, ITEM, para, run, word } from "./testing/word.ts";

const BULLET = ITEM.replace('w:val="2"', 'w:val="1"');
const head = (text: string): string => para(run(text), { props: HEADING });
const item = (text: string, props = ITEM): string => para(run(text), { props });
const NEW = "# Storage\n- Masts are stored dry.\n- Sails are folded.";

/** The items under the new heading, put in after the last line under "Berths". */
async function under(blocks: string, last: string, text = NEW): Promise<string[]> {
  const file = word(blocks);
  const after = await texts((await changed(file, [{ after: await named(file, last), text }])).file);
  const at = after.indexOf("# Storage");
  return after.slice(at + 1, at + 3);
}

test("under a new heading between parts whose paragraphs count on through all of them, new items count on too", async () => {
  const parts = head("Berths") + item("A berth is let for a year.") + item("A berth is kept clean.") + head("Boats") + item("A boat is insured.");
  expect(await under(parts, "kept clean")).toEqual(["- ⟨3.⟩ Masts are stored dry.", "- ⟨4.⟩ Sails are folded."]);
  // Bullets elsewhere in the file do not draw them away, nor do some at the end of the part above.
  expect(await under(parts + head("Tools") + item("A saw", BULLET), "kept clean")).toEqual(["- ⟨3.⟩ Masts are stored dry.", "- ⟨4.⟩ Sails are folded."]);
  const listed = head("Berths") + item("A berth holds:") + item("a boat", BULLET) + item("a skiff", BULLET) + head("Boats") + item("A boat is insured.");
  expect(await under(listed, "a skiff")).toEqual(["- ⟨2.⟩ Masts are stored dry.", "- ⟨3.⟩ Sails are folded."]);
});

test("they are bullets where a bullet is typed, or where the numbered list is one of a single part", async () => {
  const parts = head("Berths") + item("A berth is let for a year.") + head("Boats") + item("A boat is insured.") + head("Tools") + item("A saw", BULLET);
  for (const typed of ["- ⟨•⟩", "- •"])
    expect(await under(parts, "for a year", `# Storage\n${typed} Masts are stored dry.\n${typed} Sails are folded.`)).toEqual(["- ⟨•⟩ Masts are stored dry.", "- ⟨•⟩ Sails are folded."]);
  const one = head("Berths") + item("A berth is let for a year.") + head("Boats") + para(run("Boats are insured.")) + head("Tools") + item("A saw", BULLET);
  expect(await under(one, "for a year")).toEqual(["- ⟨•⟩ Masts are stored dry.", "- ⟨•⟩ Sails are folded."]);
});
