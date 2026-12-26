// ao check on headings of a Word file that began on a new page and follow on since a script worked on it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { PAGE_BREAK, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const QUAYS = ["north", "south", "east", "west"] as const;
type Quay = (typeof QUAYS)[number];
/** A part for each quay; `on`: those that begin on a new page, `gap`: what stands under each boat. */
const guide = (on: readonly Quay[], gap = "", quays: readonly Quay[] = QUAYS): string =>
  wordFile("Guide.docx", quays.map((q) => `${on.includes(q) ? PAGE_BREAK : ""}${para(`The ${q} quay`, "Heading1")}${para(`The skiffs lie at the ${q} wall.`)}${gap}${para(`Dues of the ${q} quay are paid in April.`)}${gap}`).join(""));
const LATER = ["south", "east", "west"] as const;

async function said(now: string, was: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", was], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("names the one heading that follows on where the others of its level begin a page still", async () => {
  expect(await said(guide(["south", "west"]), guide(LATER))).toEqual([
    '- the text: "The east quay" began on a new page and follows on now: each other heading of its level still begins a page. Let it begin a page again (python-docx: p.paragraph_format.page_break_before = True).',
  ]);
});

it("names page breaks that went with the empty paragraphs", async () => {
  expect(await said(guide([]), guide(LATER, para("")))).toEqual([
    '- the text: "The south quay", "The east quay" and "The west quay" began on new pages and follow on now: the page breaks before them went with the empty paragraphs. Let each begin a page again (python-docx: p.paragraph_format.page_break_before = True).',
  ]);
});

it("says nothing where all of them run on, where others did before, or of the part that comes first now", async () => {
  expect(await said(guide([]), guide(LATER))).toEqual([]);
  expect(await said(guide(["west"]), guide(["east", "west"]))).toEqual([]);
  expect(await said(guide(["east", "west"], "", LATER), guide(LATER))).toEqual([]);
});
