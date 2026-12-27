// ao check on a Word file whose paragraphs were parted by a space, once a change closed some of these gaps alone.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { run } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RULES = ["Boats go out by the slip.", "Oars go back to the loft.", "Lamps are lit at dusk.", "Dues fall due in May.", "The winch is locked at night.", "Guests sign the book.", "Dogs stay on the quay.", "The gate is shut after nine."];
interface Rule {
  readonly text: string;
  readonly after?: number;
  readonly before?: number;
}
const rule = ({ text, after = 120, before = 0 }: Rule): string => `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}"/></w:pPr>${run(text)}</w:p>`;
const file = (rules: readonly Rule[]): string => wordFile("Rules.docx", rules.map(rule).join(""));
async function said(now: readonly Rule[], was: readonly Rule[] = RULES.map((text) => ({ text }))): Promise<string[]> {
  const { text } = await runAo(["check", file(now), "--against", file(was)], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}
const each = (change: (text: string, k: number) => Partial<Rule>): Rule[] => RULES.map((text, k) => ({ text, ...change(text, k) }));

it("names a paragraph whose space from the one above was closed", async () => {
  expect(await said(each((_, k) => (k === 2 ? { after: 0 } : {})))).toEqual([
    '- "Dues fall due in May.": stands right under the paragraph above now, where 6 pt parted the two before, as they part the others still. Give it that space again, 6 pt under the paragraph above (python-docx: paragraph_format.space_after = Pt(6)); where its page needs the room, take a little off each gap of that page, so that none closes.',
  ]);
});

it("names it too where the paragraph above was written anew without its space", async () => {
  expect(await said(each((_, k) => (k === 2 ? { text: "Lamps are lit at dusk, and put out at eleven.", after: 0 } : {})))).toEqual([expect.stringContaining('"Dues fall due in May.": stands right under the paragraph above now')]);
});

it("names the space over a paragraph as one over it", async () => {
  const over = (rules: readonly Rule[]): Rule[] => rules.map((r) => ({ after: 0, before: 160, ...r }));
  expect(await said(over(each((_, k) => (k === 3 ? { before: 0 } : {}))), over(RULES.map((text) => ({ text }))))).toEqual([expect.stringContaining("Give it that space again, 8 pt over it (python-docx: paragraph_format.space_before = Pt(8))")]);
});

it("says nothing of gaps made smaller, closed throughout, or of a paragraph that stands elsewhere now", async () => {
  expect(await said(each((_, k) => (k > 1 && k < 6 ? { after: 80 } : {})))).toEqual([]);
  expect(await said(each(() => ({ after: 0 })))).toEqual([]);
  const list = each((_, k) => (k === 6 ? { after: 0 } : {}));
  const [first, ...rest] = list;
  const moved = [...rest, first].filter((r) => r !== undefined);
  expect(await said(moved, list)).toEqual([]);
});
