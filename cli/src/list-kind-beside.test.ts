// A numbered line typed right beside a list of another kind or form does not join it: numbered lines right under or
// above a bulleted list are a numbered list of their own, in the document's numbered look, else List Number's where the
// file defines it; a 1. right under a list numbered K1, K2 is 1., not K3. A bare 1. right under items numbered 1., 2.
// is still their next, and a "- " line beside a numbered list is that list's item, as every item's line reads "- ".
// So in a file ao made and in one whose items are Normal paragraphs, as another tool writes them; in a direct and in
// a tracked save.
import { afterEach, describe, expect, it } from "vitest";
import { inserted, removeCopies } from "./testing/files.ts";
import {
  aoMade,
  firstLevel,
  item,
  numbersOf,
  otherTool,
  para,
  paragraphOf,
  SAVES,
  savedWith,
} from "./testing/lists.ts";
import { level } from "./testing/word-notes.ts";

afterEach(removeCopies);

const TOOLS = ["Secateurs.", "A ladder.", "Twine."];

/** A made-up orchard's rota whose only list is bulleted. */
const BULLETS = [
  "# Orchard rota",
  "Take these to the orchard:",
  ...TOOLS.map((w) => `- ${w}`),
  "Then the picking begins.",
  "The barn is shut at dusk.",
];

/** The rota with a numbered list and a list numbered K1, K2 after its bullets. */
const MIXED = [
  "# Orchard rota",
  "Take these to the orchard:",
  "- Secateurs.",
  "- A ladder.",
  "Then the picking begins.",
  "1. Pick the low branches.",
  "2. Sort the windfalls.",
  "Before you leave:",
  "- K1 Close the gate.",
  "- K2 Count the crates.",
  "The barn is shut at dusk.",
];

const BULLET_DEF =
  '<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>';
const NUMS = [7, 8, 9].map((n) => `<w:num w:numId="${n}"><w:abstractNumId w:val="${n}"/></w:num>`);

/** A file of `lines` as another tool writes it: "- " items bulleted, "1. " numbered, "- K1" in a K1 list. */
function asOtherTool(lines: readonly string[]): string {
  const body = lines.map((l) => {
    const words = l.replace(/^(?:# |- K\d |- |\d\. )/u, "");
    if (l.startsWith("# ")) return para(words, '<w:pStyle w:val="Heading1"/>');
    if (/^- K\d /u.test(l)) return item(words, 9);
    if (l.startsWith("- ")) return item(words, 7);
    return /^\d\. /u.test(l) ? item(words, 8) : para(words);
  });
  return otherTool(
    "Orchard rota.docx",
    body.join(""),
    BULLET_DEF +
      `<w:abstractNum w:abstractNumId="8"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, "%1.", 567, 567)}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="9"><w:multiLevelType w:val="multilevel"/>${level(0, "K%1", 360, 360)}</w:abstractNum>`,
    NUMS.join(""),
  );
}

const FILES = [
  { what: "a file ao made", make: (ls: readonly string[]) => aoMade("Orchard rota.docx", ls) },
  {
    what: "a file of Normal items, as another tool writes it",
    make: async (ls: readonly string[]) => asOtherTool(ls),
  },
];
const CASES = FILES.flatMap((f) => SAVES.map((s) => ({ ...f, ...s })));

describe.each(CASES)("in $what, a $how save", ({ what, make, flags }) => {
  it("1., 2. and 3. typed right under the bullets are a numbered list 1. to 3., the bullets as they were", async () => {
    const file = await make(BULLETS);
    const typed = ["1. Walk the rows.", "2. Check the nets.", "3. Count the trees."];
    await savedWith(file, flags, inserted("Twine.", ...typed));
    const words = typed.map((l) => l.slice(3));
    const lists = new Set(words.map((w) => paragraphOf(file, w).numId));
    const [one] = [...lists];
    expect({
      numbers: await numbersOf(file, ...words, ...TOOLS),
      lists: lists.size,
      bullets: lists.has(paragraphOf(file, "Twine.").numId),
      style: paragraphOf(file, "Walk the rows.").style,
      level: firstLevel(file, one ?? null),
    }).toMatchObject({
      numbers: ["1.", "2.", "3.", "•", "•", "•"],
      lists: 1,
      bullets: false,
      style: what === "a file ao made" ? "ListNumber" : null,
      level: expect.stringMatching(/^decimal %1\. from 1 at /u),
    });
  });

  it("1. typed right above the bullets is numbered 1., the bullets as they were", async () => {
    const file = await make(BULLETS);
    await savedWith(file, flags, inserted("Take these to the orchard:", "1. Oil the hinges."));
    expect(await numbersOf(file, "Oil the hinges.", ...TOOLS)).toEqual(["1.", "•", "•", "•"]);
  });

  it("a - line typed right under or right above the numbered list is an item of it, numbered in turn", async () => {
    const file = await make(MIXED);
    await savedWith(file, flags, (ls) =>
      inserted("Sort the windfalls.", "- Fill the baskets.")(
        inserted("Then the picking begins.", "- Wash the crates.")(ls),
      ),
    );
    expect({
      numbers: await numbersOf(
        file,
        "Wash the crates.",
        "Pick the low branches.",
        "Sort the windfalls.",
        "Fill the baskets.",
      ),
      list: [paragraphOf(file, "Wash the crates."), paragraphOf(file, "Fill the baskets.")].every(
        (p) => p.numId === paragraphOf(file, "Pick the low branches.").numId,
      ),
    }).toEqual({ numbers: ["1.", "2.", "3.", "4."], list: true });
  });

  it("1. typed right under the list numbered K1, K2 is numbered 1., not K3", async () => {
    const file = await make(MIXED);
    await savedWith(file, flags, inserted("Count the crates.", "1. Stack the boxes."));
    expect({
      numbers: await numbersOf(file, "Stack the boxes.", "Close the gate.", "Count the crates."),
      list: paragraphOf(file, "Stack the boxes.").numId === paragraphOf(file, "Close the gate.").numId,
    }).toEqual({ numbers: ["1.", "K1", "K2"], list: false });
  });

  it("a bare 1. typed right under items numbered 1., 2. is their next", async () => {
    const file = await make(MIXED);
    await savedWith(file, flags, inserted("Sort the windfalls.", "1. Fill the baskets."));
    expect({
      number: await numbersOf(file, "Fill the baskets."),
      list: paragraphOf(file, "Fill the baskets.").numId,
    }).toEqual({ number: ["3."], list: paragraphOf(file, "Pick the low branches.").numId });
  });
});
