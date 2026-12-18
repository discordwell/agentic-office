// A numbered line typed away from any list joins a list only where that list gives it the number typed, as 3. after a
// list's 2.; otherwise it starts a list of the typed form, 1. from 1, in the look of the document's own list of that
// form, never one of another form such as B1. So in a file ao made, whose lists are List Paragraph and List Number,
// and in one whose items are Normal paragraphs, as another tool writes them; in a direct and in a tracked save.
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

/** A made-up bakery's rules as ao writes them from its own new file: clauses B1, B2, then a list 1., 2. */
const aoRules = (): Promise<string> =>
  aoMade("Bakery rules.docx", [
    "# Bakery rules",
    "- B1 Wash your hands first.",
    "- B2 Wear a hairnet.",
    "The baker lights the ovens at five.",
    "1. Weigh the flour.",
    "2. Mix the dough.",
    "The shop opens at seven.",
  ]);

/** The same rules as another tool writes them, the clauses' definition first. */
const otherRules = (): string =>
  otherTool(
    "Bakery rules.docx",
    [
      para("Bakery rules", '<w:pStyle w:val="Heading1"/>'),
      item("Wash your hands first.", 5),
      item("Wear a hairnet.", 5),
      para("The baker lights the ovens at five."),
      item("Weigh the flour.", 6),
      item("Mix the dough.", 6),
      para("The shop opens at seven."),
    ].join(""),
    `<w:abstractNum w:abstractNumId="5"><w:multiLevelType w:val="multilevel"/>${level(0, "B%1", 720, 720)}${level(1, "B%1.%2", 1440, 720)}</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="6"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, "%1.", 567, 567)}</w:abstractNum>`,
    '<w:num w:numId="5"><w:abstractNumId w:val="5"/></w:num><w:num w:numId="6"><w:abstractNumId w:val="6"/></w:num>',
  );

const FILES = [
  { what: "a file ao made", make: aoRules, style: "ListNumber" },
  { what: "a file of Normal items, as another tool writes it", make: otherRules, style: null },
];
const CASES = FILES.flatMap((f) => SAVES.map((s) => ({ ...f, ...s })));

/** The line typed above the document's first line. */
const first =
  (line: string) =>
  (ls: string[]): string[] => {
    const at = ls.findIndex((l) => /^\{[0-9a-z]{6}\} /u.test(l));
    return [...ls.slice(0, at), line, ...ls.slice(at)];
  };

describe.each(CASES)("in $what, a $how save", ({ make, flags, style }) => {
  it.each([
    ["after the last line", inserted("The shop opens at seven.", "1. Sweep the floor.")],
    ["as the first line", first("1. Sweep the floor.")],
  ])("1. typed %s starts a list of its own from 1, in the look of the 1. list", async (_, edit) => {
    const file = await make();
    await savedWith(file, flags, edit);
    const [own, clauses, typed] = ["Weigh the flour.", "Wash your hands", "Sweep the floor."].map(
      (w) => paragraphOf(file, w),
    );
    expect({
      number: await numbersOf(file, "Sweep the floor."),
      style: typed?.style,
      apart: typed?.numId !== own?.numId && typed?.numId !== clauses?.numId,
      level: firstLevel(file, typed?.numId ?? null),
    }).toEqual({
      number: ["1."],
      style,
      apart: true,
      level: firstLevel(file, own?.numId ?? null),
    });
    expect(firstLevel(file, typed?.numId ?? null)).toMatch(/^decimal %1\. from 1 at \d+\/\d+$/u);
  });

  it("3. typed after the last line goes on from the list of 1. and 2.", async () => {
    const file = await make();
    await savedWith(file, flags, inserted("The shop opens at seven.", "3. Sweep the floor."));
    expect({
      number: await numbersOf(file, "Sweep the floor."),
      list: paragraphOf(file, "Sweep the floor.").numId,
    }).toEqual({ number: ["3."], list: paragraphOf(file, "Weigh the flour.").numId });
  });
});
