// "1. text" is how a numbered item is written in the folder. Typed among the items of a list whose own numbers have
// another form, A. B. C., 1 2 3 with no full stop or (a) (b), it is an item of that list, which numbers it in turn.
import { afterEach, describe, expect, it } from "vitest";
import { inserted, removeCopies } from "./testing/files.ts";
import { item, numbersOf, otherTool, para, paragraphOf, SAVES, savedWith } from "./testing/lists.ts";
import { level } from "./testing/word-notes.ts";

afterEach(removeCopies);

const ITEMS = ["Sweep the porch.", "Lock the shed.", "Feed the hens."];

/** A file of three items of a list whose numbers are `format` written as `text`, between two plain lines. */
const listed = (format: string, text: string): string =>
  otherTool(
    "Chores.docx",
    para("Every evening:") + ITEMS.map((w) => item(w, 7)).join("") + para("Then rest."),
    `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/>${level(0, text, 567, 567).replace(/<w:numFmt w:val="[^"]*"\/>/u, `<w:numFmt w:val="${format}"/>`)}</w:abstractNum>`,
    '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
  );

const FORMS = [
  { form: "A. B. C.", format: "upperLetter", text: "%1.", shown: ["A.", "B.", "C.", "D.", "E."] },
  { form: "1 2 3", format: "decimal", text: "%1", shown: ["1", "2", "3", "4", "5"] },
  { form: "(a) (b) (c)", format: "lowerLetter", text: "(%1)", shown: ["(a)", "(b)", "(c)", "(d)", "(e)"] },
];
const CASES = FORMS.flatMap((f) => SAVES.map((s) => ({ ...f, ...s })));

describe.each(CASES)("1. typed in a list numbered $form, a $how save", (c) => {
  /** The numbers of the list's items and `typed` in the order they stand in, once typed after `after`. */
  const numbers = async (after: string, ...typed: string[]) => {
    const file = listed(c.format, c.text);
    await savedWith(file, c.flags, inserted(after, ...typed));
    const words = typed.map((l) => l.replace(/^\d\. /u, ""));
    const at = ITEMS.indexOf(after) + 1;
    const all = [...ITEMS.slice(0, at), ...words, ...ITEMS.slice(at)];
    return {
      numbers: await numbersOf(file, ...all),
      lists: new Set(all.map((w) => paragraphOf(file, w).numId)).size,
    };
  };

  it("between two items is an item of it", async () => {
    expect(await numbers("Lock the shed.", "1. Rake the path.")).toEqual({
      numbers: c.shown.slice(0, 4),
      lists: 1,
    });
  });

  it("on two lines between two items makes two items of it, numbered 1. twice or 1. and 2.", async () => {
    const want = { numbers: c.shown, lists: 1 };
    expect(await numbers("Lock the shed.", "1. Rake the path.", "1. Shut the gate.")).toEqual(want);
    expect(await numbers("Lock the shed.", "1. Rake the path.", "2. Shut the gate.")).toEqual(want);
  });

  it("after its last item or before its first is an item of it", async () => {
    const want = { numbers: c.shown.slice(0, 4), lists: 1 };
    expect(await numbers("Feed the hens.", "1. Rake the path.")).toEqual(want);
    expect(await numbers("Every evening:", "1. Rake the path.")).toEqual(want);
  });

  it("and 2. after its last item are a list of their own", async () => {
    expect(await numbers("Feed the hens.", "1. Rake the path.", "2. Shut the gate.")).toEqual({
      numbers: [...c.shown.slice(0, 3), "1.", "2."],
      lists: 2,
    });
  });
});

describe.each(SAVES)("  1. typed among items lettered a) b) one level in, a $how save", ({ flags }) => {
  it("is an item of theirs", async () => {
    const at = (words: string, ilvl: number): string =>
      item(words, 7).replace('<w:ilvl w:val="0"/>', `<w:ilvl w:val="${ilvl}"/>`);
    const inner = level(1, "%2)", 1134, 567).replace('"decimal"', '"lowerLetter"');
    const file = otherTool(
      "Chores.docx",
      at("Outside.", 0) + at("Sweep the porch.", 1) + at("Lock the shed.", 1) + at("Inside.", 0),
      `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="multilevel"/>${level(0, "%1.", 567, 567)}${inner}</w:abstractNum>`,
      '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>',
    );
    await savedWith(file, flags, inserted("Sweep the porch.", "  1. Rake the path.", "  2. Shut the gate."));
    const all = ["Sweep the porch.", "Rake the path.", "Shut the gate.", "Lock the shed.", "Inside."];
    expect(await numbersOf(file, ...all)).toEqual(["a)", "b)", "c)", "d)", "2."]);
    expect(new Set(all.map((w) => paragraphOf(file, w).numId)).size).toBe(1);
  });
});
