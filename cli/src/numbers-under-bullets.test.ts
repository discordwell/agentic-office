// Numbers typed one level in under a bullet are a numbered list of their own, from 1 in the form typed, in a direct and in
// a tracked save: the list of the bullet they stand under has bullets at that level too, which a numbered line never
// joins. The bullets around them, and those one level in elsewhere, stay as they are.
import { afterEach, describe, expect, it } from "vitest";
import { removeCopies } from "./testing/files.ts";
import { item, numbersOf, otherTool, para, paragraphOf, SAVES, savedWith } from "./testing/lists.ts";
import { level } from "./testing/word-notes.ts";

afterEach(removeCopies);

const bullet = (k: number, sign: string): string =>
  level(k, sign, 720 * (k + 1), 360).replace('w:val="decimal"', 'w:val="bullet"');
const ABSTRACT = `<w:abstractNum w:abstractNumId="7"><w:multiLevelType w:val="hybridMultilevel"/>${bullet(0, "•")}${bullet(1, "o")}</w:abstractNum>`;
const NUM = '<w:num w:numId="7"><w:abstractNumId w:val="7"/></w:num>';
const inner = (s: string): string => para(s, '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="7"/></w:numPr>');

const planting = (...items: string[]): string =>
  otherTool("Hedge plan.docx", [para("Hedge plan"), ...items, para("Water them weekly.")].join(""), ABSTRACT, NUM);
/** The lines with `added` typed under the one that holds `words`. */
const under =
  (words: string, ...added: string[]) =>
  (lines: string[]): string[] =>
    lines.flatMap((l) => (l.includes(words) ? [l, ...added] : [l]));

describe.each(SAVES)("in a $how save", ({ flags }) => {
  it.each([
    ["in place of the bullet", "  1. Beech", "  2. Birch"],
    ["after the bullet", "  - 1. Beech", "  - 2. Birch"],
  ])("new lines numbered %s are numbered 1. and 2.", async (_, ...added) => {
    const file = planting(item("Trees", 7), item("Shrubs", 7), inner("Box"));
    await savedWith(file, flags, under("Trees", ...added));
    expect(await numbersOf(file, "Trees", "Beech", "Birch", "Shrubs", "Box")).toEqual(["•", "1.", "2.", "•", "o"]);
    expect(paragraphOf(file, "Birch").numId).toBe(paragraphOf(file, "Beech").numId);
    expect(paragraphOf(file, "Beech").numId).not.toBe("7");
  });

  it("two such lists under two bullets each start at 1.", async () => {
    const file = planting(item("Trees", 7), item("Shrubs", 7));
    await savedWith(file, flags, (lines) =>
      under("Shrubs", "  1. Box", "  2. Yew")(under("Trees", "  1. Beech", "  2. Birch")(lines)),
    );
    expect(await numbersOf(file, "Beech", "Birch", "Box", "Yew")).toEqual(["1.", "2.", "1.", "2."]);
  });

  it("the document's own bullets one level in, numbered on from a new line over them, are one list with it", async () => {
    const file = planting(item("Trees", 7), inner("Birch"), inner("Hazel"), item("Shrubs", 7));
    await savedWith(file, flags, (lines) =>
      under("Trees", "  1. Beech")(
        lines.map((l) => l.replace("- ⟨o⟩ Birch", "2. Birch").replace("- ⟨o⟩ Hazel", "3. Hazel")),
      ),
    );
    expect(await numbersOf(file, "Trees", "Beech", "Birch", "Hazel", "Shrubs")).toEqual(["•", "1.", "2.", "3.", "•"]);
  });

  it("the document's own bullets one level in are numbered as typed", async () => {
    const file = planting(item("Trees", 7), inner("Birch"), inner("Hazel"), item("Shrubs", 7));
    await savedWith(file, flags, (lines) =>
      lines.map((l) => l.replace("- ⟨o⟩ Birch", "1. Birch").replace("- ⟨o⟩ Hazel", "2. Hazel")),
    );
    expect(await numbersOf(file, "Trees", "Birch", "Hazel", "Shrubs")).toEqual(["•", "1.", "2.", "•"]);
  });
});
