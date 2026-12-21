// A new list in a file made with ao new --like is the list of the file it was made like: its indents, its number or
// bullet and its items' style. Of several of a kind it is the one that file used most; a definition that file's
// paragraphs did not use, as a generator leaves one, and the numbers of its headings are no list of it.
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { firstLevel, item, numbersOf, otherTool, para, paragraphOf, SAVES } from "./testing/lists.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

/** A one-level definition `id`: its number's format and text, and its indent, all of it hanging. */
const def = (id: number, fmt: string, text: string, indent: number): string =>
  `<w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${indent}" w:hanging="${indent}"/></w:pPr></w:lvl></w:abstractNum>`;
const num = (id: number): string => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`;

/** A new file made like one of this body and these definitions. */
async function madeLike(body: string, defs: readonly string[], ids: readonly number[]): Promise<string> {
  const source = otherTool("pantry.docx", body, defs.join(""), ids.map(num).join(""));
  const file = join(dirname(source), "cellar.docx");
  const made = await runAo(["new", file, "--like", source], {});
  expect(made.exit, made.text).toBe(0);
  return file;
}
/** `lines` written after what the body holds, and saved; the receipt. */
async function written(file: string, lines: readonly string[], flags: readonly string[] = []): Promise<string> {
  editBody(file, (ls) => {
    const end = ls.findIndex((l) => l.includes("⟦end of the document⟧"));
    return [...ls.slice(0, end), ...lines, ...ls.slice(end)];
  });
  const saved = await runAo(["save", file, ...flags], {});
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}
const listOf = (file: string, words: string): string => firstLevel(file, paragraphOf(file, words).numId);

const NUMBERED = def(20, "decimal", "%1.", 567);
const DASHES = def(21, "bullet", "–", 425);
const STEPS = Array.from({ length: 12 }, (_, k) => `${k + 1}. Rinse jar ${"abcdefghijkl"[k] ?? ""}.`);

describe.each(SAVES)("a new list in a file made like another, $how", ({ flags }) => {
  it("numbers as that file's numbered list does, at its indent, in its items' style", async () => {
    const file = await madeLike([para("Rules."), item("Label the jars.", 20)].join(""), [NUMBERED], [20]);
    const said = await written(file, ["# Cellar", ...STEPS], flags);
    expect(listOf(file, "Rinse jar a")).toBe("decimal %1. from 1 at 567/567");
    expect(paragraphOf(file, "Rinse jar l")).toEqual(paragraphOf(file, "Rinse jar a"));
    expect(paragraphOf(file, "Rinse jar a").style).toBeNull();
    expect(await numbersOf(file, "Rinse jar a", "Rinse jar l")).toEqual(["1.", "12."]);
    expect(said).toContain("numbered as the document's own list");
  });

  it("is bulleted as that file's bulleted list is", async () => {
    const file = await madeLike([para("Rules."), item("Label the jars.", 21)].join(""), [NUMBERED, DASHES], [20, 21]);
    const said = await written(file, ["# Cellar", "- Sweep the floor.", "- Shut the hatch."], flags);
    expect(listOf(file, "Shut the hatch")).toBe("bullet – from 1 at 425/425");
    expect(said).toContain("bulleted as the document's own list");
  });
});

describe("a new list in a file made like another", () => {
  it("is, of several of its kind, the one that file used most", async () => {
    const file = await madeLike(
      [item("Air the room.", 22), para("Then:"), item("Label the jars.", 20), item("Fill the jars.", 20)].join(""),
      [def(22, "decimal", "%1.", 900), NUMBERED],
      [22, 20],
    );
    await written(file, STEPS);
    expect(listOf(file, "Rinse jar a")).toBe("decimal %1. from 1 at 567/567");
  });

  it("is that file's in a later save too, and a second list numbers from 1", async () => {
    const file = await madeLike(item("Label the jars.", 20), [NUMBERED], [20]);
    await written(file, ["# Cellar", "The cellar is cold."]);
    await written(file, ["1. Bring a lamp.", "2. Mind the step.", "On the way out:", "1. Shut the hatch.", "2. Hang the key."]);
    expect(listOf(file, "Bring a lamp")).toBe("decimal %1. from 1 at 567/567");
    expect(listOf(file, "Shut the hatch")).toBe("decimal %1. from 1 at 567/567");
    expect(await numbersOf(file, "Mind the step", "Shut the hatch", "Hang the key")).toEqual(["2.", "1.", "2."]);
  });

  it("has a level under it, though that file's list has one level", async () => {
    const file = await madeLike(item("Label the jars.", 20), [NUMBERED], [20]);
    await written(file, ["1. Bring a lamp.", "  1. Trim the wick.", "2. Mind the step."]);
    expect(await numbersOf(file, "Bring a lamp", "Trim the wick", "Mind the step")).toEqual(["1.", "a.", "2."]);
  });

  it("is Word's where that file's paragraphs use no list of the kind, though its numbering part holds one", async () => {
    const file = await madeLike(para("Rules."), [NUMBERED, DASHES], [20, 21]);
    const said = await written(file, ["- Sweep the floor.", "Then:", "1. Bring a lamp."]);
    expect(listOf(file, "Sweep the floor")).toBe("bullet \uF0B7 from 1 at 720/360");
    expect(listOf(file, "Bring a lamp")).toBe("decimal %1. from 1 at 720/360");
    expect(said).not.toContain("document's own list");
  });

  it("is not the numbers of that file's headings", async () => {
    const heading = (words: string): string =>
      para(words, '<w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="20"/></w:numPr>');
    const file = await madeLike([heading("Rules"), heading("Hours")].join(""), [NUMBERED], [20]);
    expect(mainXml(file, "/word/styles.xml")).toContain('w:styleId="Heading1"');
    await written(file, STEPS);
    expect(listOf(file, "Rinse jar a")).toBe("decimal %1. from 1 at 720/360");
  });
});
