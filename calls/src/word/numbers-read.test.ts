// The number that a list's item is read with: the one Word shows before it, worked out from the file's numbering.
import { expect, it } from "vitest";
import { decided } from "../testing/calls.ts";
import { edited, run, word } from "../testing/word.ts";
import { file, itemOf, lines, p } from "../testing/word-folder.ts";

const level = (at: number, format: string, text: string, more = '<w:start w:val="1"/>'): string => `<w:lvl w:ilvl="${at}">${more}<w:numFmt w:val="${format}"/><w:lvlText w:val="${text}"/></w:lvl>`;
const list = (id: number, ...levels: readonly string[]): string => `<w:abstractNum w:abstractNumId="${id}">${levels.join("")}</w:abstractNum>`;
/** A w:num of the list `of`, with the numbers its levels start again from. */
const num = (id: number, of: number, starts: Readonly<Record<number, number>> = {}): string =>
  `<w:num w:numId="${id}"><w:abstractNumId w:val="${of}"/>${Object.entries(starts).map(([at, n]) => `<w:lvlOverride w:ilvl="${at}"><w:startOverride w:val="${n}"/></w:lvlOverride>`).join("")}</w:num>`;
const numbered = (from: Uint8Array, numbering: string): Uint8Array => edited(from, "/word/numbering.xml", (x) => x.replace(/(<w:numbering [^>]*>).*(<\/w:numbering>)/su, `$1${numbering}$2`));
/** The numbers of the lines, null where one has none. */
const numbers = async (from: Uint8Array): Promise<(string | null)[]> => (await lines(from)).map((l) => /⟨(.*?)⟩/u.exec(l)?.[1] ?? null);
/** Items at these levels, each of the list 1 or of [another, its level]. */
const items = (...at: readonly (number | readonly [number, number])[]): Uint8Array => file(...at.map((x) => p("Item", typeof x === "number" ? itemOf(1, x) : itemOf(...x))));
const LEGAL = list(1, level(0, "decimal", "%1"), level(1, "decimal", "%1.%2"), level(2, "decimal", "%1.%2.%3"));
const style = (id: string, props: string, on = ""): string => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${on === "" ? "" : `<w:basedOn w:val="${on}"/>`}<w:pPr>${props}</w:pPr></w:style>`;

it("each number is in its level's own form, one of a form that ao does not know has none, and levels begin again under a new item above", async () => {
  const forms = list(1, level(0, "upperRoman", "%1."), level(1, "upperLetter", "%2)"), level(2, "lowerRoman", "(%3)"), level(3, "lowerLetter", "%4.", '<w:start w:val="26"/>'), level(4, "bullet", "•"), level(5, "ordinal", "%6"), level(6, "decimal", "%1.%7"), level(7, "chicago", "%8"));
  expect(await numbers(numbered(items(0, 1, 1, 2, 3, 3, 4, 5, 7, 0, 6, 1, [2, 0]), forms + num(1, 1) + num(2, 1, { 0: 1 })))).toEqual(["I.", "A)", "B)", "(i)", "z.", "aa.", "•", "1st", null, "II.", "II.1", "B)", "I."]);
});

it("a number written in words is in the language of its paragraph, or of the file, and in none that ao does not count in", async () => {
  const lang = (l: string): string => `<w:rPr><w:lang w:val="${l}"/></w:rPr>`;
  const from = numbered(file(p("Item", itemOf(1)), p("Item", itemOf(1)), p("Item", itemOf(1) + lang("fr-FR"))), list(1, level(0, "cardinalText", "%1:")) + num(1, 1));
  expect(await numbers(from)).toEqual(["One:", "Two:", null]);
});

it("a list goes on through a style that links it, and a style that names only a level counts in the list of the style it is based on", async () => {
  const linked = list(1, '<w:numStyleLink w:val="Outline"/>') + list(2, '<w:styleLink w:val="Outline"/>', level(0, "upperRoman", "%1."), level(1, "upperLetter", "%2)")) + num(1, 1) + num(2, 2);
  const outline = `<w:style w:type="numbering" w:styleId="Outline"><w:name w:val="Outline"/><w:pPr>${itemOf(2)}</w:pPr></w:style>`;
  const body = [0, 1, 0].map((at) => p("Item", itemOf(1, at))).join("") + p("Item", itemOf(2));
  expect(await numbers(numbered(word(body, { styles: outline }), linked))).toEqual(["I.", "A)", "II.", "III."]);
  const styles = style("Rule", itemOf(1)) + style("SubRule", '<w:numPr><w:ilvl w:val="1"/></w:numPr>', "Rule") + style("LastRule", "", "SubRule");
  const styled = word(["Rule", "SubRule", "LastRule", "Rule"].map((id) => p("Item", `<w:pStyle w:val="${id}"/>`)).join(""), { styles });
  expect(await numbers(numbered(styled, LEGAL + num(1, 1)))).toEqual(["1", "1.1", "1.2", "2"]);
});

it("a level begins where its definition says: at 0, never again, or again only under a level above that", async () => {
  expect(await numbers(numbered(items(0, 0), list(1, level(0, "decimal", "%1.", '<w:start w:val="0"/>')) + num(1, 1)))).toEqual(["0.", "1."]);
  expect(await numbers(numbered(items(0, 0), list(1, level(0, "decimal", "%1.", "")) + num(1, 1)))).toEqual(["0.", "1."]);
  const again = (n: number): string => `<w:start w:val="1"/><w:lvlRestart w:val="${n}"/>`;
  const restart = list(1, level(0, "decimal", "%1."), level(1, "decimal", "%1.%2", again(0)), level(2, "decimal", "%3)", again(1)));
  // CT_Lvl has the format before the restart; the reader takes either.
  expect(await numbers(numbered(items(0, 1, 2, 1, 2, 0, 1, 2), restart + num(1, 1)))).toEqual(["1.", "1.1", "1)", "1.2", "2)", "2.", "2.3", "1)"]);
});

it("an item that begins again by a number of its own counts from there, and the levels above it as they did", async () => {
  expect(await numbers(numbered(items(0, 1, 0, 1, 1, [2, 2], 2, 0), LEGAL + num(1, 1) + num(2, 1, { 0: 2, 1: 2, 2: 1 })))).toEqual(["1", "1.1", "2", "2.1", "2.2", "2.2.1", "2.2.2", "3"]);
  expect(await numbers(numbered(items(0, 0, 1, 1, 2, [2, 2], 2, [2, 1], 0), LEGAL + num(1, 1) + num(2, 1, { 0: 1, 1: 1, 2: 1 })))).toEqual(["1", "2", "2.1", "2.2", "2.2.1", "2.2.1", "2.2.2", "2.3", "3"]);
  expect(await numbers(numbered(items(0, 1, [2, 0], [2, 1], 1), LEGAL + num(1, 1) + num(2, 1, { 1: 5 })))).toEqual(["1", "1.1", "2", "2.5", "2.6"]);
  expect(await numbers(numbered(items(2, 2, 1, 2, 0, 2, 1, 0), LEGAL + num(1, 1)))).toEqual(["1.1.1", "1.1.2", "1.2", "1.2.1", "2", "2.1.1", "2.2", "3"]);
});

it("while changes are pending each item has the number it will have when all are accepted", async () => {
  const BY = 'w:author="Tove Berg" w:date="2027-03-02T09:00:00Z"';
  const was = (props: string): string => `<w:pPrChange w:id="5" ${BY}><w:pPr>${props}</w:pPr></w:pPrChange>`;
  const moved = (way: "From" | "To", id: number): string => `<w:move${way}RangeStart w:id="${id}" w:name="m1" ${BY}/><w:p><w:pPr>${itemOf(1)}<w:rPr><w:move${way} w:id="${id + 1}" ${BY}/></w:rPr></w:pPr><w:move${way} w:id="${id + 2}" ${BY}>${run("Moved")}</w:move${way}></w:p><w:move${way}RangeEnd w:id="${id}"/>`;
  const item = p("Item", itemOf(1));
  for (const [what, ...blocks] of [
    ["a number put in", item, p("New", `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:ins w:id="5" ${BY}/></w:numPr>`), item],
    ["a number taken off", item, p("Bare", was(itemOf(1))), item],
    ["another level", item, p("Under", itemOf(1, 1) + was(itemOf(1))), item],
    ["an item moved", moved("From", 20), item, item, moved("To", 30), item],
  ] as const) {
    const from = numbered(file(...blocks), LEGAL + num(1, 1));
    const seen = (all: readonly string[]): string[] => all.filter((l) => !l.trimStart().startsWith("↳"));
    expect(seen(await lines(from)), what).toEqual(await lines(await decided(from, "accept")));
  }
});
