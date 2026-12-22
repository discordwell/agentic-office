// Markdown's and HTML's signs typed on new lines of a Word file's text are what they stand for in the document: `• ` or
// `* ` before the words an item of a list, `---` a rule across the page, `> ` a quotation, `&amp;` an &, `<br>` a line
// break, `[^1]: words` a note's words; a sign the document holds as words stays words.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";
import { partText } from "./testing/word-notes.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

/** What a save makes of a page of two lines with `lines` typed between them. */
async function between(lines: readonly string[], first = "Kelp is cut in May.") {
  const file = wordFile("Shore notes.docx", para(first) + para("Dulse is dried on the wall."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes("Dulse is dried") ? [...lines, l] : [l])));
  const out = await runAo(["save", file], {});
  const paras = [...mainXml(file).matchAll(/<w:p(?: [^>]*)?(?:\/>|>(.*?)<\/w:p>)/gsu)].map(([p, inner = ""]) => ({
    xml: p,
    words: inner.replaceAll("<w:br/>", "/").replaceAll(/<[^>]+>/gu, ""),
  }));
  return { ...out, file, paras, words: paras.map((p) => p.words) };
}
const WAS = ["Kelp is cut in May.", "Dulse is dried on the wall."] as const;

describe("signs before the words of new lines", () => {
  it.each([
    ["•", ["• A hook", "• A creel", "  • A lid for it"]],
    ["*", ["* A hook", "* A creel", "  * A lid for it"]],
    ["• and ◦", ["• A hook", "", "• A creel", "◦ A lid for it"]],
  ])("%s make a list of them", async (_, lines) => {
    const { exit, text, paras, words } = await between(lines);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "A hook", "A creel", "A lid for it", WAS[1]]);
    expect(paras.slice(1, 4).every((p) => p.xml.includes("<w:numPr>") || p.xml.includes("List"))).toBe(true);
    expect(text).toContain("read as a list's items");
  });

  it("a line of dashes is a rule across the page", async () => {
    const { exit, text, paras, words } = await between(["---", "Laver is boiled.", "***"]);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "", "Laver is boiled.", "", WAS[1]]);
    expect([paras[1], paras[3]].every((p) => p?.xml.includes("<w:pBdr><w:bottom ") === true)).toBe(true);
    expect(text).toContain("read as a rule across the page");
  });

  it("> makes a quotation, and a fence of backticks goes", async () => {
    const { exit, text, paras, words } = await between(["> Cut it at low water.", ">", "```text", "a creel a day", "```"]);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "Cut it at low water.", "a creel a day", WAS[1]]);
    expect(paras[1]?.xml).toContain('<w:pStyle w:val="Quote"/>');
  });

  it("[^1]: starts a footnote's words", async () => {
    const { exit, text, file, words } = await between(["Laver is boiled[^1].", "[^1]: For an hour or more."]);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "Laver is boiled.", WAS[1]]);
    expect(partText(file, "/word/footnotes.xml")).toContain("For an hour or more.");
  });

  it.each(["[page break before]", "⟦page break⟧", "\\pagebreak"])("%s alone on a line starts the page of the line under it", async (sign) => {
    const { exit, text, words, paras } = await between([sign, "Laver is boiled.", sign]);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "Laver is boiled.", WAS[1]]);
    expect(paras.map((p) => p.xml.includes("<w:pageBreakBefore/>"))).toEqual([false, true, true]);
    expect(text).toContain("read as the page the line under starts");
  });

  it("* before one line alone is a remark's, which stays", async () => {
    const { exit, text, words } = await between(["* Not on a Sunday"]);
    expect(exit, text).toBe(0);
    expect(words).toEqual([WAS[0], "* Not on a Sunday", WAS[1]]);
  });

  it("a sign the document starts its own lines with stays", async () => {
    const { exit, text, words } = await between(["• A hook", "• A creel"], "• A knife");
    expect(exit, text).toBe(0);
    expect(words).toEqual(["• A knife", "• A hook", "• A creel", WAS[1]]);
  });
});

describe("HTML's signs among the words", () => {
  it("show as HTML shows them, in a cell too", async () => {
    const lines = ["Salt &amp; sun &mdash; &pound;3&nbsp;a creel", "| Weed | Use |", "| Laver<br>and dulse | &lt;5 kg |"];
    const { exit, text, words, file } = await between(lines);
    expect(exit, text).toBe(0);
    expect(words).toContain("Salt &amp; sun — £3\u00A0a creel");
    expect(words).toContain("Laver/and dulse");
    expect(words).toContain("&lt;5 kg");
    expect(text).toContain("`&amp;` is read as &");
    expect(readFileSync(join(`${file}.ao`, "body.md"), "utf8")).toContain("Laver↵and dulse");
  });

  it("mark the words between two tags as bold, italic or struck through", async () => {
    const { exit, text, words, paras } = await between(["Cut it <strong>slowly</strong>, <em>not</em> <del>never</del> at noon"]);
    expect(exit, text).toBe(0);
    expect(words[1]).toBe("Cut it slowly, not never at noon");
    const look = (word: string): string => paras[1]?.xml.match(new RegExp(`<w:r>(?:(?!</w:r>).)*>${word}</w:t>`, "u"))?.[0] ?? "";
    expect(look("slowly")).toContain("<w:b/>");
    expect(look("not")).toContain("<w:i/>");
    expect(look("never")).toContain("<w:strike/>");
    expect(text).toContain("`<strong>` is read as bold");
  });

  it("make a box to tick, and a comment no words of the text", async () => {
    const { exit, text, words, paras } = await between(["- [ ] Tie the boat", "- [x] Rinse the hook", "<!-- a better word for this? -->", "<!-- pagebreak -->", "The tides"]);
    expect(exit, text).toBe(0);
    expect(words.slice(1, -1)).toEqual(["☐ Tie the boat", "☒ Rinse the hook", "The tides"]);
    expect(paras[3]?.xml).toContain("<w:pageBreakBefore/>");
    expect(text).toContain("left out: a comment in <!-- --> would stand in the text as words");
  });

  it("are words where they are typed as words, or the document holds them so", async () => {
    const typed = await between(["Type &amp;amp; or \\<br> for `&lt;`"]);
    expect(typed.exit, typed.text).toBe(0);
    expect(typed.words[1]).toBe("Type &amp;amp; or &lt;br&gt; for `&amp;lt;`");
    const held = await between(["Write &amp; for it"], "In HTML an &amp;amp; is an and.");
    expect(held.exit, held.text).toBe(0);
    expect(held.words[1]).toBe("Write &amp;amp; for it");
  });
});
