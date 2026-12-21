// A plain line added to a document whose clauses are numbered is body text: it takes the look the document's plain
// paragraphs have, or that of the two it stands between, and never the hanging indent that holds a clause's number.
// A line typed with a clause's number takes the clauses' look. The save names a line that has the look it gave.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, pPr = ""): string =>
  `<w:p><w:pPr>${pPr}</w:pPr>${text
    .split("\t")
    .map((t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`)
    .join("<w:r><w:tab/></w:r>")}</w:p>`;
const BODY = '<w:spacing w:after="120"/>';
const CLAUSE = '<w:spacing w:after="80"/><w:ind w:left="709" w:hanging="709"/><w:jc w:val="both"/>';
const MEANING = '<w:spacing w:after="80"/><w:ind w:left="1418"/>';

const CLAUSES = [
  para("1.\tMoor bows out.", CLAUSE),
  para("2.\tCoil the lines.", CLAUSE),
  para("“Shed” means the boathouse.", MEANING),
  para("“Stroke” means the rower at the stern.", MEANING),
  para("3.\tShut the gate.", CLAUSE),
  para("4.\tLeave by dusk.", CLAUSE),
].join("");
const rules = (): string =>
  wordFile(
    "Club rules.docx",
    `${para("These rules bind every member.", BODY)}${para("The secretary keeps this copy.", BODY)}${CLAUSES}${para("Agreed in spring.", BODY)}`,
  );

/** `line` written under the body's line that holds `under`, saved; the new paragraph's own properties and the answer. */
async function added(file: string, under: string, line: string, ...flags: string[]) {
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) => ls.flatMap((l) => (l.includes(under) ? [l, line] : [l])));
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const words = line.split("⇥").at(-1) ?? line;
  const made = [...mainXml(file).matchAll(/<w:p>[\s\S]*?<\/w:p>/gu)].find(([p]) => p.includes(words));
  const look = [...(made?.[0] ?? "").matchAll(/<w:(?:spacing|ind|jc) [^>]*\/>/gu)].map(([x]) => x);
  return { look: look.join(""), text: out.text };
}

describe("a plain line added", () => {
  for (const flags of [[], ["--track"]])
    it(`under a numbered clause is like the document's plain paragraphs${flags.length === 0 ? "" : ", tracked"}`, async () => {
      const { look, text } = await added(rules(), "Shut the gate.", "Visitors sign the book.", ...flags);
      expect(look).toBe(BODY);
      expect(text).toContain("[6 pt after] on body.md line 8, as line 2 has");
    });

  it("between two paragraphs that look alike is like them", async () => {
    const { look, text } = await added(rules(), "means the boathouse", "“Cox” means who steers.");
    expect(look).toBe(MEANING);
    expect(text).toContain("on body.md line 6, as line 5 has");
  });

  it("with a clause's number typed in it is like the clauses", async () => {
    const { look } = await added(rules(), "Leave by dusk.", "5.⇥Bring no dogs.");
    expect(look).toBe(CLAUSE);
  });

  it("where every paragraph is a numbered clause has their spacing and no hanging indent", async () => {
    const only = wordFile(
      "Gate rules.docx",
      para("1.\tShut the gate.", CLAUSE) + para("2.\tLeave by dusk.", CLAUSE),
    );
    const { look } = await added(only, "Leave by dusk.", "Visitors sign the book.");
    expect(look).toBe('<w:spacing w:after="80"/><w:jc w:val="both"/>');
  });
});
