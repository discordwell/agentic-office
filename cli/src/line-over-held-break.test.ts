// A paragraph that ends a section holds the section break itself, and the folder shows the break on a line of its own
// under the paragraph's words. What is typed between the two goes between them, as in Word when Enter is pressed at the
// paragraph's end: the last new paragraph holds the break then. The save was refused whole, as its own fault.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { boxRun } from "./testing/text-boxes.ts";
import { decided } from "./testing/word-links.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const PAGE =
  '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const HOLDS = `<w:pPr><w:sectPr>${PAGE}</w:sectPr></w:pPr>`;
const body = (...more: string[]): string =>
  [
    p(r("The mill opens at nine.")),
    p(HOLDS, r("The sluice is shut at dusk."), ...more),
    p(r("The old wheel turns slowly.")),
  ].join("");
const isBreak = (l: string): boolean => l.includes("⟦section break");
const over =
  (...typed: string[]) =>
  (ls: string[]): string[] =>
    ls.toSpliced(ls.findIndex(isBreak), 0, ...typed);

async function saved(blocks: string, edit: (ls: string[]) => string[], ...flags: string[]) {
  const file = wordFile("Mill.docx", blocks);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const lines = bodyLines(file)
    .filter((l) => !l.startsWith("  ↳"))
    .map((l) => l.replace(/^\{[^}]*\} ?/u, ""));
  return { file, text: out.text, lines, ends: lines.slice(1, lines.findIndex(isBreak)) };
}

/** Each of the body's paragraphs outside a table: its words, with "|" after those of one that ends a section. */
const paragraphs = (xml: string): string[] =>
  [...xml.replace(/<w:tbl>.*?<\/w:tbl>/gu, "").matchAll(/<w:p>(.*?)<\/w:p>/gu)].map(([, x = ""]) => {
    const words = [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu)].map((t) => t[1]).join("");
    return `${words}${/<w:sectPr>/u.test(x) ? "|" : ""}`;
  });
const [OPENS, SHUT, WHEEL] = [
  "The mill opens at nine.",
  "The sluice is shut at dusk.",
  "The old wheel turns slowly.",
];

describe.each([["directly"], ["with changes tracked", "--track"]])("a save made %s", (_, ...flags) => {
  it.each([
    [["The bench is swept."], ["The bench is swept."]],
    [["The bench is swept.", "The gate is left open."], ["The bench is swept.", "The gate is left open."]],
    [["# The bench"], ["# The bench"]],
    [["- Sweep the bench.", "- Shut the gate."], ["- ⟨•⟩ Sweep the bench.", "- ⟨•⟩ Shut the gate."]],
  ] as const)("puts %j between the paragraph and the break it held", async (typed, shown) => {
    const { file, ends } = await saved(body(), over(...typed), ...flags);
    expect(ends).toEqual([SHUT, ...shown]);
    const words = typed.map((t) => t.replace(/^(?:#|-) /u, ""));
    const asked = [OPENS, SHUT, ...words.slice(0, -1), `${words.at(-1)}|`, WHEEL];
    expect(paragraphs(decided(file, "accept"))).toEqual(asked);
    expect(mainXml(file).split(PAGE)).toHaveLength(2);
    if (flags.length > 0)
      expect(paragraphs(decided(file, "reject"))).toEqual([OPENS, `${SHUT}|`, WHEEL]);
  });

  it("puts a new table there, and the break on a paragraph of its own after it", async () => {
    const { file, ends } = await saved(body(), over("| Bench | Oak |", "| Gate | Elm |"), ...flags);
    expect(ends[0]).toBe(SHUT);
    expect(ends[1]).toContain("⟦table · 2 rows × 2 columns");
    expect(ends).toHaveLength(4);
    expect(paragraphs(decided(file, "accept"))).toEqual([OPENS, SHUT, "|", WHEEL]);
    if (flags.length > 0)
      expect(paragraphs(decided(file, "reject"))).toEqual([OPENS, `${SHUT}|`, WHEEL]);
  });

  it("puts a new section break there, each break on its own section's last paragraph", async () => {
    const { ends, lines } = await saved(
      body(),
      over("The bench is swept.", "[A4 portrait] ⟦section break · next page⟧", "The gate is left open."),
      ...flags,
    );
    expect(ends).toEqual([SHUT, "The bench is swept."]);
    const [first, last] = lines.filter(isBreak);
    expect(first).toContain("A4 portrait");
    expect(last).toContain("A4 landscape");
    expect(lines.indexOf("The gate is left open.")).toBe(lines.indexOf(last ?? "") - 1);
  });

  it("puts an empty line with a look there", async () => {
    const { file, ends } = await saved(body(), over("[6 pt after]"), ...flags);
    expect(ends).toEqual([SHUT, "[6 pt after] "]);
    expect(paragraphs(decided(file, "accept"))).toEqual([OPENS, SHUT, "", "|", WHEEL]);
  });

  it("moves a line there", async () => {
    const { file, ends } = await saved(body(), (ls) => over(ls[0] ?? "")(ls.slice(1)), ...flags);
    expect(ends).toEqual(["The mill opens at nine."]);
    expect(paragraphs(decided(file, "accept"))).toEqual([SHUT, `${OPENS}|`, WHEEL]);
    if (flags.length > 0)
      expect(paragraphs(decided(file, "reject"))).toEqual([OPENS, `${SHUT}|`, WHEEL]);
  });

  it("moves the paragraph over two lines of its section, which go between it and the break", async () => {
    const [LATCH, HINGE] = ["The latch is lifted.", "The hinge is oiled."];
    const { file, text, lines } = await saved(
      p(r(LATCH)) + p(r(HINGE)) + body(),
      (ls) => {
        const at = ls.findIndex((l) => l.includes(SHUT));
        return [ls[at] ?? "", ...ls.toSpliced(at, 1)];
      },
      ...flags,
    );
    expect(lines.slice(0, 4)).toEqual([SHUT, LATCH, HINGE, OPENS]);
    expect(lines[4]).toMatch(/⟦section break/u);
    expect(text).toContain(`moved "${LATCH}" here from line 1`);
    if (flags.length > 0)
      expect(paragraphs(decided(file, "reject"))).toEqual([LATCH, HINGE, OPENS, `${SHUT}|`, WHEEL]);
  });

  it("keeps lines typed over the break and under it on their sides", async () => {
    const { lines } = await saved(
      body(),
      (ls) => {
        const at = ls.findIndex(isBreak);
        return over("The bench is swept.")(ls.toSpliced(at + 1, 0, "The gate is left open."));
      },
      ...flags,
    );
    const at = lines.findIndex(isBreak);
    expect(lines.slice(1, at)).toEqual([SHUT, "The bench is swept."]);
    expect(lines.slice(at + 1, at + 3)).toEqual(["The gate is left open.", WHEEL]);
  });

  it("changes the break's page and the paragraph's words beside the new line", async () => {
    const { lines, ends } = await saved(
      body(),
      (ls) =>
        over("The bench is swept.")(ls).map((l) =>
          isBreak(l) ? l.replace("margins 72 pt", "margins 50 pt") : l.replace("shut at dusk", "**shut** at noon"),
        ),
      ...flags,
    );
    expect(ends).toEqual(["The sluice is **shut** at noon.", "The bench is swept."]);
    expect(lines.find(isBreak)).toContain("margins 50 pt");
  });

  it("puts a line under a text box the same paragraph holds, over the break", async () => {
    const { ends } = await saved(
      body(boxRun(p(r("Mind the step.")), 21)),
      over("The bench is swept."),
      ...flags,
    );
    expect(ends).toEqual([SHUT, '⟦text box: "Mind the step."⟧', "The bench is swept."]);
  });
});
