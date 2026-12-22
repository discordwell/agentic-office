// ao look names a page of a Word file that the text before runs onto and that a page break then leaves mostly empty,
// with the line or the words that make the break; not a cover or a page that starts at a break too, not one the text
// fills, and not the ends of a file's parts where each starts a page. A stand-in soffice draws the pages.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { para, run, textPdf } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(() => {
  removeCopies();
  removeCanned();
});

const [ROPES, NETS] = ["rope", "net"].map((what) =>
  ["red", "blue", "grey", "green", "white", "brown", "black", "amber", "pink", "tan"].map(
    (c) => `The ${c} ${what} hangs behind the third door.`,
  ),
) as [string[], string[]];
const FARES = "A crossing is two marks each way.";
const BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const heading = (text: string, pr = ""): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/>${pr}</w:pPr>${run(text)}</w:p>`;
const paras = (texts: readonly string[]): string => texts.map((t) => para(t)).join("");

/** What ao look says of the pages a break empties, of a file of these blocks drawn on these pages. */
async function look(blocks: readonly string[], pages: readonly (readonly string[])[]) {
  const file = wordFile("Quays.docx", blocks.join(""));
  const { env } = cannedSoffice([textPdf(pages)]);
  await runAo(["open", file], env);
  const said = await runAo(["look", file], env);
  expect(said.exit, said.text).toBe(0);
  return { file, env, notes: said.text.split("\n").filter((l) => l.includes("leaves the rest of the page empty")) };
}
const anchorOf = (file: string, words: string): string =>
  /^\{(\w{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";

describe("a page that a page break leaves mostly empty", () => {
  const text = [heading("Quays"), paras([...ROPES, ...NETS])];
  const drawn = [["Quays", ...ROPES], NETS, ["Fares", FARES]];

  it("is named with the break's line, and no more once that line is deleted", async () => {
    const { file, env, notes } = await look([...text, BREAK, heading("Fares"), para(FARES)], drawn);
    expect(notes).toEqual([
      `page 2: its text ends 30% of the way down, and the ⟦page break⟧ line {${anchorOf(file, "⟦page break⟧")}} leaves the rest of the page empty. Without that line, what follows goes on under it, where it need not start on a page of its own.`,
    ]);
    editBody(file, (ls) => ls.filter((l) => !l.includes("⟦page break⟧")));
    const mended = cannedSoffice([textPdf([["Quays", ...ROPES], [...NETS, "Fares", FARES]])]).env;
    expect((await runAo(["save", file], env)).exit).toBe(0);
    expect((await runAo(["look", file], mended)).text).not.toContain("leaves the rest of the page empty");
  });

  it("is named with the words on the line that starts the next page", async () => {
    const { file, notes } = await look([...text, heading("Fares", "<w:pageBreakBefore/>"), para(FARES)], drawn);
    expect(notes).toEqual([
      `page 2: its text ends 30% of the way down, and [page break before] on {${anchorOf(file, "Fares")}} leaves the rest of the page empty. Without those words, that line goes on under it, where it need not start on a page of its own.`,
    ]);
  });

  it("is not named where it is a page of its own, where text fills it, or where each part starts a page", async () => {
    const own = await look(
      [heading("Quays"), BREAK, paras(NETS), BREAK, heading("Fares"), para(FARES)],
      [["Quays"], NETS, ["Fares", FARES]],
    );
    const lines = [...ROPES, ...NETS].map((t) => `${t} Ask at the office.`);
    const full = await look(
      [heading("Quays"), paras([...ROPES, ...lines]), BREAK, heading("Fares"), para(FARES)],
      [["Quays", ...ROPES], lines, ["Fares", FARES]],
    );
    const parts = await look(
      [...text, BREAK, heading("Fares"), para(FARES), BREAK, heading("Tides"), para("High water is at six.")],
      [...drawn, ["Tides", "High water is at six."]],
    );
    expect([...own.notes, ...full.notes, ...parts.notes]).toEqual([]);
  });
});
