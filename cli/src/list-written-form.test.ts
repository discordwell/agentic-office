// A list written in its own form keeps it. a) to d) typed in place of a numbered list's numbers, or as new lines after
// its items, number a) to d) in the items' style, and no letter stays among the words; a number or bullet typed in
// the item's own form is no part of its words either. On items numbered by their style, as Word writes List Number,
// and by each item's own numbering, as other tools write a template's.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, ppr = ""): string =>
  `<w:p>${ppr === "" ? "" : `<w:pPr>${ppr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

type Numbered = "by its style" | "item by item";

/** A report whose recommendations are two numbered items in List Number, and one bulleted point in List Bullet. */
function report(numbered: Numbered): string {
  const own = (id: number): string =>
    numbered === "by its style" ? "" : `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
  const file = wordFile(
    "Report.docx",
    [
      para("Recommendations", '<w:pStyle w:val="Heading1"/>'),
      para("First sample.", `<w:pStyle w:val="ListNumber"/>${own(2)}`),
      para("Second sample.", `<w:pStyle w:val="ListNumber"/>${own(2)}`),
      para("Points", '<w:pStyle w:val="Heading1"/>'),
      para("A sample point.", `<w:pStyle w:val="ListBullet"/>${own(1)}`),
      para("Some words."),
    ].join(""),
  );
  // Numbered item by item, the list styles carry no numbering of their own.
  if (numbered === "item by item")
    editStyles(file, (xml) =>
      xml.replace(
        /(<w:style [^>]*w:styleId="List(?:Number|Bullet)"[^>]*>[\s\S]*?)<w:numPr>[\s\S]*?<\/w:numPr>/gu,
        "$1",
      ),
    );
  return file;
}

const WORDS = ["Open bookings.", "Repeat the walk.", "Replace the forms.", "Set the budget."];

/** Each line holding one of `words`, less its anchor. */
const shown = (lines: readonly string[], words: readonly string[]): (string | undefined)[] =>
  words.map((w) => lines.find((l) => l.includes(w))?.replace(/^\{[0-9a-z]{6}\} /u, ""));
/** The style of each paragraph holding one of `words`. */
const styles = (file: string, words: readonly string[]): (string | null)[] => {
  const paras = [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
  return words.map((w) => {
    const p = paras.find((x) => x.includes(w)) ?? "";
    return /<w:pStyle w:val="([^"]+)"\/>/u.exec(p)?.[1] ?? null;
  });
};

async function saved(file: string, edit: (lines: string[]) => string[]): Promise<string[]> {
  await runAo(["open", file], {});
  editBody(file, edit);
  const r = await runAo(["save", file], {});
  expect({ exit: r.exit, text: r.text }).toMatchObject({ exit: 0 });
  return reopenedLines(file);
}

describe.each(["by its style", "item by item"] as const)("a numbered list numbered %s", (n) => {
  it("typed a) to d) in place of its numbers reads a) to d), in its style, the letters no part of the words", async () => {
    const file = report(n);
    const lines = await saved(file, (ls) =>
      ls.flatMap((l) => {
        if (l.includes("First sample.")) return [l.replace(/⟨1\.⟩ First sample\./u, `a) ${WORDS[0]}`)];
        if (!l.includes("Second sample.")) return [l];
        return [
          l.replace(/⟨2\.⟩ Second sample\./u, `b) ${WORDS[1]}`),
          `- c) ${WORDS[2]}`,
          `- d) ${WORDS[3]}`,
        ];
      }),
    );
    expect(shown(lines, WORDS)).toEqual(WORDS.map((w, k) => `- ⟨${"abcd"[k]})⟩ ${w}`));
    expect(styles(file, WORDS)).toEqual(WORDS.map(() => "ListNumber"));
  });

  it("typed a) and b) as new lines after its items starts a list in that form, and its items keep 1. and 2.", async () => {
    const file = report(n);
    const lines = await saved(file, (ls) =>
      ls.flatMap((l) =>
        l.includes("Second sample.") ? [l, `- a) ${WORDS[0]}`, `- b) ${WORDS[1]}`] : [l],
      ),
    );
    expect(shown(lines, ["First sample.", "Second sample.", WORDS[0], WORDS[1]] as string[])).toEqual([
      "- ⟨1.⟩ First sample.",
      "- ⟨2.⟩ Second sample.",
      `- ⟨a)⟩ ${WORDS[0]}`,
      `- ⟨b)⟩ ${WORDS[1]}`,
    ]);
  });

  it("a number or bullet typed in place of an item's own, in its form, is no part of the item's words", async () => {
    const file = report(n);
    const lines = await saved(file, (ls) =>
      ls.map((l) =>
        l
          .replace(/⟨1\.⟩ First sample\./u, `1. ${WORDS[0]}`)
          .replace(/⟨[^⟩]*⟩ A sample point\./u, "• A new point."),
      ),
    );
    expect(shown(lines, [WORDS[0] as string, "A new point."])).toEqual([
      `- ⟨1.⟩ ${WORDS[0]}`,
      expect.stringMatching(/^- ⟨[^⟩]+⟩ A new point\.$/u),
    ]);
  });
});
