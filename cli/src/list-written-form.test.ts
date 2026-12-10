// A list written in its own form keeps it. a) to d) typed on a numbered list's item, in place of its number or after
// it, and on new lines under it, number a) to d) in the item's style, and no letter stays among the words; a) and b)
// typed on new lines after a list numbered 1. start a list of their own; a number or bullet typed in the item's own
// form is no part of its words. On items numbered by their style, as Word writes List Number, and by each item's own
// numbering, as other tools write a template's; bulleted items outnumber the numbered ones, so those show their tag.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, ppr = ""): string =>
  `<w:p>${ppr === "" ? "" : `<w:pPr>${ppr}</w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

type Numbered = "by its style" | "item by item";

/** A report with five bulleted points in List Bullet and one numbered recommendation in List Number. */
function report(numbered: Numbered): string {
  const own = (id: number): string =>
    numbered === "by its style"
      ? ""
      : `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
  const file = wordFile(
    "Report.docx",
    [
      para("Points", '<w:pStyle w:val="Heading1"/>'),
      para("A sample point.", `<w:pStyle w:val="ListBullet"/>${own(1)}`),
      ...["Two", "Three", "Four", "Five"].map((w) =>
        para(`Point ${w}.`, `<w:pStyle w:val="ListBullet"/>${own(1)}`),
      ),
      para("Recommendations", '<w:pStyle w:val="Heading1"/>'),
      para("A sample recommendation.", `<w:pStyle w:val="ListNumber"/>${own(2)}`),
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
const SAMPLE = /⟨1\.⟩ A sample recommendation\./u;

/** Each line holding one of `words`, less its anchor and its tag. */
const shown = (lines: readonly string[], words: readonly string[]): (string | undefined)[] =>
  words.map((w) =>
    lines.find((l) => l.includes(w))?.replace(/^\{[0-9a-z]{6}\} (?:\[[^\]]*\] )?/u, ""),
  );
/** The style of each paragraph whose text, over all its runs, holds one of `words`. */
const styles = (file: string, words: readonly string[]): (string | null)[] => {
  const paras = [...mainXml(file).matchAll(/<w:p\b[\s\S]*?<\/w:p>/gu)].map((m) => m[0]);
  return words.map((w) => {
    const p = paras.find((x) => x.replace(/<[^>]+>/gu, "").includes(w)) ?? "";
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
  it.each([
    ["in place of its number", `a) ${WORDS[0]}`],
    ["after its number", `⟨1.⟩ a) ${WORDS[0]}`],
  ])(
    "typed a) to d) on its item, %s, and on new lines under it, reads a) to d) in its style",
    async (_, first) => {
      const file = report(n);
      const lines = await saved(file, (ls) =>
        ls.flatMap((l) =>
          SAMPLE.test(l)
            ? [
                l.replace(SAMPLE, first),
                `[List Number] - b) ${WORDS[1]}`,
                `[List Number] - c) ${WORDS[2]}`,
                `[List Number] - d) ${WORDS[3]}`,
              ]
            : [l],
        ),
      );
      expect(shown(lines, WORDS)).toEqual(WORDS.map((w, k) => `- ⟨${"abcd"[k]})⟩ ${w}`));
      expect(styles(file, WORDS)).toEqual(WORDS.map(() => "ListNumber"));
    },
  );

  it("typed a) and b) on new lines after its item start a list in that form, and its item keeps 1.", async () => {
    const file = report(n);
    const lines = await saved(file, (ls) =>
      ls.flatMap((l) =>
        SAMPLE.test(l)
          ? [l, `[List Number] - a) ${WORDS[0]}`, `[List Number] - b) ${WORDS[1]}`]
          : [l],
      ),
    );
    expect(shown(lines, ["A sample recommendation.", WORDS[0], WORDS[1]] as string[])).toEqual([
      "- ⟨1.⟩ A sample recommendation.",
      `- ⟨a)⟩ ${WORDS[0]}`,
      `- ⟨b)⟩ ${WORDS[1]}`,
    ]);
  });

  it("a number or bullet typed in place of an item's own, in its form, is no part of its words", async () => {
    const file = report(n);
    const lines = await saved(file, (ls) =>
      ls.map((l) =>
        l.replace(SAMPLE, `1. ${WORDS[0]}`).replace(/⟨•⟩ A sample point\./u, "• A new point."),
      ),
    );
    expect(shown(lines, [WORDS[0] as string, "A new point."])).toEqual([
      `- ⟨1.⟩ ${WORDS[0]}`,
      "- ⟨•⟩ A new point.",
    ]);
  });
});
