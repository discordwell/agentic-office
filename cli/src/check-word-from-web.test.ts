// ao check on a Word file that LibreOffice made from a web page: its style sheet's list of typefaces as one name, and
// the margins that LibreOffice gives every such file.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { copied, removeCopies } from "./testing/files.ts";
import { para } from "./testing/toc.ts";
import { editMain, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const WEB = '<w:pgMar w:left="1134" w:right="567" w:gutter="0" w:header="0" w:top="567" w:footer="0" w:bottom="567"/>';
/** The rules of a yard, each line in the typeface named beside it. */
function rules(lines: readonly (readonly [text: string, font: string])[], margins?: string): string {
  const file = wordFile("Rules.docx", lines.map(([t]) => para(t)).join(""));
  editMain(file, (xml) => {
    const faced = lines.reduce((x, [t, font]) => x.replace(new RegExp(`<w:r>(?:<w:rPr>.*?</w:rPr>)?(?=<w:t[^>]*>${t})`, "u"), `<w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/></w:rPr>`), xml);
    return margins === undefined ? faced : faced.replace(/<w:pgMar [^>]*\/>/u, margins);
  });
  return file;
}
async function said(now: string, old?: string): Promise<string[]> {
  const { text } = await runAo(["check", now, ...(old === undefined ? [] : ["--against", old])], { PATH: "" });
  return text.split("\n").filter((l) => /typefaces|web page/u.test(l));
}

it("names a list of typefaces that stands for one, and the margins of a web page", async () => {
  expect(await said(rules([["Gates are shut at dusk.", "Georgia;Garamond;serif"], ["Dogs stay on the lead.", "Georgia;Garamond;serif"], ["Fires are lit in the pit.", "Georgia"]], WEB))).toEqual([
    '- the text: 2 of its 3 lines ("Gates are shut at dusk." the first) are set in "Georgia;Garamond;serif", a list of typefaces that Word takes for the name of one: it has none of that name and shows them in another, as Cambria. Name one typeface wherever a w:rFonts has the list, in word/styles.xml and word/document.xml: w:ascii="Georgia" w:hAnsi="Georgia".',
    "- the pages: their margins are 2 cm at the left and 1 cm at the right, which LibreOffice gives every file that it makes from a web page: the text stands off the middle. Make both 1.5 cm, which leaves the text as wide as it is (python-docx: section.left_margin = section.right_margin = Cm(1.5)).",
  ]);
});

it("is silent on a list whose first name Word shows in its like, on such margins with room for a header, and on a file that was so before", async () => {
  expect(await said(rules([["Gates are shut at dusk.", "Arial;Liberation Sans;sans-serif"], ["Dogs stay on the lead.", "Liberation Sans;Arial"]], WEB.replace('w:header="0"', 'w:header="720"')))).toEqual([]);
  const lines = [["Gates are shut at dusk.", "Verdana;sans-serif"]] as const;
  const old = copied(rules(lines, WEB), "Old rules.docx");
  expect(await said(rules([...lines, ["Dogs stay on the lead.", "Verdana;sans-serif"]], WEB), old)).toEqual([]);
});
