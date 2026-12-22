// A table of contents as Word writes it links each entry to its heading and shows its page by a field. A save that
// rebuilds the table keeps both, and the entries' look; an entry of a new heading is given both too, with a bookmark
// around the heading as Word makes one.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { begin, entriesOf, fld, para, run, withTocStyles, WORD_TOC } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const LOOK = '<w:rPr><w:rStyle w:val="Hyperlink"/><w:noProof/></w:rPr>';
const HIDDEN = "<w:rPr><w:noProof/><w:webHidden/></w:rPr>";
const looked = (look: string, inner: string): string => `<w:r>${look}${inner}</w:r>`;
const BEDS = ["Plants", "Water", "Soil"] as const;

/** Word's entry for the heading that holds bookmark _Toc10`k`: a link around its words and its page's field. */
function entry(words: string, k: number, linked: boolean): string {
  const to = `_Toc10${k}`;
  const page = [
    looked(HIDDEN, "<w:tab/>"),
    looked(HIDDEN, '<w:fldChar w:fldCharType="begin"/>'),
    looked(HIDDEN, `<w:instrText xml:space="preserve"> PAGEREF ${to} \\h </w:instrText>`),
    looked(HIDDEN, '<w:fldChar w:fldCharType="separate"/>'),
    looked(HIDDEN, "<w:t>1</w:t>"),
    looked(HIDDEN, '<w:fldChar w:fldCharType="end"/>'),
  ].join("");
  const shown = `${looked(LOOK, `<w:t>${words}</w:t>`)}${page}`;
  const link = linked ? `<w:hyperlink w:anchor="${to}" w:history="1">${shown}</w:hyperlink>` : shown;
  return `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${k === 0 ? begin(WORD_TOC) : ""}${link}</w:p>`;
}

const gardenGuide = (linked: boolean): string =>
  withTocStyles(
    wordFile(
      "Garden guide.docx",
      [
        ...BEDS.map((words, k) => entry(words, k, linked)),
        `<w:p>${fld("end")}</w:p>`,
        ...BEDS.flatMap((words, k) => [
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${k}" w:name="_Toc10${k}"/>${run(words)}<w:bookmarkEnd w:id="${k}"/></w:p>`,
          para(`${words} is seen to on Mondays.`),
        ]),
      ].join(""),
    ),
  );

/** Each entry in the file, none a deleted one: its words, the bookmark it links to and the one its page is of. */
const entries = (file: string): string[] =>
  [...mainXml(file).matchAll(/<w:p>(?:(?!<\/w:p>).)*?<w:pStyle w:val="TOC1"\/>(?:(?!<\/w:p>).)*<\/w:p>/gsu)]
    .map((m) => m[0])
    .filter((p) => !p.includes("<w:del "))
    .map((p) => {
      const words = [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(" ");
      const link = /HYPERLINK \\l "(\w+)"|w:anchor="(\w+)"/u.exec(p);
      return `${words}: ${link?.[1] ?? link?.[2] ?? "no link"}, ${/PAGEREF (\w+)/u.exec(p)?.[1] ?? "no field"}`;
    });

describe("a table of contents a save rebuilds", () => {
  for (const args of [[], ["--track"]])
    for (const linked of [true, false])
      it(`keeps its ${linked ? "links" : "page fields"}${args.length > 0 ? ", tracked" : ""}`, async () => {
        const file = gardenGuide(linked);
        await runAo(["open", file, ...args], {});
        editBody(file, (lines) => {
          const at = lines.findIndex((l) => /^\{\w+\} # Water$/u.test(l));
          return lines.toSpliced(at, 0, "# Compost", "Compost is turned on Fridays.");
        });
        const out = await runAo(["save", file], {});
        expect(out.exit, out.text).toBe(0);
        const to = (name: string | number): string => `${linked ? `_Toc${name}` : "no link"}, _Toc${name}`;
        const made = /<w:bookmarkStart [^>]*w:name="_Toc(\d+)"\/>(?:(?!<\/w:p>).)*Compost/u.exec(mainXml(file))?.[1];
        expect(entries(file)).toEqual([
          `Plants 1: ${to(100)}`,
          `Compost 1: ${to(made ?? "")}`,
          `Water 1: ${to(101)}`,
          `Soil 1: ${to(102)}`,
        ]);
        const words = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>Compost<\/w:t>/u.exec(mainXml(file));
        expect(words?.[1]).toBe('<w:rStyle w:val="Hyperlink"/><w:noProof/>');
        const lines = bodyLines(file).filter((l) => !/^\s*↳/u.test(l));
        expect(entriesOf(lines)).toEqual(["Plants⇥1", "Compost⇥1", "Water⇥1", "Soil⇥1"]);
      });
});
