// New sections typed in one save among sections that have settings of their own. Every part of a split section keeps
// its number format, columns, line numbers, page borders and vertical place, and its page numbers go on as they were:
// the number they start from and the different first page stay with the part where the section began, since on a later
// part they would start the count and the first page again. A section with no break typed in it is left as it was.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string, props = ""): string =>
  `<w:p>${props === "" ? "" : `<w:pPr>${props}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>';
const BORDERS =
  '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="4" w:space="24" w:color="445566"/></w:pgBorders>';
const sect = (own: string): string => `<w:sectPr>${PAGE}${own}</w:sectPr>`;
const FIRST = `${BORDERS}<w:lnNumType w:countBy="5" w:start="2"/><w:pgNumType w:fmt="lowerRoman" w:start="3"/><w:cols w:num="2" w:space="708"/><w:vAlign w:val="center"/><w:titlePg/>`;
const LAST =
  '<w:lnNumType w:countBy="2"/><w:pgNumType w:start="7"/><w:cols w:space="708"/><w:titlePg/>';

const props = (xml: string): string[] =>
  xml.match(/<w:(?:pgBorders|lnNumType|pgNumType|cols|vAlign|titlePg)\b[^>]*>/gu) ?? [];

const file = (): string =>
  wordFile(
    "Lofts.docx",
    p("Lofts one.") +
      p("Lofts two.") +
      p("Lofts three.", sect(FIRST)) +
      p("Lofts four.") +
      p("Lofts five.") +
      p("Lofts six.", sect(LAST)) +
      p("Lofts seven."),
  );

/** What each section has of its own once a break is typed after each line named, in the order of the document. */
async function split(after: readonly string[], args: readonly string[]): Promise<string[][]> {
  const doc = file();
  expect((await runAo(["open", doc], {})).exit).toBe(0);
  editBody(doc, (lines) =>
    lines.flatMap((l) =>
      after.some((w) => l.includes(`Lofts ${w}.`)) ? [l, "⟦section break · next page⟧"] : [l],
    ),
  );
  const saved = await runAo(["save", doc, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  const xml = mainXml(doc).replace(/<w:sectPrChange.*?<\/w:sectPrChange>/gsu, "");
  return [...xml.matchAll(/<w:sectPr\b.*?<\/w:sectPr>/gsu)].map((s) => props(s[0]));
}

/** A later part's: the same but for the start of the count and the first page. */
const later = (xml: string): string[] =>
  props(xml.replace(/ w:start="[37]"/u, "").replace("<w:titlePg/>", "")).filter(
    (x) => x !== "<w:pgNumType/>",
  );

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("new sections typed in one save, %s,", (_, args) => {
  it("leave a section's own settings on each of its parts, and the others as they were", async () => {
    expect(await split(["four", "five"], args)).toEqual([
      props(FIRST),
      props(LAST),
      later(LAST),
      later(LAST),
      [],
    ]);
  });

  it("leave each section's own settings where two are split", async () => {
    expect(await split(["one", "two", "four"], args)).toEqual([
      props(FIRST),
      later(FIRST),
      later(FIRST),
      props(LAST),
      later(LAST),
      [],
    ]);
  });
});
