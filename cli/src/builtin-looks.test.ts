// A built-in style the document lacks, added as a line takes it, reads as part of the document: it takes the body's
// font and text colour, with no font, colour or letter spacing of its own, as Word's defaults carry.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string =>
  `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const TAGGED: readonly (readonly [string, string, string])[] = [
  ["Title", "Title", "Riverside allotments"],
  ["Subtitle", "Subtitle", "Members' guide, spring edition"],
  ["Heading 1", "Heading1", "Plots"],
  ["Heading 4", "Heading4", "Water butts"],
  ["Quote", "Quote", "Dig once, plant twice."],
  ["Intense Quote", "IntenseQuote", "Gates shut at dusk."],
];

it("a built-in style the document lacks takes the body's font and colour, with no letter spacing", async () => {
  const file = wordFile("Guide.docx", TAGGED.map(([, , text]) => para(text)).join(""));
  // As a file another program wrote: none of these styles defined.
  editStyles(file, (xml) =>
    xml.replace(
      /<w:style [^>]*w:styleId="(Title|Subtitle|Heading\d|Quote)"[\s\S]*?<\/w:style>/gu,
      "",
    ),
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => {
      const hit = TAGGED.find(([, , text]) => l.endsWith(` ${text}`));
      return hit === undefined ? l : l.replace(` ${hit[2]}`, ` [${hit[0]}] ${hit[2]}`);
    }),
  );
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  const styles = mainXml(file, "/word/styles.xml");
  const own = TAGGED.map(([, id]) => {
    const def = new RegExp(`<w:style [^>]*w:styleId="${id}"[\\s\\S]*?</w:style>`, "u").exec(
      styles,
    )?.[0];
    const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(def ?? "")?.[1] ?? "";
    return {
      id,
      defined: def !== undefined,
      font: /<w:rFonts /u.test(rPr),
      colour: /<w:color /u.test(rPr),
      spacing: /<w:spacing /u.test(rPr),
      basedOnNormal: /<w:basedOn w:val="Normal"\/>/u.test(def ?? ""),
    };
  });
  expect(own).toEqual(
    TAGGED.map(([, id]) => ({
      id,
      defined: true,
      font: false,
      colour: false,
      spacing: false,
      basedOnNormal: true,
    })),
  );
});
