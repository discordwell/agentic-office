// A change of the document's language takes the paragraph marks that stated the old one with the runs that did, and
// the receipt says how many styles, runs and paragraph marks it re-marked, and claims no more every other block
// unchanged, since the blocks of those runs and marks changed. Tracked, a mark's change is recorded as a run's is: a
// w:rPrChange in the mark's own run properties (ECMA-376 Part 1, 17.13.5.30).
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { editStyles, mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const DE = '<w:lang w:val="de-DE"/>';
const run = (text: string, lang = DE): string =>
  `<w:r>${lang === "" ? "" : `<w:rPr>${lang}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (style: string | null, ...runs: string[]): string =>
  `<w:p><w:pPr>${style === null ? "" : `<w:pStyle w:val="${style}"/>`}<w:rPr>${DE}</w:rPr></w:pPr>${runs.join("")}</w:p>`;

/**
 * A log in German: its default, Normal and the first heading style say de-DE, and so do three runs and the marks of
 * three paragraphs; one run is French, and a fourth paragraph states no language.
 */
function german(): string {
  const file = wordFile(
    "Pottery log.docx",
    [
      para("Heading1", run("Kiln firing")),
      para(null, run("The kiln reached its heat by noon.")),
      para(null, run("Glaze the cups first. "), run("Bon courage.", '<w:lang w:val="fr-FR"/>')),
      `<w:p>${run("Plain words.", "")}</w:p>`,
    ].join(""),
  );
  editStyles(file, (xml) =>
    xml
      .replace('<w:lang w:val="en-US"', '<w:lang w:val="de-DE"')
      .replace(
        '<w:name w:val="Normal"/><w:qFormat/>',
        `<w:name w:val="Normal"/><w:qFormat/><w:rPr>${DE}</w:rPr>`,
      )
      .replace('<w:szCs w:val="32"/></w:rPr>', `<w:szCs w:val="32"/>${DE}</w:rPr>`),
  );
  return file;
}

function writeLanguage(file: string, to: string): void {
  const path = join(`${file}.ao`, "styles.md");
  chmodSync(path, 0o644);
  writeFileSync(path, readFileSync(path, "utf8").replace(/language "[^"]*"/u, `language "${to}"`));
}

/** Each paragraph mark's own run properties, in order. */
const marks = (xml: string): string[] =>
  [...xml.matchAll(/<w:pPr>[\s\S]*?<\/w:pPr>/gu)].map(
    ([p]) => /<w:rPr>[\s\S]*<\/w:rPr>/u.exec(p)?.[0] ?? "",
  );

it("takes the paragraph marks with the runs, and the receipt counts what it re-marked", async () => {
  const file = german();
  await runAo(["open", file], {});
  writeLanguage(file, "en-GB");
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(marks(mainXml(file))).toEqual(Array(3).fill('<w:rPr><w:lang w:val="en-GB"/></w:rPr>'));
  expect(saved.text).toContain("2 styles, 3 runs and 3 paragraph marks");
  const proven = saved.text.split("\n").find((l) => l.startsWith("Proven unchanged:")) ?? "";
  expect(proven).not.toContain("every other block");
});

it("records a paragraph mark's change of language as Word records a format change of the mark", async () => {
  const file = german();
  await runAo(["open", file, "--track"], {});
  writeLanguage(file, "en-GB");
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  const recorded =
    /^<w:rPr><w:lang w:val="en-GB"\/><w:rPrChange w:id="\d+" w:author="Agent" w:date="[^"]+"><w:rPr><w:lang w:val="de-DE"\/><\/w:rPr><\/w:rPrChange><\/w:rPr>$/u;
  expect(marks(mainXml(file))).toEqual(Array(3).fill(expect.stringMatching(recorded)));
});
