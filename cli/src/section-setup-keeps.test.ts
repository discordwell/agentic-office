// A section's page setup changed on its line leaves what the line does not show of it as the file has it: the line
// between its columns, widths its columns have of their own, and how the file writes that it starts on a new page.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const section = (first: string, last: string): string =>
  `<w:p><w:pPr><w:sectPr>${first}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${last}</w:sectPr></w:pPr></w:p>`;

/** The first section's properties once `from` on its line is `to`, without those a pending change records. */
async function changed(
  sect: string,
  from: string,
  to: string,
  args: readonly string[],
): Promise<string> {
  const file = wordFile("Guide.docx", p("The hall opens at nine.") + sect + p("Bring a cup."));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) =>
    lines.map((l) => (l.includes("⟦section break") ? l.replace(from, to) : l)),
  );
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  const now = /<w:sectPr>.*?<\/w:sectPr>(?=<\/w:pPr>)/u.exec(mainXml(file))?.[0] ?? "";
  return now.replace(/<w:sectPrChange.*<\/w:sectPrChange>/u, "");
}

const NEXT = '<w:type w:val="nextPage"/>';
const LINED = '<w:cols w:num="2" w:sep="1" w:space="600"/>';
const OWN =
  '<w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="6000" w:space="426"/><w:col w:w="2600"/></w:cols>';

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("a section's page setup changed, %s,", (_, args) => {
  it("keeps the line between its columns and the start the file writes", async () => {
    const now = await changed(section(NEXT, LINED), "portrait", "landscape", args);
    expect(now).toContain('w:orient="landscape"');
    expect(now).toContain(NEXT);
    expect(now).toContain(LINED);
  });

  it("keeps each column's share of the text where they have widths of their own", async () => {
    // The text is 451.3 pt wide, then 475.3 pt: each width and space 475.3 / 451.3 of what it was.
    const now = await changed(section("", OWN), "margins 72 pt", "margins 60 pt", args);
    expect(now).toContain(
      '<w:cols w:num="2" w:space="720" w:equalWidth="0"><w:col w:w="6319" w:space="449"/><w:col w:w="2738"/></w:cols>',
    );
  });

  it("keeps the columns as they are where its text stays as wide", async () => {
    const now = await changed(
      section("", OWN),
      "margins 72 pt",
      "margins 60 pt top, 72 pt right, 72 pt bottom, 72 pt left",
      args,
    );
    expect(now).toContain('w:top="1200"');
    expect(now).toContain(OWN);
  });

  it("keeps the line between its columns where it gets another one", async () => {
    const now = await changed(section("", LINED), "2 columns", "3 columns", args);
    expect(now).toContain('<w:cols w:num="3" w:sep="1" w:space="600"/>');
  });
});
