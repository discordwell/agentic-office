// A tracked change of a section's page orientation records the old page size with the orientation it had stated,
// w:orient (ECMA-376 Part 1, 17.6.13 and 17.18.65), as Word's own change does: rejecting it then gives the old page
// and the old orientation, where without the attribute Word kept the orientation the change gave. A page turned
// upright states that too: Word reads a turned page's orientation from the attribute, and showed one without it as
// landscape still.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const MARGINS =
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
/** A paragraph that ends a section of this page size. */
const sectionEnd = (size: string): string =>
  `<w:p><w:pPr><w:sectPr>${size}${MARGINS}</w:sectPr></w:pPr></w:p>`;

/** Each w:sectPr's own page size, then the one its pending change records, in the order the part holds them. */
function sizes(file: string): { readonly now: string; readonly was: string | null }[] {
  const xml = mainXml(file);
  return [...xml.matchAll(/<w:sectPr>(<w:pgSz [^>]*\/>)[\s\S]*?<\/w:sectPr>(?!<\/w:sectPrChange>)/gu)].map(
    (m) => {
      const change = /<w:sectPrChange [^>]*><w:sectPr>(<w:pgSz [^>]*\/>)/u.exec(m[0]);
      return { now: m[1] ?? "", was: change?.[1] ?? null };
    },
  );
}

it("records a portrait page turned landscape as portrait, the new page written as before", async () => {
  const file = wordFile("ostery.docx", para("The crossing runs twice a day."));
  expect(mainXml(file)).toContain('<w:pgSz w:w="11906" w:h="16838"/>');
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (lines) => lines.map((l) => l.replace("[A4 portrait · ", "[A4 landscape · ")));
  const saved = await runAo(["save", file, "--track"], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(sizes(file)).toEqual([
    {
      now: '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>',
      was: '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>',
    },
  ]);
});

for (const [said, size] of [
  ["stated", '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'],
  ["not stated", '<w:pgSz w:w="16838" w:h="11906"/>'],
] as const)
  it(`writes a landscape page turned portrait as portrait and records it as landscape, its orientation ${said} in the file`, async () => {
    const file = wordFile(
      "ostery.docx",
      `${para("The timetable, wide.")}${sectionEnd(size)}${para("The crossing runs twice a day.")}`,
    );
    expect((await runAo(["open", file], {})).exit).toBe(0);
    let turned = 0;
    editBody(file, (lines) =>
      lines.map((l) => {
        if (!l.includes("[A4 landscape · ")) return l;
        turned += 1;
        return l.replace("[A4 landscape · ", "[A4 portrait · ");
      }),
    );
    expect(turned).toBe(1);
    const saved = await runAo(["save", file, "--track"], {});
    expect(saved.exit, saved.text).toBe(0);
    expect(sizes(file)[0]).toEqual({
      now: '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>',
      was: '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>',
    });
  });

it("keeps portrait stated on a page whose size named it, when its margins change", async () => {
  const file = wordFile(
    "ostery.docx",
    `${para("The fares, upright.")}${sectionEnd('<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>')}${para("The crossing runs twice a day.")}`,
  );
  expect((await runAo(["open", file], {})).exit).toBe(0);
  let narrowed = 0;
  editBody(file, (lines) =>
    lines.map((l) => {
      if (!l.includes("⟦section break") || !l.includes("margins 72 pt")) return l;
      narrowed += 1;
      return l.replace("margins 72 pt", "margins 54 pt");
    }),
  );
  expect(narrowed).toBe(1);
  const saved = await runAo(["save", file], {});
  expect(saved.exit, saved.text).toBe(0);
  expect(mainXml(file)).toContain(
    '<w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/><w:pgMar w:top="1080"',
  );
});
