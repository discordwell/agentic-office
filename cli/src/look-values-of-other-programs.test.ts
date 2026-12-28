// Some programs write a colour with a sign before it, "#004080", or a look by a value Word's format has none of, a
// highlight "orange". The folder shows the colour by its six letters and the others not at all, so a line that holds
// them takes an edit, and the file keeps what stands in it.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { run } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const looked = (look: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t>every Monday</w:t></w:r>`;

for (const [look, shown] of [
  ['<w:color w:val="#004080"/>', "[every Monday]{colour 004080}"],
  ['<w:color w:val=" 004080"/>', "[every Monday]{colour 004080}"],
  ['<w:color w:val="navy"/>', "every Monday"],
  ['<w:color w:val="048"/>', "every Monday"],
  ['<w:highlight w:val="orange"/>', "every Monday"],
  ['<w:highlight w:val="#FFFF00"/>', "every Monday"],
] as const)
  it(`a line whose words hold ${look} takes an edit and keeps it`, async () => {
    const file = wordFile("Loft rules.docx", `<w:p>${run("The loft is swept ")}${looked(look)}${run(" by the crew.")}</w:p>`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    expect(bodyLines(file)[0]).toContain(`The loft is swept ${shown} by the crew.`);
    editBody(file, (lines) => lines.map((l) => l.replace("by the crew", "by its crew")));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(mainXml(file)).toContain("its");
    expect(mainXml(file)).toContain(look);
  });

it("a rule and a shade with the sign before them are shown by their letters", async () => {
  const props =
    '<w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="#004080"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="#FFEE00"/>';
  const file = wordFile("Loft rules.docx", `<w:p><w:pPr>${props}</w:pPr>${run("The loft is swept.")}</w:p>`);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(bodyLines(file)[0]).toContain("[top rule in 004080 · shaded FFEE00] The loft is swept.");
  editBody(file, (lines) => lines.map((l) => l.replace("The loft", "The old loft")));
  const out = await runAo(["save", file], {});
  expect(out.exit, out.text).toBe(0);
  expect(mainXml(file)).toContain('w:fill="#FFEE00"');
});
