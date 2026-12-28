// The words of a link written over in a tracked save: they stay struck in their link, so a rejection brings back the
// link with them, and once the change is accepted nothing of it is left. In each form a file holds a link.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { fld } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const CODE = 'HYPERLINK "https://tern.example/rules"';
const LINKS: Readonly<Record<string, string>> = {
  "in a field": `${fld("begin")}<w:r><w:instrText xml:space="preserve"> ${CODE} </w:instrText></w:r>${fld("separate")}${r("the loft rules")}${fld("end")}`,
  "in a simple field": `<w:fldSimple w:instr=' ${CODE} '>${r("the loft rules")}</w:fldSimple>`,
  "to a place in the file": `<w:hyperlink w:anchor="Loft">${r("the loft rules")}</w:hyperlink>`,
};

it.each(Object.entries(LINKS))("a link %s comes back with its words, and goes with them", async (_, link) => {
  const file = wordFile("Ropes.docx", `${p(r("Rowers follow "), link, r(" at all times."))}${p('<w:bookmarkStart w:id="1" w:name="Loft"/>', r("The loft is swept."), '<w:bookmarkEnd w:id="1"/>')}`);
  const lines = async (choice: string): Promise<string[]> => {
    editBody(file, (ls) => ls.map((l) => l.replace(/↳ (your )?pending /u, `↳ $1${choice} `)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    return bodyLines(file).filter((l) => l.includes("Rowers"));
  };
  expect((await runAo(["open", file, "--track"], {})).exit).toBe(0);
  const given = bodyLines(file).filter((l) => l.includes("Rowers"));
  const rewrite = async (): Promise<void> => {
    editBody(file, (ls) => ls.map((l) => (l.includes("Rowers") ? `${l.slice(0, 9)}Rowers meet at all times.` : l)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(bodyLines(file).join("\n")).toContain("Rowers meet at all times.");
  };
  await rewrite();
  expect(await lines("reject")).toEqual(given);
  await rewrite();
  expect(await lines("accept")).toEqual([`${given[0]?.slice(0, 9)}Rowers meet at all times.`]);
  expect(mainXml(file)).not.toMatch(/HYPERLINK|<w:hyperlink/u);
});
