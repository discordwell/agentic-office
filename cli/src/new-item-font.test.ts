// A new item of a list looks as the words of the item it joins do: the font, the colour and the size that most of them
// have by hand, which its paragraph mark may lack or have otherwise. Neither a lead-in's colour nor a link's is one.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const FACE = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:color w:val="1F3864"/><w:sz w:val="18"/>';
const faced = (look: string, text: string): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const item = (runs: string, mark = ""): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${mark === "" ? "" : `<w:rPr>${mark}</w:rPr>`}</w:pPr>${runs}</w:p>`;
const LINK = `<w:hyperlink w:anchor="gate">${faced('<w:color w:val="0563C1"/><w:u w:val="single"/>', "The gate rules of the club")}</w:hyperlink>`;

/** The own look of the runs that hold these words, less what a line's marks write. */
function lookOf(xml: string, words: string): string {
  const run = [...xml.matchAll(/<w:r>(?:(?!<\/w:r>).)*<\/w:r>/gsu)].map((m) => m[0]).find((x) => x.includes(`>${words}<`)) ?? "none";
  return (/<w:rPr>(.*?)<\/w:rPr>/su.exec(run)?.[1] ?? "").replace(/<w:b\/>|<w:bCs\/>/gu, "");
}

it.each([
  ["the words' own font, colour and size", item(faced(FACE, "Oars are dried.")), FACE],
  ["none that the paragraph mark alone has", item(r("Oars are dried."), '<w:color w:val="C00000"/><w:sz w:val="30"/>'), ""],
  ["the look of the text and not of its lead-in", item(faced('<w:b/><w:color w:val="C00000"/>', "Oars.") + r(" They are dried in the loft.")), ""],
  ["the look of the text and not of a link in it", item(LINK + faced(FACE, " apply.")), FACE],
])("a new item takes %s", async (_, above, look) => {
  const file = wordFile("Loft rules.docx", `${p(r("Rules of the loft"))}${above}${above}${p(r("The end."))}`);
  for (const track of [[], ["--track"]]) {
    expect((await runAo(["open", file, ...track], {})).exit).toBe(0);
    const words = track.length === 0 ? "keys" : "ropes";
    editBody(file, (ls) => ls.flatMap((l, k) => (/- /u.test(l) && !/- /u.test(ls[k + 1] ?? "") ? [l, `- The ${words} hang here.`, `- **Lost ${words}** are paid for.`] : [l])));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    const xml = mainXml(file);
    expect([`The ${words} hang here.`, `Lost ${words}`, " are paid for."].map((x) => lookOf(xml, x))).toEqual([look, look, look]);
  }
});
