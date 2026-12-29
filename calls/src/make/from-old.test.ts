// make, a file of today's kind from an older one: what stands in both is counted, and what the converter lost is named.
import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { make, type Converter, type FromOld, type MadeFromOld } from "../index.ts";
import { over } from "../testing/over.ts";
import { para, run, word } from "../testing/word.ts";

const old = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`../../../cli/src/testing/from-old/${name}`, import.meta.url)));
const giving = (file: Uint8Array): Converter => () => Promise.resolve(file);
async function made(as: FromOld["as"], from: Uint8Array, convert: Converter): Promise<MadeFromOld> {
  const r = await make({ as, from, convert });
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r;
}
const code = async (as: FromOld["as"], from: Uint8Array, convert: Converter): Promise<string | undefined> => {
  const r = await make({ as, from, convert });
  return r.ok ? undefined : r.refused[0]?.code;
};

const OLD = [
  ["word", "winch.doc", "winch.docx", "82 words"],
  ["word", "winch.rtf", "winch.docx", "2 tables"],
  ["word", "winch.odt", "winch.docx", "1 footnote"],
  ["workbook", "tides.xls", "tides.xlsx", "39 cells"],
  ["workbook", "tides.ods", "tides.xlsx", "3 sheets"],
  ["deck", "mooring.odp", "mooring.pptx", "1 table"],
] as const;
test("a file of an older kind is the converter's file, with what stands in both counted", async () => {
  for (const [as, from, today, counted] of OLD) {
    const asked: string[] = [];
    const r = await made(as, old(from), (file, to) => {
      asked.push(to);
      expect(file).toEqual(old(from));
      return Promise.resolve(old(today));
    });
    expect(asked).toEqual([today.slice(today.indexOf(".") + 1)]);
    expect(r.file).toEqual(old(today));
    expect([from, r.apart, r.uncounted]).toEqual([from, [], null]);
    expect(r.same).toContain(counted);
  }
});

test("what the new file lacks is named", async () => {
  const r = await made("word", old("winch.doc"), giving(word(para(run("Winch rules")))));
  expect(r.apart).toEqual(expect.arrayContaining(["2 of its 2 tables", "1 of its 1 picture"]));
});

const rtf = (text: string): Uint8Array => new TextEncoder().encode(`{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}{\\f1\\fnil\\fcharset2 Symbol;}}${text}}`);
const PICTURE = "{\\shp{\\*\\shpinst{\\sp{\\sn shapeType}{\\sv 75}}{\\sp{\\sn pib}{\\sv {\\pict\\pngblip 89504e47}}}}{\\shprslt a picture for old programs}}";

test("a picture that the text of an RTF runs round is counted, and signs of a symbol font are no other words", async () => {
  const kept = await made("word", rtf(`Boats ${PICTURE} at the quay {\\f1 a}\\par`), giving(word(para(run("Boats at the quay \uf061")))));
  expect(kept.apart).toEqual(["1 of its 1 picture"]);
});

test("a header that no page has any more is named as lost", async () => {
  const old = rtf("{\\header Heron yard}Rules\\par");
  const header = '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Heron yard</w:t></w:r></w:p></w:hdr>';
  const today = word(para(run("Rules")), { header });
  expect((await made("word", old, giving(today))).apart).toEqual([]);
  const off = over(today, { "/word/document.xml": (xml) => xml.replace(/<w:headerReference\b[^>]*\/>/u, "") });
  expect((await made("word", old, giving(off))).apart).toEqual(['2 words of its headers and footers: "Heron yard"']);
});

test("a page of the web or a kind that ao does not read is made and said to be uncounted, and a file of today's kind under an old name is given back", async () => {
  const page = await made("word", new TextEncoder().encode("<html><body>Winch rules</body></html>"), giving(old("winch.docx")));
  expect(page.uncounted).toMatch(/web page/u);
  expect((await made("word", Uint8Array.of(0xff, 0x57, 0x50, 0x43, 1, 2), giving(old("winch.docx")))).uncounted).toMatch(/does not read files of its kind/u);
  const today = old("winch.docx");
  const same = await made("word", today, () => Promise.reject(new Error("never asked")));
  expect([same.file, same.notes[0]?.code]).toEqual([today, "made_before"]);
});

test("another kind, no file, and a converter that fails or gives another kind are refused", async () => {
  expect(await code("word", old("tides.xls"), giving(old("winch.docx")))).toBe("wrong_kind");
  expect(await code("word", old("winch.doc"), giving(old("tides.xlsx")))).toBe("not_converted");
  expect(await code("word", old("winch.doc"), () => Promise.reject(new Error("no soffice")))).toBe("not_converted");
  expect(await code("word", old("winch.doc"), () => Promise.reject(Object.create(null)))).toBe("not_converted");
});
