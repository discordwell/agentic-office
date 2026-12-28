// A colleague's pending change that puts in or strikes a link or a form field, accepted or rejected by a save: the
// link or the field comes and goes with its words.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { del, p, r, WENNA } from "./testing/pond.ts";
import { fld } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RULES = "the loft rules";
const field = (code: string, words: string): string =>
  `${fld("begin")}<w:r><w:${code} xml:space="preserve"> HYPERLINK "https://tern.example/rules" </w:${code}></w:r>${fld("separate")}${words}${fld("end")}`;
const struckWords = `<w:r><w:delText>${RULES}</w:delText></w:r>`;
const struckLine = (held: string): string =>
  `<w:p><w:pPr><w:rPr><w:del w:id="6" ${WENNA}/></w:rPr></w:pPr>${del(7, WENNA, "Rowers follow ")}${held}${del(8, WENNA, " always.")}</w:p>`;
const LINK = /HYPERLINK|<w:hyperlink/u;
const CONTROL = /<w:sdt>/u;

describe.each([
  ["a new link", p(r("Rowers follow "), `<w:ins w:id="5" ${WENNA}>${field("instrText", r(RULES))}</w:ins>`, r(" always.")), "accept", LINK],
  ["a struck link", p(r("Rowers follow "), `<w:del w:id="5" ${WENNA}>${field("delInstrText", struckWords)}</w:del>`, r(" always.")), "reject", LINK],
  ["a struck line that holds a link", struckLine(`<w:hyperlink w:anchor="Loft">${del(5, WENNA, RULES)}</w:hyperlink>`), "reject", LINK],
  [
    "a struck line that holds a form field",
    struckLine(`<w:sdt><w:sdtPr><w:id w:val="78"/><w:text/></w:sdtPr><w:sdtContent>${del(5, WENNA, RULES)}</w:sdtContent></w:sdt>`),
    "reject",
    CONTROL,
  ],
])("%s", (_, line, keeps, held) => {
  it.each(["accept", "reject"])("%sed", async (choice) => {
    const file = wordFile("Ropes.docx", `${line}${p('<w:bookmarkStart w:id="1" w:name="Loft"/>', r("The loft is swept."), '<w:bookmarkEnd w:id="1"/>')}`);
    expect((await runAo(["open", file], {})).exit).toBe(0);
    editBody(file, (ls) => ls.map((l) => l.replace("↳ pending ", `↳ ${choice} `)));
    const out = await runAo(["save", file], {});
    expect(out.exit, out.text).toBe(0);
    expect(mainXml(file)).not.toMatch(/<w:(?:ins|del)\b/u);
    expect(bodyLines(file).some((l) => l.includes(RULES))).toBe(choice === keeps);
    expect(held.test(mainXml(file))).toBe(choice === keeps);
  });
});
