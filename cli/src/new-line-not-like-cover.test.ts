// A plain line added under a heading is body text: its spacing comes from the text it stands in, never from a cover's
// line, from a line over the first heading that no other line is like, or from a line that only holds room between two
// others. Where the text has no line to go by, its style's own look is right.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (t: string, rPr = ""): string => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (t: string, pPr = "", rPr = ""): string => `<w:p><w:pPr>${pPr}</w:pPr>${run(t, rPr)}</w:p>`;
const heading = (t: string, more = ""): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/>${more}</w:pPr>${run(t)}</w:p>`;
const cell = (t: string): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Rail")}${cell("Galvanised")}</w:tr></w:tbl>`;
const NEW_PAGE = "<w:pageBreakBefore/>";
const PAGE_BREAK = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const SECTION = '<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>';
const FAR = '<w:spacing w:before="600"/>';
const TIGHT = '<w:spacing w:after="60"/>';
const FONT = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>';
const office = (t = "Drawing office"): string =>
  para(t, FAR, `${FONT}<w:color w:val="1F3864"/><w:sz w:val="28"/>`);

/** The own look, spacing to size, of the line `line` once typed at the document's end under a new heading, or `at`. */
async function look(
  body: string,
  flags: string[] = [],
  edit = (ls: string[], line: string): string[] =>
    ls.flatMap((l) => (l.includes("⟦end of the document⟧") ? ["# Mooring guide", line, l] : [l])),
): Promise<string> {
  const line = "Ropes are checked each spring.";
  const file = wordFile("Boatyard.docx", body);
  await runAo(["open", file], {});
  editBody(file, (ls) => edit(ls, line));
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const made = [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].find(([p]) => p.includes(line))?.[0] ?? "";
  const [, words = ""] = /<w:r>(?:<w:rPr>([\s\S]*?)<\/w:rPr>)?<w:t[ >]/u.exec(made) ?? [];
  return [...made.matchAll(/<w:(?:spacing|ind|jc) [^>]*\/>/gu)].map(([x]) => x).join("") + words;
}

describe("a plain line under a new heading", () => {
  it.each([
    ["the next heading starts a page", office() + heading("Slipway", NEW_PAGE)],
    ["a page break ends it", office() + PAGE_BREAK + heading("Slipway")],
    ["a section break ends it", office() + SECTION + heading("Slipway")],
    ["two of its lines look alike", office() + office("Upper yard") + heading("Slipway", NEW_PAGE)],
  ])("takes only the font of a cover: %s", async (_, body) => {
    expect(await look(body + TABLE)).toBe(FONT);
    expect(await look(body + TABLE, ["--track"])).toBe(FONT);
  });

  it("takes the text's look, however many lines the cover has", async () => {
    const text = para("The rail is greased monthly.", TIGHT);
    const cover = office() + office("Upper yard") + office("Lower yard");
    expect(await look(cover + heading("Slipway", NEW_PAGE) + text + TABLE)).toBe(TIGHT);
  });

  it("takes the look of the lines between the cover and the first heading", async () => {
    const intro = para("The yard opens daily.", TIGHT) + para("It shuts at dusk.", TIGHT);
    expect(await look(office() + PAGE_BREAK + intro + heading("Slipway") + TABLE)).toBe(TIGHT);
  });

  it("takes no spacing of the one line over the first heading, and that of two alike", async () => {
    const [one, two] = [para("The yard opens daily.", FAR), para("It shuts at dusk.", FAR)];
    expect(await look(one + heading("Slipway") + TABLE)).toBe("");
    expect(await look(one + two + heading("Slipway") + TABLE)).toBe(FAR);
  });

  it("takes nothing of a line of spaces under a table", async () => {
    const spacer = para(" ", '<w:spacing w:after="0"/>');
    expect(await look(heading("Slipway") + TABLE + spacer + heading("Winch") + TABLE + spacer)).toBe("");
  });
});

it("a line added on the cover takes the cover's look", async () => {
  const body = office() + office("Upper yard") + heading("Slipway", NEW_PAGE) + para("Greased monthly.", TIGHT);
  const under = (ls: string[], line: string): string[] => ls.flatMap((l) => (l.includes("Upper yard") ? [l, line] : [l]));
  expect(await look(body, [], under)).toBe(`${FAR}${FONT}<w:color w:val="1F3864"/><w:sz w:val="28"/>`);
});
