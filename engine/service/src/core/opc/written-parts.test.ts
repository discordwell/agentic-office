import { describe, expect, it } from "vitest";
import { zip } from "./packages.fixture.ts";
import { unreadPart } from "./written-parts.ts";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const PLAIN = '<a xmlns:v="urn:v"><v:b n="1"/></a>';
const UNBOUND = '<a><v:b n="1"/></a>';
/** As Office writes the drawing of a control: an attribute with no quotes. */
const LOOSE = '<a xmlns:v="urn:v"><v:b n=1/></a>';
const PARTS = ["xl/sheet1.xml", "xl/_rels/sheet1.xml.rels", "xl/drawings/vmlDrawing1.vml"];

const holding = (parts: Readonly<Record<string, string>>): Uint8Array => zip({ "a.xml": "<a/>", ...parts });
const unread = (was: Record<string, string>, now: Record<string, string>): string | null =>
  unreadPart(holding(was), holding(now))?.part ?? null;

describe("the parts a save wrote", () => {
  it.each(PARTS)("are named when one no longer parses: %s", (part) => {
    expect(unread({ [part]: PLAIN }, { [part]: UNBOUND })).toBe(`/${part}`);
    expect(unread({}, { [part]: UNBOUND })).toBe(`/${part}`);
    expect(unread({ [part]: PLAIN }, { [part]: PLAIN.replace("1", "2") })).toBeNull();
  });

  it("are the only ones judged", () => {
    const [sheet, , drawing] = PARTS as [string, string, string];
    expect(unread({ [drawing]: LOOSE, [sheet]: PLAIN }, { [drawing]: LOOSE, [sheet]: "<a/>" })).toBeNull();
    expect(unread({ "xl/media/note.txt": "a" }, { "xl/media/note.txt": "<a" })).toBeNull();
  });

  it("may keep the fault they came with, and take no other", () => {
    const [, , drawing] = PARTS as [string, string, string];
    expect(unread({ [drawing]: LOOSE }, { [drawing]: LOOSE.replace("<v:b", "\n  <v:c/><v:b") })).toBeNull();
    expect(unread({ [drawing]: LOOSE }, { [drawing]: LOOSE.replace("<v:b", "<x:c/><v:b") })).toBe(`/${drawing}`);
  });

  it("may be copies of a part with that fault", () => {
    const old = { "ppt/drawings/vmlDrawing1.vml": LOOSE };
    expect(unread(old, { ...old, "ppt/drawings/vmlDrawing2.vml": LOOSE.replace("<a", "<a id='2'") })).toBeNull();
    expect(unread(old, { ...old, "ppt/drawings/vmlDrawing2.vml": UNBOUND })).toBe("/ppt/drawings/vmlDrawing2.vml");
  });

  it.each([
    ["mc:Ignorable", (p: string) => `<a xmlns:v="urn:v" xmlns:mc="${MC}" mc:Ignorable="v ${p}"/>`],
    [
      "mc:Choice",
      (p: string) => `<a xmlns:v="urn:v" xmlns:mc="${MC}"><mc:AlternateContent><mc:Choice Requires="${p}"/></mc:AlternateContent></a>`,
    ],
  ])("bind each prefix that %s names", (_, xml) => {
    const [sheet] = PARTS as [string, string, string];
    expect(unread({ [sheet]: PLAIN }, { [sheet]: xml("x14") })).toBe(`/${sheet}`);
    expect(unread({ [sheet]: PLAIN }, { [sheet]: xml("v") })).toBeNull();
    expect(unread({ [sheet]: xml("x14") }, { [sheet]: xml("x14").replace("<a", '<a n="2"') })).toBeNull();
  });

  it("may say such a name in their words", () => {
    const [sheet] = PARTS as [string, string, string];
    expect(unread({ [sheet]: PLAIN }, { [sheet]: '<a Requires="x14">Ignorable="x15"</a>' })).toBeNull();
  });

  it("say why, with the place", () => {
    const found = unreadPart(holding({}), holding({ "xl/drawings/vmlDrawing1.vml": UNBOUND }));
    expect(found?.detail).toMatch(/^\/xl\/drawings\/vmlDrawing1\.vml: .*prefix v is not bound/u);
  });

  it("lose no relationship and no content type to another namespace than their list's", () => {
    const rels = (entry: string): string => `<n:Relationships xmlns:n="urn:rels"><n:Relationship Id="rId1"/>${entry}</n:Relationships>`;
    const at = "ppt/slides/_rels/slide1.xml.rels";
    expect(unread({ [at]: rels("") }, { [at]: rels('<n:Relationship Id="rId2"/>') })).toBeNull();
    const lost = unreadPart(holding({ [at]: rels("") }), holding({ [at]: rels('<Relationship Id="rId2"/>') }));
    expect(lost?.detail).toBe(`/${at}: the Relationship "rId2" is not of the list's namespace`);
    const types = '<Types xmlns="urn:types"><Override xmlns="" PartName="/a.xml"/></Types>';
    expect(unread({}, { "[Content_Types].xml": types })).toBe("/[Content_Types].xml");
    expect(unread({ [at]: rels('<Relationship Id="rId2"/>') }, { [at]: rels('<Relationship Id="rId3"/>') })).toBeNull();
  });

  it("are none in a file that is no archive", () => {
    const pdf = new TextEncoder().encode("%PDF-1.7 and more than twenty-two bytes");
    expect(unreadPart(pdf, pdf.slice(1))).toBeNull();
  });
});
