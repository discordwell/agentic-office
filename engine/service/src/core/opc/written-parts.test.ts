// The parts that a save wrote parse, and bind each prefix that they name: a fault that a part came with may stay, and no other comes in.
import { expect, test } from "vitest";
import { zip } from "./packages.fixture.ts";
import { unreadPart } from "./written-parts.ts";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const PLAIN = '<a xmlns:v="urn:v"><v:b n="1"/></a>';
const UNBOUND = '<a><v:b n="1"/></a>';
/** As Office writes the drawing of a control: an attribute with no quotes. */
const LOOSE = '<a xmlns:v="urn:v"><v:b n=1/></a>';
const [SHEET, RELS, DRAWING] = ["xl/sheet1.xml", "xl/_rels/sheet1.xml.rels", "xl/drawings/vmlDrawing1.vml"] as const;

const fault = (was: Record<string, string>, now: Record<string, string>): ReturnType<typeof unreadPart> => unreadPart(zip({ "a.xml": "<a/>", ...was }), zip({ "a.xml": "<a/>", ...now }));
const unread = (was: Record<string, string>, now: Record<string, string>): string | null => fault(was, now)?.part ?? null;

test("a part that a save wrote and that no longer parses is named, and one that it left as it came is not", () => {
  for (const part of [SHEET, RELS, DRAWING]) expect([unread({ [part]: PLAIN }, { [part]: UNBOUND }), unread({}, { [part]: UNBOUND }), unread({ [part]: PLAIN }, { [part]: PLAIN.replace("1", "2") })]).toEqual([`/${part}`, `/${part}`, null]);
  expect(unread({ [DRAWING]: LOOSE, [SHEET]: PLAIN }, { [DRAWING]: LOOSE, [SHEET]: "<a/>" })).toBeNull();
  expect(unread({ "xl/media/note.txt": "a" }, { "xl/media/note.txt": "<a" })).toBeNull();
});

test("a part that is written, or copied, may keep the fault that it came with, and takes no other", () => {
  expect(unread({ [DRAWING]: LOOSE }, { [DRAWING]: LOOSE.replace("<v:b", "\n  <v:c/><v:b") })).toBeNull();
  expect(unread({ [DRAWING]: LOOSE }, { [DRAWING]: LOOSE.replace("<v:b", "<x:c/><v:b") })).toBe(`/${DRAWING}`);
  const [old, copy] = [{ [DRAWING]: LOOSE }, "xl/drawings/vmlDrawing2.vml"];
  expect(unread(old, { ...old, [copy]: LOOSE.replace("<a", "<a id='2'") })).toBeNull();
  expect(unread(old, { ...old, [copy]: UNBOUND })).toBe(`/${copy}`);
});

test("each prefix that a value names is bound, and words may say such a name", () => {
  const naming: readonly ((p: string) => string)[] = [
    (p) => `<a xmlns:v="urn:v" xmlns:mc="${MC}" mc:Ignorable="v ${p}"/>`,
    (p) => `<a xmlns:v="urn:v" xmlns:mc="${MC}"><mc:AlternateContent><mc:Choice Requires="${p}"/></mc:AlternateContent></a>`,
  ];
  for (const xml of naming)
    expect([unread({ [SHEET]: PLAIN }, { [SHEET]: xml("x14") }), unread({ [SHEET]: PLAIN }, { [SHEET]: xml("v") }), unread({ [SHEET]: xml("x14") }, { [SHEET]: xml("x14").replace("<a", '<a n="2"') })]).toEqual([`/${SHEET}`, null, null]);
  expect(unread({ [SHEET]: PLAIN }, { [SHEET]: '<a Requires="x14">Ignorable="x15"</a>' })).toBeNull();
});

test("no relationship and no content type is lost to another namespace than its list's", () => {
  const rels = (entry: string): Record<string, string> => ({ [RELS]: `<n:Relationships xmlns:n="urn:rels"><n:Relationship Id="rId1"/>${entry}</n:Relationships>` });
  expect(unread(rels(""), rels('<n:Relationship Id="rId2"/>'))).toBeNull();
  expect(fault(rels(""), rels('<Relationship Id="rId2"/>'))?.detail).toBe(`/${RELS}: the Relationship "rId2" is not of the list's namespace`);
  expect(unread(rels('<Relationship Id="rId2"/>'), rels('<Relationship Id="rId3"/>'))).toBeNull();
  expect(unread({}, { "[Content_Types].xml": '<Types xmlns="urn:types"><Override xmlns="" PartName="/a.xml"/></Types>' })).toBe("/[Content_Types].xml");
});
