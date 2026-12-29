// A Word part whose namespaces have other prefixes than Office writes, or none, read under Office's.
import { describe, expect, it } from "vitest";
import { tokenizeXml } from "../xml/index.ts";
import { namedOtherwise, underWordNames } from "./word-names.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const read = (xml: string): string => {
  const t = tokenizeXml(xml);
  if (!t.ok) throw new Error(t.fault.detail);
  return underWordNames(t.tokens);
};

describe("a Word part under other prefixes than Office's", () => {
  it("is read under Office's, each renamed where it is declared", () => {
    expect(read(`<ns0:document xmlns:ns0="${W}"><ns0:p ns0:rsidR="1">ns0:x<!-- ns0: --></ns0:p></ns0:document>`)).toBe(
      `<w:document xmlns:w="${W}"><w:p w:rsidR="1">ns0:x<!-- ns0: --></w:p></w:document>`,
    );
  });

  it("with no prefix on its elements takes one on each, declared once", () => {
    expect(read(`<document xmlns="${W}" xmlns:a="${W}"><p a:rsidR="1"/></document>`)).toBe(
      `<w:document xmlns:w="${W}"><w:p w:rsidR="1"/></w:document>`,
    );
  });

  it("leaves an element of another namespace inside it as it is, and what that holds", () => {
    expect(
      read(`<document xmlns="${W}"><p><m xmlns="urn:math"><r/></m><r/></p></document>`),
    ).toBe(`<w:document xmlns:w="${W}"><w:p><m xmlns="urn:math"><r/></m><w:r/></w:p></w:document>`);
  });

  it("is told by its declarations, and only a Word part's", () => {
    expect(namedOtherwise(`<?xml version="1.0"?>\n<!-- a > b -->\n<document xmlns='${W}'/>`)).toBe(true);
    expect(namedOtherwise(`<w:document xmlns:w="${W}"><w:p><ns1:blip xmlns:ns1="${A}"/></w:p></w:document>`)).toBe(true);
    expect(namedOtherwise(`<w:document xmlns:w="${W}" xmlns:a="${A}" xmlns:q="urn:q"/>`)).toBe(false);
    expect(namedOtherwise(`<worksheet xmlns="urn:sheet"><x xmlns="${W}"/></worksheet>`)).toBe(false);
  });
});
