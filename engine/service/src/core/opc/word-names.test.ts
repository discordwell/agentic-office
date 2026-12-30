// A Word part whose namespaces have other prefixes than Office writes, or none, read under Office's.
import { expect, test } from "vitest";
import { tokenizeXml } from "../xml/index.ts";
import { namedOtherwise, underWordNames } from "./word-names.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

test("a Word part under other prefixes than Office's, or none, is read under Office's, and what is of another namespace stays as it is", () => {
  const read = (xml: string): string => {
    const t = tokenizeXml(xml);
    return t.ok ? underWordNames(t.tokens) : t.fault.detail;
  };
  expect(read(`<ns0:document xmlns:ns0="${W}"><ns0:p ns0:rsidR="1">ns0:x<!-- ns0: --></ns0:p></ns0:document>`)).toBe(`<w:document xmlns:w="${W}"><w:p w:rsidR="1">ns0:x<!-- ns0: --></w:p></w:document>`);
  expect(read(`<document xmlns="${W}" xmlns:a="${W}"><p a:rsidR="1"/></document>`)).toBe(`<w:document xmlns:w="${W}"><w:p w:rsidR="1"/></w:document>`);
  expect(read(`<document xmlns="${W}"><p><m xmlns="urn:math"><r/></m><r/></p></document>`)).toBe(`<w:document xmlns:w="${W}"><w:p><m xmlns="urn:math"><r/></m><w:r/></w:p></w:document>`);
});

test("only a Word part that declares other prefixes is told to be named otherwise", () => {
  expect(namedOtherwise(`<?xml version="1.0"?>\n<!-- a > b -->\n<document xmlns='${W}'/>`)).toBe(true);
  expect(namedOtherwise(`<w:document xmlns:w="${W}"><w:p><ns1:blip xmlns:ns1="${A}"/></w:p></w:document>`)).toBe(true);
  expect(namedOtherwise(`<w:document xmlns:w="${W}" xmlns:a="${A}" xmlns:q="urn:q"/>`)).toBe(false);
  expect(namedOtherwise(`<worksheet xmlns="urn:sheet"><x xmlns="${W}"/></worksheet>`)).toBe(false);
});
