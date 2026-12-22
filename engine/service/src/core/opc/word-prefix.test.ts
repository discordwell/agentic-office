// A part whose WordprocessingML stands under the default namespace, read with a prefix on each such element.
import { describe, expect, it } from "vitest";
import { tokenizeXml } from "../xml/index.ts";
import { bareWord, withWordPrefix } from "./word-prefix.ts";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const read = (xml: string): string => {
  const t = tokenizeXml(xml);
  if (!t.ok) throw new Error(t.fault.detail);
  return withWordPrefix(t.tokens);
};

describe("a Word part with no prefix on its elements", () => {
  it("takes the prefix its attributes have", () => {
    expect(read(`<document xmlns="${W}" xmlns:a="${W}"><p a:rsidR="1"/></document>`)).toBe(
      `<a:document xmlns="${W}" xmlns:a="${W}"><a:p a:rsidR="1"/></a:document>`,
    );
  });

  it("takes w where nothing has it, and another where something does", () => {
    expect(read(`<styles xmlns="${W}"><style/></styles>`)).toBe(
      `<w:styles xmlns:w="${W}" xmlns="${W}"><w:style/></w:styles>`,
    );
    expect(read(`<styles xmlns="${W}"><x xmlns:w="urn:y" w:z="1"/></styles>`)).toContain(
      `<w1:styles xmlns:w1="${W}"`,
    );
  });

  it("leaves an element of another namespace inside it as it is, and what that holds", () => {
    expect(
      read(`<document xmlns="${W}"><p><m xmlns="urn:math"><r/></m><r/></p></document>`),
    ).toBe(
      `<w:document xmlns:w="${W}" xmlns="${W}"><w:p><m xmlns="urn:math"><r/></m><w:r/></w:p></w:document>`,
    );
  });

  it("is told by its first tag", () => {
    expect(bareWord(`<?xml version="1.0"?>\n<!-- a > b -->\n<document xmlns='${W}'/>`)).toBe(true);
    expect(bareWord(`<w:document xmlns:w="${W}" xmlns="${W}"/>`)).toBe(false);
    expect(bareWord(`<worksheet xmlns="urn:sheet"><x xmlns="${W}"/></worksheet>`)).toBe(false);
  });
});
