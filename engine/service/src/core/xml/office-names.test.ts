import { describe, expect, it } from "vitest";
import { hasOfficeNames, underOfficeNames } from "./office-names.ts";
import { tokenizeXml } from "./tokenize.ts";

const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const ROOT = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;

/** The part under Office's names; the same text where it has them. */
function read(source: string): string {
  if (hasOfficeNames(source)) return source;
  const t = tokenizeXml(source);
  if (!t.ok) throw new Error(t.fault.detail);
  const out = underOfficeNames(t.tokens);
  expect(hasOfficeNames(out)).toBe(true);
  expect(tokenizeXml(out).ok).toBe(true);
  return out;
}

describe("a part under Office's prefixes", () => {
  it("is left as it is where it has them, an extension's own declaration included", () => {
    const own = `<p:sld ${ROOT}><p:ext><p14:id xmlns:p14="${P14}" val="1"/></p:ext><q:own xmlns:q="urn:q"/></p:sld>`;
    expect(read(own)).toBe(own);
  });

  it("is the same whether its names are numbered, without a prefix or declared on each element", () => {
    const office = `<p:sld ${ROOT}><p:pic><a:blip r:embed="rId2"/></p:pic></p:sld>`;
    expect(read(`<n0:sld xmlns:n0="${P}" xmlns:n1="${A}" xmlns:n2="${R}"><n0:pic><n1:blip n2:embed="rId2"/></n0:pic></n0:sld>`)).toBe(office);
    expect(read(`<sld xmlns="${P}"><pic><blip xmlns="${A}" xmlns:x="${R}" x:embed="rId2"/></pic></sld>`)).toBe(office);
  });

  it("declares on the root what an edit may put into it", () => {
    expect(read(`<p:sld xmlns:p="${P}"><p:cSld/></p:sld>`)).toBe(`<p:sld ${ROOT}><p:cSld/></p:sld>`);
  });

  it("gives another prefix to a namespace that holds one of Office's", () => {
    expect(read(`<a:sld xmlns:a="${P}" xmlns:p="${A}"><p:t/><r:own xmlns:r="urn:own" r:at="1"/></a:sld>`)).toBe(
      `<p:sld ${ROOT}><a:t/><r_0:own xmlns:r_0="urn:own" r_0:at="1"/></p:sld>`,
    );
  });

  it("changes the prefixes named in values with the names they stand for", () => {
    expect(
      read(
        `<x:sld xmlns:x="${P}" xmlns:m="${MC}" xmlns:n="${P14}" xmlns:v="urn:v" m:Ignorable="n v"><m:AlternateContent><m:Choice Requires="n"/></m:AlternateContent></x:sld>`,
      ),
    ).toBe(
      `<p:sld ${ROOT} xmlns:mc="${MC}" xmlns:p14="${P14}" xmlns:v="urn:v" mc:Ignorable="p14 v"><mc:AlternateContent><mc:Choice Requires="p14"/></mc:AlternateContent></p:sld>`,
    );
  });

  it("leaves a prefix a value names and nothing declares as it is", () => {
    expect(read(`<x:sld xmlns:x="${P}" xmlns:m="${MC}" m:Ignorable="p14 x"/>`)).toBe(
      `<p:sld ${ROOT} xmlns:mc="${MC}" mc:Ignorable="p14 p"/>`,
    );
  });

  it("names a relationships part with no prefix, comments, text and quotes kept", () => {
    expect(read(`<?xml version="1.0"?>\n<k:Relationships xmlns:k='${RELS}'><!-- k:x --><k:Relationship Id='rId1' Target="a&amp;b"/> </k:Relationships>`)).toBe(
      `<?xml version="1.0"?>\n<Relationships xmlns="${RELS}"><!-- k:x --><Relationship Id='rId1' Target="a&amp;b"/> </Relationships>`,
    );
  });

  it("leaves a part of no namespace Office names alone", () => {
    const own = `<b:Sources xmlns:b="urn:b" xmlns="urn:c"><Source/></b:Sources>`;
    expect(read(own)).toBe(own);
  });
});
