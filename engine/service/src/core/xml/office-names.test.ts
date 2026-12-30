// A part of a deck or a workbook whose namespaces have other prefixes than Office writes, read under Office's.
import { expect, test } from "vitest";
import { hasOfficeNames, underOfficeNames } from "./office-names.ts";
import { tokenizeXml } from "./tokenize.ts";

const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const ROOT = `xmlns:a="${A}" xmlns:r="${R}" xmlns:p="${P}"`;

test("a part is read under Office's prefixes, however its own are named, and is left as it is where it has them", () => {
  const office = `<p:sld ${ROOT}><p:pic><a:blip r:embed="rId2"/></p:pic></p:sld>`;
  const own = `<p:sld ${ROOT}><p:ext><p14:id xmlns:p14="${P14}" val="1"/></p:ext><q:own xmlns:q="urn:q"/></p:sld>`;
  for (const [what, source, read] of [
    ["Office's own, with an extension's declaration", own, own],
    ["numbered", `<n0:sld xmlns:n0="${P}" xmlns:n1="${A}" xmlns:n2="${R}"><n0:pic><n1:blip n2:embed="rId2"/></n0:pic></n0:sld>`, office],
    ["none, or declared on each element", `<sld xmlns="${P}"><pic><blip xmlns="${A}" xmlns:x="${R}" x:embed="rId2"/></pic></sld>`, office],
    ["one of Office's for another namespace", `<a:sld xmlns:a="${P}" xmlns:p="${A}"><p:t/><r:own xmlns:r="urn:own" r:at="1"/></a:sld>`, `<p:sld ${ROOT}><a:t/><r_0:own xmlns:r_0="urn:own" r_0:at="1"/></p:sld>`],
    [
      "prefixes named in values",
      `<x:sld xmlns:x="${P}" xmlns:m="${MC}" xmlns:n="${P14}" xmlns:v="urn:v" m:Ignorable="n v"><m:AlternateContent><m:Choice Requires="n"/></m:AlternateContent></x:sld>`,
      `<p:sld ${ROOT} xmlns:mc="${MC}" xmlns:p14="${P14}" xmlns:v="urn:v" mc:Ignorable="p14 v"><mc:AlternateContent><mc:Choice Requires="p14"/></mc:AlternateContent></p:sld>`,
    ],
    [
      "a relationships part, which has none in Office",
      `<?xml version="1.0"?>\n<k:Relationships xmlns:k='${RELS}'><!-- k:x --><k:Relationship Id='rId1' Target="a&amp;b"/> </k:Relationships>`,
      `<?xml version="1.0"?>\n<Relationships xmlns="${RELS}"><!-- k:x --><Relationship Id='rId1' Target="a&amp;b"/> </Relationships>`,
    ],
  ] as const) {
    const t = tokenizeXml(source);
    if (!t.ok) throw new Error(t.fault.detail);
    expect(hasOfficeNames(source), what).toBe(source === read);
    expect(source === read ? source : underOfficeNames(t.tokens), what).toBe(read);
    expect(hasOfficeNames(read), what).toBe(true);
  }
});
