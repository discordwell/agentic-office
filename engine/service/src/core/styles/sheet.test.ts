// The style sheet's latent styles (ECMA-376 Part 1 17.7.4.5) and the lookup a format names a style by: a defined
// style by id or by the name a read shows, a latent built-in told apart from a name the file does not know.
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { findStyle } from "./lookup.ts";
import { wdocOf } from "./styles.fixture.ts";

const styles =
  '<w:latentStyles w:defLockedState="0" w:defUIPriority="99" w:defSemiHidden="1" w:defUnhideWhenUsed="1" w:defQFormat="0" w:count="376">' +
  '<w:lsdException w:name="heading 1" w:uiPriority="9" w:semiHidden="0" w:unhideWhenUsed="0" w:qFormat="1"/>' +
  '<w:lsdException w:name="Quote" w:locked="1" w:uiPriority="29"/></w:latentStyles>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="BodyText2"><w:name w:val="Body Text 2"/></w:style>' +
  '<w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/></w:style>';
const sheet = wdocOf({ body: p(r("x")), styles }).sheet;

describe("latent styles", () => {
  test("each exception takes the latent defaults for what it does not state", () => {
    expect(sheet.latent.defaults).toEqual({
      locked: false,
      uiPriority: 99,
      semiHidden: true,
      unhideWhenUsed: true,
      qFormat: false,
    });
    expect(sheet.latent.exceptions.get("heading 1")).toEqual({
      name: "heading 1",
      locked: false,
      uiPriority: 9,
      semiHidden: false,
      unhideWhenUsed: false,
      qFormat: true,
    });
    expect(sheet.latent.exceptions.get("quote")).toMatchObject({ locked: true, semiHidden: true });
  });
});

describe("finding a style a format names", () => {
  test("by id, by the name a read shows with or without its brackets, letter case aside", () => {
    for (const name of ["BodyText", "Body Text", "[Body Text]", "body text"])
      expect(findStyle(sheet, name, "paragraph")).toMatchObject({
        ok: true,
        style: { id: "BodyText" },
      });
  });

  test("a latent built-in the file does not define is no style, and says it is latent", () => {
    const got = findStyle(sheet, "Heading 1", "paragraph");
    expect(got.ok).toBe(false);
    if (got.ok) return;
    expect(got.latent).toBe(true);
    expect(got.candidates.map((c) => c.name).sort()).toEqual([
      "Body Text",
      "Body Text 2",
      "Normal",
    ]);
  });

  test("a name the document does not know is neither defined nor latent; the nearest names come first", () => {
    const got = findStyle(sheet, "Body Txt", "paragraph");
    expect(got).toMatchObject({ ok: false, latent: false });
    if (got.ok) return;
    expect(got.candidates.map((c) => c.id)).toEqual(["BodyText", "BodyText2", "Normal"]);
  });

  test("a style of another type is not found, and only that type's styles are offered", () => {
    const got = findStyle(sheet, "Strong", "paragraph");
    expect(got.ok).toBe(false);
    expect(findStyle(sheet, "Strong", "character")).toMatchObject({ ok: true });
  });
});
