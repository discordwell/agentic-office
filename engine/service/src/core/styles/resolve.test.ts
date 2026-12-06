// Effective run properties on hand-written packages, each expected value from the clause of ECMA-376 Part 1 it cites:
// 17.7.2 (the order of the style hierarchy), 17.7.3 (toggle properties), 17.7.6 (table style conditional formats),
// 17.4.56 (tblLook), 17.3.2.26 (rFonts' theme attributes) and 20.1.4.1.16 (the theme's font scheme).
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { fonts, propsOf } from "./styles.fixture.ts";

const style = (type: string, id: string, rPr: string, extra = ""): string =>
  `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${extra}<w:rPr>${rPr}</w:rPr></w:style>`;
const para = (pStyle: string, ...runs: string[]): string =>
  `<w:p><w:pPr><w:pStyle w:val="${pStyle}"/></w:pPr>${runs.join("")}</w:p>`;
const charRun = (rStyle: string, text: string, rPr = ""): string =>
  `<w:r><w:rPr><w:rStyle w:val="${rStyle}"/>${rPr}</w:rPr><w:t>${text}</w:t></w:r>`;
const defaults = (rPr: string): string =>
  `<w:docDefaults><w:rPrDefault><w:rPr>${rPr}</w:rPr></w:rPrDefault></w:docDefaults>`;

describe("toggle properties combine across style kinds (17.7.3)", () => {
  const styles =
    style("paragraph", "Strong", "<w:b/><w:i/>") +
    style("character", "Emph", "<w:b/>") +
    style("character", "Plain", "") +
    style("character", "Child", "", '<w:basedOn w:val="Emph"/>');

  test("bold in both the paragraph style and the character style is not bold", () => {
    const body = para("Strong", charRun("Emph", "both"), charRun("Plain", "para only"));
    expect(propsOf({ body, styles }, "both")?.b).toBe(false);
    expect(propsOf({ body, styles }, "both")?.i).toBe(true);
    expect(propsOf({ body, styles }, "para only")?.b).toBe(true);
  });

  test("within one style kind basedOn is last-wins, so a derived character style still toggles once", () => {
    const body = para("Strong", charRun("Child", "derived"));
    expect(propsOf({ body, styles }, "derived")?.b).toBe(false);
  });

  test("direct formatting sets a toggle outright, whatever the styles say", () => {
    const body = para(
      "Strong",
      charRun("Emph", "on", "<w:b/>"),
      charRun("Emph", "off", '<w:b w:val="0"/>'),
    );
    expect(propsOf({ body, styles }, "on")?.b).toBe(true);
    expect(propsOf({ body, styles }, "off")?.b).toBe(false);
  });

  test("the document defaults hold a toggle no style kind sets, and a style that sets it replaces them", () => {
    const withDefaults = defaults("<w:i/><w:b/>") + style("paragraph", "Body", '<w:b w:val="0"/>');
    const body = para("Body", r("text"));
    const got = propsOf({ body, styles: withDefaults }, "text");
    expect([got?.i, got?.b]).toEqual([true, false]);
  });

  test("hidden text set by a style reads hidden, and by two style kinds reads shown", () => {
    const hidden =
      style("paragraph", "Secret", "<w:vanish/>") + style("character", "AlsoSecret", "<w:vanish/>");
    const body = para("Secret", r("gone"), charRun("AlsoSecret", "back"));
    expect(propsOf({ body, styles: hidden }, "gone")?.vanish).toBe(true);
    expect(propsOf({ body, styles: hidden }, "back")?.vanish).toBe(false);
  });
});

describe("table styles and their conditional formats (17.7.6, 17.4.56)", () => {
  const styles =
    '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:rPr><w:color w:val="111111"/></w:rPr>' +
    '<w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:tblStylePr>' +
    '<w:tblStylePr w:type="lastCol"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>' +
    style("paragraph", "Strong", "<w:b/>");
  const table = (look: string, cells: readonly (readonly string[])[]): string =>
    `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/>${look}</w:tblPr>${cells
      .map((row) => `<w:tr>${row.map((c) => `<w:tc>${c}</w:tc>`).join("")}</w:tr>`)
      .join("")}</w:tbl>`;
  const rows = [
    [p(r("head")), p(r("head end"))],
    [p(r("cell")), para("Strong", r("styled cell"))],
  ];

  test("with tblLook's first row on, the first row takes the firstRow format over the whole table's", () => {
    const body = table('<w:tblLook w:firstRow="1" w:lastColumn="0"/>', rows) + p(r("after"));
    expect(propsOf({ body, styles }, "head")).toMatchObject({ b: true, color: "FF0000" });
    expect(propsOf({ body, styles }, "cell")).toMatchObject({ color: "111111" });
    expect(propsOf({ body, styles }, "cell")?.b).toBeUndefined();
    expect(propsOf({ body, styles }, "head end")?.i).toBeUndefined();
  });

  test("with tblLook's first row off, the first row takes only the whole table's", () => {
    const body = table('<w:tblLook w:firstRow="0"/>', rows);
    expect(propsOf({ body, styles }, "head")?.b).toBeUndefined();
    expect(propsOf({ body, styles }, "head")?.color).toBe("111111");
  });

  test("the first edition's w:val bit mask turns conditions on (0x0020 first row, 0x0100 last column)", () => {
    const body = table('<w:tblLook w:val="0120"/>', rows);
    expect(propsOf({ body, styles }, "head")?.b).toBe(true);
    expect(propsOf({ body, styles }, "head end")?.i).toBe(true);
  });

  test("the paragraph style overrides the table style, and a bold of both toggles off", () => {
    const body = table('<w:tblLook w:firstRow="1"/>', [
      [para("Strong", r("both bold"))],
      rows[1] ?? [],
    ]);
    expect(propsOf({ body, styles }, "both bold")?.b).toBe(false);
    expect(propsOf({ body, styles }, "styled cell")?.b).toBe(true);
  });
});

describe("theme fonts (17.3.2.26, 20.1.4.1.16)", () => {
  const fontScheme = `<a:majorFont>${fonts("Georgia", "", "", { Jpan: "MS Gothic" })}</a:majorFont><a:minorFont>${fonts("Calibri", "SimSun")}</a:minorFont>`;
  const themed = (attrs: string): string => p(r("themed", `<w:rFonts ${attrs}/>`));

  test("a theme attribute takes the theme's typeface, and wins over the typeface beside it", () => {
    const body = themed(
      'w:asciiTheme="majorHAnsi" w:ascii="Arial" w:eastAsiaTheme="minorEastAsia"',
    );
    const got = propsOf({ body, fontScheme }, "themed");
    expect(got?.font).toBe("Georgia");
    expect(got?.fonts).toMatchObject({ ascii: { face: "Georgia" }, eastAsia: { face: "SimSun" } });
  });

  test("an empty a:ea takes the a:font of the script settings' w:themeFontLang names", () => {
    const body = themed('w:eastAsiaTheme="majorEastAsia"');
    const settings = '<w:themeFontLang w:val="en-US" w:eastAsia="ja-JP"/>';
    expect(propsOf({ body, fontScheme, settings }, "themed")?.fonts?.eastAsia).toEqual({
      face: "MS Gothic",
    });
    expect(propsOf({ body, fontScheme }, "themed")?.fonts?.eastAsia).toEqual({
      theme: "majorEastAsia",
    });
  });

  test("a theme font the package lacks stays unresolved, never a guess", () => {
    const body = themed('w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"');
    const got = propsOf({ body }, "themed");
    expect(got?.font).toBeUndefined();
    expect(got?.fonts?.ascii).toEqual({ theme: "majorHAnsi" });
  });

  test("the document defaults' theme fonts resolve for an unstyled run", () => {
    const styles = defaults('<w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>');
    expect(propsOf({ body: p(r("plain")), styles, fontScheme }, "plain")?.font).toBe("Calibri");
  });
});
