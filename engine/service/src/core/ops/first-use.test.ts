import type { DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, open } from "./ops.fixture.ts";

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>' +
  '<w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>';
const base = (): DocState =>
  open({
    styles: STYLES,
    body: [
      p(r("Welcome", "<w:b/>")),
      p(r("Thanks for joining.")),
      p(r("Your first shift", "<w:b/>")),
    ].join(""),
  });
const heading = (s: DocState, words: string): DocOp => ({
  op: "set_style",
  anchor: anchorOf(s, words),
  style: "Heading 1",
});

describe("a style's first use", () => {
  test("says once what the style draws as and what its first paragraph drew as", () => {
    const s = base();
    const out = applied(s, [heading(s, "Welcome"), heading(s, "Your first shift")]);
    expect(out.notes.filter((n) => n.note === "style_first_use")).toEqual([
      {
        note: "style_first_use",
        style: "Heading 1",
        anchor: anchorOf(s, "Welcome"),
        // Heading 1 is new to the file and its lines are set apart by bold: it takes their look, in the body's font.
        draws: "Calibri 16 pt bold black",
        was: "Calibri 12 pt bold black",
        defined: "Calibri Light 16 pt colour 2F5496",
      },
    ]);
  });

  test("says nothing once a paragraph of the document has the style", () => {
    const s = base();
    const once = applied(s, [heading(s, "Welcome")]).next;
    const out = applied(once, [heading(once, "Your first shift")]);
    expect(out.notes.filter((n) => n.note === "style_first_use")).toEqual([]);
  });
});
