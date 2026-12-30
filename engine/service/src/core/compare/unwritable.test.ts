// Nothing dropped: a difference that cannot be written as an insertion or a deletion of text is listed with its
// kind and place, and the redline writes nothing of it. One planted pair per kind.
import type { UnwritableKind } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r, type FixtureParts } from "../wml/docx.fixture.ts";
import { listOf, para, versions } from "./compare.fixture.ts";
import { redline } from "./redline.ts";

const STAMP: TurnStamp = { author: "Mara Holtby", date: "2026-11-21T08:00:00Z" };
const H = "Section 4. Reporting deadlines";
const P1 = "Clinics shall report Class A conditions within 24 hours.";
const T = "Questions go to the duty officer at the county office.";
const NORMAL = '<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>';
const QUOTE = '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/></w:style>';
const NUMBERING = (fmt: string): string =>
  `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
const row = (...cells: string[]): string =>
  `<w:tr>${cells.map((c) => `<w:tc>${para(c)}</w:tc>`).join("")}</w:tr>`;
const table = (...rows: string[]): string => `<w:tbl>${rows.join("")}</w:tbl>`;
const sect = (w: number): string =>
  `<w:p><w:pPr><w:sectPr><w:pgSz w:w="${w}" w:h="15840"/></w:sectPr></w:pPr>${r("End of part one.")}</w:p>`;
const COMMENT =
  '<w:comment w:id="3" w:author="Legal" w:date="2026-11-02T00:00:00Z" w:initials="L"><w:p><w:r><w:t>Check rule 14-220.</w:t></w:r></w:p></w:comment>';
const commented = p(
  '<w:commentRangeStart w:id="3"/>',
  r(P1),
  '<w:commentRangeEnd w:id="3"/>',
  '<w:r><w:commentReference w:id="3"/></w:r>',
);
const NOTE =
  '<w:footnote w:id="1"><w:p><w:r><w:t>See the 2025 rule.</w:t></w:r></w:p></w:footnote>';

const FEE = row("Fee", "$4.95");
const LATE = row("Late fee", "$1.00");
const about = (inner: string): FixtureParts => ({ body: `${para(H)}${inner}${para(T)}` });
const NOTED = about(p(r(P1), '<w:r><w:footnoteReference w:id="1"/></w:r>'));

const PLANTS: readonly (readonly [UnwritableKind, name: string, before: FixtureParts, after: FixtureParts])[] = [
  ["formatting", "run formatting only", about(para(P1)), about(para(P1, "<w:b/>"))],
  ["formatting", "paragraph alignment only", about(para(P1)), about(p('<w:pPr><w:jc w:val="center"/></w:pPr>', r(P1)))],
  ["table_structure", "a table row added", about(table(FEE)), about(table(FEE, LATE))],
  ["table_structure", "a table row removed", about(table(FEE, LATE)), about(table(FEE))],
  ["table_structure", "a table cell added", about(table(FEE)), about(table(row("Fee", "$4.95", "monthly")))],
  ["section", "section properties", about(sect(12240)), about(sect(15840))],
  ["style_definition", "a style definition added", { ...about(""), styles: NORMAL }, { ...about(""), styles: `${NORMAL}${QUOTE}` }],
  ["numbering_definition", "a numbering definition changed", { ...about(""), numbering: NUMBERING("decimal") }, { ...about(""), numbering: NUMBERING("lowerLetter") }],
  ["comment", "a comment added", { ...about(para(P1)), comments: "" }, { ...about(commented), comments: COMMENT }],
  ["needs_style", "a paragraph in a style the earlier version lacks", { ...about(""), styles: NORMAL }, { ...about(p('<w:pPr><w:pStyle w:val="Quote"/></w:pPr>', r(P1))), styles: `${NORMAL}${QUOTE}` }],
  ["needs_relationship", "a paragraph with a hyperlink", about(""), about(p(r("Apply at the "), `<w:hyperlink r:id="rLink">${r("county portal")}</w:hyperlink>`, r(".")))],
  ["needs_part", "a footnote the earlier version has no part for", about(para(P1)), { ...NOTED, footnotes: NOTE }],
  ["object", "a note reference added to a paragraph", { ...about(para(P1)), footnotes: NOTE }, { ...NOTED, footnotes: NOTE }],
];

describe("a difference a redline cannot write", () => {
  test("each is listed as its kind, with its place, and nothing of it is written", () => {
    for (const [kind, name, before, after] of PLANTS) {
      const { a, b } = versions(before, after);
      const listed = listOf(a, b).unwritable.filter((u) => u.kind === kind);
      expect(listed.length, name).toBeGreaterThan(0);
      for (const u of listed) expect(u.scope !== null || u.part !== null).toBe(true);
      const out = redline(a, b, STAMP);
      if (!out.ok) throw new Error(JSON.stringify(out.refusal));
      expect(out.redline.revisions, name).toEqual([]);
      expect(out.redline.state).toBe(a);
      expect(out.redline.notWritten).toEqual(listOf(a, b).unwritable);
    }
  });
});
