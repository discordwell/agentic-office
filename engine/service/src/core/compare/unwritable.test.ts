// Nothing dropped: a difference that cannot be written as an insertion or a deletion of text is listed with its
// kind and place, and the redline writes nothing of it. One planted pair per kind.
import type { UnwritableKind } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { p, r, type FixtureParts } from "../wml/docx.fixture.ts";
import { body, listOf, para, versions } from "./compare.fixture.ts";
import { redline } from "./redline.ts";

const STAMP: TurnStamp = { author: "Dana Okafor", date: "2026-11-21T08:00:00Z" };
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

interface Planted {
  readonly kind: UnwritableKind;
  readonly name: string;
  readonly before: FixtureParts;
  readonly after: FixtureParts;
}

const PLANTS: readonly Planted[] = [
  {
    kind: "formatting",
    name: "run formatting only",
    before: { body: body([H, P1, T]) },
    after: { body: [para(H), para(P1, "<w:b/>"), para(T)].join("") },
  },
  {
    kind: "formatting",
    name: "paragraph alignment only",
    before: { body: body([H, P1, T]) },
    after: { body: [para(H), p('<w:pPr><w:jc w:val="center"/></w:pPr>', r(P1)), para(T)].join("") },
  },
  {
    kind: "table_structure",
    name: "a table row added",
    before: { body: `${para(H)}${table(row("Fee", "$4.95"))}${para(T)}` },
    after: { body: `${para(H)}${table(row("Fee", "$4.95"), row("Late fee", "$1.00"))}${para(T)}` },
  },
  {
    kind: "table_structure",
    name: "a table row removed",
    before: { body: `${para(H)}${table(row("Fee", "$4.95"), row("Late fee", "$1.00"))}${para(T)}` },
    after: { body: `${para(H)}${table(row("Fee", "$4.95"))}${para(T)}` },
  },
  {
    kind: "table_structure",
    name: "a table cell added",
    before: { body: `${para(H)}${table(row("Fee", "$4.95"))}${para(T)}` },
    after: { body: `${para(H)}${table(row("Fee", "$4.95", "monthly"))}${para(T)}` },
  },
  {
    kind: "section",
    name: "section properties",
    before: { body: `${para(H)}${sect(12240)}${para(T)}` },
    after: { body: `${para(H)}${sect(15840)}${para(T)}` },
  },
  {
    kind: "style_definition",
    name: "a style definition added",
    before: { body: body([H, T]), styles: NORMAL },
    after: { body: body([H, T]), styles: `${NORMAL}${QUOTE}` },
  },
  {
    kind: "numbering_definition",
    name: "a numbering definition changed",
    before: { body: body([H, T]), numbering: NUMBERING("decimal") },
    after: { body: body([H, T]), numbering: NUMBERING("lowerLetter") },
  },
  {
    kind: "comment",
    name: "a comment added",
    before: { body: body([H, P1, T]), comments: "" },
    after: { body: [para(H), commented, para(T)].join(""), comments: COMMENT },
  },
  {
    kind: "needs_style",
    name: "a paragraph in a style the earlier version lacks",
    before: { body: body([H, T]), styles: NORMAL },
    after: {
      body: [para(H), p('<w:pPr><w:pStyle w:val="Quote"/></w:pPr>', r(P1)), para(T)].join(""),
      styles: `${NORMAL}${QUOTE}`,
    },
  },
  {
    kind: "needs_relationship",
    name: "a paragraph with a hyperlink",
    before: { body: body([H, T]) },
    after: {
      body: [
        para(H),
        p(
          r("Apply at the "),
          `<w:hyperlink r:id="rLink">${r("county portal")}</w:hyperlink>`,
          r("."),
        ),
        para(T),
      ].join(""),
    },
  },
  {
    kind: "needs_part",
    name: "a footnote the earlier version has no part for",
    before: { body: body([H, P1, T]) },
    after: {
      body: [para(H), p(r(P1), '<w:r><w:footnoteReference w:id="1"/></w:r>'), para(T)].join(""),
      footnotes: NOTE,
    },
  },
  {
    kind: "object",
    name: "a note reference added to a paragraph",
    before: { body: body([H, P1, T]), footnotes: NOTE },
    after: {
      body: [para(H), p(r(P1), '<w:r><w:footnoteReference w:id="1"/></w:r>'), para(T)].join(""),
      footnotes: NOTE,
    },
  },
];

describe("a difference a redline cannot write", () => {
  test.each(PLANTS)(
    "$name is listed as $kind, with its place, and nothing of it is written",
    ({ kind, before, after }) => {
      const { a, b } = versions(before, after);
      const listed = listOf(a, b).unwritable.filter((u) => u.kind === kind);
      expect(listed.length).toBeGreaterThan(0);
      for (const u of listed) expect(u.scope !== null || u.part !== null).toBe(true);
      const out = redline(a, b, STAMP);
      if (!out.ok) throw new Error(JSON.stringify(out.refusal));
      expect(out.redline.revisions).toEqual([]);
      expect(out.redline.state).toBe(a);
      expect(out.redline.notWritten).toEqual(listOf(a, b).unwritable);
    },
  );

  test("a block-level difference names the block's anchor on the side that has it", () => {
    const { a, b } = versions(PLANTS[0]?.before ?? { body: "" }, PLANTS[0]?.after ?? { body: "" });
    const list = listOf(a, b);
    const [formatted] = list.changes;
    expect(formatted?.kind).toBe("formatted");
    expect(list.unwritable[0]).toMatchObject({
      kind: "formatting",
      scope: "body",
      before: formatted?.before?.anchor,
      after: formatted?.after?.anchor,
    });
  });
});
