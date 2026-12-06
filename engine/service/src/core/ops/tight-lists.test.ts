// Lists and tables the turn did not make keep their look.
import type { DocState } from "@agentic-office/contracts";
import type { DocOp } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { packagePart } from "../opc/index.ts";
import { p, r } from "../wml/docx.fixture.ts";
import { anchorOf, applied, mainXml, open, texts } from "./ops.fixture.ts";

const NORMAL =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  '<w:pPr><w:spacing w:after="160"/></w:pPr></w:style>';
const BODY_TEXT =
  '<w:style w:type="paragraph" w:styleId="BodyText"><w:name w:val="Body Text"/></w:style>';
const base = (): DocState =>
  open({
    styles: NORMAL + BODY_TEXT,
    body: [
      p(r("Bring water.")),
      p(r("Wear gloves.")),
      p('<w:pPr><w:pStyle w:val="BodyText"/></w:pPr>', r("Sign in at the desk.")),
      p(r("Thank you.")),
    ].join(""),
  });
const styleOf = (s: DocState, words: string): string | undefined =>
  texts(s).find((b) => b.text.startsWith(words))?.style;
const write = (s: DocState, ops: readonly DocOp[], mode: "tracked" | "direct" = "direct") =>
  applied(s, ops, mode).next;

describe("a list item our tools make", () => {
  test("a Normal paragraph made a bullet takes List Paragraph, which the document gains with its contextual spacing", () => {
    const s = base();
    const out = applied(
      s,
      [{ op: "set_list", anchor: anchorOf(s, "Bring water"), kind: "bullet" }],
      "direct",
    );
    expect({
      style: styleOf(out.next, "Bring water"),
      label: texts(out.next).find((b) => b.text.startsWith("Bring water"))?.list?.label,
      added: out.notes.some((n) => n.note === "definition_added" && n.what === "style"),
      close: (packagePart(out.next.doc, "/word/styles.xml")?.xml?.text ?? "").includes(
        "<w:contextualSpacing/>",
      ),
    }).toEqual({ style: "List Paragraph", label: "•", added: true, close: true });
  });

  test("an item that joins it takes List Paragraph too; a paragraph of another style keeps its style", () => {
    const s = base();
    const first = write(s, [
      { op: "set_list", anchor: anchorOf(s, "Bring water"), kind: "bullet" },
    ]);
    const like = anchorOf(first, "Bring water");
    const next = write(first, [
      { op: "set_list", anchor: anchorOf(first, "Wear gloves"), like },
      { op: "set_list", anchor: anchorOf(first, "Sign in"), like },
    ]);
    expect([styleOf(next, "Wear gloves"), styleOf(next, "Sign in")]).toEqual([
      "List Paragraph",
      "Body Text",
    ]);
  });

  test("where the document's own List Paragraph gives no contextual spacing, the item carries it", () => {
    const lp =
      '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/></w:style>';
    const s = open({
      styles: NORMAL + lp,
      body: [p(r("Bring water.")), p(r("Thank you."))].join(""),
    });
    const next = write(s, [{ op: "set_list", anchor: anchorOf(s, "Bring water"), kind: "bullet" }]);
    const item =
      [...mainXml(next).matchAll(/<w:p>.*?<\/w:p>/gsu)].find((m) =>
        m[0].includes("Bring water"),
      )?.[0] ?? "";
    expect([styleOf(next, "Bring water"), item.includes("<w:contextualSpacing/>")]).toEqual([
      "List Paragraph",
      true,
    ]);
  });

  test("an item joining a list of Normal items stays Normal", () => {
    const numbered = open({
      styles: NORMAL,
      numbering:
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>',
      body: [
        p(
          '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>',
          r("Old item."),
        ),
        p(r("New item.")),
      ].join(""),
    });
    const next = write(numbered, [
      {
        op: "set_list",
        anchor: anchorOf(numbered, "New item"),
        like: anchorOf(numbered, "Old item"),
      },
    ]);
    expect([styleOf(next, "Old item"), styleOf(next, "New item")]).toEqual(["Normal", "Normal"]);
  });
});

describe("a new table's cells", () => {
  test("with no table to follow, its cells have no space after", () => {
    const s = base();
    const next = write(s, [
      {
        op: "insert_blocks",
        where: "after",
        anchor: anchorOf(s, "Thank you"),
        blocks: [
          {
            rows: [
              ["Day", "Time"],
              ["Monday", "9:00 am"],
            ],
          },
        ],
      },
    ]);
    const table = /<w:tbl>.*<\/w:tbl>/su.exec(mainXml(next))?.[0] ?? "";
    const cells = [...table.matchAll(/<w:p>.*?<\/w:p>/gsu)].map((m) => m[0]);
    expect([cells.length, cells.every((c) => c.includes('<w:spacing w:after="0"/>'))]).toEqual([
      4,
      true,
    ]);
  });
});
