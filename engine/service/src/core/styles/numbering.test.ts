// List labels on hand-written packages: a list numbered through a numbering style (ECMA-376 Part 1 17.9.21
// numStyleLink), w:lvlRestart, a w:start of 0, the run language the word formats need, and labels read as if every
// pending change were accepted: each such label equals the label of the same document with every change accepted
// by acceptRevisions.
import type { DocState, TextBlock, ViewContext } from "@agentic-office/contracts";
import type { DraftRev, FileId } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { mintInitialAnchors } from "../anchors/index.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { project } from "../projection/index.ts";
import { revisionsOf } from "../revisions/registry/index.ts";
import { acceptRevisions } from "../revisions/write/index.ts";
import { entropy } from "../wml/seeded.fixture.ts";
import { r } from "../wml/docx.fixture.ts";
import { themedDocx, type ThemedParts } from "./styles.fixture.ts";
import {
  CONTROL_SHEET_ARM,
  CONTROL_SHEET_VIEW,
  CONTROL_SWITCHES,
  CONTROL_DECK_ARM,
  CONTROL_DECK_VIEW,
  CONTROL_PDF_ARM,
  CONTROL_PDF_VIEW,
} from "@agentic-office/contracts";

const VIEW: ViewContext = {
  file: "f" as FileId,
  name: "lists.docx",
  draft: 0 as DraftRev,
  mode: "tracked",
  viewer: { principal: "u", kind: "agent", author: "ao agent (Mara Holtby)" },
  policy: {
    modeOf: () => "tracked",
    protectedParts: () => [],
    docArm: () => CONTROL_SWITCHES,
    sheetView: () => CONTROL_SHEET_VIEW,
    sheetArm: () => CONTROL_SHEET_ARM,
    deckView: () => CONTROL_DECK_VIEW,
    deckArm: () => CONTROL_DECK_ARM,
    pdfView: () => CONTROL_PDF_VIEW,
    pdfArm: () => CONTROL_PDF_ARM,
    maxOpsPerTurn: 1000,
  },
  changedSinceBase: [],
};
const EN = `<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults>`;

function open(parts: ThemedParts): DocState {
  const opened = openPackage(themedDocx(parts), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(13)) };
}
function itemsOf(state: DocState): { text: string; label: string | null }[] {
  return project(state, { scope: "body", limit: 200, budgetChars: 100_000 }, VIEW)
    .blocks.filter((b): b is TextBlock => "text" in b)
    .map((b) => ({
      text: b.text,
      label: b.list === null ? null : (b.list.label ?? "label not computed"),
    }));
}
const labels = (parts: ThemedParts): (string | null)[] => itemsOf(open(parts)).map((i) => i.label);
/** The list items of the document with every pending change accepted, and none left pending. */
function accepted(parts: ThemedParts): { text: string; label: string | null }[] {
  const state = open(parts);
  const done = acceptRevisions(
    state,
    revisionsOf(state.doc).entries.map((e) => e.key),
  );
  expect(revisionsOf(done.doc).entries).toEqual([]);
  return itemsOf(done);
}

const level = (ilvl: number, fmt: string, text: string, extra = ""): string =>
  `<w:lvl w:ilvl="${ilvl}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/>${extra}<w:lvlText w:val="${text}"/></w:lvl>`;
const decimalList =
  `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1.")}${level(1, "lowerLetter", "(%2)")}</w:abstractNum>` +
  `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
const numPr = (numId: number, ilvl: number, extra = ""): string =>
  `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/>${extra}</w:numPr>`;
const item = (text: string, ilvl = 0, numId = 1): string =>
  `<w:p><w:pPr>${numPr(numId, ilvl)}</w:pPr>${r(text)}</w:p>`;
const WHO = 'w:author="Talia Ferro" w:date="2026-11-02T10:31:00Z"';
const by = (id: number): string => `w:id="${id}" ${WHO}`;

describe("numbering definitions", () => {
  test("a list whose definition links a numbering style takes that style's levels and counts with it", () => {
    const styles = `<w:style w:type="numbering" w:styleId="OutlineList"><w:name w:val="Outline List"/><w:pPr>${numPr(2, 0)}</w:pPr></w:style>`;
    const numbering =
      `<w:abstractNum w:abstractNumId="1"><w:numStyleLink w:val="OutlineList"/></w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="2"><w:styleLink w:val="OutlineList"/>${level(0, "upperRoman", "%1.")}${level(1, "upperLetter", "%2)")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>`;
    const body = item("a") + item("b", 1) + item("c") + item("d", 0, 2);
    expect(labels({ body, styles, numbering })).toEqual(["I.", "A)", "II.", "III."]);
  });

  test("a style that names only a level takes it in the list of the style it is based on", () => {
    const style = (id: string, on: string, num: string): string =>
      `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${on === "" ? "" : `<w:basedOn w:val="${on}"/>`}<w:pPr>${num}</w:pPr></w:style>`;
    const styles =
      style("Rule", "", numPr(1, 0)) + style("SubRule", "Rule", '<w:numPr><w:ilvl w:val="1"/></w:numPr>') + style("LastRule", "SubRule", "");
    const body = ["Rule", "SubRule", "LastRule", "Rule"].map((id) => `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr>${r(id)}</w:p>`).join("");
    expect(labels({ body, styles, numbering: decimalList })).toEqual(["1.", "(a)", "(b)", "2."]);
  });

  test("lvlRestart 0 never restarts a level, and lvlRestart 1 restarts it only after level 0", () => {
    const numbering =
      `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1.")}${level(1, "decimal", "%1.%2", '<w:lvlRestart w:val="0"/>')}${level(2, "decimal", "%3)", '<w:lvlRestart w:val="1"/>')}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
    const body = [
      item("a"),
      item("b", 1),
      item("c", 2),
      item("d", 1),
      item("e", 2),
      item("f"),
      item("g", 1),
      item("h", 2),
    ].join("");
    expect(labels({ body, numbering })).toEqual([
      "1.",
      "1.1",
      "1)",
      "1.2",
      "2)",
      "2.",
      "2.3",
      "1)",
    ]);
  });

  test("a style that states its level alone numbers at that level in the list of the style it is based on", () => {
    const style = (id: string, on: string, props: string): string =>
      `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${on}<w:pPr><w:numPr>${props}</w:numPr></w:pPr></w:style>`;
    const styles =
      style("Clause", "", '<w:ilvl w:val="0"/><w:numId w:val="1"/>') +
      style("Point", '<w:basedOn w:val="Clause"/>', '<w:ilvl w:val="1"/>');
    const styled = (id: string): string => `<w:p><w:pPr><w:pStyle w:val="${id}"/></w:pPr>${r("The dues.")}</w:p>`;
    const body = [styled("Clause"), styled("Point"), styled("Point"), styled("Clause"), styled("Point")].join("");
    expect(labels({ body, styles, numbering: decimalList })).toEqual(["1.", "(a)", "(b)", "2.", "(a)"]);
  });

  // A contract restarted its clause list mid-clause with a second instance whose overrides set 24, 4, 1 and whose
  // first item is at level 3: Word shows 24.4.1, then 24.4.2 on the first instance, and the next clause is 25.
  test("an instance first used below its start overrides shows them as parent numbers, and the list it shares goes on from there", () => {
    const starts = [2, 2, 1]
      .map((v, k) => `<w:lvlOverride w:ilvl="${k}"><w:startOverride w:val="${v}"/></w:lvlOverride>`)
      .join("");
    const numbering =
      `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1")}${level(1, "decimal", "%1.%2")}${level(2, "decimal", "%1.%2.%3")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/>${starts}</w:num>`;
    const body = [
      item("a"),
      item("b", 1),
      item("c"),
      item("d", 1),
      item("e", 1),
      item("f", 2, 2),
      item("g", 2),
      item("h"),
    ].join("");
    expect(labels({ body, numbering })).toEqual([
      "1",
      "1.1",
      "2",
      "2.1",
      "2.2",
      "2.2.1",
      "2.2.2",
      "3",
    ]);
  });

  test("a level that an item below it showed before any of its own did counts on from there", () => {
    const numbering =
      `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1")}${level(1, "decimal", "%1.%2")}${level(2, "decimal", "%1.%2.%3")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
    const body = [2, 2, 1, 2, 0, 2, 1, 0].map((at) => item("a", at)).join("");
    expect(labels({ body, numbering })).toEqual(["1.1.1", "1.1.2", "1.2", "1.2.1", "2", "2.1.1", "2.2", "3"]);
  });

  test("an item that starts again by an instance of its own leaves the numbers above it as they count", () => {
    const starts = [0, 1, 2]
      .map((k) => `<w:lvlOverride w:ilvl="${k}"><w:startOverride w:val="1"/></w:lvlOverride>`)
      .join("");
    const numbering =
      `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1.")}${level(1, "decimal", "%1.%2")}${level(2, "lowerLetter", "%1.%2(%3)")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/>${starts}</w:num>`;
    const body = [
      item("Beds"),
      item("Fires"),
      item("No fire is left alone.", 1),
      item("A stove is filled by:", 1),
      item("the warden;", 2),
      item("the guests.", 2, 2),
      item("the porter.", 2),
      item("Ash is cold before it is moved.", 1, 2),
      item("Keys"),
    ].join("");
    expect(labels({ body, numbering })).toEqual([
      "1.",
      "2.",
      "2.1",
      "2.2",
      "2.2(a)",
      "2.2(a)",
      "2.2(b)",
      "2.3",
      "3.",
    ]);
  });

  test("an instance that overrides a lower level alone starts it there, though its first item is above", () => {
    const numbering =
      `<w:abstractNum w:abstractNumId="1">${level(0, "decimal", "%1.")}${level(1, "decimal", "%1.%2")}</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride></w:num>`;
    const body = [item("a"), item("b", 1), item("c", 0, 2), item("d", 1, 2), item("e", 1)].join("");
    expect(labels({ body, numbering })).toEqual(["1.", "1.1", "2.", "2.5", "2.6"]);
  });

  test("a level whose w:start is 0 counts from 0, and one with no w:start does too (17.9.25)", () => {
    const zero = (start: string): string =>
      `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">${start}<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
    const body = item("a") + item("b");
    expect(labels({ body, numbering: zero('<w:start w:val="0"/>') })).toEqual(["0.", "1."]);
    expect(labels({ body, numbering: zero("") })).toEqual(["0.", "1."]);
  });

  test("a word format takes the paragraph's language, then the defaults', and another language is not computed", () => {
    const numbering = `<w:abstractNum w:abstractNumId="1">${level(0, "cardinalText", "%1:")}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
    const french = `<w:p><w:pPr>${numPr(1, 0)}<w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr>${r("c")}</w:p>`;
    const body = item("a") + item("b") + french;
    expect(labels({ body, numbering, styles: EN })).toEqual(["One:", "Two:", "label not computed"]);
    expect(labels({ body, numbering })).toEqual([
      "label not computed",
      "label not computed",
      "label not computed",
    ]);
  });
});

describe("labels as if every pending change were accepted", () => {
  const cases: readonly (readonly [string, ThemedParts])[] = [
    [
      "a pending numbering insertion",
      {
        numbering: decimalList,
        body:
          item("a") +
          `<w:p><w:pPr>${numPr(1, 0, `<w:ins ${by(5)}/>`)}</w:pPr>${r("b")}</w:p>` +
          item("c"),
      },
    ],
    [
      "a pending numbering removal",
      {
        numbering: decimalList,
        body:
          item("a") +
          `<w:p><w:pPr><w:pPrChange ${by(5)}><w:pPr>${numPr(1, 0)}</w:pPr></w:pPrChange></w:pPr>${r("b")}</w:p>` +
          item("c"),
      },
    ],
    [
      "a pending level change",
      {
        numbering: decimalList,
        body:
          item("a") +
          `<w:p><w:pPr>${numPr(1, 1)}<w:pPrChange ${by(5)}><w:pPr>${numPr(1, 0)}</w:pPr></w:pPrChange></w:pPr>${r("b")}</w:p>` +
          item("c"),
      },
    ],
    [
      "a pending style change that adds numbering",
      {
        numbering: decimalList,
        styles: `<w:style w:type="paragraph" w:styleId="Listed"><w:name w:val="Listed"/><w:pPr>${numPr(1, 0)}</w:pPr></w:style>`,
        body:
          item("a") +
          `<w:p><w:pPr><w:pStyle w:val="Listed"/><w:pPrChange ${by(5)}><w:pPr/></w:pPrChange></w:pPr>${r("b")}</w:p>` +
          item("c"),
      },
    ],
    [
      "a moved item",
      {
        numbering: decimalList,
        body:
          `<w:moveFromRangeStart w:id="7" w:name="m1" ${WHO}/><w:p><w:pPr>${numPr(1, 0)}<w:rPr><w:moveFrom ${by(6)}/></w:rPr></w:pPr><w:moveFrom ${by(8)}>${r("moved")}</w:moveFrom></w:p><w:moveFromRangeEnd w:id="7"/>` +
          item("a") +
          item("b") +
          `<w:moveToRangeStart w:id="10" w:name="m1" ${WHO}/><w:p><w:pPr>${numPr(1, 0)}<w:rPr><w:moveTo ${by(9)}/></w:rPr></w:pPr><w:moveTo ${by(11)}>${r("moved")}</w:moveTo></w:p><w:moveToRangeEnd w:id="10"/>` +
          item("c"),
      },
    ],
    [
      "two items a deleted paragraph mark joins",
      {
        numbering: decimalList,
        body:
          item("a") +
          `<w:p><w:pPr>${numPr(1, 0)}<w:rPr><w:del ${by(5)}/></w:rPr></w:pPr>${r("b")}</w:p>` +
          item("joined") +
          item("c"),
      },
    ],
  ];

  // Each labelled block's text ends the accepted item's text: a paragraph whose deleted mark joins it to the next
  // shows apart from it until accepted.
  test.each(cases)(
    "%s: the labels a reader sees are those of the accepted document",
    (_, parts) => {
      const shown = itemsOf(open(parts)).filter((i) => i.label !== null);
      const want = accepted(parts).filter((i) => i.label !== null);
      expect(shown.map((i) => i.label)).toEqual(want.map((i) => i.label));
      shown.forEach((i, k) => expect(want[k]?.text.endsWith(i.text)).toBe(true));
    },
  );
});
