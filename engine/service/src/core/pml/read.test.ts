// The deck reader on small decks: a deck opens as a presentation and its slides follow p:sldIdLst, not their part
// names; custom shows resolve their relationship ids to slides; sections list slide ids; a .ppt, a Strict deck and an
// encrypted container are refused at open with their typed reasons, and an .xls is still a binary workbook.
import { describe, expect, test } from "vitest";
import { DEFAULT_LIMITS, openPackage, packageKind } from "../opc/index.ts";
import { compoundFile } from "../opc/packages.fixture.ts";
import { deckBytes, textBox } from "./deck.fixture.ts";
import { readDeck } from "./read.ts";

function model(bytes: Uint8Array) {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  expect(packageKind(opened.doc)).toBe("presentation");
  const read = readDeck(opened.doc);
  if (!read.ok) throw new Error(read.refusal.reason);
  return read.model;
}

const reason = (bytes: Uint8Array, accept: Parameters<typeof openPackage>[2]): string => {
  const r = openPackage(bytes, DEFAULT_LIMITS, accept);
  return r.ok ? "opened" : r.refusal.reason;
};

const SHOWS =
  '<p:custShowLst><p:custShow name="Short" id="0"><p:sldLst><p:sld r:id="rIdS2"/><p:sld r:id="rIdGone"/></p:sldLst></p:custShow></p:custShowLst>' +
  '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst><p14:section name="Open" id="{11111111-0000-0000-0000-000000000001}"><p14:sldIdLst><p14:sldId id="300"/></p14:sldIdLst></p14:section><p14:section name="Close" id="{11111111-0000-0000-0000-000000000002}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>';

describe("the deck reader", () => {
  const deck = model(
    deckBytes({
      slides: [
        { id: 300, part: 2, shapes: textBox(2, "first by the list") },
        { id: 256, part: 1, shapes: textBox(2, "second by the list") },
      ],
      presentationTail: SHOWS,
    }),
  );

  test("slides follow p:sldIdLst, not their part names", () => {
    expect(deck.slides.map((s) => [s.key, s.part])).toEqual([
      [300, "/ppt/slides/slide2.xml"],
      [256, "/ppt/slides/slide1.xml"],
    ]);
    const words = deck.slides.map((s) => s.pieces[0]?.text?.paragraphs[0]?.runs[0]);
    expect(words.map((r) => (r?.kind === "text" ? r.text : ""))).toEqual([
      "first by the list",
      "second by the list",
    ]);
  });

  test("a custom show's entries resolve through the presentation part's relationships", () => {
    expect(deck.customShows).toEqual([
      {
        name: "Short",
        id: 0,
        entries: [
          { rel: "rIdS2", slide: 300 },
          { rel: "rIdGone", slide: null },
        ],
      },
    ]);
  });

  test("sections list slide ids", () => {
    expect(deck.sections.map((s) => [s.name, s.slides])).toEqual([
      ["Open", [300]],
      ["Close", [256]],
    ]);
  });

  test("the theme is read: its colours by slot and its faces", () => {
    const theme = deck.masters[0]?.theme;
    expect([
      theme?.name,
      theme?.colors.accent2,
      theme?.fonts.major.latin,
      theme?.fonts.minor.latin,
    ]).toEqual(["Fixture", "ED7D31", "Georgia", "Calibri"]);
  });
});

describe("files a deck open refuses", () => {
  test("a .ppt is a binary deck, to a deck open and to a workbook open", () => {
    const ppt = compoundFile(["Current User", "PowerPoint Document"]);
    expect([reason(ppt, ["presentation"]), reason(ppt, ["spreadsheet"])]).toEqual([
      "binary_presentation",
      "binary_presentation",
    ]);
  });

  test("PowerPoint 4.0's file is a binary deck", () => {
    expect(reason(compoundFile(["PP40"]), ["presentation"])).toBe("binary_presentation");
  });

  test("an .xls is still a binary workbook when decks are accepted too", () => {
    expect(reason(compoundFile(["Workbook"]), ["spreadsheet", "presentation"])).toBe(
      "binary_workbook",
    );
  });

  test("an encrypted container is refused as encrypted", () => {
    expect(reason(compoundFile(["EncryptionInfo", "EncryptedPackage"]), ["presentation"])).toBe(
      "encrypted",
    );
  });

  test("a Strict deck is refused, never misread", () => {
    expect(
      reason(deckBytes({ slides: [{ id: 256, part: 1, shapes: "" }], strict: true }), [
        "presentation",
      ]),
    ).toBe("strict_presentation");
  });

  test("a deck is refused by an open that takes only Word", () => {
    expect(reason(deckBytes({ slides: [] }), ["wordprocessing"])).toBe("unsupported_main_part");
  });
});
