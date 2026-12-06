// Several items of one deck call on one text: items that quote their own words of one paragraph or one chart text
// apply together, and items whose words overlap are refused with the words that cover both; an item on a table cell
// of two paragraphs writes the paragraph that holds its words; ↵ in an expect is a line break of the text it quotes.
import { describe, expect, it } from "vitest";
import type { AnchorId, DeckNodeKind, DraftRev, OpId, ProposalId } from "@agentic-office/types";
import { bindDeckAnchors } from "../anchors/deck-bind.ts";
import { chartTextItems, readChart } from "../charts/index.ts";
import { packMetrics } from "../fit/index.ts";
import { partXml, savePackage } from "../opc/index.ts";
import type { DeckState } from "../pieces/state.ts";
import { plainText } from "../pieces/text.ts";
import { deckBytes, textBox } from "../pml/deck.fixture.ts";
import { CHART_FRAME, openDeckState as open, withChart } from "../pml/deck-state.fixture.ts";
import { applyDeckWrites, verifyDeckEffect, type DeckTextOp } from "./index.ts";

const CTX = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
};

/** A deck of one slide that holds `shapes`. */
const deckOf = (shapes: string): DeckState =>
  open(deckBytes({ slides: [{ id: 256, part: 1, shapes }] }));

function anchorOf(s: DeckState, kind: DeckNodeKind, path: readonly number[]): AnchorId {
  const slide = s.deck.slides[0];
  const bound = bindDeckAnchors(s.deck, s.anchors);
  const a = slide === undefined ? null : bound.anchorOf(slide.key, kind, path);
  if (a === null) throw new Error(`no ${kind} at ${path.join(".")}`);
  return a;
}

function applied(s: DeckState, ops: readonly DeckTextOp[]) {
  const r = applyDeckWrites(s, ops, CTX);
  if (!r.ok) throw new Error(`refused ${r.reason.code}`);
  return r;
}

const words = (anchor: AnchorId, expect: string, replace: string): DeckTextOp => ({
  op: "replace_words",
  anchor,
  expect,
  replace,
});

/** The plain text of each paragraph of the first piece on the first slide, or of its first table cell. */
function paragraphs(s: DeckState): string[] {
  const piece = s.deck.slides[0]?.pieces[0];
  const body = piece?.text ?? piece?.table?.rows[0]?.cells[0]?.text;
  return (body?.paragraphs ?? []).map(plainText);
}

const CELL_OF_TWO =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="5" name="Table 4"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="1828800"/><a:ext cx="4572000" cy="740664"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid><a:gridCol w="2286000"/><a:gridCol w="2286000"/></a:tblGrid><a:tr h="740664">' +
  '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Approved in</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>Fiscal Year</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
  '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>12</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>';

/** A column chart whose first category holds a line break, as PowerPoint stores "Rural areas /" over "Entry level". */
const CHART_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
  '<c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>Rural areas /\nEntry level</c:v></c:pt><c:pt idx="1"><c:v>Special Events</c:v></c:pt></c:strLit></c:cat>' +
  '<c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>5</c:v></c:pt><c:pt idx="1"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>';

/** One slide holding the chart of CHART_XML. */
const chartDeck = (): DeckState =>
  open(withChart(deckBytes({ slides: [{ id: 256, part: 1, shapes: CHART_FRAME }] }), CHART_XML));

/** The chart's first category as its part now holds it. */
function firstCategory(s: DeckState): string | undefined {
  const x = partXml(s.doc, "/ppt/charts/chart1.xml");
  if (x === undefined || !x.ok) throw new Error("no chart part");
  const t = x.xml.tokens;
  return chartTextItems(t, readChart(t)).find((i) => i.place === "category 1")?.text;
}

describe("several items of one call on one text", () => {
  it("applies items that quote their own words of one paragraph together, as one edit of it", () => {
    const s = deckOf(textBox(2, "Fee rises to $7.25 in April"));
    const box = anchorOf(s, "piece", [0]);
    const r = applied(s, [words(box, "Fee", "The fee"), words(box, "April", "May")]);
    expect(paragraphs(r.next)).toEqual(["The fee rises to $7.25 in May"]);
    const back = open(savePackage(r.next.doc));
    const saved = { ...back, anchors: r.next.anchors };
    expect(verifyDeckEffect(s, saved, r.effect, CTX.fonts)).toEqual([]);
  });

  it("refuses items whose words overlap in one paragraph, naming the words that cover both", () => {
    const s = deckOf(textBox(2, "Fee rises to $7.25 in April"));
    const box = anchorOf(s, "piece", [0]);
    const ops = [words(box, "rises to", "goes to"), words(box, "to $7.25", "at $7.25")];
    const r = applyDeckWrites(s, ops, CTX);
    expect(r.ok ? null : r.reason).toEqual({
      code: "batch_overlap",
      first: 0,
      second: 1,
      anchor: box,
      cover: "rises to $7.25",
    });
  });

  it("formats each run of one paragraph that items of one call name", () => {
    const s = deckOf(textBox(2, "Due from 1 May to 10 July 2020"));
    const box = anchorOf(s, "piece", [0]);
    const bold = (expect: string): DeckTextOp => ({
      op: "deck_format_runs",
      anchor: box,
      expect,
      bold: true,
      departure: false,
    });
    const r = applied(s, [bold("1 May"), bold("10 July")]);
    const runs = r.next.deck.slides[0]?.pieces[0]?.text?.paragraphs[0]?.runs ?? [];
    const shown = runs.flatMap((x) => (x.kind === "text" && x.props.bold === true ? [x.text] : []));
    expect(shown).toEqual(["1 May", "10 July"]);
    expect(paragraphs(r.next)).toEqual(["Due from 1 May to 10 July 2020"]);
  });

  it("writes an item on a table cell of two paragraphs into the paragraph that holds its words", () => {
    const s = deckOf(CELL_OF_TWO);
    const cell = anchorOf(s, "cell", [0, 0, 0]);
    const r = applied(s, [
      words(cell, "Approved in", "Approuvées en"),
      words(cell, "Fiscal Year", "Exercice"),
    ]);
    expect(paragraphs(r.next)).toEqual(["Approuvées en", "Exercice"]);
  });

  it("reads ↵ in an expect as the line break of the chart text it quotes, and writes ↵ as one", () => {
    const s = chartDeck();
    const chart = anchorOf(s, "piece", [0]);
    const r = applied(s, [
      words(chart, "Rural areas /↵Entry level", "Régions rurales /↵Niveau d’entrée"),
    ]);
    expect(firstCategory(r.next)).toBe("Régions rurales /\nNiveau d’entrée");
  });

  it("applies items that quote their own words of one chart text together", () => {
    const s = chartDeck();
    const chart = anchorOf(s, "piece", [0]);
    const r = applied(s, [
      words(chart, "Rural areas /", "Régions rurales /"),
      words(chart, "Entry level", "Niveau d’entrée"),
    ]);
    expect(firstCategory(r.next)).toBe("Régions rurales /\nNiveau d’entrée");
  });
});
