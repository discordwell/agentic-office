// deck.style's file language (set_file): the language a reader speaks a deck's text in is every run's, so the
// layouts, the masters and the charts take it beside the slides, as their text shows on the slides.
import { describe, expect, it } from "vitest";
import type { DraftRev, OpId, ProposalId } from "@agentic-office/types";
import type { OpenDocument } from "@agentic-office/contracts";
import { packMetrics } from "../../fit/index.ts";
import { partXml } from "../../opc/index.ts";
import { deckBytes, textBox } from "../../pml/deck.fixture.ts";
import {
  CHART_FRAME,
  openDeckState,
  related,
  repacked,
  withChart,
} from "../../pml/deck-state.fixture.ts";
import { applyDeckLook, type LookContext } from "./index.ts";

const CTX: LookContext = {
  base: 0 as DraftRev,
  draft: 1 as DraftRev,
  proposal: "p" as ProposalId,
  firstOp: 1 as OpId,
  classes: true,
  usedParts: new Set<string>(),
  fonts: packMetrics(),
  images: new Map(),
};

const CHART_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
  '<c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>Fees</c:v></c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart>' +
  '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr lang="en-US"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>';

const TX_STYLES =
  '<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr lang="en-US"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr lang="en-US"/></a:lvl1pPr></p:bodyStyle><p:otherStyle/></p:txStyles>';

const CORE_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Fees</dc:title></cp:coreProperties>';

/** A deck whose layout holds a text box, whose master states its text styles, and whose slide holds a chart. */
function deck(): Uint8Array {
  const slides = deckBytes({ slides: [{ id: 256, part: 1, shapes: CHART_FRAME }] });
  return repacked(
    withChart(slides, CHART_XML),
    {
      "ppt/slideLayouts/slideLayout1.xml": (x) =>
        x.replace("</p:spTree>", `${textBox(9, "Layout words")}</p:spTree>`),
      "ppt/slideMasters/slideMaster1.xml": (x) =>
        x.replace("</p:sldMaster>", `${TX_STYLES}</p:sldMaster>`),
      "_rels/.rels": related(
        "rIdP",
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
        "docProps/core.xml",
      ),
    },
    {
      "docProps/core.xml": {
        xml: CORE_XML,
        type: "application/vnd.openxmlformats-package.core-properties+xml",
      },
    },
  );
}

/** Every proofing language tag of a part. */
function langs(doc: OpenDocument, part: string): string[] {
  const x = partXml(doc, part);
  if (x === undefined || !x.ok) throw new Error(`no ${part}`);
  return [...x.xml.text.matchAll(/\blang="([^"]*)"/gu)].map((m) => m[1] ?? "");
}

describe("the file language of a deck", () => {
  it("is every run's of the layouts, the masters and the charts too", () => {
    const r = applyDeckLook(openDeckState(deck()), [{ op: "set_file", language: "fr-CA" }], CTX);
    if (!r.ok) throw new Error(`refused ${r.reason.code}`);
    expect(langs(r.next.doc, "/ppt/slideLayouts/slideLayout1.xml")).toEqual(["fr-CA"]);
    expect(langs(r.next.doc, "/ppt/slideMasters/slideMaster1.xml")).toEqual(["fr-CA", "fr-CA"]);
    expect(langs(r.next.doc, "/ppt/charts/chart1.xml")).toEqual(["fr-CA", "fr-CA"]);
  });
});
