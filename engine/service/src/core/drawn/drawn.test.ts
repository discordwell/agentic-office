// Fixed heights besides a table's rows that cut off words in Word: a text box of a fixed size and a frame of an exact
// height. Each is named only when the draft made it, and only when its words need more than the box gives.
import { describe, expect, it } from "vitest";
import type { DocState } from "@agentic-office/contracts";
import { mintInitialAnchors } from "../anchors/mint.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { docx, p, r } from "../wml/docx.fixture.ts";
import { entropy } from "../wml/seeded.fixture.ts";
import { drawnSince } from "./index.ts";

function state(body: string): DocState {
  const opened = openPackage(docx({ body }), DEFAULT_LIMITS);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  return { doc: opened.doc, anchors: mintInitialAnchors(opened.doc, entropy(3)) };
}

const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
/**
 * A text box two inches wide and 0.3 in high as Word writes one, its insets Word's own: 0.1 in left and right, 0.05 in
 * top and bottom, so 14.4 pt of height for its words. `fit`: the shape grows to fit its text.
 */
const box = (paras: string, fit = ""): string =>
  `<w:p><w:r><w:drawing><wp:anchor><wp:extent cx="1828800" cy="274320"/><wp:docPr id="1" name="Note"/><a:graphic ${A}><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp ${WPS}><wps:txbx><w:txbxContent>${paras}</w:txbxContent></wps:txbx><wps:bodyPr>${fit}</wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
/** A paragraph in a frame two inches wide and exactly 15 pt high. */
const framed = (runs: string): string =>
  `<w:p><w:pPr><w:framePr w:w="2880" w:h="300" w:hRule="exact"/></w:pPr>${runs}</w:p>`;

// With no styles part a run is Times New Roman 10 pt, whose single line Word sets at about 11.5 pt.
describe("fixed heights that cut off words", () => {
  it("names a text box of a fixed size whose three lines need more than its 14.4 pt", () => {
    const base = state(box(p(r("Due Friday."))));
    const draft = state(
      box([p(r("Due Friday.")), p(r("Sign here.")), p(r("Keep a copy."))].join("")),
    );
    expect(drawnSince(base, base)).toEqual([]);
    expect(drawnSince(base, draft).map((d) => d.text)).toEqual([
      expect.stringMatching(/^a text box 14\.4 pt high holds words that need/u),
    ]);
  });

  it("names nothing for a text box whose shape grows to fit its text", () => {
    const base = state(box(p(r("Due Friday.")), "<a:spAutoFit/>"));
    const lines = [p(r("Due Friday.")), p(r("Sign here.")), p(r("Keep a copy."))].join("");
    expect(drawnSince(base, state(box(lines, "<a:spAutoFit/>")))).toEqual([]);
  });

  it("names no box or frame whose one line fits and only its space after runs past: the space is below its words", () => {
    // 8 pt after one 11.5 pt line: 19.5 pt in all, past the box's 14.4 pt and the frame's 15 pt, its words within.
    const after = (runs: string, frame = ""): string =>
      `<w:p><w:pPr>${frame}<w:spacing w:after="160"/></w:pPr>${runs}</w:p>`;
    const draft = state(
      `${box(after(r("Due Friday.")))}${after(r("Draft"), '<w:framePr w:w="2880" w:h="300" w:hRule="exact"/>')}`,
    );
    expect(drawnSince(state(""), draft)).toEqual([]);
  });

  it("names a frame of an exact height whose two lines need more than its 15 pt, and not its one line", () => {
    const base = state(framed(r("Draft")));
    const draft = state(framed(`${r("Draft")}<w:r><w:br/></w:r>${r("Not for release")}`));
    expect(drawnSince(state(""), base)).toEqual([]);
    expect(drawnSince(base, draft).map((d) => d.text)).toEqual([
      expect.stringMatching(/^its frame is exactly 15 pt high/u),
    ]);
  });
});
