// set_file's footer: the words every slide shows whose layout has a footer placeholder, as PowerPoint's Header and
// Footer "Apply to All" writes them. The masters' and layouts' footer placeholders hold the words and a master's p:hf
// turns the footer on, so a slide added later carries them (deck-ops/slides/add.ts); a slide whose footer is one
// paragraph takes the words in its own look, and a slide with none gains the layout's footer placeholder holding them
// (new-slide.ts madeXml). A footer of several paragraphs is the slide's own and stays.
import type { AnchorId, OpId } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import type { PlaceholderModel, SlideModel } from "../../pml/index.ts";
import { A, kid, kids, P } from "../../pml/xml.ts";
import { attributesOf, elementRange } from "../../xml/access.ts";
import { escapeText } from "../../xml/escape.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { madeXml } from "../slides/new-slide.ts";
import { anchorAt } from "./targets.ts";
import type { LookWork } from "./work.ts";

const slice = (t: XmlTokens, el: number): string => {
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};

/** A placeholder's paragraphs as one that holds `text`, in the first paragraph's pPr and its first run's rPr. */
function wordsSplice(t: XmlTokens, sp: number, text: string, lang: string): XmlSplice | null {
  const body = kid(t, sp, "txBody", P);
  const paras = body === undefined ? [] : kids(t, body, "p", A);
  const first = paras[0];
  const last = paras.at(-1);
  const a = prefixFor(t, A);
  if (first === undefined || last === undefined || a === null) return null;
  const pPr = kid(t, first, "pPr", A);
  const r = kid(t, first, "r", A);
  const rPr = r === undefined ? undefined : kid(t, r, "rPr", A);
  const look = rPr === undefined ? `<${a}:rPr lang="${lang}" dirty="0"/>` : slice(t, rPr);
  const para =
    `<${a}:p>${pPr === undefined ? "" : slice(t, pPr)}<${a}:r>${look}` +
    `<${a}:t>${escapeText(text)}</${a}:t></${a}:r></${a}:p>`;
  return { from: elementRange(t, first).from, to: elementRange(t, last).to, text: para };
}

const langOf = (t: XmlTokens): string => /\slang="([^"]+)"/u.exec(t.source)?.[1] ?? "en-US";

/** The footer placeholder of a layout or master, its part's tokens. */
const footerOf = (phs: readonly PlaceholderModel[]): PlaceholderModel | undefined =>
  phs.find((p) => p.type === "ftr");

/** A slide's footer: its one-paragraph footer takes the words, a slide with none gains one; the count it reached. */
function slideFooter(w: LookWork, slide: SlideModel, text: string, op: OpId): number {
  const layout = w.state.deck.masters
    .flatMap((m) => m.layouts)
    .find((l) => l.part === slide.layout);
  const own = layout === undefined ? undefined : footerOf(layout.placeholders);
  if (layout === undefined || own === undefined) return 0;
  const t = w.d.plan.tokens(slide.part);
  const at = slide.pieces.findIndex((p) => p.placeholder?.type === "ftr");
  const piece = slide.pieces[at];
  if (piece !== undefined) {
    if ((piece.text?.paragraphs.length ?? 0) > 1) return 0;
    const s = wordsSplice(t, piece.src.token, text, langOf(t));
    const anchor = anchorAt(w, slide, [at]);
    if (s === null || anchor === null) return 0;
    w.splice(slide.part, s);
    w.d.declare({ op, anchor, kind: "piece", text, box: null });
    w.changed(slide, anchor);
    return 1;
  }
  const last = slide.pieces.at(-1);
  const to: AnchorId | null = anchorAt(w, slide, [slide.pieces.length - 1]);
  if (last === undefined || to === null || prefixFor(t, P) !== "p" || prefixFor(t, A) !== "a")
    return 0;
  const lt = w.d.plan.tokens(layout.part);
  const id = w.d.shapeIds.next(slide.part, t);
  const xml = madeXml({ layoutTokens: lt, lang: langOf(t), number: 0 }, own, id, escapeText(text));
  if (xml === null) return 0;
  const anchor = w.d.mint(op);
  w.added.push({ op, slide, after: last, xml, anchor, kind: "piece", to });
  w.d.facts.made.push({
    op,
    anchor,
    kind: "piece",
    slide: w.slideNumber(slide),
    label: "footer",
    from: null,
  });
  w.d.declare({ op, anchor, kind: "piece", text, box: null });
  w.changed(slide, anchor);
  return 1;
}

/** The footer `text` on every master, layout and slide that has a place for it; a deck-wide fact says where. */
export function footerTo(w: LookWork, text: string, op: OpId): void {
  const { deck } = w.state;
  for (const m of deck.masters) {
    const t = w.d.plan.tokens(m.part);
    const hf = kid(t, t.root, "hf", P);
    const off = hf === undefined ? undefined : attributesOf(t, hf).find((x) => x.name === "ftr");
    if (hf !== undefined && off !== undefined && (off.raw === "0" || off.raw === "false"))
      w.splice(m.part, setAttribute(t, hf, "ftr", "1"));
    const parts = [
      { part: m.part, ph: footerOf(m.placeholders) },
      ...m.layouts.map((l) => ({ part: l.part, ph: footerOf(l.placeholders) })),
    ];
    for (const { part, ph } of parts) {
      if (ph === undefined) continue;
      const lt = w.d.plan.tokens(part);
      const s = wordsSplice(lt, ph.src.token, text, langOf(lt));
      if (s !== null) w.splice(part, s);
    }
  }
  const reached = deck.slides.reduce((n, s) => n + slideFooter(w, s, text, op), 0);
  w.facts.deckWide.push(
    `footer "${text}" on ${reached} slide${reached === 1 ? "" : "s"}, and on the layouts a new slide takes it from`,
  );
}
