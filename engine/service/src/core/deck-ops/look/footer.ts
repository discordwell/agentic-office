// set_file's footer: the words of each footer a slide shows, and the default a slide made later takes. The masters'
// and layouts' footer placeholders hold the words and a master's p:hf turns the footer on, so a slide added later
// carries them (deck-ops/slides/add.ts); a slide whose footer is one paragraph takes the words in its own look. A
// slide that shows no footer stays without one, as its deck decided; on a starter's master, whose layouts decide where
// a footer goes, it gains its layout's footer placeholder holding the words (new-slide.ts madeXml). A footer of several
// paragraphs is the slide's own and stays. Where no slide shows a footer and no starter's layout places one, the deck
// has no footer place: refused, with what to write instead.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { setAttribute } from "../../deck-refs/xml-edits.ts";
import type { MasterModel, PlaceholderModel, SlideModel } from "../../pml/index.ts";
import { isStarter } from "../../starters/pptx-themes.ts";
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

/** What the footer did on a slide: its words written, or none shown and none added, or neither (its own stays). */
type Reached = "written" | "kept" | "none";

/**
 * A slide's footer: its one-paragraph footer takes the words; a slide with none gains one only on a starter's master,
 * where its layout decides.
 */
function slideFooter(
  w: LookWork,
  m: MasterModel | undefined,
  slide: SlideModel,
  text: string,
  op: OpId,
): Reached {
  const layout = m?.layouts.find((l) => l.part === slide.layout);
  const own = layout === undefined ? undefined : footerOf(layout.placeholders);
  const t = w.d.plan.tokens(slide.part);
  const at = slide.pieces.findIndex((p) => p.placeholder?.type === "ftr");
  const piece = slide.pieces[at];
  if (piece !== undefined) {
    if ((piece.text?.paragraphs.length ?? 0) > 1) return "none";
    const s = wordsSplice(t, piece.src.token, text, langOf(t));
    const anchor = anchorAt(w, slide, [at]);
    if (s === null || anchor === null) return "none";
    w.splice(slide.part, s);
    w.d.declare({ op, anchor, kind: "piece", text, box: null });
    w.changed(slide, anchor);
    return "written";
  }
  if (layout === undefined || own === undefined) return "none";
  if (m === undefined || !isStarter(m)) return "kept";
  const last = slide.pieces.at(-1);
  const to: AnchorId | null = anchorAt(w, slide, [slide.pieces.length - 1]);
  if (last === undefined || to === null || prefixFor(t, P) !== "p" || prefixFor(t, A) !== "a")
    return "kept";
  const lt = w.d.plan.tokens(layout.part);
  const id = w.d.shapeIds.next(slide.part, t);
  const xml = madeXml({ layoutTokens: lt, lang: langOf(t), number: 0 }, own, id, escapeText(text));
  if (xml === null) return "kept";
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
  return "written";
}

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** Why the line is not written where no slide can show it: the deck's slides have no footer place. */
function noPlace(w: LookWork, index: number): RefusalReason | null {
  const { deck } = w.state;
  const shown = deck.slides.some((s) => s.pieces.some((p) => p.placeholder?.type === "ftr"));
  const placed = (m: MasterModel): boolean =>
    m.layouts.some((l) => footerOf(l.placeholders) !== undefined);
  if (shown || deck.masters.some((m) => isStarter(m) && placed(m))) return null;
  return {
    code: "invalid_input",
    issues: [
      {
        path: `ops[${index}].file.footer`,
        problem: deck.masters.some(placed)
          ? "the deck has no footer place: no slide shows a footer, and a slide that shows none stays without one"
          : "the deck has no footer place: no layout holds a footer placeholder and no slide shows a footer",
        expected:
          "the words in a text box at the foot of each slide that should show them (`text box · x … y … w … h …: words`)",
        didYouMean: null,
      },
    ],
  };
}

/**
 * The footer `text` on every master, layout and slide that has a place for it; a deck-wide fact says where. Refused
 * where no slide shows a footer, unless a starter's layouts decide where it goes (noPlace).
 */
export function footerTo(w: LookWork, text: string, op: OpId, index: number): RefusalReason | null {
  const no = noPlace(w, index);
  if (no !== null) return no;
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
  const reached = deck.slides.map((s) =>
    slideFooter(
      w,
      deck.masters.find((m) => m.part === s.master),
      s,
      text,
      op,
    ),
  );
  const [written, kept] = [
    reached.filter((r) => r === "written").length,
    reached.filter((r) => r === "kept").length,
  ];
  w.facts.deckWide.push(
    `footer "${text}" on ${plural(written, "slide")}, and on the layouts a new slide takes it from${kept === 0 ? "" : `; ${plural(kept, "slide")} that show${kept === 1 ? "s" : ""} no footer stay${kept === 1 ? "s" : ""} without one`}`,
  );
  return null;
}
