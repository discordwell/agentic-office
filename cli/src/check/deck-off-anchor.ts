// The title or the text of a slide set higher or lower in its place than the layout sets it, where the other slides on
// that layout keep to it: a script that gives a slide another layout leaves on its text what a text box wanted there,
// "anchor" in the middle, and the title floats above or below where the others' stand. What the old deck had is its way.
import { bodyWords, listed, slideName, slidesNow, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { effectiveBody, effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { slidesOf } from "./said-once.ts";

/** The slides that show the layout's way. */
const OTHERS = 2;
/** A step that a viewer sees, in points. */
const SEEN = 18;
const EMU = 12_700;
const LINE = 1.2;
const PLACES: Readonly<Record<string, string>> = { title: "title", ctrTitle: "title", subTitle: "subtitle", body: "text" };
const WHERE: Readonly<Record<string, string>> = { t: "at the top", ctr: "in the middle", b: "at the foot" };
const SHARE: Readonly<Record<string, number>> = { t: 0, ctr: 0.5, b: 1 };

interface Off {
  readonly slide: SlideModel;
  readonly idx: number;
  readonly place: string;
  readonly own: string;
  readonly laid: string;
}

const anchorOf = (deck: DeckModel, s: SlideModel, p: PieceModel): string => effectiveBody(deck, s, p).anchor ?? "";
/** The anchor its layout gives it. */
const laidAt = (deck: DeckModel, s: SlideModel, p: PieceModel): string =>
  p.text === null ? "" : anchorOf(deck, s, { ...p, text: { ...p.text, bodyPr: { ...p.text.bodyPr, anchor: null } } });

/** How tall its words are, by their lines and their size, were none of them wrapped. */
function tall(deck: DeckModel, s: SlideModel, piece: number, p: PieceModel): number {
  const sizes = p.text?.paragraphs.map((para, k) => Math.max(0, ...para.runs.flatMap((r, n) => (r.kind === "text" ? [effectiveRun(deck, s, { piece: [piece] }, k, n).sizePt] : [])))) ?? [];
  return sizes.reduce((sum, size) => sum + size * LINE, 0);
}

const offOn = (deck: DeckModel, slide: SlideModel): Off[] =>
  slide.pieces.flatMap((p, i): Off[] => {
    const place = PLACES[p.placeholder?.type ?? ""];
    if (place === undefined || p.placeholder === null || p.hidden || bodyWords(p.text) === "") return [];
    const [own, laid] = [anchorOf(deck, slide, p), laidAt(deck, slide, p)];
    const step = Math.abs((SHARE[own] ?? 0) - (SHARE[laid] ?? 0)) * (p.box.h / EMU - tall(deck, slide, i, p));
    return WHERE[own] === undefined || WHERE[laid] === undefined || step < SEEN ? [] : [{ slide, idx: p.placeholder.idx, place, own, laid }];
  });

/** The other slides on its layout that have words in that place, and whether each keeps to the layout. */
function others({ deck }: DeckRead, { slide, idx }: Off): readonly SlideModel[] | null {
  const like = deck.slides.flatMap((s) => (s === slide || s.hidden || s.layout !== slide.layout ? [] : s.pieces.filter((p) => p.placeholder?.idx === idx && bodyWords(p.text) !== "").map((p) => ({ s, p }))));
  return like.length >= OTHERS && like.every(({ s, p }) => anchorOf(deck, s, p) === laidAt(deck, s, p)) ? like.map(({ s }) => s) : null;
}

export function offAnchor({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const before = new Map([...slidesNow(was, now).to].map(([a, b]) => [b, a] as const));
  return now.deck.slides.flatMap((slide): Finding[] => {
    const old = before.get(slide);
    const had = old === undefined ? [] : offOn(was.deck, old);
    const off = offOn(now.deck, slide).flatMap((o) => {
      const like = others(now, o);
      return like === null || had.some((h) => h.idx === o.idx && h.own === o.own && h.laid === o.laid) ? [] : [{ ...o, like }];
    });
    const [first] = off;
    if (first === undefined) return [];
    const like = slidesOf(first.like.map((s) => ({ key: "", slide: now.deck.slides.indexOf(s) + 1 })));
    const same = off.every((o) => o.own === first.own);
    const owns = same ? `${listed(off.map((o) => `its ${o.place}`))} ${off.length === 1 ? "stands" : "stand"} ${WHERE[first.own] ?? ""} of ${off.length === 1 ? "its place" : "their places"}` : listed(off.map((o) => `its ${o.place} stands ${WHERE[o.own] ?? ""} of its place`));
    const laid = off.length === 1 ? (WHERE[first.laid] ?? "") : listed(off.map((o) => `the ${o.place} ${WHERE[o.laid] ?? ""}`));
    return [
      {
        key: `off anchor ${slideName(now.deck, slide)}`,
        at: slideName(now.deck, slide),
        seen: `${owns}, where the layout, and with it ${like}, has ${off.length === 1 ? "it" : ""}${off.length === 1 ? " " : ""}${laid}`,
        fix: `Take the anchor off ${off.length === 1 ? "that text" : "those texts"}, so that the layout sets it (python-pptx: text_frame.vertical_anchor = None)`,
        rank: 2,
      },
    ];
  });
}
