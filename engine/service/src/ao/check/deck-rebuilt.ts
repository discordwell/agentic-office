// The look a deck lost as a whole, in one line: the slides' shape, the typefaces and colours of its theme, its ground
// and what its layouts draw on each slide. People ask for each of these too, so they are said of a deck made anew only.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml } from "../../core/index.ts";
import { drawColor, effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "../../core/pml/index.ts";
import { backgroundIn } from "../deck/background.ts";
import { every, pieceWords, type DeckRead } from "./deck-things.ts";
import { fromOneEmpty, madeAnew } from "./made-anew.ts";
import type { Pairs } from "./pairs.ts";
import { cut, type Finding } from "./things.ts";
import { faceName, isStock, Most, wholeLook, type Turn } from "./whole-look.ts";

const SHAPES = [["16:9", 16 / 9], ["16:10", 1.6], ["4:3", 4 / 3]] as const;
/** The shape of the slides of python-pptx's empty deck. */
const STARTS = "4:3";
/** Half of the fewer slides stand in both, or the new deck is another one. */
const SAME = 0.5;
const EMU = 914_400;

const ratio = ({ size }: DeckModel): number => size.cx / size.cy;
const inches = (emu: number): string => String(Math.round((emu / EMU) * 10) / 10);
const shapeName = (d: DeckModel): string => SHAPES.find(([, r]) => Math.abs(r - ratio(d)) < 0.02)?.[0] ?? `${inches(d.size.cx)} × ${inches(d.size.cy)} in`;

interface Ink {
  readonly font: string;
  readonly colour: string;
}
const TITLES: ReadonlySet<string> = new Set(["title", "ctrTitle"]);

/** The typeface and colour that most letters of a slide's titles, or of its other words, show in. */
function inkOf(deck: DeckModel, slide: SlideModel, titles: boolean): Ink | null {
  const most = new Most<Ink>();
  const read = (pieces: readonly PieceModel[], path: readonly number[]): void =>
    pieces.forEach((p, i) => {
      const at = { piece: [...path, i] };
      if (TITLES.has(p.placeholder?.type ?? "") === titles)
        for (const [k, para] of (p.text?.paragraphs ?? []).entries())
          for (const [n, r] of para.runs.entries()) {
            if (r.kind !== "text" || r.text.trim() === "") continue;
            const { face, color } = effectiveRun(deck, slide, at, k, n);
            most.add({ font: face, colour: color.rgb }, r.text.length);
          }
      read(p.children, at.piece);
    });
  read(slide.pieces, []);
  return most.get();
}

/** A slide's ground as a person names it: "#17324D", "a picture"; white where nothing declares one. */
function groundOf(doc: OpenDocument, deck: DeckModel, s: SlideModel): string {
  const master = deck.masters.find((m) => m.part === s.master);
  for (const part of [s.part, s.layout, s.master]) {
    const read = partXml(doc, part);
    const bg = read?.ok === true ? backgroundIn(read.xml.text) : null;
    if (bg === null || bg.kind === "other") continue;
    if (bg.kind !== "colour") return `a ${bg.kind}`;
    return master === undefined ? "" : `#${drawColor(bg.color, { theme: master.theme.colors, map: s.clrMapOvr ?? master.clrMap }).rgb}`;
  }
  return "#FFFFFF";
}

/** The words, or the kinds, of what the layouts and masters the slides use draw on them. */
function marksOf(deck: DeckModel): string[] {
  const used = new Set(deck.slides.flatMap((s) => [s.layout, s.master]));
  return deck.masters.flatMap((m) => [m, ...m.layouts]).filter((x) => used.has(x.part)).flatMap((x) => every(x.shapes)).flatMap((p) => {
    const words = pieceWords(p);
    return words === "" ? (p.kind === "picture" ? ["a picture"] : []) : [`"${cut(words, 32)}"`];
  });
}

const white = (ground: string): string => (ground === "#FFFFFF" ? "white" : ground);
/** A black a theme of its own has, which reads as black. */
const isDark = (colour: string): boolean => (colour.match(/../gu) ?? []).every((x) => Number.parseInt(x, 16) < 0x40);
const black = (colour: string): string => (colour === "000000" ? "black" : `#${colour}`);

/** Titles or other words in a stock typeface where the deck had its own, and in black where they were in a colour. */
function inked(what: string, turn: Turn<Ink> | null): string[] {
  if (turn === null) return [];
  const [a, b] = turn;
  const [face, plain] = [isStock(b.font, a.font), b.colour === "000000" && !isDark(a.colour)];
  const said = (i: Ink): string => [...(face ? [faceName(i.font)] : []), ...(plain ? [black(i.colour)] : [])].join(", ");
  return face || plain ? [`${what} in ${said(b)} (${said(a)} before)`] : [];
}

export function rebuiltFindings(was: DeckRead, now: DeckRead, pairs: Pairs<SlideModel>): Finding[] {
  if (pairs.to.size === 0 || pairs.to.size < Math.min(was.deck.slides.length, now.deck.slides.length) * SAME) return [];
  const reshaped = Math.abs(ratio(was.deck) - ratio(now.deck)) >= 0.02;
  const anew = madeAnew(was.doc, now.doc) || (reshaped && shapeName(now.deck) === STARTS && fromOneEmpty(was.doc, now.doc));
  if (!anew) return [];
  const [titles, text, ground] = [new Most<Turn<Ink>>(), new Most<Turn<Ink>>(), new Most<Turn<string>>()];
  for (const [a, b] of pairs.to) {
    for (const [most, isTitle] of [[titles, true], [text, false]] as const) {
      const [x, y] = [inkOf(was.deck, a, isTitle), inkOf(now.deck, b, isTitle)];
      if (x !== null && y !== null) most.add([x, y], 1);
    }
    ground.add([groundOf(was.doc, was.deck, a), groundOf(now.doc, now.deck, b)], 1);
  }
  const [from, to] = ground.get() ?? ["", ""];
  const [marks, kept] = [marksOf(was.deck), marksOf(now.deck)];
  return wholeLook("the deck", [
    ...(reshaped ? [`${shapeName(now.deck)} slides (${shapeName(was.deck)} before)`] : []),
    ...inked("titles", titles.get()),
    ...inked("text", text.get()),
    ...(from !== to && to === "#FFFFFF" ? [`a ${white(to)} ground (${from} before)`] : []),
    ...(marks.length > 0 && kept.length === 0 ? [`nothing of what stood on every slide (${[...new Set(marks)].slice(0, 3).join(", ")})`] : []),
  ]);
}
