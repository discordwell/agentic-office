// Whether a piece of a slide, moved by so much, stands on no other further than it does now.
import type { Box, Emu } from "@agentic-office/types";
import { intersect, isBackground, layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "@agentic-office/deck/drawn";
import { inkOf, wordsIn } from "@agentic-office/deck/onto-nothing";
import { leaves, type Slide } from "./drawn-slide.ts";

/** Pieces that meet by less than this, 0.03 in, are not seen to. */
const TOUCH = 27_432;

/** How far two boxes stand on each other, the shorter way. */
const shared = (a: Box, b: Box): number => {
  const i = intersect(a, b);
  return i === null ? 0 : Math.min(i.w, i.h);
};
const meet = (a: Box, b: Box): boolean => shared(a, b) > TOUCH;
const holds = (a: Box, b: Box): boolean => b.x >= a.x && b.y >= a.y && b.x + b.w <= a.x + a.w && b.y + b.h <= a.y + a.h;

/**
 * Whether the words of a text box that draws nothing else run past it and stay clear of all: a viewer sees no box, so
 * nothing is wrong there. A piece that holds the whole box, as a lane does, holds the words as well.
 */
export function runsUnseen(d: DrawnDeck, s: Slide, own: string): boolean {
  const path = s.at.get(own);
  const [p, , extent] = s.fit.all.find(([, at]) => at === path) ?? [];
  const words = extent?.text;
  if (p === undefined || extent === undefined || words == null || p.kind !== "text" || p.placeholder !== null || extent.opaque || (extent.ink !== null && extent.ink !== extent.extent)) return false;
  const { cx, cy } = d.deck.size;
  const others = leaves(s.fit, []).filter((o) => o.model !== p && o.model.kind !== "connector" && !isBackground(o.extent, { cx, cy }));
  return holds({ x: 0 as Emu, y: 0 as Emu, w: cx, h: cy }, words) && others.every(({ extent: { extent: o } }) => o === null || !meet(words, o) || holds(o, words));
}

/** A line this share too long for its box may stand in it: PowerPoint sets some pairs of letters closer, as T before a, and the fit does not. */
const KERNED = 0.02;
/** From so many letters on, such pairs save no more than this: 99 in 100 lines of 41 to 100 letters, in Calibri, Arial and Cambria alike. */
const LONG = { letters: 60, saves: 0.01 };
/** How many letters go on one line of a box this wide, by the width that its lines take. */
const lettersIn = (w: number, words: string, lines: readonly Box[]): number => (w * words.length) / Math.max(1, lines.reduce((sum, l) => sum + l.w, 0));

/** Whether a piece's words run past their box for a line that breaks by a hair, or the piece is a line, which has no box. */
export function runsPerhaps(d: DrawnDeck, s: Slide, own: string): boolean {
  const path = s.at.get(own);
  const [p, , extent] = s.fit.all.find(([, at]) => at === path) ?? [];
  if (p === undefined || path === undefined || p.text === null) return false;
  if (p.geometry === "line") return true;
  const { box } = p;
  const saves = lettersIn(box.w, wordsIn(p), extent?.words ?? []) < LONG.letters ? KERNED : LONG.saves;
  const laid = layoutBody(p.text, { ...box, w: Math.round(box.w * (1 + saves)) as Emu }, d.deck, s.fit.slide, { piece: path }, packMetrics());
  const [line, second] = laid.words;
  if (laid.status !== "overflows") return true;
  if (line === undefined || second !== undefined) return false;
  const letters = inkOf(line, wordsIn(p));
  return letters.y >= 0 && letters.y + letters.h <= box.h;
}

/**
 * Whether what a piece draws, or a part of it, stands on the slide in another box, and on none of the others there
 * further than it does now, but for one it stands on already that then holds it whole, as a panel does.
 */
export function roomFor({ cx, cy }: DrawnDeck["deck"]["size"], fit: Slide["fit"], path: readonly number[]): (from: Box, to: Box) => boolean {
  const ours = leaves(fit, path);
  const others = leaves(fit, []).filter((o) => !ours.some((q) => q.model === o.model) && !isBackground(o.extent, { cx, cy }));
  return (from, to) =>
    to.x >= 0 && to.y >= 0 && to.x + to.w <= cx && to.y + to.h <= cy && others.every(({ extent: { extent: o } }) => o === null || shared(to, o) <= shared(from, o) + TOUCH || (meet(from, o) && holds(o, to)));
}

/** Whether a piece moved by so much stands on the slide, and on no other further than it does now. */
export function landsClear(d: DrawnDeck, s: Slide, own: string, by: { readonly x: number; readonly y: number }): boolean {
  const path = s.at.get(own);
  if (path === undefined) return true;
  const has = roomFor(d.deck.size, s.fit, path);
  return leaves(s.fit, path).every(({ extent: { extent } }) => extent === null || has(extent, { ...extent, x: (extent.x + by.x) as Emu, y: (extent.y + by.y) as Emu }));
}
