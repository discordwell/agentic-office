// Whether a piece of a slide, moved by so much, stands on no other further than it does now.
import type { Box, Emu } from "@agentic-office/types";
import { layoutBody, packMetrics } from "@agentic-office/service/core/fit";
import type { DrawnDeck } from "../drawn.ts";
import { inkOf, wordsIn } from "../onto-nothing.ts";
import { type Slide } from "./drawn-slide.ts";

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
