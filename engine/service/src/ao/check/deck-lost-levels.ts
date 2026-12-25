// Points of a slide's list that lost their level (lost-levels.ts).
import { effectivePara, type DeckModel, type SlideModel } from "../../core/pml/index.ts";
import type { Both, Held } from "./deck-lost-looks.ts";
import { slideName } from "./deck-things.ts";
import { levelsSaid, lostLevelsIn, type Line } from "./lost-levels.ts";
import type { Finding } from "./things.ts";

interface Point extends Line {
  /** From 1. */
  readonly level: number;
}

const pointsOf = (deck: DeckModel, slide: SlideModel, { body, at }: Held): Point[] =>
  body.paragraphs.flatMap((para, k): Point[] => {
    const words = para.runs.map((r) => (r.kind === "text" ? r.text : " ")).join("").replace(/\s+/gu, " ").trim();
    return /[\p{L}\p{N}]/u.test(words) ? [{ words, level: para.level, left: effectivePara(deck, slide, at, k).marL }] : [];
  });

export function lostLevels(old: DeckModel, now: DeckModel, texts: readonly Both[]): Finding[] {
  return texts.flatMap((t): Finding[] => {
    if (!("piece" in t.now.at) || t.now.at.cell !== undefined) return [];
    const [was, is] = [pointsOf(old, t.from, t.was), pointsOf(now, t.slide, t.now)];
    const levelOf = (k: number): number => was[k]?.level ?? 1;
    const lost = lostLevelsIn(was, is).filter((l) => (is[l.now]?.level ?? 1) < levelOf(l.was));
    const levels = new Set(lost.map((l) => levelOf(l.was) - 1));
    return levelsSaid(lost, String(now.slides.indexOf(t.slide)), slideName(now, t.slide), `python-pptx: paragraph.level${levels.size === 1 ? ` = ${[...levels].join("")}` : ""}`);
  });
}
