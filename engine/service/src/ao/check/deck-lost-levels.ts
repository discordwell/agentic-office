// Points of a slide's list that lost their level (lost-levels.ts).
import { effectivePara, type DeckModel, type SlideModel } from "../../core/pml/index.ts";
import type { Both, Held } from "./deck-lost-looks.ts";
import { slideName } from "./deck-things.ts";
import { lessTyped, levelsSaid, lostLevelsIn, typedLevels, type Line } from "./lost-levels.ts";
import type { Finding } from "./things.ts";

interface Point extends Line {
  /** From 1. */
  readonly level: number;
  /** Whether a part of it is typed: a gap before its mark, or a mark of a second kind. */
  readonly typed: boolean;
}

/** A level that is typed counts for so much, in EMU: a quarter of an inch. */
const STEP = 228_600;

function pointsOf(deck: DeckModel, slide: SlideModel, { body, at }: Held): Point[] {
  const lines = body.paragraphs.map((para) => para.runs.map((r) => (r.kind === "text" ? r.text : " ")).join("")).map((t, k) => ({ t, k })).filter(({ t }) => /[\p{L}\p{N}]/u.test(t));
  const down = typedLevels(lines.map(({ t }) => t));
  return lines.map(({ t, k }, i) => {
    const by = down[i] ?? 0;
    return { words: lessTyped(t).replace(/\s+/gu, " ").trim(), level: (body.paragraphs[k]?.level ?? 1) + by, left: effectivePara(deck, slide, at, k).marL + by * STEP, typed: by > 0 };
  });
}

export function lostLevels(old: DeckModel, now: DeckModel, texts: readonly Both[]): Finding[] {
  return texts.flatMap((t): Finding[] => {
    if (!("piece" in t.now.at) || t.now.at.cell !== undefined) return [];
    const [was, is] = [pointsOf(old, t.from, t.was), pointsOf(now, t.slide, t.now)];
    const levelOf = (k: number): number => was[k]?.level ?? 1;
    const lost = lostLevelsIn(was, is).filter((l) => (is[l.now]?.level ?? 1) < levelOf(l.was));
    const levels = new Set(lost.map((l) => levelOf(l.was) - 1));
    return levelsSaid(lost, String(now.slides.indexOf(t.slide)), slideName(now, t.slide), `python-pptx: paragraph.level${levels.size === 1 ? ` = ${[...levels].join("")}` : ""}`, lost.every((l) => was[l.was]?.typed === true));
  });
}
