// The census's place classes and shape classes (the bench's code). A layout's placeholder declares a place, its box;
// when at least K1 slides of the layout put that placeholder in one box, every edge within K3, that box is the habit.
// Free shapes with equal geometry, fill, line and text look on at least K5 slides form a shape class, named from
// their common name stem.
import type { DeckRead, PieceRead } from "../reader/index.ts";
import { effectiveBox, layoutOf, type GBox } from "../inherit/index.ts";
import { walkPieces } from "./keys.ts";
import { K1, K2, K3, K5, K6 } from "./thresholds.ts";
import { lookOf } from "./units.ts";

export interface CensusPlace {
  readonly master: string | null;
  readonly layout: string;
  /** The placeholder as `type:idx`, obj and body counted as one. */
  readonly placeholder: string;
  readonly box: GBox | null;
  readonly source: "declared" | "habit";
  readonly slides: number;
}
export interface CensusShapeClass {
  readonly name: string;
  readonly look: string;
  readonly slides: number;
}

const near = (a: GBox, b: GBox): boolean =>
  [a.x - b.x, a.y - b.y, a.x + a.w - b.x - b.w, a.y + a.h - b.y - b.h].every(
    (d) => Math.abs(d) <= K3,
  );
const phKey = (p: PieceRead): string =>
  `${p.placeholder?.type === "obj" ? "body" : (p.placeholder?.type ?? "")}:${p.placeholder?.idx ?? 0}`;

const PLACED: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle", "body", "obj"]);

/**
 * Whether a placeholder has a place, as the core's pieces/places.ts decides it: one that holds text, or a table. A
 * picture or chart keeps its own frame in its placeholder, so its box never votes or departs.
 */
export const hasPlace = (p: PieceRead): boolean =>
  p.placeholder !== null &&
  (p.kind === "table" || (p.kind === "text" && PLACED.has(p.placeholder.type)));

export function placeClasses(deck: DeckRead): CensusPlace[] {
  const seen = new Map<
    string,
    {
      master: string | null;
      layout: string;
      placeholder: string;
      declared: GBox | null;
      boxes: GBox[];
    }
  >();
  deck.slides.forEach((slide) => {
    const layout = layoutOf(deck, slide);
    if (layout === null) return;
    slide.pieces.forEach((piece, i) => {
      if (!hasPlace(piece)) return;
      const key = `${slide.master ?? ""}|${layout.name}|${phKey(piece)}`;
      const hit = seen.get(key) ?? {
        master: slide.master,
        layout: layout.name,
        placeholder: phKey(piece),
        declared: effectiveBox(deck, { ...slide, pieces: [{ ...piece, xfrm: null }] }, [0]).box,
        boxes: [],
      };
      const box = effectiveBox(deck, slide, [i]).box;
      if (box !== null) hit.boxes.push(box);
      seen.set(key, hit);
    });
  });
  return [...seen.values()].map((c) => {
    const top = c.boxes
      .map((b) => ({ b, n: c.boxes.filter((o) => near(o, b)).length }))
      .sort((x, y) => y.n - x.n)[0];
    const habit =
      deck.slides.length > K6 &&
      top !== undefined &&
      c.boxes.length >= K1 &&
      top.n >= K2 * c.boxes.length;
    const box = habit ? top.b : c.declared;
    return {
      master: c.master,
      layout: c.layout,
      placeholder: c.placeholder,
      box,
      source: habit && (c.declared === null || !near(top.b, c.declared)) ? "habit" : "declared",
      slides: c.boxes.length,
    };
  });
}

const stem = (name: string): string => name.replace(/[\s\d]+$/, "");

export function shapeClasses(deck: DeckRead): CensusShapeClass[] {
  const groups = new Map<string, { names: string[]; slides: Set<number> }>();
  deck.slides.forEach((slide, s) => {
    for (const { path, piece } of walkPieces(slide.pieces)) {
      if (piece.kind !== "shape" || piece.placeholder !== null) continue;
      const text = piece.text?.paragraphs.findIndex((p) => p.runs.length > 0) ?? -1;
      const run = text < 0 ? null : lookOf(deck, slide, { piece: path }, text, 0);
      const look = JSON.stringify([
        piece.geometry,
        piece.fill ?? null,
        piece.line ?? null,
        piece.style,
        run,
      ]);
      const hit = groups.get(look) ?? { names: [], slides: new Set<number>() };
      hit.names.push(piece.name);
      hit.slides.add(s);
      groups.set(look, hit);
    }
  });
  let n = 0;
  return [...groups]
    .filter(([, g]) => g.slides.size >= K5)
    .map(([look, g]) => {
      const stems = new Set(g.names.map(stem));
      const name =
        stems.size === 1 && [...stems][0] !== "" ? ([...stems][0] ?? "") : `shape ${++n}`;
      return { name, look, slides: g.slides.size };
    });
}
