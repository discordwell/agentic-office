// The line a shape is drawn with, as its own line shows it where nothing else of the shape is seen: `outline 3 pt accent2`
// on a line or an arrow, and on a shape with no words and no fill. PowerPoint calls both a shape outline. A save sets it
// on any shape, its dashes and arrowheads kept, and `no outline` takes it off (cli/src/deck/diff-outline.ts).
import type { ColorContext, PieceModel } from "../../core/pml/index.ts";
import { sideOf } from "./cell-lines.ts";

const OUTLINE = /^outline (\d+(?:\.\d+)?) pt (\S+)$/u;
const NO_OUTLINE = "no outline";
export const isOutline = (fact: string): boolean => fact === NO_OUTLINE || /^outline \S/u.test(fact);

/** What an outline's fact sets, its colour as typed; null for one in no form a save writes. */
export function outlineAsked(fact: string): { readonly pt: number; readonly color: string } | "none" | null {
  if (fact === NO_OUTLINE) return "none";
  const m = OUTLINE.exec(fact);
  return m === null ? null : { pt: Number(m[1]), color: m[2] ?? "" };
}

const hasWords = (p: PieceModel): boolean =>
  p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "text" && r.text.trim() !== "")) === true;

/** The fact of a shape seen by its line alone; none where the file leaves the line to the shape's style. */
export function outlineFact(p: PieceModel, xml: (part: string) => string, ctx: ColorContext | null): string[] {
  const bare = p.kind === "connector" || (p.kind === "shape" && p.fill === "none" && !hasWords(p));
  if (ctx === null || !bare || !p.outline) return [];
  const el = xml(p.src.part).slice(p.src.from, p.src.to);
  const own = /<(?:\w+:)?spPr\b[\s\S]*?<\/(?:\w+:)?spPr>/u.exec(el)?.[0] ?? "";
  const line = sideOf(own, "ln", ctx);
  return line === null || line === "none" ? [] : [`outline ${line}`];
}
