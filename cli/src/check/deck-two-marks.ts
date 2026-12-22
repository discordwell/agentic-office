// Lines of a slide with two marks before their words, the bullet their box draws and a number or a bullet typed behind it:
// "• 1. It goes where people want to go". Numbers are told where they count, 1. 2. 3., and not "1. Quartal", "2. Quartal",
// which are words.
import { bodyWords, type Finding } from "@agentic-office/service/ao/check";
import { effectivePara, type DeckModel, type PieceModel, type SlideModel, type TextBody } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { quoted, saidOnce, type Spot } from "./said-once.ts";

const NUMBER = /^(\d{1,2})[.)]\s+(\S+)/u;
const DOT = /^[•●▪◦‣■□]\s*\S/u;
const DASH = /^[-–—*]\s+\p{L}/u;

interface Line {
  readonly words: string;
  /** The deck draws a bullet or a number before it. */
  readonly marked: "bullet" | "number" | null;
}

function linesOf(deck: DeckModel, s: SlideModel, path: readonly number[], body: TextBody): Line[] {
  return body.paragraphs.flatMap((p, n): Line[] => {
    const words = bodyWords({ ...body, paragraphs: [p] });
    if (words === "") return [];
    const { bullet } = effectivePara(deck, s, { piece: path }, n);
    return [{ words, marked: bullet === null || bullet.kind === "none" ? null : bullet.kind === "auto" ? "number" : "bullet" }];
  });
}

/** The typed marks behind drawn ones: numbers that count up from 1, bullets, or dashes on two lines or more. */
function typedIn(lines: readonly Line[]): readonly Line[] {
  const drawn = lines.filter((l) => l.marked !== null);
  const counted = drawn.filter((l) => NUMBER.test(l.words));
  const [nos, next] = [counted.map((l) => Number(NUMBER.exec(l.words)?.[1])), counted.map((l) => NUMBER.exec(l.words)?.[2] ?? "")];
  const counts = nos.length > 1 && nos.every((n, i) => n === i + 1) && new Set(next).size > 1 && next.every((w) => !/^\p{Ll}/u.test(w));
  if (counts) return counted;
  const dots = drawn.filter((l) => DOT.test(l.words));
  if (dots.length > 0) return dots;
  const dashes = drawn.filter((l) => DASH.test(l.words));
  return dashes.length > 1 ? dashes : [];
}

const textsOn = (ps: readonly PieceModel[], path: readonly number[] = []): (readonly [readonly number[], TextBody])[] =>
  ps.flatMap((p, i) => [...(p.text === null || p.hidden ? [] : [[[...path, i], p.text] as const]), ...textsOn(p.children, [...path, i])]);

interface Marked extends Spot {
  readonly line: Line;
}

const twoMarksIn = (deck: DeckModel): Marked[] =>
  deck.slides.flatMap((s, i) =>
    textsOn(s.pieces).flatMap(([path, body]) => typedIn(linesOf(deck, s, path, body)).map((line) => ({ key: `marks two ${line.words}`, slide: i + 1, line }))),
  );

export const twoMarks = (at: DeckLook): Finding[] =>
  saidOnce(at, ({ deck }) => twoMarksIn(deck), (all, { line }) => {
    const [number, own] = [NUMBER.test(line.words), line.marked ?? "bullet"];
    return {
      seen: `${all.length === 1 ? "a line has" : `${all.length} lines have`} two marks before the words, the ${own} the box draws and a ${number ? "number" : "bullet"} typed behind it: ${quoted(`${own === "number" ? "1." : "•"} ${line.words}`)}`,
      fix: number ? "Take the typed numbers out and let the list number its lines, or take its bullets off" : "Take the typed one out",
      rank: 2,
    };
  });
