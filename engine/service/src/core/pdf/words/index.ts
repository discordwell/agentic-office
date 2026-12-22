// core/pdf/words: printed words of a page changed in its own content. A block's text as the page's file prints it,
// changed, says which letters go and which come; the show operators that draw them are written again with the new
// letters in the page's own font, the line laid out from the side that holds, and nothing else of the page touched.
import type { EngineDoc } from "@agentic-office/contracts";
import { fileLine, wordsOfLine } from "@agentic-office/contracts/pdf-view";
import type { ObjRef, Rect } from "@agentic-office/types";
import { newRef, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { pageTree, type PdfModel } from "../read/index.ts";
import { runsLeft } from "../read/spaces.ts";
import type { Attached } from "./attached.ts";
import { trimmed, wordEdits, type Edit } from "./diff.ts";
import { addLine, changedShows, unsaidMarks, type Edits } from "./edits.ts";
import { Faces } from "./faces.ts";
import { layLine, type LayRefusal } from "./lay.ts";
import { editsByLine, printedLines } from "./onlines.ts";
import { partedFrom, readPage, slanted, spaceOf, unseen, type LineChange, type Page } from "./page.ts";
import { byLook } from "./looks.ts";
import { boxesOf, plannedLetters, type PlannedLetter } from "./planned.ts";
import type { PrintedBlock } from "./printed.ts";
import { roomOf, sideOf } from "./side.ts";
import { pageWritten } from "./write.ts";

/** A line of a page's file changed: its page, from 1, which of its blocks it prints, from 0, and it as laid out and now. */
export interface AskedLine {
  readonly page: number;
  readonly block: number;
  readonly was: string;
  readonly now: string;
}
export type WordsRefusal =
  | LayRefusal
  /** The line's cells, or its heading's lines, are parted differently from the page's. */
  | { readonly why: "cells" }
  /** A word in letters of more than one size or height, and new letters that cannot be shared out among them. */
  | { readonly why: "looks" }
  /** Words written to the left, or that run at a slant. */
  | { readonly why: "leftward" }
  | { readonly why: "slant" }
  /** Letters no one sees, over a scan's picture of them. */
  | { readonly why: "scan" }
  /** A line, a colour or a link that goes with the words and would no longer fit them. */
  | { readonly why: "attached"; readonly kind: Attached["kind"] }
  /** The page's content does not draw these letters in a way ao reads. */
  | { readonly why: "unread" };

/** Words of a page changed: what they were, what they are, and where they stand. */
export interface ChangedWords {
  readonly was: string;
  readonly now: string;
  readonly narrow: number;
}
export type AskedAnswer =
  | {
      readonly asked: AskedLine;
      readonly done: readonly ChangedWords[];
      /** The block's text as it was and as it is to read. */
      readonly was: string;
      readonly now: string;
    }
  | { readonly asked: AskedLine; readonly refused: WordsRefusal };

/** A page changed: its number from 0, the boxes its drawing may differ in, and every letter it is to show. */
export interface TouchedPage {
  readonly index: number;
  readonly boxes: readonly Rect[];
  readonly letters: readonly PlannedLetter[];
}
export interface WordsChange {
  readonly answers: readonly AskedAnswer[];
  readonly changes: readonly ObjectChange[];
  readonly pages: readonly TouchedPage[];
}

/** The lines of a block with its edits laid out, or why they are not. */
function laidLines(p: Page, b: PrintedBlock, edits: readonly Edit[], faces: Faces): LineChange[] | WordsRefusal {
  const lines = printedLines(b, p.chars, p.glyphs);
  const byLine = editsByLine(b.text, edits, lines);
  if (byLine === null) return { why: "unread" };
  const out: LineChange[] = [];
  for (const [line, on] of byLine) {
    const l = p.page.lines[line.line];
    if (l === undefined || line.letters.some((x) => x.glyphs.length === 0)) return { why: "unread" };
    if (line.letters.some((x) => x.glyphs.some((g) => slanted(p, g)))) return { why: "slant" };
    if (line.letters.every((x) => x.glyphs.every((g) => unseen(g.show)))) return { why: "scan" };
    if (line.letters.some((x) => runsLeft(x.c.ch)) || on.some((e) => [...e.text].some(runsLeft))) return { why: "leftward" };
    const parts = on.map((e) => byLook(line.letters, e));
    if (parts.includes(null)) return { why: "looks" };
    const cell = b.cells.find((c) => c.includes(line.line)) ?? [line.line];
    const space = spaceOf(p, line.letters, l.dir);
    const laid = layLine(line.letters, parts.flatMap((e) => e ?? []), space, {
      faces,
      side: sideOf(p.lines, line.line, cell),
      room: roomOf(p.lines, line.line, { objects: p.objects, inTable: b.view.kind === "table" }),
    });
    if (laid === null) return { why: "unread" };
    if ("why" in laid) return laid;
    const apart = partedFrom(p, line, laid, space);
    if (apart !== null) return { why: "attached", kind: apart };
    out.push({ line, laid, space, dir: l.dir });
  }
  return out;
}

/** The words changed, whole, those that stand next to each other as one. */
function said(was: string, edits: readonly Edit[], narrow: number): ChangedWords[] {
  const runs: Edit[] = [];
  for (const e of edits) {
    const last = runs.at(-1);
    if (last !== undefined && e.from > last.to && was.slice(last.to, e.from).trim() === "")
      runs[runs.length - 1] = { from: last.from, to: e.to, text: `${last.text} ${e.text}` };
    else runs.push(e);
  }
  return runs.map((e) => ({ was: was.slice(e.from, e.to).trim(), now: e.text.trim(), narrow }));
}

function answerLine(p: Page, asked: AskedLine, faces: Faces, edits: Edits, all: LineChange[]): AskedAnswer {
  const b = p.blocks[asked.block] ?? null;
  if (b === null || fileLine(b.view) !== asked.was) return { asked, refused: { why: "unread" } };
  const now = wordsOfLine(b.view, asked.now);
  const words = wordEdits(b.text, now, b.parted);
  if (words === null) return { asked, refused: { why: "cells" } };
  const lines = laidLines(p, b, words.map((e) => trimmed(b.text, e)), faces);
  if ("why" in lines) return { asked, refused: lines };
  for (const l of lines) addLine(p, l, edits);
  all.push(...lines);
  const narrow = Math.min(1, ...lines.flatMap((l) => l.laid.words.map((w) => w.narrow)));
  return { asked, done: said(b.text, words, narrow), was: b.text, now };
}

/** The asked lines of a file's pages changed; `engine` reads the file as it is. */
export async function changeWords(
  doc: ObjectDoc,
  model: PdfModel,
  engine: EngineDoc,
  asks: readonly AskedLine[],
): Promise<WordsChange> {
  const nodes = pageTree(doc);
  const faces = new Faces(doc);
  const answers: AskedAnswer[] = [];
  const changes: ObjectChange[] = [];
  const fresh: ObjectChange[] = [];
  const pages: TouchedPage[] = [];
  const next = (value: PdfValue): ObjRef => {
    fresh.push({ ref: "new", value, why: "stamp" });
    return newRef(doc, fresh.length - 1);
  };
  for (const number of [...new Set(asks.map((a) => a.page))].sort((a, b) => a - b)) {
    const index = number - 1;
    const node = nodes[index];
    const p = node === undefined ? null : await readPage(doc, model, engine, node, index);
    if (p === null) continue;
    faces.learn(p.chars, p.glyphs);
    const edits: Edits = new Map();
    const lines: LineChange[] = [];
    for (const a of asks.filter((x) => x.page === number)) answers.push(answerLine(p, a, faces, edits, lines));
    const shows = changedShows(edits);
    if (shows.length === 0) continue;
    const { splices, under } = unsaidMarks(doc, p, shows);
    changes.push(pageWritten(doc, p.node, { shows, splices }, next));
    pages.push({ index, boxes: lines.flatMap((l) => boxesOf(p, l)), letters: plannedLetters(p, lines, under) });
  }
  return { answers, changes: [...changes, ...fresh], pages };
}
export { asPlanned, sameOutside } from "./shown.ts";
export type { PlannedLetter };
