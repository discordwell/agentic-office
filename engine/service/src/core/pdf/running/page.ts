// One page's running lines as a save changes them: those it prints written again with their numbers now, in place where
// its own font holds the new figures, and those it is given drawn where the page beside it has them.
import type { EngineDoc } from "@agentic-office/contracts";
import { fileLine } from "@agentic-office/contracts/pdf-view";
import type { Rect } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { Fonts } from "../print/choose.ts";
import type { NewLine, Ran } from "../print/index.ts";
import type { DrawnLine } from "../print/write.ts";
import type { PdfModel, TextBlock } from "../read/index.ts";
import type { AskedAnswer, AskedLine } from "../words/index.ts";
import type { Page } from "../words/page.ts";
import type { Splice } from "../words/write.ts";
import { isStamp } from "./lines.ts";
import type { RunPage, RunText } from "./plan.ts";
import { fitsOn, setRun, takenOut, type RunRefusal } from "./put.ts";
import type { TypedRuns } from "./typed.ts";

export interface RunAnswer {
  /** From 1. */
  readonly page: number;
  /** A line the page was given, or one it had whose numbers changed. */
  readonly given: boolean;
  readonly was: string;
  readonly now: string;
  readonly refused: RunRefusal | null;
}
export interface RunDone {
  readonly answers: RunAnswer[];
  readonly drawn: DrawnLine[];
  readonly splices: Splice[];
  /** The page's characters that go, and the boxes they stood in. */
  readonly gone: Set<number>;
  readonly boxes: Rect[];
}

export interface On {
  readonly doc: ObjectDoc;
  readonly model: PdfModel;
  readonly engine: EngineDoc;
  readonly p: Page;
  readonly index: number;
  readonly fonts: Fonts;
  /** Writes a line of the page's file again in the page's own content. */
  readonly change: (asked: AskedLine) => AskedAnswer;
  /** Another page of the file as it is, by its place from 0. */
  readonly pageOf: (index: number) => Promise<Page | null>;
}

/** `line` with its figures those of `now`, one for one. */
function figuresOf(line: string, now: string): string {
  const figures = now.match(/\d+/gu) ?? [];
  let k = 0;
  return line.replace(/\d+/gu, (d) => figures[k++] ?? d);
}

/** A block's running line in its place, in its own letters; where they lack a figure it goes, to be drawn anew. */
function blockAgain(o: On, b: TextBlock, t: RunText): "in place" | "gone" | "unread" {
  const block = o.p.blocks.findIndex((x) => x?.view.anchor === b.anchor);
  const view = o.p.blocks[block]?.view;
  if (view === undefined) return "unread";
  const was = fileLine(view);
  const asked = { page: o.index + 1, block, was, now: figuresOf(was, t.texts.join(" ")) };
  const a = o.change(asked);
  if (!("refused" in a)) return "in place";
  return "refused" in o.change({ ...asked, now: "" }) ? "unread" : "gone";
}

function again(o: On, t: RunText, d: RunDone): RunRefusal | null {
  const { of } = t.line;
  if (!isStamp(of)) {
    const how = blockAgain(o, of, t);
    if (how !== "gone") return how === "unread" ? how : null;
  }
  const lines = setRun(o.doc, o.p.page, o.p, t, o.fonts);
  if (lines === "letters") return lines;
  if (isStamp(of)) {
    const out = takenOut(o.doc, o.p, of);
    if (out === null) return "unread";
    d.splices.push(out.splice);
    for (const i of out.chars) d.gone.add(i);
    d.boxes.push(of.rect);
  }
  d.drawn.push(...lines);
  return null;
}

async function give(o: On, t: RunText, d: RunDone): Promise<RunRefusal | null> {
  const lines = setRun(o.doc, o.p.page, await o.pageOf(t.from), t, o.fonts);
  if (lines === "letters") return lines;
  for (const line of lines) if (!(await fitsOn(o.engine, o.model, o.p, o.index, line))) return "taken";
  d.drawn.push(...lines);
  return null;
}

/** The page's new lines that run on other pages, each printed as it runs there; and the others. */
export async function typedOn(o: On, fresh: readonly NewLine[], typed: TypedRuns, d: RunDone): Promise<{ readonly ran: readonly Ran[]; readonly rest: readonly NewLine[] }> {
  const [ran, rest]: [Ran[], NewLine[]] = [[], []];
  for (const line of fresh) {
    const t = typed.of(line, o.p.page);
    if (t === null) rest.push(line);
    else if ("there" in t) ran.push({ line, runs: { there: true, row: null, text: t.there } });
    else if ((await give(o, t, d)) === null) ran.push({ line, runs: { there: false, row: t.line.row, text: line.text } });
    else rest.push(line);
  }
  return { ran, rest };
}

export async function runOn(o: On, run: RunPage): Promise<RunDone> {
  const d: RunDone = { answers: [], drawn: [], splices: [], gone: new Set(), boxes: [] };
  const said = (t: RunText, given: boolean, refused: RunRefusal | null): void => {
    d.answers.push({ page: run.page, given, was: t.line.parts.map((p) => p.text).join(" "), now: t.texts.join(" "), refused });
  };
  for (const t of run.recounted) said(t, false, again(o, t, d));
  for (const t of run.given) said(t, true, await give(o, t, d));
  return d;
}
