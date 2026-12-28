// core/pdf/words: printed words of a page changed in its own content. A block's text as the page's file prints it,
// changed, says which letters go and which come; the show operators that draw them are written again with the new
// letters in the page's own font, the line laid out from the side that holds, and nothing else of the page touched.
import type { EngineDoc } from "@agentic-office/contracts";
import { fileLine, wordsOfLine } from "@agentic-office/contracts/pdf-view";
import type { ObjRef, Rect } from "@agentic-office/types";
import { unzlibSync } from "fflate";
import { dictOf, newRef, pdfDict, pdfNum, withKey, type ObjectChange, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { numbersIn } from "../print/aim.ts";
import { Going } from "../print/annots.ts";
import { Fonts } from "../print/choose.ts";
import { boxesOfLine, lettersOfLine, Printer, type NewAnswer, type NewLine } from "../print/index.ts";
import { movedSplices } from "../print/shift.ts";
import type { MachineFonts } from "../print/shelf.ts";
import { Tags } from "../print/tags.ts";
import { pageWith } from "../print/write.ts";
import { catalogOf, pageTree, type PdfModel } from "../read/index.ts";
import { textAt } from "../read/values.ts";
import { runOn, typedOn, type RunAnswer } from "../running/page.ts";
import type { RunPage } from "../running/plan.ts";
import { TypedRuns } from "../running/typed.ts";
import { runsLeft } from "../../styles/direction.ts";
import type { Attached } from "./attached.ts";
import { joinedWords, trimmed, wordEdits, type Edit } from "./diff.ts";
import { addLine, changedShows, unsaidMarks, type Edits } from "./edits.ts";
import { Faces } from "./faces.ts";
import { layLine, type LayRefusal } from "./lay.ts";
import { editsByLine, printedLines } from "./onlines.ts";
import { partedFrom, readPage, slanted, spaceOf, unseen, type LineChange, type Move, type Page } from "./page.ts";
import { entryMade, rowsPutIn, rowsTakenOut } from "./rows.ts";
import { byLook } from "./looks.ts";
import { Lacking, standIns, standsIn, type StandIn } from "./stand-in.ts";
import { boxesOf, nowOf, plannedLetters, type PlannedLetter } from "./planned.ts";
import type { PrintedBlock } from "./printed.ts";
import { roomOf, sideOf } from "./side.ts";
import { spokenOut } from "./spoken.ts";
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
      /** The new words that stand in another face than the line's own, whose part in the file lacks letters of them. */
      readonly standIns: readonly StandIn[];
      /** The rows put into the line, a table's or a heading's, which go on the page as new lines. */
      readonly rows: readonly NewLine[];
    }
  | { readonly asked: AskedLine; readonly refused: WordsRefusal };

/** A page changed: its number from 0, the boxes its drawing may differ in, and every letter it is to show. */
export interface TouchedPage {
  readonly index: number;
  readonly boxes: readonly Rect[];
  readonly letters: readonly PlannedLetter[];
  /** The parts of the page moved down for its new lines. */
  readonly moves: readonly Move[];
  /** Only the figures of its running lines changed, as on the file's other pages. */
  readonly recounted: boolean;
}
export interface WordsChange {
  readonly answers: readonly AskedAnswer[];
  readonly printed: readonly NewAnswer[];
  readonly run: readonly RunAnswer[];
  readonly changes: readonly ObjectChange[];
  readonly pages: readonly TouchedPage[];
}

/** What lines are set with: the fonts of the file, those at hand beside them, and the language it is in. */
interface Setting {
  readonly doc: ObjectDoc;
  readonly faces: Faces;
  readonly fonts: Fonts;
  readonly lang: string | null;
}

/** The lines of a block with its edits laid out, or why they are not; a word with a letter in `lacking` in another font. */
function laidLines(p: Page, b: PrintedBlock, edits: readonly Edit[], s: Setting, lacking: Lacking, gone: boolean): LineChange[] | WordsRefusal {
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
      faces: s.faces,
      stand: standsIn(s.doc, p, line.line, { fonts: s.fonts, lacking, lang: s.lang }),
      side: sideOf(p.lines, line.line, cell),
      room: roomOf(p.lines, line.line, { objects: p.objects, inTable: b.view.kind === "table" }),
    });
    if (laid === null) return { why: "unread" };
    if ("why" in laid) return laid;
    // A link goes with a line that is taken out.
    const apart = partedFrom(gone ? { ...p, links: [] } : p, line, laid, space);
    if (apart !== null) return { why: "attached", kind: apart };
    out.push({ line, laid, space, dir: l.dir });
  }
  return out;
}

/** The words of a block laid out, all of which go where `gone`: each less the letters that stay, or whole where a letter of it takes another font. */
function laidWords(p: Page, b: PrintedBlock, words: readonly Edit[], s: Setting, gone: boolean): { readonly lines: LineChange[]; readonly standIns: readonly StandIn[] } | WordsRefusal {
  const lacking = new Lacking();
  for (;;) {
    const lines = laidLines(p, b, words.map((e) => lacking.whole(e, (x) => trimmed(b.text, x))), s, lacking, gone);
    if (!("why" in lines)) return { lines, standIns: lines.flatMap((l) => standIns(l, (text) => [...new Set([...text])].filter((ch) => lacking.in(ch)))) };
    if (lines.why !== "letters" || !lacking.learn(lines.missing)) return lines;
  }
}

const NULL: PdfValue = { t: "null", v: null };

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

function answerLine(p: Page, asked: AskedLine, s: Setting, edits: Edits, all: LineChange[]): AskedAnswer {
  const b = p.blocks[asked.block] ?? null;
  if (b === null || fileLine(b.view) !== asked.was) return { asked, refused: { why: "unread" } };
  const typed = wordsOfLine(b.view, asked.now);
  const entry = entryMade(p, b, asked, typed);
  if (entry !== null) return { asked, done: [], was: b.text, now: b.text, standIns: [], rows: [entry] };
  const gone = typed.trim() === "";
  const more = gone ? null : rowsPutIn(b, asked, typed);
  const now = more?.own ?? typed;
  const words = gone ? [{ from: 0, to: b.text.length, text: "" }] : (rowsTakenOut(b, typed) ?? wordEdits(b.text, now, b.parted));
  if (words === null) return { asked, refused: { why: "cells" } };
  const laid = laidWords(p, b, words, s, gone);
  if ("why" in laid) return { asked, refused: laid };
  const { lines } = laid;
  for (const l of lines) addLine(p, l, edits);
  all.push(...lines);
  const narrow = Math.min(1, ...lines.flatMap((l) => l.laid.words.map((w) => w.narrow)));
  return { asked, done: said(b.text, words, narrow), was: b.text, now, standIns: laid.standIns, rows: more?.fresh ?? [] };
}

/** The new objects of a change: each numbered as it is made, or held first and filled in once its value is known. */
class NewObjects {
  readonly changes: ObjectChange[] = [];
  private readonly doc: ObjectDoc;
  constructor(doc: ObjectDoc) {
    this.doc = doc;
  }
  readonly next = (value: PdfValue): ObjRef => {
    this.changes.push({ ref: "new", value, why: "stamp" });
    return newRef(this.doc, this.changes.length - 1);
  };
  readonly hold = (): { ref: ObjRef; fill: (value: PdfValue) => void } => {
    const k = this.changes.length;
    const ref = this.next(NULL);
    return { ref, fill: (value) => (this.changes[k] = { ref: "new", value, why: "stamp" }) };
  };
  /** A stream's dictionary and bytes, one of the file's or a new one. */
  readonly streamOf = (v: PdfValue): { dict: ReadonlyMap<string, PdfValue>; data: Uint8Array } => {
    const ref = v.t === "ref" ? v.v : null;
    const fresh = this.changes.find((_, k) => newRef(this.doc, k) === ref)?.value;
    const old = ref === null ? null : this.doc.get(ref);
    const data = ref === null || fresh !== undefined ? null : this.doc.decoded(ref);
    return {
      dict: dictOf(fresh ?? old) ?? new Map(),
      data: fresh?.t === "stream" ? unzlibSync(fresh.v.raw) : data instanceof Uint8Array ? data : new Uint8Array(),
    };
  };
}

/** `read` with the last few pages it read kept, as a page's running lines are drawn like those of the one beside it. */
function onceRead(read: (at: number) => Promise<Page | null>): (at: number) => Promise<Page | null> {
  const kept = new Map<number, Promise<Page | null>>();
  return (at) => {
    const p = kept.get(at) ?? read(at);
    kept.delete(at);
    kept.set(at, p);
    for (const old of [...kept.keys()].slice(0, -3)) kept.delete(old);
    return p;
  };
}

/** Two lists of changes as one: where both write an object, the first list's, without what the second takes out of it. */
function apart(first: readonly ObjectChange[], second: readonly ObjectChange[]): ObjectChange[] {
  const had = new Map(first.map((c) => [c.ref, c] as const));
  const both = new Set(second.filter((c) => had.has(c.ref)).map((c) => c.ref));
  const less = (c: ObjectChange): ObjectChange => {
    const d = both.has(c.ref) ? dictOf(c.value) : null;
    return d === null ? c : { ...c, value: pdfDict([...d].filter(([k]) => k !== "ActualText")) };
  };
  return [...first.map(less), ...second.filter((c) => !both.has(c.ref))];
}

/** What a file's pages are asked to print: lines of theirs changed, lines that are new, and what runs in their margins. */
export interface Asked {
  readonly changed: readonly AskedLine[];
  readonly fresh: readonly NewLine[];
  readonly running?: readonly RunPage[];
  /** Nothing the pages print is to be moved for a new line. */
  readonly still?: boolean;
  /** The lines are those of the page as it prints them, with the words beside the fields of its form among them. */
  readonly plain?: boolean;
}

/** The asked lines of a file's pages changed or put in; `engine` reads the file as it is. */
export async function changeWords(
  doc: ObjectDoc,
  model: PdfModel,
  engine: EngineDoc,
  asks: Asked,
  machine: MachineFonts,
): Promise<WordsChange> {
  const nodes = pageTree(doc);
  const faces = new Faces(doc);
  const news = new NewObjects(doc);
  const fonts = new Fonts(doc, faces, machine, model.meta.pdfa !== null, news);
  const setting = { doc, faces, fonts, lang: textAt(doc, catalogOf(doc), "Lang") };
  const tags = Tags.of(doc, model, nodes, news);
  const going = new Going(doc, model, nodes, news);
  const pageOf = onceRead(async (at) => {
    const node = nodes[at];
    const p = node === undefined ? null : await readPage(doc, model, engine, node, at, asks.plain === true);
    if (p !== null) faces.learn(p.chars, p.glyphs);
    return p;
  });
  const typed = new TypedRuns(model);
  const running = new Map((asks.running ?? []).map((r) => [r.page, r]));
  const [answers, printed, run]: [AskedAnswer[], NewAnswer[], RunAnswer[]] = [[], [], []];
  const [changes, pages]: [ObjectChange[], TouchedPage[]] = [[], []];
  const gone = new Map<ObjRef, readonly { readonly line: string; readonly words: readonly string[] }[]>();
  const numbers = new Set([...asks.changed.map((a) => a.page), ...asks.fresh.map((a) => a.page), ...running.keys()]);
  for (const number of [...numbers].sort((a, b) => a - b)) {
    const index = number - 1;
    const p = await pageOf(index);
    if (p === null) continue;
    const edits: Edits = new Map();
    const lines: LineChange[] = [];
    const change = (a: AskedLine): AskedAnswer => answerLine(p, a, setting, edits, lines);
    const own = asks.changed.filter((x) => x.page === number).map(change);
    answers.push(...own);
    const rows = own.flatMap((a) => ("done" in a ? a.rows : []));
    const ask = running.get(number) ?? { page: number, recounted: [], given: [] };
    const on = { doc, model, engine, p, index, fonts, change, pageOf };
    const runs = await runOn(on, ask);
    run.push(...runs.answers);
    const { ran, rest } = await typedOn(on, asks.fresh.filter((x) => x.page === number), typed, runs);
    printed.push(...ran);
    const fresh = [...rows, ...rest];
    const printer = new Printer(doc, model, p, fonts, { fresh, changed: [...lines.flatMap((l) => nowOf(p, l)), ...runs.drawn.flatMap(boxesOfLine)], still: asks.still === true });
    const put = fresh.map((l) => printer.print(l));
    const reworded = own.flatMap((a) => ("done" in a && a.done.length > 0 ? [a] : []));
    for (const a of reworded) going.retitle(a.was, a.now, p.node.ref);
    gone.set(p.node.ref, reworded.map((a) => ({ line: a.was, words: a.done.map((w) => w.was).filter((w) => w !== "") })));
    const shows = changedShows(edits);
    const now = printer.page;
    const out = own.flatMap((a) => ("done" in a && a.now.trim() === "" ? (p.blocks[a.asked.block]?.cells.flat() ?? []) : [])).flatMap((l) => p.page.lines[l]?.rect ?? []);
    const annots = going.annotsOf(now, printer.printed, numbersIn(own.flatMap((a) => ("done" in a ? [a.now] : []))), out);
    printed.push(...put.map((a) => ("refused" in a ? a : { ...(printer.printed.find((d) => d.line === a.line) ?? a), goes: going.with.get(a.line) ?? null })));
    const drawn = [...printer.drawn(tags?.marksOf(now, index, printer.printed, going.links) ?? new Map()), ...runs.drawn];
    const [marked, mended] = [annots !== null, printer.printed.some((d) => going.with.get(d.line)?.bookmark === true)];
    if (shows.length + drawn.length === 0 && !marked && !mended) continue;
    const { splices, under } = unsaidMarks(doc, p, shows);
    // First where bytes go in, then where some are written again: they can start at one place.
    const cuts = [...movedSplices(doc, now), ...splices, ...runs.splices];
    let page: PdfValue = shows.length + cuts.length === 0 ? pdfDict(p.node.dict) : pageWritten(doc, p.node, { shows, splices: cuts }, news.next);
    if (drawn.length > 0) page = pageWith(doc, p.page, page, dictOf(page)?.get("Resources") ?? p.node.resources, drawn, news);
    if (annots !== null) page = withKey(page, "Annots", annots);
    if (printer.printed.length > 0 && tags !== null) page = withKey(page, "StructParents", pdfNum(tags.keyOf(p.node)));
    changes.push({ ref: p.node.ref, value: page, why: "stamp" });
    pages.push({
      index,
      boxes: [...lines.flatMap((l) => boxesOf(now, l)), ...now.redrawn, ...runs.boxes, ...drawn.flatMap(boxesOfLine)],
      letters: [...plannedLetters(now, lines, under, runs.gone), ...drawn.flatMap(lettersOfLine)],
      moves: now.moves,
      recounted: ask.recounted.length > 0 && !asks.changed.some((x) => x.page === number) && fresh.length + ran.length === 0,
    });
  }
  if (pages.length === 0 || !fonts.finish()) return { answers, printed, run, changes: [], pages: [] };
  return { answers, printed, run, changes: [...changes, ...going.finish(tags?.keyOfLink ?? (() => null)), ...apart([...(tags?.finish() ?? [])], spokenOut(doc, gone)), ...news.changes], pages };
}
export { lettersIn, missesNone, newlyMissed, type Missed, type TwoReads } from "./missed.ts";
export { asPlanned, sameOutside } from "./shown.ts";
export { unshownIn, type Unshown } from "./unshown.ts";
export { joinedWords, wordEdits, type Edit };
export type { PlannedLetter, StandIn };
