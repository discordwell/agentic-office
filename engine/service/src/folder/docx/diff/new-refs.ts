// Cross-references typed where the document has none. ⟦field REF: "10.4"⟧ on a new line, or among new words, goes in as
// the words it shows, "10.4", which set_ref then makes a live reference to the one clause so numbered (core
// constructs/reference-words.ts), once all else is written. One that copies a reference a body line shows is that
// field's copy (copies.ts); but where the agent typed new numbers over the ones it is a copy of, it is led by its
// number too. A number typed as words is led likewise where it surely names one clause (plain-refs.ts), and a caption's
// by its place among the captions (caption-refs.ts). The other operations on those words name them as they stand then.
import type { FolderChange, FolderLine, LineAt } from "@agentic-office/contracts/folder";
import { refShown, wordPlaces } from "@agentic-office/contracts/marks";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId, DocOp, MarkSpan, NewBlock, SetRef } from "@agentic-office/types";
import { occurrences } from "../../../core/projection/span.ts";
import { keptSteps } from "../../../core/kept.ts";
import { asItWas, isBody, type BaseView } from "./base.ts";
import { captionFacts, captionOf, captionWords, NO_CAPTIONS, type CaptionFacts } from "./caption-refs.ts";
import { lineText, sameLine } from "./line.ts";
import { meantIn, plainFacts, type PlainFacts } from "./plain-refs.ts";
import { spanAt } from "./span-at.ts";

const refsIn = (text: string): string[] =>
  (text.match(/⟦[^⟦⟧]*⟧/gu) ?? []).filter((t) => refShown(t) !== null);
const count = (tokens: readonly string[], token: string): number => tokens.filter((t) => t === token).length;

const plainOf = keptSteps<PlainFacts | null>();

/** What each text of a save is read against. */
export interface RefFacts {
  /** The references a line may copy. */
  readonly copies: ReadonlySet<string>;
  /** Those the agent typed another number over, on a line of their own. */
  readonly retyped: ReadonlySet<string>;
  /** Where the document's references are live, how a number typed as words is read; null: as words. */
  readonly plain: PlainFacts | null;
  readonly captions: CaptionFacts;
}

export function* refFacts(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): Steps<RefFacts> {
  const retyped = new Set<string>();
  for (const line of [...now].flatMap(([path, lines]) => (asItWas(view, path, lines) ? [] : lines))) {
    const was = line.kind === "attach" || line.anchor === "new" ? undefined : view.entries.get(line.anchor);
    if (was === undefined || line.kind === "attach" || sameLine(was.line, line)) continue;
    const [had, has] = [refsIn(lineText(was.line)), refsIn(lineText(line))];
    if (had.length !== has.length) continue;
    for (const t of had) if (count(has, t) < count(had, t)) retyped.add(t);
  }
  yield;
  const plain = yield* plainOf(view.base, [], () => plainFacts(view.base));
  yield;
  return { copies: new Set(view.base.copies ?? []), retyped, plain, captions: captionFacts(view, now) };
}

/** A text with its new references as words. */
interface Worded {
  readonly was: string;
  readonly text: string;
  /** Where a place of `was` stands in `text`. */
  readonly at: (i: number) => number;
  /** The references that are words now, each by its place among those of `was`, from 1. */
  readonly gone: readonly number[];
  readonly leads: readonly Omit<SetRef, "anchor">[];
}

/** `had`: the text it takes the place of. Null: it holds no new reference. */
function worded(facts: RefFacts, text: string, had = ""): Worded | null {
  const kept = refsIn(had);
  const cuts: { from: number; to: number; shown: string; caption?: SetRef["caption"] }[] = [];
  const [gone, copied]: [number[], { nth: number; shown: string }[]] = [[], []];
  let nth = 0;
  for (const m of text.matchAll(/⟦[^⟦⟧]*⟧/gu)) {
    const [token] = m;
    const shown = refShown(token);
    if (shown === null) continue;
    nth++;
    const own = kept.indexOf(token);
    const caption = own >= 0 ? null : captionOf(facts.captions, shown, facts.copies.has(token));
    if (own >= 0) kept.splice(own, 1);
    else if (caption !== null) {
      cuts.push({ from: m.index, to: m.index + token.length, shown, caption });
      gone.push(nth);
    } else if (facts.copies.has(token)) {
      if (facts.retyped.has(token)) copied.push({ nth: nth - gone.length, shown });
    } else if (shown !== "") {
      cuts.push({ from: m.index, to: m.index + token.length, shown });
      gone.push(nth);
    }
  }
  const meant = facts.plain === null ? [] : meantIn(facts.plain, text, had);
  const captioned = captionWords(facts.captions, text, had);
  if (cuts.length + copied.length + meant.length + captioned.length === 0) return null;
  const at = (i: number): number =>
    cuts.reduce((n, c) => (c.from >= i ? n : n - Math.min(c.to, i) + c.from + Math.min(c.shown.length, i - c.from)), i);
  const words = cuts.reduceRight((t, c) => `${t.slice(0, c.from)}${c.shown}${t.slice(c.to)}`, text);
  const nthOf = (shown: string, from: number): number => wordPlaces(words, shown).indexOf(at(from)) + 1;
  const op = "set_ref" as const;
  const leads = [
    ...copied.map((c) => ({ op, ref: c.nth, shown: c.shown })),
    ...cuts.map(({ from, shown, caption }) => ({ op, occurrence: nthOf(shown, from), shown, ...(caption && { caption }) })),
    ...meant.map((m) => ({ op, occurrence: nthOf(m.shown, m.at), shown: m.shown, was: m.was })),
    ...captioned.map((m) => ({ op, occurrence: nthOf(m.shown, m.at), shown: m.shown, was: [], caption: m.caption })),
  ];
  return { was: text, text: words, at, gone, leads };
}

const spansIn = <T extends MarkSpan>(w: Worded, spans: readonly T[]): T[] =>
  spans.map((s) => ({ ...s, from: w.at(s.from), to: w.at(s.to) }));

const fieldsOf = (fields: readonly string[] | undefined, texts: readonly string[]) => {
  const left = (fields ?? []).filter((t) => texts.some((x) => x.includes(t)));
  return left.length === 0 ? {} : { fields: left };
};

/** An operation on words of a line, or on one of its references, as it names them once `w` is its text. */
function asWorded(op: DocOp, w: Worded | undefined): DocOp {
  if (w === undefined || w.gone.length === 0) return op;
  if (op.op === "set_ref" && op.ref !== undefined) {
    if (op.page === true) return op;
    const { ref } = op;
    return { ...op, ref: ref - w.gone.filter((n) => n < ref).length };
  }
  if (op.op === "replace_text" || !("expect" in op) || op.expect === undefined || !("anchor" in op)) return op;
  const from = occurrences(w.was, op.expect)[(op.occurrence ?? 1) - 1];
  if (from === undefined) return op;
  const [start, end] = [w.at(from), w.at(from + op.expect.length)];
  const { expect: _words, occurrence: _nth, ...rest } = op;
  return { ...rest, ...spanAt(op.anchor, w.text, w.text.slice(start, end), start) } as DocOp;
}

const leadsOn = (anchor: AnchorId, w: Worded | null): SetRef[] =>
  (w?.leads ?? []).map((l) => ({ ...l, anchor }));

/** Each new block's texts by the name its formats give it: its own "@j", or a cell's paragraph "@rRcC". */
class Blocks {
  readonly read: Map<AnchorId, Worded> = new Map();
  readonly ops: SetRef[] = [];
  private readonly facts: RefFacts;
  private row = 0;

  constructor(facts: RefFacts) {
    this.facts = facts;
  }

  private text(self: string, text: string, had = ""): Worded | null {
    const w = worded(this.facts, text, had);
    if (w === null) return null;
    this.read.set(self as AnchorId, w);
    this.ops.push(...leadsOn(self as AnchorId, w));
    return w;
  }

  /** Cells' texts row by row, and their marked spans in one list. */
  cells(rows: readonly (readonly string[])[], marks: readonly (readonly MarkSpan[])[] | undefined) {
    const read = rows.map((cells) => {
      const r = this.row++;
      return cells.map((text, k) => this.text(`@r${r}c${k}`, text));
    });
    const flat = read.flat();
    return {
      rows: rows.map((cells, r) => cells.map((text, k) => read[r]?.[k]?.text ?? text)),
      marks: marks?.map((spans, i) => {
        const w = flat[i];
        return w === undefined || w === null ? spans : spansIn(w, spans);
      }),
    };
  }

  block(b: NewBlock, self: string): NewBlock {
    if (b.rows !== undefined) {
      const { rows, marks } = this.cells(b.rows, b.cellMarks);
      const { fields, ...rest } = b;
      return { ...rest, rows, ...(marks === undefined ? {} : { cellMarks: marks }), ...fieldsOf(fields, rows.flat()) };
    }
    // A moved paragraph goes in with the words it has; its edits follow (moved-line.ts).
    const w = b.text === undefined || b.moved === true ? null : this.text(self, b.text);
    if (w === null) return b;
    const { fields, marks, ...rest } = b;
    return {
      ...rest,
      text: w.text,
      ...(marks === undefined ? {} : { marks: spansIn(w, marks) }),
      ...fieldsOf(fields, [w.text]),
    };
  }

  /** The operations of an insert's blocks, with the texts they write read first. */
  formats(formats: readonly DocOp[]): DocOp[] {
    const written = formats.map((op): DocOp => {
      if (op.op === "insert_blocks")
        return { ...op, blocks: op.blocks.map((b, j) => this.block(b, `${op.anchor}.${j}`)) };
      if (op.op !== "replace_text") return op;
      const w = this.text(op.anchor, op.replace, op.expect);
      if (w === null) return op;
      const { fields, marks, ...rest } = op;
      return {
        ...rest,
        replace: w.text,
        ...(marks === undefined ? {} : { marks: spansIn(w, marks) }),
        ...fieldsOf(fields, [w.text]),
      };
    });
    const named = written.map((op) => ("anchor" in op ? asWorded(op, this.read.get(op.anchor)) : op));
    return [...named, ...this.ops];
  }
}

/** The changes as they write each new reference: its words, and the set_ref that makes them one. */
export function withNewRefs(changes: readonly FolderChange[], all: RefFacts): FolderChange[] {
  // A number typed in a header, a footer or a note stays words, as no reference leads from there.
  const factsAt = (at: LineAt | undefined): RefFacts =>
    at !== undefined && isBody(at.file) ? all : { ...all, plain: null, captions: NO_CAPTIONS };
  const read = new Map<AnchorId, Worded>();
  for (const c of changes)
    if (c.c === "text") {
      const w = worded(factsAt(c.at), c.after, c.before);
      if (w !== null) read.set(c.anchor, w);
    }
  return changes.flatMap((c): FolderChange[] => {
    if (c.c === "text") {
      const w = read.get(c.anchor);
      if (w === undefined) return [c];
      const { fields, marks, ...rest } = c;
      const now = {
        ...rest,
        after: w.text,
        ...(marks === undefined ? {} : { marks: spansIn(w, marks) }),
        ...fieldsOf(fields, [w.text]),
      };
      const lead = { c: "format" as const, anchor: c.anchor, at: c.at, ops: leadsOn(c.anchor, w) };
      return w.text === c.before ? [lead] : [now, lead];
    }
    if (c.c === "format") {
      const w = read.get(c.anchor);
      return [w === undefined ? c : { ...c, ops: c.ops.map((op) => asWorded(op, w)) }];
    }
    if (c.c === "inserted") {
      const of = new Blocks(factsAt(c.at[0]));
      const blocks = c.blocks.map((b, j) => of.block(b, `@${j}`));
      const formats = of.formats(c.formats ?? []);
      return [of.read.size === 0 ? c : { ...c, blocks, formats }];
    }
    if (c.c === "rows" && c.change === "added") {
      const of = new Blocks(factsAt(c.at));
      const { rows, marks } = of.cells([c.cells], c.marks);
      const formats = of.formats(c.formats ?? []);
      if (of.read.size === 0) return [c];
      const { fields, ...rest } = c;
      const [cells = []] = rows;
      return [{ ...rest, cells, ...(marks === undefined ? {} : { marks }), formats, ...fieldsOf(fields, cells) }];
    }
    return [c];
  });
}
