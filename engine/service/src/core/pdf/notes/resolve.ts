// pdf.annotate's items as note ops: a new note goes on a field, named as pdf.fill names one, or at quoted words of a
// page, at the words' start; a change or a removal names a note by its anchor, with `expect`, the start of its text, so
// a wrong note is refused, not changed. Only a note the turn's base holds is changed or removed here: one this turn
// added is taken back with doc.revert of its op.
import type {
  NoteModel,
  PdfAnnotateInput,
  PdfAnnotateItem,
  PdfReceiptNote,
  PdfViewSwitches,
  QuoteInput,
  RefusalReason,
} from "@agentic-office/contracts";
import { PDF_MAX_OPS } from "@agentic-office/contracts";
import { foldLookalikes, foldMap } from "@agentic-office/contracts/fold";
import {
  checkAnchor,
  type NotePlace,
  type PageKey,
  type PdfOp,
  type Rect,
} from "@agentic-office/types";
import { forbiddenFor } from "../fill/plan.ts";
import { byField } from "../fill/resolve.ts";
import {
  tableCells,
  type PageModel,
  type PdfModel,
  type TextLine,
  type TextSpan,
} from "../read/index.ts";
import { placeAnchored } from "./inside.ts";
import { placeNamed } from "./names.ts";
import { unprintable } from "./printed.ts";
import { stampOp } from "../stamp/resolve.ts";

export type NotesResolved =
  | {
      readonly ok: true;
      readonly ops: readonly PdfOp[];
      readonly notes: readonly PdfReceiptNote[];
    }
  | { readonly ok: false; readonly reason: RefusalReason };

const issue = (i: number, key: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [
    { path: `items[${i}]${key === "" ? "" : `.${key}`}`, problem, expected, didYouMean: null },
  ],
});

const flat = (s: string): string => foldLookalikes(s).folded.replace(/\s+/gu, " ").trim();

/** A note the base holds, by its anchor; a note this turn added is not one. */
function noteNamed(model: PdfModel, given: string): NoteModel | RefusalReason {
  const parsed = checkAnchor(given);
  const hit = parsed.ok ? model.notes.find((n) => n.anchor === parsed.anchor) : undefined;
  if (hit !== undefined) return hit;
  return {
    code: "anchor_not_found",
    anchor: given,
    fate: { fate: "never_issued", nearest: [] },
    candidates: model.notes.slice(0, 5).map((n) => ({
      anchor: n.anchor,
      text: (n.text ?? "").slice(0, 60),
      why: "nearby" as const,
    })),
  };
}

/** The kinds of note whose text a change sets: a sticky note, a printed note, and words marked with a note's text. */
const WORDED: ReadonlySet<NoteModel["kind"]> = new Set([
  "note",
  "free_text",
  "highlight",
  "underline",
]);

/** `expect` holds the start of the note's text, blanks and look-alikes folded. */
function expectHolds(n: NoteModel, expect: string, i: number): RefusalReason | null {
  if (!WORDED.has(n.kind)) return { code: "not_a_note", note: n.anchor, kind: n.kind };
  const text = n.text ?? "";
  if (flat(text).startsWith(flat(expect))) return null;
  if (expect.trim() === "")
    return issue(i, "expect", "is empty", "the start of the note's text, as pdf_read prints it");
  return {
    code: "expected_text_mismatch",
    anchor: n.anchor,
    expect,
    blockText: text,
    closest: null,
    elsewhere: [],
  };
}

interface Hit {
  readonly page: PageModel;
  readonly line: number;
  readonly x: number;
  readonly top: number;
  /** The quoted words' box on each line they cross. */
  readonly words: readonly Rect[];
  /** The words as found on the page. */
  readonly quoted: string;
}

/**
 * Each character of the span's folded text, as flat() folds it, with its glyph's left and right (TextSpan.xs); null
 * where the boxes do not match its characters.
 */
function glyphsOf(s: TextSpan): (readonly [number, number])[] | null {
  if (s.xs.length !== 2 * s.text.length) return null;
  const m = foldMap(s.text);
  const out: (readonly [number, number])[] = [];
  let blank = false;
  for (let i = 0; i < m.folded.length; i++) {
    const src = m.source[i] ?? 0;
    const box = [s.xs[2 * src] ?? 0, s.xs[2 * src + 1] ?? 0] as const;
    if (/\s/u.test(m.folded[i] ?? "")) {
      blank = true;
      continue;
    }
    const last = out.at(-1);
    if (blank && last !== undefined) out.push([last[1], box[0]]);
    blank = false;
    out.push(box);
  }
  return out;
}

/**
 * The glyph box of a line's folded character `at`, a line in the page's reading direction alone; null where its span
 * gives none: a line joins its spans by one space, which spans the gap between them.
 */
function glyphOn(line: TextLine, at: number): readonly [number, number] | null {
  if (line.dir !== 0) return null;
  let seen = 0;
  for (const [k, s] of line.spans.entries()) {
    const n = flat(s.text).length;
    if (at < seen + n) return glyphsOf(s)?.[at - seen] ?? null;
    const next = line.spans[k + 1];
    if (at === seen + n && next !== undefined) return [s.rect.x1, next.rect.x0];
    seen += n + 1;
  }
  return null;
}

/** Where on a line its folded text's character `at` sits: its glyph's left, else its span's share before it. */
function xOn(line: TextLine, at: number): number {
  const glyph = glyphOn(line, at);
  if (glyph !== null) return glyph[0];
  let seen = 0;
  for (const s of line.spans) {
    const n = flat(s.text).length;
    if (at <= seen + n) {
      const share = n === 0 ? 0 : (at - seen) / n;
      return s.rect.x0 + (s.rect.x1 - s.rect.x0) * share;
    }
    seen += n + 1;
  }
  return line.rect.x0;
}

/**
 * The box of `length` folded characters from character `from` of the run's line `i`, one a line they cross: a block
 * joins its lines by one space, which no line holds. A character's place is its glyph's box, as its font sets it;
 * where a span gives none, its span's share, so each end reaches half a character further, inside the line: the read
 * takes the characters whose centres the box holds.
 */
function wordsOn(
  page: PageModel,
  run: readonly number[],
  i: number,
  from: number,
  length: number,
): Rect[] {
  const out: Rect[] = [];
  let [k, start, left] = [i, from, length];
  while (left > 0 && k < run.length) {
    const line = page.lines[run[k] ?? -1];
    if (line === undefined) break;
    const chars = flat(line.text).length;
    const end = Math.min(chars, start + left);
    const half = (line.rect.x1 - line.rect.x0) / Math.max(1, chars) / 2;
    const first = glyphOn(line, start);
    const last = glyphOn(line, end - 1);
    const x0 = first?.[0] ?? Math.max(line.rect.x0, xOn(line, start) - half);
    const x1 = last?.[1] ?? Math.min(line.rect.x1, xOn(line, end) + half);
    if (end > start) out.push({ x0, top: line.rect.top, x1, bottom: line.rect.bottom });
    left -= end - start + 1;
    [k, start] = [k + 1, 0];
  }
  return out;
}

/**
 * The runs of lines a quote may cross: each block's lines, each line no block holds, alone, and each table cell's
 * lines, as a label that wraps in its cell reads.
 */
function runsOf(page: PageModel): (readonly number[])[] {
  const held = new Set(page.blocks.flatMap((b) => b.lines));
  const tables = page.blocks.filter((b) => b.kind === "table");
  return [
    ...page.blocks.map((b) => b.lines),
    ...tables.flatMap((b) => tableCells(page.lines, b.lines).flat().filter((c) => c.length > 1)),
    ...page.lines.flatMap((_, k) => (held.has(k) ? [] : [[k]])),
  ];
}

/**
 * Where the quote starts, once a line, in line order. A block is searched as its lines joined by one space, as
 * pdf_read prints it, so a quote over a line break is found on the line where it starts.
 */
function hitsOn(page: PageModel, quote: string): Hit[] {
  const want = flat(quote);
  const hits = new Map<number, Hit>();
  for (const run of want === "" ? [] : runsOf(page)) {
    const texts = run.map((k) => flat(page.lines[k]?.text ?? ""));
    const joined = texts.join(" ");
    for (let at = joined.indexOf(want); at >= 0; at = joined.indexOf(want, at + 1)) {
      let [i, start] = [0, 0];
      while (i < texts.length - 1 && at > start + (texts[i]?.length ?? 0))
        start += (texts[i++]?.length ?? 0) + 1;
      const k = run[i];
      const line = k === undefined ? undefined : page.lines[k];
      if (k !== undefined && line !== undefined && !hits.has(k))
        hits.set(k, {
          page,
          line: k,
          x: xOn(line, at - start),
          top: line.rect.top,
          words: wordsOn(page, run, i, at - start, want.length),
          quoted: quote,
        });
    }
  }
  return [...hits.values()].sort((a, b) => a.line - b.line);
}

function quoted(model: PdfModel, q: QuoteInput): Hit | RefusalReason {
  const n = q.page === undefined ? null : Number.parseInt(q.page, 10);
  const pages = n === null ? model.pages : model.pages.filter((_, k) => k + 1 === n);
  const hits = pages.flatMap((p) => hitsOn(p, q.text));
  const pick = q.occurrence === undefined ? undefined : hits[q.occurrence - 1];
  if (pick !== undefined) return pick;
  if (hits.length === 1 && hits[0] !== undefined) return hits[0];
  // pages/NN.md starts a heading with "# ", which is not the page's words: a quote copied with it is found without it.
  const bare = q.text.replace(/^# +/u, "");
  if (hits.length === 0 && bare !== q.text) return quoted(model, { ...q, text: bare });
  if (hits.length === 0)
    return { code: "quote_not_found", quote: q.text, page: n, closest: [], onPages: [] };
  return {
    code: "quote_ambiguous",
    quote: q.text,
    matches: hits.flatMap((h, k) => {
      const block = h.page.blocks.find((b) => b.lines.includes(h.line));
      return block === undefined
        ? []
        : [
            {
              page: model.pages.indexOf(h.page) + 1,
              block: block.anchor,
              kind: block.kind,
              occurrence: k + 1,
              context: h.page.lines[h.line]?.text ?? "",
            },
          ];
    }),
  };
}

type ItemOp = { op: PdfOp; note: PdfReceiptNote | null } | RefusalReason;

/** The answer ao wrote into a place a page prints for one, by the place's anchor; null for any other anchor. */
function answerAt(
  model: PdfModel,
  given: string,
): { readonly page: PageKey; readonly place: number; readonly text: string | null } | null {
  const parsed = checkAnchor(given.replace(/^\{|\}$/gu, ""));
  const at = parsed.ok ? placeAnchored(model, parsed.anchor) : null;
  if (at?.place === undefined) return null;
  const place = at.place;
  const page = model.pages.find((p) => p.key === at.page);
  const text = page?.answers.find((a) => a.place === place)?.text ?? null;
  return { page: at.page, place, text };
}

/**
 * An answer written into the page's content on a file whose signature covers that content, or whose permissions forbid
 * a change to it: neither changed nor taken out, since that would break the signature.
 */
function keptAnswer(base: PdfModel, i: number, key: string, text: string): RefusalReason {
  const why = forbiddenFor(base, "text");
  const by =
    why?.code === "signature_forbids" && why.kind === "permissions"
      ? "the file's own permissions forbid a change to it"
      : "the file's signature covers it, so a change there would break that signature";
  return issue(
    i,
    key,
    `is an answer written into the page's content, and ${by}`,
    `the value the file holds, "${text}", and tell the user`,
  );
}

/** The answer written into a place taken out, named by the place's anchor, its text's start as `expect`. */
function unanswered(
  model: PdfModel,
  base: PdfModel,
  item: PdfAnnotateItem,
  i: number,
): ItemOp | null {
  const a = answerAt(model, item.remove ?? "");
  if (a === null) return null;
  if (a.text === null)
    return issue(
      i,
      "remove",
      "names a place with no answer written in it",
      "the anchor of a place that holds one",
    );
  if (!flat(a.text).startsWith(flat(item.expect ?? "")))
    return issue(
      i,
      "expect",
      `is not the start of the place's answer, "${a.text}"`,
      "its answer's start",
    );
  if (forbiddenFor(base, "text") !== null) return keptAnswer(base, i, "remove", a.text);
  const op = { op: "answer", page: a.page, place: a.place, text: null, was: a.text } as const;
  return { op, note: null };
}

/** A change or a removal of a note the turn's base holds, named by its anchor, its text's start as `expect`. */
function changeOrRemove(model: PdfModel, base: PdfModel, item: PdfAnnotateItem, i: number): ItemOp {
  const answer = unanswered(model, base, item, i);
  if (answer !== null) return answer;
  const n = noteNamed(model, (item.remove ?? item.change ?? "").replace(/^\{|\}$/gu, ""));
  if ("code" in n) return n;
  if (!base.notes.some((b) => b.ref === n.ref))
    return issue(
      i,
      item.remove === undefined ? "change" : "remove",
      "names a note this turn added",
      "doc_revert of the op that added it, then a new note",
    );
  const bad = expectHolds(n, item.expect ?? "", i);
  if (bad !== null) return bad;
  const expect = item.expect ?? "";
  if (item.remove !== undefined)
    return { op: { op: "remove_note", note: n.anchor, expect }, note: null };
  if (item.note === undefined) return issue(i, "note", "is missing", "the note's new text");
  const typed = n.ours && placeNamed(n.nm) !== null;
  const unfit = n.kind === "free_text" ? printable(model, item.note, i, typed) : null;
  if (unfit !== null) return unfit;
  const ink = item.ink === undefined ? {} : { ink: item.ink };
  return { op: { op: "edit_note", note: n.anchor, text: item.note, expect, ...ink }, note: null };
}

/**
 * A printed note's text, or an answer's, is drawn in Helvetica, which every viewer has and no file need embed, a
 * note's signs of arithmetic in Symbol, as standard; a file that declares PDF/A must embed every font it draws with, so
 * it takes neither. A note is offered as an icon instead; an answer has no such other form.
 */
function printable(
  model: PdfModel,
  text: string,
  i: number,
  answer: boolean,
): RefusalReason | null {
  if (model.meta.pdfa !== null)
    return issue(
      i,
      "printed",
      `cannot be used: the file declares PDF/A-${model.meta.pdfa}, which requires every font in it embedded, and ${answer ? "an answer's" : "a printed note's"} font is not`,
      answer
        ? "the value the file holds, and tell the user"
        : "a note without printed: an icon whose text opens on screen",
    );
  const missing = unprintable(text, !answer);
  if (missing.length === 0) return null;
  return issue(
    i,
    "note",
    `holds ${missing.map((c) => `"${c}"`).join(", ")}, which ${answer ? "an answer's" : "a printed note's"} font cannot draw`,
    answer
      ? "the text without those characters"
      : "the text without those characters, or a note without printed",
  );
}

/**
 * A value for a place a page prints for an answer. The note an earlier ao typed in the place is that value, so it is
 * changed. Else the value is written into the page where the file takes a change to its pages' content. On
 * a file that takes none, an answer the page holds there is kept and the line refused; an empty place takes a note
 * typed onto the page (null here).
 */
function inPlace(
  model: PdfModel,
  base: PdfModel,
  at: { readonly page: PageKey; readonly place: number; readonly text: string | null },
  text: string,
  i: number,
): ItemOp | null {
  const typed = model.notes.find(
    (n) => n.page === at.page && n.ours && n.kind === "free_text" && placeNamed(n.nm) === at.place,
  );
  if (typed !== undefined && base.notes.some((b) => b.ref === typed.ref)) {
    const expect = typed.text ?? "";
    return { op: { op: "edit_note", note: typed.anchor, text, expect }, note: null };
  }
  if (forbiddenFor(base, "text") === null) {
    const { page, place, text: was } = at;
    return { op: { op: "answer", page, place, text, was }, note: null };
  }
  return at.text === null ? null : keptAnswer(base, i, "note", at.text);
}

/** By an anchor: beside a note (at its words, else its mark), on a black box, or in a place for an answer. */
function besideNote(model: PdfModel, given: string): NotePlace | null {
  const parsed = checkAnchor(given.replace(/^\{|\}$/gu, ""));
  if (!parsed.ok) return null;
  const place = placeAnchored(model, parsed.anchor);
  if (place !== null) return place;
  for (const page of model.pages) {
    const box = page.darkBoxes.findIndex((b) => b.anchor === parsed.anchor);
    const rect = page.darkBoxes[box]?.rect;
    if (rect !== undefined)
      return { page: page.key, x: rect.x0, top: rect.top, words: [], quoted: "", box };
  }
  const n = model.notes.find((x) => x.anchor === parsed.anchor);
  if (n === undefined) return null;
  const first = n.on?.quads[0] ?? n.rect;
  return {
    page: n.page,
    x: first.x0,
    top: first.top,
    words: n.on?.quads ?? [],
    quoted: n.on?.quoted ?? "",
  };
}

/**
 * A place on a page with no words to quote: `down` of the way from its top, near its right edge, where the mark then
 * goes in the nearest free space as any note's does.
 */
function spotOn(
  model: PdfModel,
  spot: NonNullable<PdfAnnotateItem["spot"]>,
  i: number,
): NotePlace | RefusalReason {
  const page = model.pages[Number.parseInt(spot.page, 10) - 1];
  if (page === undefined)
    return issue(
      i,
      "spot.page",
      "is not a page of the file",
      `a page from 1 to ${model.pages.length}`,
    );
  const [x0, y0, x1, y1] = page.boxes.crop;
  const turned = page.rotate === 90 || page.rotate === 270;
  const [w, h] = turned ? [y1 - y0, x1 - x0] : [x1 - x0, y1 - y0];
  // A mark at the very top or foot would cross the page's edge: the place keeps an icon's height clear of both.
  const top = Math.min(h - 48, Math.max(24, spot.down * h));
  return { page: page.key, x: Math.max(0, w - 44), top, words: [], quoted: "" };
}

/**
 * A new note on a field or beside another note, named by anchor, at quoted words of a page, or at a spot of one. A
 * printed note in a place a page prints for an answer is that place's value (inPlace), and where the file takes no
 * change to its pages' content and the place is empty, a note typed onto the page, which keeps a signature that covers
 * the pages valid.
 */
function added(
  model: PdfModel,
  base: PdfModel,
  item: PdfAnnotateItem,
  i: number,
  view: PdfViewSwitches,
): ItemOp {
  if (item.note === undefined) return issue(i, "note", "is missing", "the note's text");
  const printed = item.printed === true;
  const misused = misusedKeys(item, printed, i);
  if (misused !== null) return misused;
  const at = printed && item.field !== undefined ? answerAt(model, item.field) : null;
  const unfit = printed ? printable(model, item.note, i, at !== null) : null;
  if (unfit !== null) return unfit;
  const value = at === null ? null : inPlace(model, base, at, item.note, i);
  if (value !== null) return value;
  const shown = { text: item.note, printed, ...(item.ink === undefined ? {} : { ink: item.ink }) };
  const beside = item.field === undefined ? null : besideNote(model, item.field);
  if (beside !== null) return { op: { op: "note", on: beside, ...shown }, note: null };
  if (item.spot !== undefined) {
    const on = spotOn(model, item.spot, i);
    return "code" in on ? on : { op: { op: "note", on, ...shown }, note: null };
  }
  if (item.field !== undefined) {
    const f = byField(model.form?.fields ?? [], item.field, view);
    if ("code" in f) return f;
    return { op: { op: "note", on: { field: f.field.anchor }, ...shown }, note: f.note };
  }
  const hit = quoted(model, item.at ?? { text: "" });
  if ("code" in hit) return hit;
  const on = {
    page: hit.page.key,
    x: hit.x,
    top: hit.top,
    words: hit.words,
    quoted: hit.quoted,
    ...(item.after === true ? { after: true } : {}),
    ...(item.mark === undefined ? {} : { mark: item.mark }),
  };
  return { op: { op: "note", on, ...shown }, note: null };
}

/** A mark with no quoted words to mark: a field, a spot, the place after words, or text printed beside them. */
function misusedKeys(item: PdfAnnotateItem, printed: boolean, i: number): RefusalReason | null {
  if (item.mark !== undefined && (item.at === undefined || item.after === true || printed))
    return issue(
      i,
      "mark",
      "marks only quoted words, and goes with neither after nor printed",
      'a new note {"note","at","mark"}, or the note without "mark" as an icon',
    );
  return null;
}

function itemOp(
  model: PdfModel,
  base: PdfModel,
  item: PdfAnnotateItem,
  i: number,
  view: PdfViewSwitches,
): ItemOp {
  if (item.stamp !== undefined || item.unstamp !== undefined) {
    const { stamp, unstamp, ...rest } = item;
    if (Object.keys(rest).length > 0 || (stamp !== undefined && unstamp !== undefined))
      return issue(
        i,
        "",
        "holds a stamp with a note's keys, or two stamps",
        '{"stamp"} or {"unstamp"} alone',
      );
    const op = stampOp(model, base, item, i);
    return "code" in op ? op : { op, note: null };
  }
  const verbs = [item.field ?? item.at ?? item.spot, item.change, item.remove, item.reply].filter(
    (v) => v !== undefined,
  );
  const places = [item.field, item.at, item.spot].filter((v) => v !== undefined).length;
  if (verbs.length !== 1 || places > 1 || (item.after === true && item.at === undefined))
    return issue(
      i,
      "",
      "names no note, or more than one, or after with no at",
      'one of {"note","field"}, {"note","at"} with "after" or "mark" or neither, {"note","spot"}, {"reply","note"}, {"change","note","expect"} or {"remove","expect"}',
    );
  if (item.reply !== undefined) return replyTo(model, base, item, item.reply, i);
  return item.remove !== undefined || item.change !== undefined
    ? changeOrRemove(model, base, item, i)
    : added(model, base, item, i, view);
}

/** A reply to a note the turn's base holds, of any author, with its text. */
function replyTo(
  model: PdfModel,
  base: PdfModel,
  item: PdfAnnotateItem,
  given: string,
  i: number,
): ItemOp {
  const n = noteNamed(model, given.replace(/^\{|\}$/gu, ""));
  if ("code" in n) return n;
  if (!base.notes.some((b) => b.ref === n.ref))
    return issue(
      i,
      "reply",
      "names a note this turn added",
      "a note the file held before the turn",
    );
  if (item.note === undefined || item.note.trim() === "")
    return issue(i, "note", "is missing", "the reply's text");
  const expect = (n.text ?? "").slice(0, 40);
  return { op: { op: "reply", to: n.anchor, text: item.note, expect }, note: null };
}

/** `model` is the draft the call names; `base` the turn's base, whose notes alone a call changes or removes. */
export function resolveNotes(
  model: PdfModel,
  base: PdfModel,
  input: PdfAnnotateInput,
  view: PdfViewSwitches,
): NotesResolved {
  if (input.items.length > PDF_MAX_OPS)
    return {
      ok: false,
      reason: {
        code: "limit_exceeded",
        limit: "ops_per_call",
        max: PDF_MAX_OPS,
        got: input.items.length,
      },
    };
  // The rights gate comes before any item is read: a file that takes no notes refuses them all.
  if (!base.writable.ok)
    return { ok: false, reason: { code: "file_read_only", why: base.writable.why } };
  // A stamp is part of the page's content: the text family's rights, which no signature allows.
  const families = new Set(
    input.items.map((it) =>
      (it.stamp ?? it.unstamp) === undefined ? ("annotate" as const) : ("text" as const),
    ),
  );
  for (const family of families) {
    const forbidden = forbiddenFor(base, family);
    if (forbidden !== null) return { ok: false, reason: forbidden };
  }
  const ops: PdfOp[] = [];
  const notes: PdfReceiptNote[] = [];
  for (const [i, item] of input.items.entries()) {
    const r = itemOp(model, base, item, i, view);
    if ("code" in r) return { ok: false, reason: r };
    ops.push(r.op);
    if (r.note !== null) notes.push(r.note);
  }
  return { ok: true, ops, notes };
}
