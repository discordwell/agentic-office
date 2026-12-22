// A PDF write or revert as the kernel lands it: the reopened draft, the history entry the older- base rule reads
// (each field a write changed, its sharers and its totals with it, by op), and the receipt once the kernel has moved
// the draft. A revert's receipt names each field whose value came back, read from both drafts, and each total the
// tools computed again as computed.
import type {
  DraftHistory,
  FormatApply,
  Landing,
  NoteKind,
  PdfApplied,
  PdfViewSwitches,
} from "@agentic-office/contracts";
import type { OpId } from "@agentic-office/types";
import type { AnswerBuilt } from "../../core/pdf/answer/write.ts";
import { storedOf, storedText } from "../../core/pdf/fill/index.ts";
import { forbiddenFor } from "../../core/pdf/fill/plan.ts";
import { BESIDE, inkSaid, noteChanges, PLAIN_INK, type MarkSaid } from "../../core/pdf/notes/index.ts";
import { shownValue, viewName } from "../../core/pdf/projection/index.ts";
import type { PageStamp, PdfModel } from "../../core/pdf/read/index.ts";
import type { StampCheck } from "../../core/pdf/stamp/write.ts";
import { pageOf, pdfApplied, sharedFields, shownFields } from "./receipt.ts";
import type { PdfDraft, PdfView } from "./types.ts";

type History = Omit<DraftHistory<string>, "draft">;
type ReadBack = PdfApplied["readBack"];

/** Each field a write's update changed, by the op that named it: a sharer and a total go with their op. */
function changedBy(after: PdfDraft, firstOp: OpId): History["changed"] {
  const facts = after.facts;
  if (facts === null) return [];
  const out = new Map<string, OpId>();
  for (const f of facts.fill.fields) {
    if (f.skipped) continue;
    out.set(f.anchor, f.op);
    for (const s of f.xfaShared) out.set(s, f.op);
  }
  for (const c of facts.fill.computed) {
    const by = facts.fill.fields.find((f) => c.of.includes(f.anchor))?.op ?? firstOp;
    out.set(c.anchor, by);
  }
  return [...out].map(([target, op]) => ({ target, by: { kind: "your_op" as const, op } }));
}

/** What was taken off a page, in a reader's words: marked words that hold a note's text are a note, as when added. */
const goneKind = (kind: NoteKind, text: string | null): string =>
  (kind === "highlight" || kind === "underline") && (text ?? "").trim() !== "" ? "note" : GONE[kind];
const GONE: Readonly<Record<NoteKind, string>> = {
  note: "note",
  free_text: "printed note",
  highlight: "highlight",
  underline: "underline",
  strikeout: "strikeout",
  squiggly: "wavy underline",
  ink: "drawing",
  shape: "shape",
  stamp: "stamp",
  file: "attached file",
  link: "link",
  redact: "redaction mark",
  caret: "caret",
  other: "mark",
};

/** The notes this write added, changed or removed, as the draft before it and the draft after it read. */
function annotationsOf(
  prev: PdfModel,
  now: PdfModel,
  facts: NonNullable<PdfDraft["facts"]>,
  arm: PdfViewSwitches,
  firstOp: OpId,
): PdfApplied["annotations"] {
  // A file that takes no change to its pages' content has its answers typed onto the page as notes (core/pdf/answer).
  const why = forbiddenFor(prev, "text");
  const typed =
    why?.code !== "signature_forbids"
      ? ""
      : why.kind === "permissions"
        ? "; it is a note typed onto the page, as the file's own permissions forbid a change to its pages' content"
        : "; it is a note typed onto the page, which keeps the file's signature valid where text written into the page would break it";
  return noteChanges(prev, now, arm).map((c) => {
    const made =
      facts.noted.find((n) => n.ref === c.ref) ?? facts.moved.find((n) => n.ref === c.ref);
    const replies = now.notes.find((n) => n.ref === c.ref)?.replyTo ?? null;
    const near = now.form?.fields.find((f) => f.anchor === made?.beside);
    const beside = near === undefined ? null : `{${near.anchor}} ${viewName(near, arm)}`;
    const ink = now.notes.find((n) => n.ref === c.ref)?.ink ?? null;
    const free = `printed${ink === null || ink === PLAIN_INK ? "" : ` in ${ink}`} on page ${c.page}`;
    const placed =
      made === undefined ? null : placeWords(made, c.kind === "free_text" ? free : null, beside);
    const inked = c.inked === undefined ? null : inkSaid(c.inked);
    const place = [inked, placed].filter((x) => x !== null).join("; ") || null;
    const kept = made?.where === "inside" ? typed : "";
    return {
      op:
        made?.op ??
        facts.sentNotes.find(
          (s) =>
            (s.note.op === "edit_note" || s.note.op === "remove_note") && s.note.note === c.anchor,
        )?.op ??
        firstOp,
      anchor: c.anchor,
      page: c.page,
      kind: c.change === "removed" ? goneKind(c.kind, c.text) : c.kind === "free_text" ? "printed note" : "note",
      // A reply is about the note it answers, which its place names, not what its icon covers.
      on: replies === null ? c.on : null,
      change: c.change === "added" && replies !== null ? "replied" : c.change,
      text: c.text,
      place: place === null ? null : `${place}${kept}`,
    };
  });
}

/** How an answer is written into the page, or that it is taken out of it. */
function answerWords(a: AnswerBuilt, kind: string, boxes: number): string {
  const l = a.laid;
  if (l === null) return "it is taken out of the page";
  if (l.kind === "tick") return "a cross is written into the page inside its printed square";
  if (l.kind === "chars")
    return `it is written into the page one character to a box in its ${boxes} printed boxes, at ${l.size} pt`;
  const lines = l.lines.length === 1 ? "on one line" : `on ${l.lines.length} lines`;
  return `it is written into the page inside its printed ${kind} ${lines} at ${l.size} pt`;
}

/** The answers this call wrote into, changed in or took out of the places its pages print for them. */
function answersOf(prev: PdfModel, facts: NonNullable<PdfDraft["facts"]>): PdfApplied["answers"] {
  const sent = new Set(facts.sentNotes.map((s) => s.op));
  return facts.answered
    .filter((a) => sent.has(a.op))
    .flatMap((a) => {
      const k = prev.pages.findIndex((p) => p.key === a.page);
      const place = prev.pages[k]?.places[a.place];
      if (place === undefined) return [];
      const { op, change, text } = a;
      const laid = answerWords(a, "box", place.cells.length);
      return [{ op, place: place.anchor, page: k + 1, change, text, laid }];
    });
}

/** A stamp the written file reads with this text, size and box, within a point. */
const reads = (x: PageStamp, c: StampCheck): boolean =>
  x.text === c.text &&
  Math.abs(x.size - c.size) <= 0.15 &&
  Math.abs(x.rect.x0 - c.rect.x0) <= 1 &&
  Math.abs(x.rect.x1 - c.rect.x1) <= 1 &&
  Math.abs(x.rect.top - c.rect.top) <= 1 &&
  Math.abs(x.rect.bottom - c.rect.bottom) <= 1;

/**
 * The stamps this call printed or took out, each held to how the written file reads its pages: a stamp printed reads
 * back with its text, at its size, in its box; one taken out does not.
 */
function stampsOf(now: PdfModel, facts: NonNullable<PdfDraft["facts"]>): PdfApplied["stamps"] {
  const sent = new Set(facts.sentNotes.map((s) => s.op));
  return facts.stamped
    .filter((s) => sent.has(s.op))
    .map((s) => {
      const unread = s.checks.flatMap((c, k) => {
        const there =
          now.pages.find((p) => p.key === c.key)?.stamps.some((x) => reads(x, c)) ?? false;
        return there === (s.change === "added") ? [] : [s.pages[k] ?? 0];
      });
      const { op, change, pages, texts, kept, inPlace, move, faults } = s;
      return {
        op,
        change,
        pages,
        texts,
        at: s.stamp.at,
        size: s.stamp.size,
        kept,
        inPlace,
        move,
        faults,
        unread,
      };
    });
}

const INCH = 72;

/**
 * Where a note's mark went, in words a reader of the page can check: what it covers, how far it is when away, and the
 * line it sits by. A printed note beside what it is about says so; an icon there says nothing. A receipt silent
 * about a box that covers part of what it notes lets a reply call the note beside it. `printed`: how a line that prints
 * a note anywhere on its page starts, `printed in red on page 3`; null for a note that is not printed.
 */
function placeWords(made: MarkSaid, printed: string | null, beside: string | null): string | null {
  const said = placeSaid(made, printed !== null, beside);
  const flags =
    printed === null ? [] : [runsPast(made, printed), farOutside(made)].filter((f) => f !== null);
  return flags.length === 0 ? said : `${said ?? "its box is beside it"}; ${flags.join("; ")}`;
}

/**
 * A ⚑ for a printed note outside the box of ruled lines that holds what it marks and more than BESIDE from it: a
 * drawing's reader ties a note to the room it sits in or by. One that a table's row reaches to within BESIDE, level
 * with it, is read across that row.
 */
function farOutside(made: MarkSaid): string | null {
  const across = made.level !== null && made.level.row !== null && made.level.across <= BESIDE;
  if (made.printed?.outside !== true || made.gap <= BESIDE || across) return null;
  const holds = made.printed.holds ?? 0;
  const shorter =
    holds === 0
      ? ""
      : `; ${KEPT}: shorten it to about ${holds} characters, what fits inside that box`;
  return `⚑ it is ${(made.gap / INCH).toFixed(1)} in from what it marks, outside its box, where a reader may take it to be about what is near it: say it at words with room beside them${shorter}`;
}

/** Before any advice to shorten a note: a person's words are not an agent's to cut for want of room. */
const KEPT = "words the request gave stay as they are, and only your own may be cut";

/**
 * A ⚑ for a printed box beside a line of text or a table's row that runs down past that row beside the next: a reader
 * takes it to be about those rows too. It names first what keeps the note's words: the height of its page where they
 * stand beside no row, on a line that starts `free`, or an icon.
 */
function runsPast(made: MarkSaid, free: string): string | null {
  const beside = made.where === "beside" || made.where === "margin" || made.where === "words";
  const n = !beside || made.level?.row === null ? 0 : (made.level?.beside.length ?? 0);
  if (n === 0) return null;
  const p = made.printed;
  const most = p === null ? "" : ` to at most ${p.most} characters, what one line holds there at ${p.size} pt,`;
  const at = made.level?.clear ?? null;
  const whole =
    at === null
      ? "say it at a line with room beside it, or without printed, as an icon whose whole text opens on screen"
      : `its whole text stands beside no row at \`${free}, ${at}% down: ...\`, begun with what it is about`;
  return `⚑ it runs past its row beside ${n === 1 ? "the next" : `the next ${n}`}, which a reader may take it to be about: ${whole}; ${KEPT}: shorten its text${most} so it keeps to its row`;
}

/** `beside`: the other field, `{anchor} name`, an icon on a field sits nearer than its own (MarkSaid's beside). */
function placeSaid(made: MarkSaid, printed: boolean, beside: string | null): string | null {
  const where =
    made.printed === null ? whereWords(made, printed, beside) : printedWords(made, made.printed);
  const by = made.clear === null || made.clear === "" ? "another note" : `a note by ${made.clear}`;
  const clear =
    made.clear === null ? null : `${by} is at that place, so its icon sits clear of that note's`;
  const said = where === null ? clear : clear === null ? where : `${where}; ${clear}`;
  if (!made.after || made.where === "after") return said;
  return `it marks the place just after those words${said === null ? ", with its icon beside it" : `; ${said}`}`;
}

/**
 * Where a printed note's text went, at what size and on how many lines: inside the black box it labels, inside the box
 * of ruled lines that holds what it marks, or beside what it marks or in the margin, on the baseline of the line it
 * marks or shifted from it to fit; at a place of the page alone, how far down it; a label beside its box says that the box holds another note, and a note outside
 * the box of ruled lines that holds what it marks says that box has no room for it.
 */
function printedWords(made: MarkSaid, p: NonNullable<MarkSaid["printed"]>): string {
  const lines = p.lines === 1 ? "one line" : `${p.lines} lines`;
  const at = `at ${p.size} pt on ${lines}`;
  if (made.where === "in_box") return `its text is printed in white inside the black box, ${at}`;
  const away = made.gap > BESIDE ? `, ${(made.gap / INCH).toFixed(1)} in away,` : "";
  if (made.where === "in_room") {
    const side = p.side === null ? "" : `, ${p.side} ${made.after ? "those words" : "what it marks"}`;
    const comma = side !== "" && away === "" ? "," : "";
    return `its text is printed inside the box of ruled lines that holds it${side}${away}${comma} ${at}`;
  }
  if (made.down !== null) return `its text is printed ${made.down}% down the page${levelWords(made)}, ${at}`;
  const held = p.held
    ? "the black box holds another note, so "
    : p.outside
      ? "the box of ruled lines that holds it has no room for it, so "
      : "";
  const beside = made.where === "margin" ? "in the margin" : "beside it";
  const where = p.outside ? `outside that box, ${beside}` : beside;
  const level = levelWords(made);
  const shift =
    level === ""
      ? ""
      : p.shift === 0
        ? ", its first line on that line's baseline"
        : `, its first line ${Math.abs(p.shift)} pt ${p.shift < 0 ? "above" : "below"} that line's baseline, so that its ${lines} fit there`;
  return `${held}its text is printed ${where}${away} ${at}${level}${shift}`;
}

/**
 * The page's row a printed box's first line is level with, and the rows its height reaches beside: a box beside a
 * table's row that runs several rows down reads as about the rows under it, so "beside it" alone says too little.
 */
function levelWords(made: MarkSaid): string {
  const l = made.level;
  if (l === null || l.row === null) return "";
  const n = l.beside.length;
  const last = l.beside.at(-1);
  const reach =
    last === undefined
      ? ""
      : `, and runs down beside ${n === 1 ? "one more row" : `${n} more rows`}, to "${last}"`;
  return `, level with "${l.row}"${reach}`;
}

function whereWords(made: MarkSaid, printed: boolean, beside: string | null): string | null {
  const mark = printed ? "its box" : "its icon";
  const away = `${(made.gap / INCH).toFixed(1)} in away`;
  const list = made.touches.join(", ").replace(/, ([^,]*)$/u, " and $1");
  const covers = made.touches.length === 0 ? "" : `, and covers ${list}`;
  if (beside !== null)
    return `${mark} is beside ${beside}, the nearest free place: a reader may take it for that field${covers}`;
  // A place of the page alone: the mark is there, or said to be where it went.
  if (made.down !== null)
    return made.gap > BESIDE || covers !== "" ? `${mark} is ${made.down}% down the page${covers}` : null;
  const level = printed ? levelWords(made) : "";
  // The row a printed box is level with is named after the distance, so the place says only where it is.
  const where = {
    words: "at the end of their line",
    margin: level === "" ? "in the margin level with it" : "in the margin",
    beside: level === "" ? "level with it" : "on its row",
  } as const;
  switch (made.where) {
    case "words":
    case "margin":
    case "beside":
      if (made.gap > BESIDE) return `${mark} is ${where[made.where]}, ${away}${level}${covers}`;
      if (covers !== "") return `${mark} is beside it${level}${covers}`;
      return printed ? `${mark} is beside it${level}` : null;
    case "after":
      return `it marks the place just after those words, with its icon there${covers}`;
    // Preview and PDFium draw each note by itself, so a reply over its parent's icon would show nothing new.
    case "reply":
      return `its icon is drawn as a reply, ${made.gap < 4 ? "next to" : `${away} from`} the note it answers and not over it${covers}; a viewer that threads comments also shows it in that note's thread`;
    case "near":
      return `there is no room level with it, so ${mark} is in the nearest free space, ${made.gap < 4 ? "next to it" : away}${made.by === null ? "" : `, by "${made.by}"`}${covers}`;
    case "in_box":
      return `${mark} is inside the black box it labels`;
    case "in_room":
      return `${mark} is inside the box of ruled lines that holds it`;
    case "end":
      return `${mark} is over the empty end of its box${covers}`;
    case "over":
      return `the page has no free space for ${mark}: it covers part of the page at its left edge${covers}`;
    case "inside":
      return insideWords(made.inside);
    case "highlight":
      return "it highlights those words, and its text shows on the highlight";
    case "underline":
      return "it underlines those words, and its text shows on the underline";
  }
}

/** Where a printed note written in a place the page prints for an answer went, and at what size. */
function insideWords(s: MarkSaid["inside"]): string {
  if (s === null) return "it is written inside its printed place";
  if (s.kind === "square") return "a cross is drawn inside its printed square, with no border";
  if (s.kind === "boxes")
    return `it is written one character to a box in its ${s.boxes} printed boxes, at ${s.size} pt, with no border`;
  const lines = s.lines === 1 ? "on one line" : `on ${s.lines} lines`;
  return `it is written inside its printed box ${lines} at ${s.size} pt, with no border`;
}

export interface WriteLanding {
  /** The model of the draft the call was sent to. */
  readonly prev: PdfModel;
  readonly after: PdfDraft;
  readonly applied: FormatApply<PdfDraft, "pdf"> & { readonly ok: true };
  readonly firstOp: OpId;
  readonly readBack: ReadBack;
  readonly arm: PdfViewSwitches;
}

export function landPdfWrite(w: WriteLanding): Landing<PdfDraft, string, "pdf"> {
  const { after } = w;
  return {
    state: after,
    history: { changed: changedBy(after, w.firstOp), coordinates: null },
    notes: w.applied.notes,
    receipt: (envelope) => {
      const facts = after.facts;
      if (facts === null) throw new Error("a PDF write landed with no facts for its receipt");
      // A page list's receipt is its pages' facts: its notes, fields and stamps went with their pages.
      if (after.paged !== null) return pdfApplied(facts, [], w.readBack, envelope);
      const fields = shownFields(w.prev, after.model, facts.fill.fields, w.arm);
      const shared = sharedFields(after.model, fields, w.arm);
      return pdfApplied(
        { ...facts, fill: { ...facts.fill, fields } },
        shared,
        w.readBack,
        envelope,
        annotationsOf(w.prev, after.model, facts, w.arm, w.firstOp),
        stampsOf(after.model, facts),
        answersOf(w.prev, facts),
      );
    },
  };
}

type Back = Pick<PdfApplied, "fields" | "computed">;

/** Each field whose value the revert brought back, as both drafts show it; a total the tools compute is `computed`. */
function backFields(view: PdfView, after: PdfDraft, op: OpId, arm: PdfViewSwitches): Back {
  const was = new Map((view.state.model.form?.fields ?? []).map((f) => [f.anchor, f]));
  const out: {
    fields: PdfApplied["fields"][number][];
    computed: PdfApplied["computed"][number][];
  } = { fields: [], computed: [] };
  for (const f of after.model.form?.fields ?? []) {
    const old = was.get(f.anchor);
    if (old === undefined) continue;
    const before = shownValue(old, view.state.model, arm);
    const now = shownValue(f, after.model, arm);
    if (before === now) continue;
    const named = {
      anchor: f.anchor,
      label: arm.view === "plain" ? null : f.label.text,
      fullName: f.fullName,
    };
    if (f.calc?.kind === "simple") {
      out.computed.push({
        ...named,
        before,
        after: now,
        stored: storedText(storedOf(f)),
        of: f.calc.of,
      });
      continue;
    }
    out.fields.push({
      op,
      ...named,
      page: pageOf(after.model, f),
      before,
      after: now,
      stored: storedText(storedOf(f)),
      repaired: null,
      skipped: false,
      guard: "empty" as const,
      xfaShared: [],
    });
  }
  return out;
}

export interface RevertLanding {
  readonly view: PdfView;
  readonly after: PdfDraft;
  readonly op: OpId;
  readonly reverting: readonly OpId[];
  readonly readBack: ReadBack;
  /** The kept update's objects; null when nothing is kept and the draft is the base again. */
  readonly written: PdfApplied["written"];
  readonly arm: PdfViewSwitches;
}

/** A revert as op `op`: the base with the kept fills, and the fields whose value came back as its history. */
export function landPdfRevert(r: RevertLanding): Landing<PdfDraft, string, "pdf"> {
  const { fields, computed } = backFields(r.view, r.after, r.op, r.arm);
  const kept = r.written !== null;
  return {
    state: r.after,
    history: {
      changed: [...fields, ...computed].map((f) => ({
        target: f.anchor as string,
        by: { kind: "your_op" as const, op: r.op },
      })),
      coordinates: null,
    },
    notes: [],
    receipt: (envelope) => ({
      ...envelope,
      format: "pdf",
      mode: "direct",
      write: kept ? "appended" : "review_only",
      asked: [
        { op: r.op, kind: "revert_ops", target: r.reverting.map((n) => `op ${n}`).join(", ") },
      ],
      fields,
      shared: [],
      computed,
      notComputed: [],
      secondLayer: { state: "none", fields: 0 },
      annotations: [],
      stamps: [],
      answers: [],
      pages: null,
      marks: [],
      marksElsewhere: [],
      readBack: r.readBack,
      written: r.written,
      signatures: [],
      drawnIn: [],
      cut: [],
      resized: [],
      wrapped: [],
      widened: [],
      restored: [],
      belowPrinted: [],
      underPrint: [],
      overRules: [],
      withdrawn: null,
      replaced: [],
      folded: false,
      surfaces: [],
    }),
  };
}
