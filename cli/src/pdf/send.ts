// A save's writes: the changed fields as one pdf.fill, the notes as one pdf.annotate and the stamps as another, in the
// turn the save runs. A refusal that names one line drops that line, with its reason, and the rest goes again; one that
// names none holds for every line; the stamps go whole or not at all. Two boxes of one choice, one ticked and one
// unticked, are one write: the tick unticks the other, so the untick is written with it. A note whose line is gone
// while a new line writes its text again is being moved: a refusal of the new line holds its removal too.
import type { PdfApplied, Refused, RefusalReason } from "@agentic-office/contracts";
import { renderRefusal } from "@agentic-office/contracts/results";
import {
  lineNamed,
  newNote,
  printedMarkWhy,
  type Fill,
  type NoteChange,
  type PrintedMark,
  type Problem,
  type SentKey,
} from "@agentic-office/service/ao/pdf";
import type { PdfTurn } from "./engine.ts";

export interface Sent<T> {
  readonly applied: PdfApplied | null;
  /** The lines of the applied write, in its order. */
  readonly sent: readonly T[];
  readonly refused: readonly {
    readonly item: T;
    readonly reason: RefusalReason;
    readonly engine: string;
    /** The line whose refusal held this one, in a write that goes whole or not at all; null when it was refused. */
    readonly by: T | null;
  }[];
  /** A line written with another's write, as an untick with the tick of its choice. */
  readonly folded: readonly { readonly item: T; readonly with: T }[];
  readonly draft: number;
}

type Tool = "pdf.fill" | "pdf.annotate" | "pdf.pages";

const keyOfFill = (f: Fill): SentKey => ({ field: f.entry.anchor, note: null, quote: null });
const keyOfNote = (n: NoteChange): SentKey => ({
  field: n.item.field ?? n.place,
  note: n.item.change ?? n.item.remove ?? n.item.reply ?? null,
  quote: n.item.at?.text ?? null,
});

const fillInput = (fills: readonly Fill[], base: number): object => ({
  base,
  fields: fills.map((f) => ({
    field: f.entry.anchor,
    value: f.value,
    ...(f.entry.expect === null ? {} : { expect: f.entry.expect }),
  })),
});
const noteInput = (notes: readonly NoteChange[], base: number): object => ({
  base,
  items: notes.map((n) => n.item),
});

/** The untick of two boxes that one tick sets both of, or null when the overlap is not that. */
function untick<T>(
  r: RefusalReason,
  items: readonly T[],
  valueOf: (t: T) => unknown,
): number | null {
  if (r.code !== "batch_overlap") return null;
  const [a, b] = [items[r.first], items[r.second]];
  if (a === undefined || b === undefined) return null;
  const [va, vb] = [valueOf(a), valueOf(b)];
  if (va === false && vb === true) return r.first;
  return va === true && vb === false ? r.second : null;
}

/** The engine's own reason line of a refusal, which a code the folder does not word is told by. */
export const engineLine = (t: PdfTurn, tool: Tool, r: Refused): string =>
  renderRefusal(r, tool, 4_000, t.render).split("\n")[1] ?? r.reason.code;

async function sendAll<T>(
  t: PdfTurn,
  tool: Tool,
  items: readonly T[],
  draft: number,
  how: {
    readonly input: (items: readonly T[], base: number) => object;
    readonly key: (t: T) => SentKey;
    readonly value: (t: T) => unknown;
    /** One refused line holds the rest: the write goes whole or not at all. */
    readonly whole: boolean;
    /** The lines a refused one holds back with it. */
    readonly held?: (refused: T, rest: readonly T[]) => readonly T[];
  },
): Promise<Sent<T>> {
  let left = [...items];
  const refused: Sent<T>["refused"][number][] = [];
  const folded: Sent<T>["folded"][number][] = [];
  while (left.length > 0) {
    const out = await t.s.write(tool, how.input(left, draft), t.call());
    if (out.outcome === "applied")
      return { applied: out, sent: left, refused, folded, draft: out.draft.after };
    const engine = engineLine(t, tool, out);
    const r = out.reason;
    const off = untick(r, left, how.value);
    const other =
      off === null || r.code !== "batch_overlap"
        ? undefined
        : left[off === r.first ? r.second : r.first];
    const k = off ?? lineNamed(r, left.map(how.key));
    const hit = k === null ? undefined : left[k];
    if (hit === undefined) {
      refused.push(...left.map((item) => ({ item, reason: r, engine, by: null })));
      return { applied: null, sent: [], refused, folded, draft };
    }
    if (other !== undefined) folded.push({ item: hit, with: other });
    else refused.push({ item: hit, reason: r, engine, by: null });
    left = left.filter((x) => x !== hit);
    if (how.whole) {
      refused.push(...left.map((item) => ({ item, reason: r, engine, by: hit })));
      return { applied: null, sent: [], refused, folded, draft };
    }
    const held = other === undefined ? (how.held?.(hit, left) ?? []) : [];
    refused.push(...held.map((item) => ({ item, reason: r, engine, by: hit })));
    left = left.filter((x) => !held.includes(x));
  }
  return { applied: null, sent: [], refused, folded, draft };
}

export const sendFills = (t: PdfTurn, fills: readonly Fill[], draft: number): Promise<Sent<Fill>> =>
  sendAll(t, "pdf.fill", fills, draft, {
    input: fillInput,
    key: keyOfFill,
    value: (f) => f.value,
    whole: false,
  });

const flat = (s: string): string => s.replace(/\s+/gu, " ").trim();

/** The removals of notes whose text a refused new note writes again, which stay with it. */
function moved(refused: NoteChange, rest: readonly NoteChange[]): NoteChange[] {
  const { note, change, reply } = refused.item;
  if (note === undefined || change !== undefined || reply !== undefined) return [];
  return rest.filter((n) => n.item.remove !== undefined && flat(n.item.expect ?? "") === flat(note));
}

const annotate = (
  t: PdfTurn,
  items: readonly NoteChange[],
  draft: number,
  whole: boolean,
): Promise<Sent<NoteChange>> =>
  sendAll(t, "pdf.annotate", items, draft, {
    input: noteInput,
    key: keyOfNote,
    value: () => null,
    whole,
    held: moved,
  });

export const sendNotes = (
  t: PdfTurn,
  notes: readonly NoteChange[],
  draft: number,
): Promise<Sent<NoteChange>> => annotate(t, notes, draft, false);

/** Stamps go together or not at all, so no stamp is taken out while the text that replaces it is refused. */
export const sendStamps = (
  t: PdfTurn,
  stamps: readonly NoteChange[],
  draft: number,
): Promise<Sent<NoteChange>> => annotate(t, stamps, draft, true);

/**
 * Why the printed note after the words has no room beside them, tried with its mark on the draft as it stands, or null
 * where it has: the engine refuses one that has none for its text, and names where on the page it has, `spot`
 * (core/pdf/fill/apply.ts unplacedRefusal).
 */
async function noRoomFor(
  t: PdfTurn,
  m: PrintedMark,
  draft: number,
): Promise<{ readonly spot: string | null } | null> {
  const items = [newNote(m.mark), newNote(m.printed)];
  if (items.some((i) => i === null)) return null;
  const out = await t.s.trial("pdf.annotate", { base: draft, items }, t.call());
  if (out.outcome === "applied") return null;
  const issue = out.reason.code === "invalid_input" ? out.reason.issues[0] : undefined;
  if (issue?.path !== "items[1].note" || !issue.problem.startsWith("has no room")) return null;
  return { spot: /`(printed [^`]*% down:)/u.exec(issue.expected)?.[1] ?? null };
}

/**
 * The problems with each printed mark's advice tried as the next save would write it, after this save's notes: where
 * the printed note after its words has no room, the advice is the mark alone and where on the page its text has room,
 * and the line it names is taken.
 */
export async function triedMarks(
  t: PdfTurn,
  problems: readonly Problem[],
  marks: readonly { readonly line: number; readonly mark: PrintedMark }[],
  draft: number,
): Promise<Problem[]> {
  const out = [...problems];
  for (const { line, mark } of marks) {
    const k = out.findIndex((p) => p.file === "notes.md" && p.line === line);
    const p = out[k];
    const none = p === undefined ? null : await noRoomFor(t, mark, draft);
    if (p !== undefined && none !== null)
      out[k] = { ...p, why: printedMarkWhy(mark, false, none.spot) };
  }
  return out;
}
