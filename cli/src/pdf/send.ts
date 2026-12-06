// A save's writes: the changed fields as one pdf.fill and the notes as one pdf.annotate, in the turn the save runs.
// A refusal that names one line drops that line, with its reason, and the rest goes again; one that names none holds
// for every line. Two boxes of one choice, one ticked and one unticked, are one write: the tick unticks the other,
// so the untick is written with it.
import type { PdfApplied, Refused, RefusalReason } from "@agentic-office/contracts";
import { renderRefusal } from "@agentic-office/contracts/results";
import {
  lineNamed,
  type Fill,
  type NoteChange,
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
  }[];
  /** A line written with another's write, as an untick with the tick of its choice. */
  readonly folded: readonly { readonly item: T; readonly with: T }[];
  readonly draft: number;
}

type Tool = "pdf.fill" | "pdf.annotate";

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
const engineLine = (t: PdfTurn, tool: Tool, r: Refused): string =>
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
      refused.push(...left.map((item) => ({ item, reason: r, engine })));
      return { applied: null, sent: [], refused, folded, draft };
    }
    if (other !== undefined) folded.push({ item: hit, with: other });
    else refused.push({ item: hit, reason: r, engine });
    left = left.filter((x) => x !== hit);
  }
  return { applied: null, sent: [], refused, folded, draft };
}

export const sendFills = (t: PdfTurn, fills: readonly Fill[], draft: number): Promise<Sent<Fill>> =>
  sendAll(t, "pdf.fill", fills, draft, { input: fillInput, key: keyOfFill, value: (f) => f.value });

export const sendNotes = (
  t: PdfTurn,
  notes: readonly NoteChange[],
  draft: number,
): Promise<Sent<NoteChange>> =>
  sendAll(t, "pdf.annotate", notes, draft, { input: noteInput, key: keyOfNote, value: () => null });
