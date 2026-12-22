// The printed notes a save writes, new and changed, gathered with what each marks and placed together, at the size of
// the printed notes their page keeps or else at one size (printed-place.ts); or the first one with no place on its
// line, which stops the save.
import type { ObjRef, OpId, PageKey } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import { at, type PageModel, type PdfModel } from "../read/index.ts";
import { insideOf, lineOf, rowsAt, type NoteStep, type Targeted } from "./marks.ts";
import { boxNamed, NOTE_ON, placeNamed } from "./names.ts";
import { placeSave, type PrintAsk, type PrintPlace } from "./printed-place.ts";
import { clearSpot, freeSpot, pointBy } from "./printed-spot.ts";
import { LEAST_SIZE } from "./printed.ts";

/** A printed note of the base whose text changes, which is placed again about what it marked. */
export interface Edited {
  readonly ref: ObjRef;
  readonly op: OpId;
  readonly ask: PrintAsk;
  /** It is about nothing but its own place on the page. */
  readonly spot: boolean;
}

/** A changed printed note beside what it marks, with what that is; null for any other changed note. */
export function editedOf(model: PdfModel, ref: ObjRef, s: NoteStep): Edited | null {
  const n = model.notes.find((x) => x.ref === ref);
  const page = model.pages.find((p) => p.key === n?.page);
  if (s.note.op !== "edit_note" || n?.kind !== "free_text" || page === undefined) return null;
  // A note of ours in a place the page prints for an answer is drawn in it again (inside.ts).
  const place = n.ours ? placeNamed(n.nm) : null;
  if (place !== null && page.places[place] !== undefined) return null;
  const field = model.form?.fields.find((f) => n.nm?.endsWith(`${NOTE_ON}${f.fullName}`) === true);
  const box = boxNamed(n.nm);
  const dark = box === null ? undefined : page.darkBoxes[box]?.rect;
  const words = n.on?.quads ?? [];
  const marked = words[0] ?? field?.widgets[0]?.rect ?? dark;
  // One about its own place alone is set by the point it was, and not beside its old box: each change would move it on.
  const target = marked ?? pointBy(n.rect);
  const ask = { page, target, words, text: s.note.text, box: dark !== undefined };
  return { ref, op: s.op, ask, spot: marked === undefined };
}

/**
 * A printed note the save could not place on the line it marks, or in the room of ruled lines that holds what it marks
 * nor beside it outside another (`room`): its op, about how much of its text would fit, and where all of it would.
 */
export interface Unplaced {
  readonly unplaced: {
    readonly op: OpId;
    readonly fits: number;
    readonly of: number;
    readonly room: boolean;
    /** Where on its page, counted from 1, a new note's whole text has room: so many percent down (printed-spot.ts). */
    readonly spot: { readonly page: number; readonly percent: number } | null;
  };
}

export interface PrintedPlan {
  readonly added: ReadonlyMap<OpId, PrintPlace>;
  readonly edited: ReadonlyMap<ObjRef, PrintPlace>;
}

/**
 * The text size of the printed notes of ao's that `model`'s pages hold, by page, the largest where they differ, and no
 * less than the least size a note is set at, which an earlier ao's smaller notes hold no new one under: the notes
 * written in a place a page prints for an answer are answers, not printed notes.
 */
function keptSizes(doc: ObjectDoc, model: PdfModel): Map<PageKey, number> {
  const out = new Map<PageKey, number>();
  for (const n of model.notes) {
    if (!n.ours || n.kind !== "free_text" || placeNamed(n.nm) !== null) continue;
    const da = at(doc, { t: "ref", v: n.ref }, "DA");
    const size =
      da?.t === "str"
        ? Number(/([\d.]+)\s+Tf/u.exec(new TextDecoder("latin1").decode(da.v))?.[1])
        : NaN;
    if (size > 0) out.set(n.page, Math.max(out.get(n.page) ?? LEAST_SIZE, size));
  }
  return out;
}

/**
 * The save's printed notes placed together, on the model less the notes the turn removes or changes, `gone`: each new
 * one by its op, each changed one by its note; or the first that has no place.
 */
export function printedPlan(
  doc: ObjectDoc,
  model: PdfModel,
  targets: readonly Targeted[],
  edited: readonly Edited[],
  gone: ReadonlySet<ObjRef>,
): PrintedPlan | Unplaced {
  const asks = [
    ...targets.flatMap(({ s, t }) =>
      s.note.op === "note" && s.note.printed && insideOf(doc, s, t) === null
        ? [
            {
              op: s.op,
              ref: null,
              ask: {
                page: t.page,
                target: t.target,
                words: t.words,
                line: lineOf(t),
                text: s.note.text,
                box: t.box,
              },
            },
          ]
        : [],
    ),
    ...edited.map((e) => ({ op: e.op, ref: e.ref, ask: e.ask })),
  ];
  const at = (p: PageModel): number => model.pages.indexOf(p);
  asks.sort(
    (a, b) =>
      at(a.ask.page) - at(b.ask.page) ||
      a.ask.target.top - b.ask.target.top ||
      a.ask.target.x0 - b.ask.target.x0,
  );
  const others = { ...model, notes: model.notes.filter((n) => !gone.has(n.ref)) };
  const kept = keptSizes(doc, others);
  const wanted = asks.map((a) => a.ask);
  const plan = placeSave(others, doc, wanted, kept);
  const taken = plan.placed.flatMap((p, i) =>
    "box" in p ? [{ page: wanted[i]?.page, box: p.box }] : [],
  );
  // Where a note that runs down beside rows not its own would stand beside none; no two are sent to one place.
  const clearOf = (ask: PrintAsk, p: PrintPlace): number | null => {
    const past = p.where === "beside" || p.where === "margin";
    if (!past || rowsAt(ask, p.box, p.laid).beside.length === 0) return null;
    const there = taken.filter((t) => t.page === ask.page).map((t) => t.box);
    const spot = clearSpot(others, doc, ask, there, p.laid.size);
    if (spot !== null) taken.push({ page: ask.page, box: spot.box });
    return spot?.percent ?? null;
  };
  const added = new Map<OpId, PrintPlace>();
  const changed = new Map<ObjRef, PrintPlace>();
  for (const [i, a] of asks.entries()) {
    const p = plan.placed[i];
    if (p === undefined) continue;
    if ("fits" in p) {
      const percent = a.ref === null ? freeSpot(others, doc, wanted, i, kept) : null;
      const spot = percent === null ? null : { page: at(a.ask.page) + 1, percent };
      return { unplaced: { op: a.op, fits: p.fits, of: p.of, room: p.room, spot } };
    }
    const clearAt = clearOf(a.ask, p);
    if (a.ref === null) added.set(a.op, { ...p, clearAt });
    else changed.set(a.ref, { ...p, clearAt });
  }
  return { added, edited: changed };
}
