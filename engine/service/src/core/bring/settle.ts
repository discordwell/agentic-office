// Which of the copies' comments a merge brings, and where: each new one the merge of its paragraph or row places, or
// a place found for it (stands.ts), with the thread it answers. What has no place is named with the reason.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { CommentLook } from "../comments/look.ts";
import type { PartText } from "../opc/index.ts";
import type { Named } from "../wml/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";
import type { Body, Unit } from "./blocks.ts";
import type { CopyComments } from "./comments.ts";
import type { NoteMarks } from "./merge.ts";
import { noteMarks } from "./own-marks.ts";
import { firstWords, type UnitIn } from "./pair.ts";
import type { Candidate, Comments } from "./placed.ts";
import type { Left } from "./report.ts";
import { laid } from "./slots.ts";
import { marksIn, notesOf, placeOf, type Marked, type Place, type Sides } from "./stands.ts";

export interface CopySide {
  readonly body: Body;
  readonly comments: CopyComments;
}

/** The file and the copies as their comments' places are looked up: read once for a bring. */
export interface Standing {
  readonly sides: readonly Sides[];
  readonly marks: readonly ReadonlyMap<string, Marked>[];
}

export function standing(
  file: OpenDocument,
  body: Body,
  ins: readonly CopySide[],
  pairs: readonly ReadonlyMap<number, number>[],
): Standing {
  const fileNotes = notesOf(file, "f");
  return {
    sides: ins.map((c, k) => ({
      file: body,
      fileNotes,
      copy: c.body,
      copyNotes: notesOf(c.comments.doc, `c${k}`),
      back: new Map([...(pairs[k] ?? [])].map(([f, t]) => [t, f] as const)),
    })),
    marks: ins.map((c) => marksIn(c.comments.wdoc.stories)),
  };
}

export interface Settled {
  /** The comments brought, in the order their marks were met. */
  readonly kept: readonly Candidate[];
  /** The place of each that no merged paragraph or row places. */
  readonly places: ReadonlyMap<Candidate, Place>;
  readonly left: Left[];
}

/** The comments to bring once the merge placed the marks it can. `leave`: those the check left out, by "copy:id". */
export function settled(
  s: Standing,
  ins: readonly CopySide[],
  comments: Comments,
  leave: ReadonlySet<string>,
): Settled {
  const left: Left[] = [];
  const places = new Map<Candidate, Place>();
  const keyOf = (c: Candidate): string => `${c.b.copy}:${c.b.from.id}`;
  const name = (c: Candidate, why: Extract<Left, { k: "comment" }>["why"], where = ""): void => {
    left.push({ k: "comment", copy: c.b.copy, author: c.b.from.author, text: c.b.text, why, where });
  };
  let kept: Candidate[] = [];
  for (const [k, c] of ins.entries())
    // A copy that is another document has a line of its own, which says nothing of it is brought.
    for (const id of s.sides[k]?.back.size === 0 ? [] : c.comments.wdoc.comments.keys()) {
      const one = comments.candidate(k, id);
      if (one === null || leave.has(keyOf(one))) continue;
      const marked = s.marks[k]?.get(id);
      const whole = [...(marked?.kinds ?? [])].every((kind) => one.placed.has(kind));
      if (one.placed.has("ref") && whole) {
        kept.push(one);
        continue;
      }
      const place = placeOf(s.sides[k] as Sides, id, marked);
      if (typeof place === "string") {
        name(one, place, marked?.part ?? "");
        continue;
      }
      comments.apart.add(keyOf(one));
      places.set(one, place);
      kept.push(one);
    }
  // A reply needs its thread: the file's own comment, or one brought with it.
  for (let changed = true; changed;) {
    const keys = new Set(kept.map(keyOf));
    const threaded = (c: Candidate): boolean => {
      const up = c.b.from.replyTo;
      const matched = ins[c.b.copy]?.comments.matched;
      return up === null || matched?.has(up) === true || keys.has(`${c.b.copy}:${up}`);
    };
    const gone = kept.filter((c) => !threaded(c));
    for (const c of gone) name(c, "thread");
    kept = kept.filter(threaded);
    changed = gone.length > 0;
  }
  for (const c of kept) {
    const p = places.get(c);
    if (p === undefined || p.on === p.now || c.b.from.replyTo !== null) continue;
    left.push({
      k: "stood",
      copy: c.b.copy,
      author: c.b.from.author,
      text: c.b.text,
      on: p.on,
      now: p.now,
      where: firstWords(p.unit.text),
    });
  }
  return { kept, places, left };
}

/** A place of its own with the marks of the comments that go there, and its paragraph as the merge reads one. */
export interface PlacedUnit {
  readonly place: Place;
  readonly unit: UnitIn;
  readonly marks: NoteMarks[];
}

/** The paragraphs that take comments with places of their own, each once. */
export function placedUnits(places: ReadonlyMap<Candidate, Place>, look: CommentLook): PlacedUnit[] {
  const out = new Map<Unit, PlacedUnit>();
  for (const [c, place] of places) {
    const { unit, group } = place;
    const at = out.get(unit) ?? {
      place,
      unit: { unit, group, laid: laid(group.atoms), parts: [] },
      marks: [],
    };
    at.marks.push(noteMarks(c.b.id, place, look));
    out.set(unit, at);
  }
  return [...out.values()];
}

/** The file's note parts with the comments that go in them. */
export function noteParts(
  placed: readonly PlacedUnit[],
  written: (u: UnitIn, marks: readonly NoteMarks[]) => XmlSplice[],
): PartText[] {
  const by = new Map<PartName, { n: Named; splices: XmlSplice[] }>();
  for (const { place, unit, marks } of placed) {
    if (place.n === null) continue;
    const at = by.get(place.part) ?? { n: place.n, splices: [] };
    at.splices.push(...written(unit, marks));
    by.set(place.part, at);
  }
  return [...by].map(([part, { n, splices }]) => ({ part, text: spliceXml(n.t.source, splices) }));
}
