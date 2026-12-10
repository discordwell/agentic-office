// The answers ao wrote into the places a page prints for them (write.ts): each section of the page's content under
// ao's answer tag, its text from its /ActualText, the place's box from its /BBox, and the box its glyphs fill, whose
// characters the page's lines leave out as a stamp's are, so the page reads, and finds its places, as it did.
import type { ObjRef, Rect } from "@agentic-office/types";
import type { PageAnswer } from "../read/model.ts";
import type { PlaceFound } from "../read/places.ts";
import { toDisplayPoint, type PageNode } from "../read/pages.ts";
import { textString } from "../read/values.ts";
import type { Run, Section } from "../stamp/walk.ts";

/** A user-space box as the page shows it. */
function shown(page: PageNode, x0: number, y0: number, x1: number, y1: number): Rect {
  const a = toDisplayPoint(page, x0, y0);
  const b = toDisplayPoint(page, x1, y1);
  return {
    x0: Math.min(a.x, b.x),
    top: Math.min(a.y, b.y),
    x1: Math.max(a.x, b.x),
    bottom: Math.max(a.y, b.y),
  };
}

/** A run's glyphs as the page shows them: along its baseline, its ascent above and its descent below. */
function inkOf(page: PageNode, r: Run): Rect {
  const a = toDisplayPoint(page, r.from.x, r.from.y);
  const b = toDisplayPoint(page, r.to.x, r.to.y);
  const base = (a.y + b.y) / 2;
  return {
    x0: Math.min(a.x, b.x),
    top: base - r.ascent * r.size,
    x1: Math.max(a.x, b.x),
    bottom: base - r.descent * r.size,
  };
}

/** The box that holds every one of `rs`; `or` when there is none. */
export const union = (rs: readonly Rect[], or: Rect): Rect =>
  rs.length === 0
    ? or
    : {
        x0: Math.min(...rs.map((r) => r.x0)),
        top: Math.min(...rs.map((r) => r.top)),
        x1: Math.max(...rs.map((r) => r.x1)),
        bottom: Math.max(...rs.map((r) => r.bottom)),
      };

/** The answers of a page whose content streams are `streams`, from its walked `sections`, in content order. */
export function answersOf(
  page: PageNode,
  streams: readonly ObjRef[],
  sections: readonly Section[],
): PageAnswer[] {
  return sections.flatMap((s) => {
    const a = s.answer;
    const [x0, y0, x1, y1] = a?.box ?? [];
    if (a === null || x0 === undefined || y0 === undefined || x1 === undefined || y1 === undefined)
      return [];
    if (s.end === null || a.box.length !== 4) return [];
    const box = shown(page, x0, y0, x1, y1);
    const drawn = s.runs.map((r) => r.text).join("");
    const stream = streams[s.start.stream];
    const whole = s.end.stream === s.start.stream && stream !== undefined;
    return [
      {
        place: null,
        box,
        text: a.text === null ? drawn : textString(a.text),
        ink: union(
          s.runs.map((r) => inkOf(page, r)),
          box,
        ),
        drawn,
        in: whole ? { stream, from: s.start.at, to: s.end.at } : null,
      },
    ];
  });
}

/** The two boxes are one place's, each side within a point. */
const same = (a: Rect, b: Rect): boolean =>
  Math.abs(a.x0 - b.x0) <= 1 &&
  Math.abs(a.x1 - b.x1) <= 1 &&
  Math.abs(a.top - b.top) <= 1 &&
  Math.abs(a.bottom - b.bottom) <= 1;

/**
 * The places a page's answers are read in: the page's places, `all` of them on a form with no fields and else those
 * that hold an answer, with a box of its own for an answer whose place the page no longer prints as one, named by no
 * words, so that every answer ao wrote reads back as a value a save can change or take out. Top to bottom, then left
 * to right.
 */
export function answeredPlaces(
  found: readonly PlaceFound[],
  answers: readonly PageAnswer[],
  o: { readonly body: number; readonly all: boolean },
): PlaceFound[] {
  const held = (r: Rect): boolean => answers.some((a) => same(a.box, r));
  const own = answers
    .filter((a) => !found.some((p) => same(p.rect, a.box)))
    .map((a) => ({
      kind: "box" as const,
      rect: a.box,
      cells: [],
      label: "",
      size: o.body,
      level: null,
    }));
  return [...found.filter((p) => o.all || held(p.rect)), ...own].sort(
    (a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0,
  );
}

/** Each answer given the place whose box it names; null where the page finds no such place. */
export function placedAnswers(
  answers: readonly PageAnswer[],
  places: readonly { readonly rect: Rect }[],
): PageAnswer[] {
  return answers.map((a) => {
    const k = places.findIndex((p) => same(p.rect, a.box));
    return { ...a, place: k < 0 ? null : k };
  });
}
