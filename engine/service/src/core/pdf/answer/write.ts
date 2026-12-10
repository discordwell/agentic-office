// The answers a turn writes into the places its pages print for them, as part of the page: each a section under ao's
// answer tag in ao's own closing stream (stamp/page.ts), naming its place's box as /BBox and holding the answer as
// /ActualText, its text laid out as a person filling the form writes it (notes/inside.ts), in ao's Helvetica, black,
// a tick a typed cross. So it prints in every viewer and cannot be dragged off, and ao reads it back as its place's
// value (read.ts). An answer replaces the one ao wrote in its place; one taken out leaves the place as it was.
import type { OpId, PageKey } from "@agentic-office/types";
import { literalOf, num, stringOf } from "../fill/appearance.ts";
import { textWidth } from "../fill/fonts.ts";
import { textBytes } from "../fill/text-bytes.ts";
import type { ObjectDoc } from "../objects/index.ts";
import type { PageAnswer, PageModel, PagePlace, PdfModel } from "../read/index.ts";
import { insideLayout, insideRuns, tickSize, type InsideLayout } from "../notes/inside.ts";
import type { NoteStep } from "../notes/marks.ts";
import { printedFont } from "../notes/printed.ts";
import { userBox } from "../notes/space.ts";
import { textMatrix, type Mark } from "../stamp/page.ts";
import { ANSWER_TAG } from "../stamp/walk.ts";
import { union } from "./read.ts";

/** An answer the turn wrote, changed or took out, for the receipt: its place, its text and how it is laid out there. */
export interface AnswerBuilt {
  readonly op: OpId;
  readonly page: PageKey;
  readonly place: number;
  readonly change: "added" | "changed" | "removed";
  /** Its text after the turn; before it, for a removal. */
  readonly text: string;
  /** How it is laid out in its place; null for a removal. */
  readonly laid: InsideLayout | null;
}

/**
 * The turn's answers as sections to cut from its pages and marks to draw on them, and each page's answers as the turn
 * leaves them, which the turn's notes and stamps keep clear of as of the page's own text.
 */
export interface AnswerPlan {
  readonly cuts: ReadonlySet<PageAnswer>;
  readonly marks: ReadonlyMap<PageKey, readonly Mark[]>;
  readonly built: readonly AnswerBuilt[];
  readonly drawn: ReadonlyMap<PageKey, readonly PageAnswer[]>;
}

type AnswerStep = NoteStep & { readonly note: Extract<NoteStep["note"], { op: "answer" }> };
const isAnswer = (s: NoteStep): s is AnswerStep => s.note.op === "answer";

/**
 * An answer's section: its place and box, its text as /ActualText, and each run of it in the page's user space; and the
 * answer as the page will read it, the box its glyphs fill with it.
 */
function answerMark(
  doc: ObjectDoc,
  page: PageModel,
  k: number,
  place: PagePlace,
  text: string,
  laid: InsideLayout,
): { readonly mark: Mark; readonly answer: PageAnswer } {
  const font = printedFont(doc);
  const size = laid.kind === "tick" ? tickSize(place) : laid.size;
  const r = place.rect;
  const [up, down] = [(font.ascent / 1000) * size, (-font.descent / 1000) * size];
  const placed = insideRuns(font, place, laid).map((u) => {
    const [x0, base] = [r.x0 + u.x, r.bottom - u.y];
    const codes = font.encode(u.text).codes;
    const ink = { x0, top: base - up, x1: x0 + textWidth(font, codes, size), bottom: base + down };
    return { ink, run: `${textMatrix(page, x0, base)} Tm ${stringOf(font, codes)} Tj` };
  });
  const box = userBox(page, r).map(num).join(" ");
  const actual = literalOf([...textBytes(text)]);
  const ink = union(
    placed.map((p) => p.ink),
    r,
  );
  return {
    mark: {
      font,
      kept: false,
      section: (name) =>
        [
          `/${ANSWER_TAG} <</Place ${k} /BBox [${box}] /ActualText ${actual}>> BDC`,
          `BT /${name} ${num(size)} Tf 0 g`,
          ...placed.map((p) => p.run),
          "ET",
          "EMC",
        ].join("\n"),
    },
    answer: { place: k, box: r, text, ink, drawn: text, in: null },
  };
}

/** The model as the turn's answers leave its pages: those it takes out or replaces gone, those it writes there. */
export function answeredModel(model: PdfModel, plan: AnswerPlan): PdfModel {
  if (plan.built.length === 0) return model;
  const pages = model.pages.map((p) => ({
    ...p,
    answers: [...p.answers.filter((a) => !plan.cuts.has(a)), ...(plan.drawn.get(p.key) ?? [])],
  }));
  return { ...model, pages };
}

/**
 * The turn's answers on its base: the last op of each place wins, the base's answer there cut. A place the base does
 * not print, or a text its place does not hold, is a fault here: the call's checks refuse it first.
 */
export function planAnswers(
  doc: ObjectDoc,
  model: PdfModel,
  steps: readonly NoteStep[],
): AnswerPlan | string {
  const last = new Map<string, AnswerStep>();
  for (const s of steps.filter(isAnswer)) last.set(`${s.note.page} ${s.note.place}`, s);
  const cuts = new Set<PageAnswer>();
  const marks = new Map<PageKey, Mark[]>();
  const drawn = new Map<PageKey, PageAnswer[]>();
  const built: AnswerBuilt[] = [];
  for (const s of last.values()) {
    const { page: key, place: k, text } = s.note;
    const page = model.pages.find((p) => p.key === key);
    const place = page?.places[k];
    if (page === undefined || place === undefined) return `no place ${k} on page ${key}`;
    const old = page.answers.find((a) => a.place === k);
    if (old !== undefined) cuts.add(old);
    const base = { op: s.op, page: key, place: k };
    if (text === null) {
      built.push({ ...base, change: "removed", text: old?.text ?? "", laid: null });
      continue;
    }
    const laid = insideLayout(doc, place, text);
    if ("max" in laid) return `the answer for place ${k} on page ${key} does not fit it`;
    const { mark, answer } = answerMark(doc, page, k, place, text, laid);
    marks.set(key, [...(marks.get(key) ?? []), mark]);
    drawn.set(key, [...(drawn.get(key) ?? []), answer]);
    built.push({ ...base, change: old === undefined ? "added" : "changed", text, laid });
  }
  return { cuts, marks, built, drawn };
}
