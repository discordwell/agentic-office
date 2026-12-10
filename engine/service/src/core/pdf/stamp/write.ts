// The stamps a turn prints and takes out, as objects (page.ts writes each page). A stamp and an unstamp at one place in
// one turn are one stamp changed, page by page: where the page already reads the new text at its size it is left as
// it is; else the new text is printed where the old one was, lined up on the same side, on its baseline, in its font
// where that font holds the text and else in ao's Helvetica. Pages only the unstamp names lose their stamp; pages only
// the stamp names take one placed as place.ts places it.
import { stampTexts, type StampFault } from "@agentic-office/contracts";
import type { OpId, PageKey, Rect, StampSpec } from "@agentic-office/types";
import { fontFrom, textWidth, type DrawFont } from "../fill/fonts.ts";
import {
  newRef,
  pdfDict,
  pdfName,
  type ObjectChange,
  type ObjectDoc,
  type PdfValue,
} from "../objects/index.ts";
import { pageTree, type PageStamp, type PdfModel } from "../read/index.ts";
import type { NoteStep } from "../notes/marks.ts";
import { printedFont } from "../notes/printed.ts";
import { answeredModel, type AnswerBuilt, type AnswerPlan } from "../answer/write.ts";
import { openingStream, pageAfter, stampMark, type Draw } from "./page.ts";
import { faultAt, moveOf, placeStamp } from "./place.ts";
import { partsOf } from "./read.ts";

/** What a page of a stamp op shows once written, for the read-back: its text, box and size. */
export interface StampCheck {
  readonly key: PageKey;
  readonly text: string;
  readonly rect: Rect;
  readonly size: number;
}

/**
 * A stamp op of the turn as built: the pages it printed or took out by number with its text on each, the pages it left
 * as they were, the pages it printed in the place of the stamp it replaces with the font it used there, how far it
 * moved from its place, and each page's text, box and size for the read-back.
 */
export interface StampBuilt {
  readonly op: OpId;
  readonly change: "added" | "removed";
  readonly stamp: StampSpec;
  readonly pages: readonly number[];
  readonly texts: readonly string[];
  readonly kept: readonly number[];
  readonly inPlace: readonly {
    readonly pages: number[];
    readonly font: string;
    readonly was: string;
  }[];
  readonly move: number;
  readonly faults: readonly StampFault[];
  readonly checks: readonly StampCheck[];
}

const HELVETICA: PdfValue = pdfDict([
  ["Type", pdfName("Font")],
  ["Subtype", pdfName("Type1")],
  ["BaseFont", pdfName("Helvetica")],
  ["Encoding", pdfName("WinAnsiEncoding")],
]);

type StampStep = NoteStep & {
  readonly note: { readonly op: "stamp" | "unstamp"; readonly stamp: StampSpec };
};
const isStamp = (s: NoteStep): s is StampStep => s.note.op === "stamp" || s.note.op === "unstamp";

/** The stamps an unstamp takes out, by page, as the base holds them; or why one is not there. */
function taken(
  model: PdfModel,
  s: StampSpec,
  claimed: ReadonlySet<PageStamp>,
): Map<PageKey, PageStamp> | string {
  const texts = stampTexts(s.text, s.numbered, s.pages.length);
  const out = new Map<PageKey, PageStamp>();
  for (const [k, key] of s.pages.entries()) {
    const page = model.pages.find((p) => p.key === key);
    const hit = page?.stamps.find(
      (x) => x.at === s.at && x.text === texts[k] && x.in !== null && !claimed.has(x),
    );
    if (hit === undefined)
      return `no stamp "${texts[k] ?? ""}" at the ${s.at} of page ${key} to take out`;
    out.set(key, hit);
  }
  return out;
}

/** An unstamp of the turn, the stamps it takes out by page, and the pages a stamp of the turn took over. */
interface Out {
  readonly step: StampStep;
  readonly hits: ReadonlyMap<PageKey, PageStamp>;
  readonly paired: Set<PageKey>;
  used: boolean;
}

/** The new text drawn in the old stamp's place: its side, its baseline, its font where that font holds the text. */
function inPlace(doc: ObjectDoc, old: PageStamp, text: string, s: StampSpec): Draw {
  const own = fontFrom(doc, old.font.name, old.font.entry);
  const holds = own !== null && own.encode(text).missing.length === 0;
  const font: DrawFont = holds ? own : printedFont(doc);
  const w = textWidth(font, font.encode(text).codes, s.size);
  const { col } = partsOf(s.at);
  const x0 =
    col === "left"
      ? old.rect.x0
      : col === "right"
        ? old.rect.x1 - w
        : (old.rect.x0 + old.rect.x1 - w) / 2;
  const [up, down] = [(font.ascent / 1000) * s.size, (-font.descent / 1000) * s.size];
  const box = { x0, top: old.base - up, x1: x0 + w, bottom: old.base + down };
  return { at: s.at, box, base: up, size: s.size, font, kept: holds, text };
}

interface Plan {
  readonly gone: Set<PageStamp>;
  readonly draws: Map<PageKey, Draw[]>;
  readonly stamped: StampBuilt[];
  /** The boxes the turn's notes hold on each page, which its stamps keep clear of as of the page's own text. */
  readonly notes: ReadonlyMap<PageKey, readonly Rect[]>;
}

const add = <K, V>(m: Map<K, V[]>, k: K, v: V): void => {
  m.set(k, [...(m.get(k) ?? []), v]);
};

/** One stamp op: its pages left as they are, printed in place, and placed afresh. */
function stampOne(
  doc: ObjectDoc,
  model: PdfModel,
  s: StampStep,
  out: Out | undefined,
  p: Plan,
): void {
  const spec = s.note.stamp;
  const texts = stampTexts(spec.text, spec.numbered, spec.pages.length);
  const no = (key: PageKey): number => model.pages.findIndex((x) => x.key === key) + 1;
  const kept: number[] = [];
  const fresh: { key: PageKey; text: string }[] = [];
  const printed = new Map<PageKey, { text: string; draw: Draw }>();
  const faults: StampFault[] = [];
  const fonts = new Map<string, { pages: number[]; font: string; was: string }>();
  const holdsOf = (key: PageKey): Rect[] => [
    ...(p.draws.get(key) ?? []).map((d) => d.box),
    ...(p.notes.get(key) ?? []),
  ];
  const goneOf = (key: PageKey): Rect[] =>
    (model.pages.find((x) => x.key === key)?.stamps ?? [])
      .filter((x) => p.gone.has(x))
      .map((x) => x.rect);
  for (const [k, key] of spec.pages.entries()) {
    const text = texts[k] ?? "";
    const old = out?.hits.get(key);
    const page = model.pages.find((x) => x.key === key);
    if (old === undefined || page === undefined) {
      fresh.push({ key, text });
      continue;
    }
    out?.paired.add(key);
    if (old.text === text && Math.abs(old.size - spec.size) < 0.05) {
      kept.push(no(key));
      p.gone.delete(old);
      continue;
    }
    const draw = inPlace(doc, old, text, spec);
    const fault = faultAt(model, page, draw.box, goneOf(key), holdsOf(key));
    if (fault !== null) faults.push({ page: no(key), ...fault });
    add(p.draws, key, draw);
    printed.set(key, { text, draw });
    const was = fontFrom(doc, old.font.name, old.font.entry)?.baseFont ?? old.font.name;
    const font = draw.font.baseFont;
    const g = fonts.get(`${font}\n${was}`) ?? { pages: [], font, was };
    g.pages.push(no(key));
    fonts.set(`${font}\n${was}`, g);
  }
  const placed = placeStamp(
    model,
    doc,
    {
      pages: fresh.map((f) => f.key),
      texts: fresh.map((f) => f.text),
      at: spec.at,
      size: spec.size,
    },
    new Map(fresh.map((f) => [f.key, goneOf(f.key)])),
    new Map(fresh.map((f) => [f.key, holdsOf(f.key)])),
  );
  const helvetica = printedFont(doc);
  for (const x of placed) {
    const draw = {
      at: spec.at,
      box: x.box,
      base: x.base,
      size: spec.size,
      font: helvetica,
      kept: false,
      text: x.text,
    };
    add(p.draws, x.page.key, draw);
    printed.set(x.page.key, { text: x.text, draw });
    if (x.fault !== null) faults.push({ page: no(x.page.key), ...x.fault });
  }
  const order = spec.pages.filter((key) => printed.has(key));
  p.stamped.push({
    op: s.op,
    change: "added",
    stamp: spec,
    pages: order.map(no),
    texts: order.map((key) => printed.get(key)?.text ?? ""),
    kept,
    inPlace: [...fonts.values()],
    move: moveOf(placed, spec.at),
    faults: faults.sort((a, b) => a.page - b.page),
    checks: order.flatMap((key) => {
      const w = printed.get(key);
      return w === undefined ? [] : [{ key, text: w.text, rect: w.draw.box, size: spec.size }];
    }),
  });
}

export interface PageMarksBuilt {
  readonly changes: ObjectChange[];
  readonly stamped: readonly StampBuilt[];
  readonly answered: readonly AnswerBuilt[];
}

/**
 * The turn's stamps and its planned answers (core/pdf/answer) on its base, the first of their new objects being the
 * `k`th new object of the update, over the notes' `changes`: a page whose /Annots the notes write takes their keys in
 * the same change. A stamp keeps clear of the turn's answers and of `notes`, the boxes its notes hold on each page.
 */
export function buildPageMarks(
  doc: ObjectDoc,
  model: PdfModel,
  steps: readonly NoteStep[],
  k: number,
  turn: {
    readonly changes: readonly ObjectChange[];
    readonly answers: AnswerPlan;
    readonly notes: ReadonlyMap<PageKey, readonly Rect[]>;
  },
): PageMarksBuilt | string {
  const { changes, answers } = turn;
  const ours = steps.filter(isStamp);
  if (ours.length === 0 && answers.built.length === 0)
    return { changes: [...changes], stamped: [], answered: [] };
  const no = (key: PageKey): number => model.pages.findIndex((x) => x.key === key) + 1;
  const plan: Plan = { gone: new Set(), draws: new Map(), stamped: [], notes: turn.notes };
  const shown = answeredModel(model, answers);
  const outs: Out[] = [];
  for (const s of ours.filter((x) => x.note.op === "unstamp")) {
    const hits = taken(model, s.note.stamp, plan.gone);
    if (typeof hits === "string") return hits;
    for (const h of hits.values()) plan.gone.add(h);
    outs.push({ step: s, hits, paired: new Set(), used: false });
  }
  for (const s of ours.filter((x) => x.note.op === "stamp")) {
    const spec = s.note.stamp;
    const out = outs.find(
      (o) =>
        !o.used && o.step.note.stamp.at === spec.at && spec.pages.some((key) => o.hits.has(key)),
    );
    if (out !== undefined) out.used = true;
    stampOne(doc, shown, s, out, plan);
  }
  for (const o of outs) {
    const spec = o.step.note.stamp;
    const cut = [...o.hits].filter(([key]) => !o.paired.has(key));
    plan.stamped.push({
      op: o.step.op,
      change: "removed",
      stamp: spec,
      pages: cut.map(([key]) => no(key)),
      texts: cut.map(([, x]) => x.text),
      kept: [],
      inPlace: [],
      move: 0,
      faults: [],
      checks: cut.map(([key, x]) => ({ key, text: x.text, rect: x.rect, size: x.size })),
    });
  }
  return {
    changes: written(doc, model, { k, changes, plan, answers }),
    stamped: plan.stamped,
    answered: answers.built,
  };
}

/** The objects: each page the turn's stamps and answers change, then the new streams and fonts they draw. */
function written(
  doc: ObjectDoc,
  model: PdfModel,
  p: {
    readonly k: number;
    readonly changes: readonly ObjectChange[];
    readonly plan: Plan;
    readonly answers: AnswerPlan;
  },
): ObjectChange[] {
  const out = [...p.changes];
  const fresh: ObjectChange[] = [];
  const before = p.k + out.filter((c) => c.ref === "new").length;
  const next = (value: PdfValue) => {
    fresh.push({ ref: "new", value, why: "stamp" });
    return newRef(doc, before + fresh.length - 1);
  };
  const once = (value: () => PdfValue) => {
    let ref: ReturnType<typeof next> | null = null;
    return () => (ref ??= next(value()));
  };
  const make = { stream: next, opening: once(openingStream), helvetica: once(() => HELVETICA) };
  const nodes = new Map(pageTree(doc).map((n) => [n.ref, n]));
  for (const page of model.pages) {
    const marks = [
      ...(p.plan.draws.get(page.key) ?? []).map((d) => stampMark(page, d)),
      ...(p.answers.marks.get(page.key) ?? []),
    ];
    const cuts = [
      ...page.stamps.filter((s) => p.plan.gone.has(s)),
      ...page.answers.filter((a) => p.answers.cuts.has(a)),
    ];
    if (marks.length === 0 && cuts.length === 0) continue;
    const k = out.findIndex((c) => c.ref === page.ref);
    const value = out[k]?.value ?? doc.get(page.ref);
    if (value === null) continue;
    const resources = nodes.get(page.ref)?.resources ?? null;
    const now = pageAfter(doc, page, value, resources, { cuts, marks }, make);
    const change: ObjectChange = { ref: page.ref, value: now, why: "stamp" };
    if (k >= 0) out[k] = change;
    else out.push(change);
  }
  return [...out, ...fresh];
}
