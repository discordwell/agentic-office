// Text boxes set on a PDF's pages as notes and answers put into its fields, as a script fills a form: a box that has no
// look of its own, which some viewers do not draw, words that stand on the printed ones, and an answer its field cuts.
import type { FieldModel, NoteModel } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { answerOf, cut, drawsGround, fieldName, hasLook, pageName, paintsGround, some, wordsDrawn, type DrawnWords, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PageModel, TextLine } from "@agentic-office/service/core/pdf/read";
import { fresh, type PdfLook } from "./parts.ts";

const quoted = (t: string): string => `"${cut(t, 32)}"`;
const boxesOf = ({ model }: PdfRead): NoteModel[] => model.notes.filter((n) => n.kind === "free_text" && !n.hidden && (n.text ?? "").trim() !== "");
/** A box whose ground lies over printed words, which is the fault told of it (the engine's check). */
const hides = (read: PdfRead, n: NoteModel): boolean => (n.on?.quoted ?? "").trim() !== "" && paintsGround(read, n);

/** The text boxes with no look, in one line. */
function undrawn(read: PdfRead): Finding[] {
  const { doc, model } = read;
  const bare = boxesOf(read).filter((n) => !hasLook(doc, n.ref) && !hides(read, n));
  if (bare.length === 0) return [];
  const pages = model.pages.filter((p) => bare.some((n) => n.page === p.key)).map((p) => pageName(model, p));
  const [box, has, its] = bare.length === 1 ? ["box", "has", "its"] : ["boxes", "have", "their"];
  return [
    {
      key: `text boxes undrawn ${bare.map((n) => n.text ?? "").join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : "the file",
      seen: `the text ${box} ${some(bare.map((n) => quoted(n.text ?? "")))} ${has} no look of ${its} own (/AP), and some viewers, Chrome among them, show nothing there`,
      fix: "Print these words on the page itself, or write their look too",
      rank: 1,
    },
  ];
}

/** What stands on a page over its print: a note's words or a field's answer. */
interface Put {
  readonly page: PageModel;
  readonly words: string;
  readonly runs: readonly DrawnWords[];
  /** The field it answers; null for a note. */
  readonly field: FieldModel | null;
  /** On a ground of its own, which hides what is printed there. */
  readonly ground: boolean;
}

function putOn(read: PdfRead): Put[] {
  const { doc, model } = read;
  const pages = new Map(model.pages.map((p) => [p.key, p] as const));
  const put = (ref: ObjRef, key: NoteModel["page"], words: string, field: FieldModel | null): Put[] => {
    const page = pages.get(key);
    const runs = page === undefined ? [] : wordsDrawn(doc, ref, page);
    return page === undefined || runs.length === 0 ? [] : [{ page, words, runs, field, ground: drawsGround(doc, ref) }];
  };
  const answered = (model.form?.fields ?? []).filter((f) => f.kind === "text" && !f.flags.password && !f.flags.comb && answerOf(f) !== "");
  return [
    ...boxesOf(read).flatMap((n) => (hides(read, n) ? [] : put(n.ref, n.page, n.text ?? "", null))),
    ...answered.flatMap((f) => f.widgets.flatMap((w) => (w.visible === "yes" ? put(w.ref, w.page, answerOf(f), f) : []))),
  ];
}

/** The share of a letter's height that must be written over for it to be spoilt, and how many letters of a line. */
const SPOILT = { high: 0.4, letters: 2 };

/** The letters of a printed line that words stand on. */
function under(l: TextLine, runs: readonly DrawnWords[]): string {
  if (l.dir !== 0 || l.aslant === true || l.invisible) return "";
  const high = l.rect.bottom - l.rect.top;
  const over = runs.filter(({ rect: r }) => Math.min(r.bottom, l.rect.bottom) - Math.max(r.top, l.rect.top) > SPOILT.high * Math.min(high, r.bottom - r.top));
  const hit = l.spans.flatMap((s) =>
    [...s.text].filter((_, i) => {
      const x = ((s.xs[2 * i] ?? 0) + (s.xs[2 * i + 1] ?? 0)) / 2;
      return over.some(({ rect }) => x > rect.x0 && x < rect.x1);
    }),
  );
  return hit.filter((c) => /[\p{L}\p{N}]/u.test(c)).length >= SPOILT.letters ? hit.join("").trim() : "";
}

/** The words of notes and answers that stand on the page's own. */
const onPrint = (read: PdfRead, put: readonly Put[]): Finding[] =>
  put.flatMap(({ page, words, runs, ground }): Finding[] => {
    const spoilt = ground ? [] : page.lines.map((l) => under(l, runs)).filter((t) => t !== "");
    if (spoilt.length === 0) return [];
    return [{ key: `set on print ${words} ${spoilt.join(" ")}`, at: pageName(read.model, page), seen: `${quoted(words)} is printed over ${some(spoilt.map(quoted))}`, fix: "Move it clear of the printed words", rank: 1 }];
  });

/** The answers whose end their field cuts off, in one line. */
function cutShort(put: readonly Put[]): Finding[] {
  const cuts = put.filter(({ field, runs }) => field !== null && runs.some((r) => r.past >= 1));
  const [first] = cuts;
  if (first === undefined) return [];
  const names = [...new Set(cuts.map(({ field }) => quoted(field === null ? "" : fieldName(field))))];
  return [
    {
      key: `answers cut ${cuts.map((c) => `${c.field?.fullName ?? ""} ${c.words}`).join("|")}`,
      at: "the form",
      seen: cuts.length === 1 ? `the end of ${quoted(first.words)} is cut off in its field ${names.join("")}` : `${cuts.length} answers are cut off at the end of their fields (${some(names)}), ${quoted(first.words)} the first`,
      fix: `Set ${cuts.length === 1 ? "it" : "them"} in smaller letters, or on two lines where the field is high enough`,
      rank: 1,
    },
  ];
}

export const setOverPage = (at: PdfLook): Finding[] =>
  fresh(at, (read) => {
    const put = putOn(read);
    return [...undrawn(read), ...onPrint(read, put), ...cutShort(put)];
  });
