// Fields of a PDF's form that a change left blank and answered on the page, as a script does that prints words over a
// form it could have filled: the page reads right, a program that reads the form finds nothing, and the box still takes
// another answer. Words that took the place of others are the form's own wording.
import type { FieldModel } from "@agentic-office/contracts";
import { cut, fieldBefore, fieldNames, pageName, pagesNow, some, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PdfLook } from "./parts.ts";
import { wordsOf, type Word } from "./pdf-notes-on-words.ts";

type Page = PdfRead["model"]["pages"][number];
type Field = NonNullable<PdfRead["model"]["form"]>["fields"][number];

/** Fields answered beside their boxes from which on it is no words that happen to stand there. */
const BESIDE = 3;
/** How far beside its box, in heights of it, an answer stands. */
const NEAR = 1.2;
/** The same on a page where others are answered so already. */
const FAR = 3;
/** The ink of a hint beside a box, as "e.g. 14 May" is set: a grey lighter than any answer's. */
const HINT = /^#([4-9a-f].)\1\1$/iu;
/** The share of a page's words that stand where they stood, below which it was set anew. */
const STANDS = 0.8;

const blank = ({ value }: Field): boolean => value.v === "empty" || (value.v === "text" && value.text.trim() === "") || (value.v === "chosen" && value.exports.length === 0) || (value.v === "state" && !value.on);
const same = (a: Word, b: Word): boolean => a.text === b.text && Math.abs(a.rect.x0 - b.rect.x0) < 1.2 && Math.abs(a.rect.top - b.rect.top) < 1.2;
const meets = (a: Word["rect"], b: Word["rect"]): boolean => Math.min(a.x1, b.x1) > Math.max(a.x0, b.x0) && Math.min(a.bottom, b.bottom) > Math.max(a.top, b.top);

/** Whether a word runs on from another on its line. */
const runsOn = ({ rect: a }: Word, { rect: b }: Word): boolean => Math.abs(a.bottom - b.bottom) < 1 && b.x0 >= a.x1 - 1 && b.x0 - a.x1 < 0.8 * (a.bottom - a.top);

/** The words printed on a page since, but for those in the place of others and what runs on from them. */
function putOn(old: Page, page: Page): Word[] {
  const [before, after] = [wordsOf(old), wordsOf(page)];
  const gone = before.filter((o) => !after.some((n) => same(o, n)));
  if (gone.length > (1 - STANDS) * before.length) return [];
  const wording = new Set<Word>();
  const put = after.filter((n) => !before.some((o) => same(o, n)));
  for (const n of put.toSorted((a, b) => a.rect.x0 - b.rect.x0)) if (gone.some((o) => meets(o.rect, n.rect)) || [...wording].some((w) => runsOn(w, n))) wording.add(n);
  return put.filter((n) => /[\p{L}\p{N}✓✔✗✘]/u.test(n.text) && !wording.has(n));
}

interface Answered {
  readonly field: Field;
  readonly word: Word;
  readonly side: "in" | "left" | "right";
}

const isInside = (a: Answered): boolean => a.side === "in";

/** The word put in a field's box, or for one that takes text beside it on its line; null for none. */
function answerAt(field: Field, page: Page, put: readonly Word[]): Answered | null {
  for (const { rect: box, visible, page: on } of field.widgets) {
    if (on !== page.key || visible !== "yes") continue;
    const level = put.filter(({ rect: r }) => (r.top + r.bottom) / 2 > box.top && (r.top + r.bottom) / 2 < box.bottom);
    const inside = level.find(({ rect: r }) => (r.x0 + r.x1) / 2 > box.x0 && (r.x0 + r.x1) / 2 < box.x1);
    if (inside !== undefined) return { field, word: inside, side: "in" };
    const beside = field.kind !== "text" ? undefined : level.find(({ rect: r, ink }) => !HINT.test(ink) && Math.max(r.x0 - box.x1, box.x0 - r.x1) < NEAR * (box.bottom - box.top));
    if (beside !== undefined) return { field, word: beside, side: beside.rect.x0 > box.x0 ? "right" : "left" };
  }
  return null;
}

/** The word that stands farther from a field's box, to its right on its line with nothing between them; null for none. */
function answerFar(field: Field, page: Page, put: readonly Word[]): Answered | null {
  if (field.kind !== "text") return null;
  for (const { rect: box, visible, page: on } of field.widgets) {
    if (on !== page.key || visible !== "yes") continue;
    const next = wordsOf(page).filter(({ rect: r }) => (r.top + r.bottom) / 2 > box.top && (r.top + r.bottom) / 2 < box.bottom && r.x0 >= box.x1).toSorted((a, b) => a.rect.x0 - b.rect.x0)[0];
    if (next !== undefined && next.rect.x0 - box.x1 < FAR * (box.bottom - box.top) && put.some((w) => same(w, next) && !HINT.test(w.ink))) return { field, word: next, side: "right" };
  }
  return null;
}

/** The fields of a page that were answered on it: where several have their answer close to the right, one that stands somewhat farther off counts too. */
function answeredOn(fields: readonly Field[], page: Page, put: readonly Word[]): Answered[] {
  const near = fields.flatMap((f) => answerAt(f, page, put) ?? []);
  if (near.filter(({ side }) => side === "right").length < BESIDE) return near;
  const free = put.filter((w) => !near.some(({ word }) => same(word, w)));
  const found = new Map(near.map((a) => [a.field, a] as const));
  return fields.flatMap((f) => found.get(f) ?? answerFar(f, page, free) ?? []);
}

export function answeredBeside({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const before = fieldBefore(was, now);
  const open = (f: FieldModel): boolean => { const old = before(f); return old !== undefined && blank(old) && !old.flags.readOnly; };
  const fields = (now.model.form?.fields ?? []).filter((f) => blank(f) && open(f));
  if (fields.length === 0) return [];
  const on = [...pagesNow(was.model, now.model).to].flatMap(([a, b]) => {
    const here = fields.filter((f) => f.widgets.some((w) => w.page === b.key));
    const put = here.length === 0 ? [] : putOn(a, b);
    return answeredOn(here, b, put).map((answered) => ({ ...answered, page: b }));
  });
  const all = on.filter((o) => isInside(o) || on.filter((x) => !isInside(x)).length >= BESIDE);
  if (all.length === 0) return [];
  const pages = [...new Set(all.map((o) => pageName(now.model, o.page)))];
  const one = all.length === 1;
  const nameOf = fieldNames(now.model.form?.fields ?? []);
  return [
    {
      key: `answers printed ${all.map((o) => o.field.fullName).join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the form") : "the form",
      seen: `${one ? "a field is" : `${all.length} fields are`} still blank, and what was put in stands on the page ${all.every(isInside) ? "over" : all.some(isInside) ? "over or beside" : "beside"} ${one ? "its box" : "their boxes"} (${some(all.map((o) => `"${cut(o.word.text, 24)}" at "${cut(nameOf(o.field), 32)}"`))}): who reads the form's ${one ? "field" : "fields"} finds nothing there, and anyone can still type in ${one ? "it" : "them"}`,
      fix: `Write ${one ? "it into the field" : "each into its field"} and take it off the page again, or take the ${one ? "field" : "fields"} out if nobody is to fill ${one ? "it" : "them"} in any more${all.some(isInside) ? "" : "; leave what is a label or a hint for whoever fills them in"}`,
      rank: 2,
    },
  ];
}
