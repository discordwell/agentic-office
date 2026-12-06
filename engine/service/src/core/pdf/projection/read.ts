// pdf.read's projection: the facts, then windows bounded by the budget. A whole read prints the form first and then as
// many pages with their blocks as fit, none when the form fills its window, and their notes; the next call reads the
// rest of the pages' blocks. When the form does not fit one window, its windows take whole pages of fields, go on with
// `{"from": the next field}`, and the last names every page's blocks. A read of a part walks that part alone and ends
// complete. A page too long for a window alone is cut after a unit, and the next call reads on `from` the unit after
// it (walk.ts). So following the next calls prints every field, block, page and note once.
import type {
  PdfFooter,
  PdfProjection,
  PdfReadInput,
  RefusalReason,
} from "@agentic-office/contracts";
import { renderPdfProjection } from "@agentic-office/contracts/pdf-view";
import { parsePages, type AnchorId } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";
import { pdfFacts, type FactsContext } from "./facts.ts";
import { spansText } from "./spans.ts";
import { formViewOf, readPieces, type ReadPieces } from "./views.ts";
import {
  BLOCKS,
  FIELDS,
  fit,
  fits,
  NOTES,
  unitsOf,
  type Walk,
  type Window,
  type WindowContext,
} from "./walk.ts";

export type PdfReadContext = FactsContext & WindowContext;
type ReadRefusal = Extract<RefusalReason, { code: "page_not_found" | "invalid_input" }>;
export type PdfReadResult =
  | { readonly ok: true; readonly projection: PdfProjection; readonly text: string }
  | { readonly ok: false; readonly refusal: ReadRefusal };

/** What one window holds: the pages whose fields, blocks and notes it prints, the units it leaves out, and the call after. */
interface Plan {
  readonly fieldPages: readonly number[];
  readonly blockPages: readonly number[];
  readonly lines: boolean;
  readonly notePages: readonly number[] | null;
  /** Units before the read's `from`, and after the cut of a page too long for a window. */
  readonly omit: ReadonlySet<AnchorId>;
  readonly cut: PdfFooter["cut"];
  readonly next: PdfReadInput | null;
}
interface Asked {
  readonly model: PdfModel;
  readonly ctx: PdfReadContext;
  readonly read: PdfReadInput;
  readonly pieces: ReadPieces;
  /** The pages the read names, in order, or every page. */
  readonly pages: readonly number[];
  readonly named: boolean;
}

const NO_FIELDS: ReadonlySet<PdfReadInput["part"]> = new Set(["facts", "pages", "blocks", "notes"]);

function build(a: Asked, plan: Plan): PdfProjection {
  const { model, pieces, read } = a;
  const fieldSet = new Set(plan.fieldPages);
  const blockSet = new Set(plan.blockPages);
  const noteSet = new Set(plan.notePages ?? []);
  const notes = pieces.notes.filter((n) => noteSet.has(n.page) && !plan.omit.has(n.anchor));
  const form =
    model.form === null || plan.fieldPages.length === 0
      ? null
      : formViewOf(pieces, fieldSet, plan.next === null, plan.omit);
  const shown = form?.sections.reduce((n, s) => n + s.fields.length, 0) ?? 0;
  const n = model.pages.length;
  const footer: PdfFooter = {
    complete: plan.next === null,
    fields:
      model.form === null || NO_FIELDS.has(read.part)
        ? null
        : { shown, of: model.form.fields.length },
    pages:
      plan.blockPages.length === 0
        ? null
        : { first: Math.min(...plan.blockPages), last: Math.max(...plan.blockPages), of: n },
    cut: plan.cut,
    next: plan.next,
  };
  const pages = (plan.lines ? pieces.pageLines : pieces.pages)
    .filter((p) => blockSet.has(p.page))
    .map((p) => ({ ...p, blocks: p.blocks.filter((b) => !plan.omit.has(b.anchor)) }));
  return {
    read,
    facts: pdfFacts(model, a.ctx, read.from === undefined),
    form,
    pages,
    notes,
    footer,
  };
}

const range = (n: number): number[] => Array.from({ length: n }, (_, i) => i + 1);
/** The pages that hold a field's line, in order: a field is listed on its first widget's page. */
const formPagesOf = (pieces: ReadPieces): number[] =>
  [...new Set(pieces.fields.map((f) => f.line.page))].sort((x, y) => x - y);
const NO_SKIP: ReadonlySet<AnchorId> = new Set();
const blocksCall = (pages: readonly number[]): PdfReadInput | null =>
  pages.length === 0 ? null : { part: "blocks", pages: spansText(pages) };

/**
 * The form's windows by whole pages of fields. A read of the form ends complete with its last field. A whole read's
 * form goes on with `{"from": the next field}`, a shape no read of a part has, and its last window names every
 * page's blocks.
 */
function formWalk(a: Asked, pages: readonly number[], whole: boolean): Walk {
  const all = range(a.model.pages.length);
  return {
    pages,
    min: 1,
    kinds: FIELDS,
    make: (shown, omit, cut, next) =>
      build(a, {
        fieldPages: shown,
        blockPages: [],
        lines: false,
        notePages: null,
        omit,
        cut,
        next,
      }),
    after: (rest) => {
      const at = rest[0] === undefined ? undefined : unitsOf(a.pieces, rest[0], FIELDS)[0];
      if (at === undefined) return whole ? blocksCall(all) : null;
      return whole ? { from: at } : { part: "form", pages: spansText(rest) };
    },
    from: (at) => (whole ? { from: at } : { part: "form", pages: spansText(pages), from: at }),
  };
}

/** Pages with their blocks and notes; in a whole read's first window, the form's fields on `fieldPages` before them. */
function blocksWalk(
  a: Asked,
  pages: readonly number[],
  fieldPages: readonly number[],
  min: 0 | 1,
): Walk {
  return {
    pages,
    min,
    kinds: BLOCKS,
    make: (shown, omit, cut, next) =>
      build(a, { fieldPages, blockPages: shown, lines: false, notePages: shown, omit, cut, next }),
    after: blocksCall,
    from: (at) => ({ part: "blocks", pages: spansText(pages), from: at }),
  };
}

function wholeRead(a: Asked): Window {
  const all = range(a.model.pages.length);
  const formPages = formPagesOf(a.pieces);
  if (formPages.length === 0) return fit(a.pieces, a.ctx, blocksWalk(a, all, [], 1), NO_SKIP);
  const formOnly = build(a, {
    fieldPages: formPages,
    blockPages: [],
    lines: false,
    notePages: null,
    omit: NO_SKIP,
    cut: null,
    next: blocksCall(all),
  });
  if (fits(formOnly, a.ctx) !== null)
    return fit(a.pieces, a.ctx, blocksWalk(a, all, formPages, 0), NO_SKIP);
  return fit(a.pieces, a.ctx, formWalk(a, formPages, true), NO_SKIP);
}

const fromRefused = (problem: string): ReadRefusal => ({
  code: "invalid_input",
  issues: [
    {
      path: "from",
      problem,
      expected: "the call an END line named, as it named it",
      didYouMean: null,
    },
  ],
});

/** The units before `from` on the walk's first page, or the refusal of a `from` that names no unit there. */
function skipOf(a: Asked, w: Walk): ReadonlySet<AnchorId> | ReadRefusal {
  const from = a.read.from;
  if (from === undefined) return NO_SKIP;
  const first = w.pages[0];
  const units = first === undefined ? [] : unitsOf(a.pieces, first, w.kinds);
  const at = units.indexOf(from as AnchorId);
  if (at >= 0) return new Set(units.slice(0, at));
  return fromRefused(`names no unit this read prints on page ${first ?? 1}`);
}

/** A walk's windows, from the read's `from`. */
function walked(a: Asked, w: Walk): Window | ReadRefusal {
  const skip = skipOf(a, w);
  return "code" in skip ? skip : fit(a.pieces, a.ctx, w, skip);
}

/** `{"from": field}`: the rest of a whole read's form from that field, then every page's blocks. */
function wholeFrom(a: Asked, from: string): Window | ReadRefusal {
  const page = a.pieces.fields.find((f) => f.line.anchor === from)?.line.page;
  if (page === undefined)
    return fromRefused("names no field: alone, it goes on with a whole read's form");
  return walked(
    a,
    formWalk(
      a,
      formPagesOf(a.pieces).filter((p) => p >= page),
      true,
    ),
  );
}

/** The page list, one line a page; the next call lists the pages after. */
function pageList(a: Asked): Window {
  const w: Walk = {
    pages: a.pages,
    min: 1,
    kinds: { fields: false, blocks: false, notes: false },
    make: (shown, omit, cut, next) =>
      build(a, {
        fieldPages: [],
        blockPages: shown,
        lines: true,
        notePages: null,
        omit,
        cut,
        next,
      }),
    after: (rest) => (rest.length === 0 ? null : { part: "pages", pages: spansText(rest) }),
  };
  return fit(a.pieces, a.ctx, w, NO_SKIP);
}

/** The notes, whole pages of notes a window; a page with more than fit is cut after a note. */
function notesRead(a: Asked): Window | ReadRefusal {
  const withNotes = new Set(a.pieces.notes.map((n) => n.page));
  const pages = a.pages.filter((p) => withNotes.has(p));
  // The named pages from a page on: a range, not a list of each page with notes.
  const onFrom = (page: number): string => spansText(a.pages.filter((p) => p >= page));
  return walked(a, {
    pages,
    min: 1,
    kinds: NOTES,
    make: (shown, omit, cut, next) =>
      build(a, {
        fieldPages: [],
        blockPages: [],
        lines: false,
        notePages: shown,
        omit,
        cut,
        next,
      }),
    after: (rest) => (rest[0] === undefined ? null : { part: "notes", pages: onFrom(rest[0]) }),
    from: (at) => ({ part: "notes", pages: onFrom(pages[0] ?? 1), from: at }),
  });
}

/** A read of some pages: their fields, blocks and notes; the next call names the rest, then every page after. */
function pagesRead(a: Asked): Window | ReadRefusal {
  const last = Math.max(...a.pages);
  const after = range(a.model.pages.length).filter((p) => p > last);
  return walked(a, {
    pages: a.pages,
    min: 1,
    kinds: { fields: true, blocks: true, notes: true },
    make: (shown, omit, cut, next) =>
      build(a, {
        fieldPages: shown,
        blockPages: shown,
        lines: false,
        notePages: shown,
        omit,
        cut,
        next,
      }),
    after: (rest) => {
      const next = rest.length > 0 ? rest : after;
      return next.length === 0 ? null : { pages: spansText(next) };
    },
    from: (at) => ({ pages: spansText(a.pages), from: at }),
  });
}

function factsRead(a: Asked): Window {
  const p = build(a, {
    fieldPages: [],
    blockPages: [],
    lines: false,
    notePages: null,
    omit: NO_SKIP,
    cut: null,
    next: null,
  });
  return {
    projection: p,
    text: renderPdfProjection(p, a.ctx.arm, a.ctx.budgetChars, a.ctx.render),
  };
}

function windowOf(a: Asked): Window | ReadRefusal {
  const { part, from } = a.read;
  if (part === "facts") return factsRead(a);
  if (part === "notes") return notesRead(a);
  if (part === "pages") return pageList(a);
  if (part === "blocks") return walked(a, blocksWalk(a, a.pages, [], 1));
  if (part === "form") {
    const withFields = new Set(formPagesOf(a.pieces));
    return walked(
      a,
      formWalk(
        a,
        a.pages.filter((p) => withFields.has(p)),
        false,
      ),
    );
  }
  if (a.named) return pagesRead(a);
  return from === undefined ? wholeRead(a) : wholeFrom(a, from);
}

/** `from` goes with `pages` in a read of the form, blocks, notes or pages, or alone after a whole read's form. */
const FROM_TAKES = fromRefused(
  "goes with `pages` in a read of the form, of blocks, of notes or of pages, or alone after a whole read's form",
);

export function projectPdf(
  model: PdfModel,
  input: PdfReadInput,
  ctx: PdfReadContext,
): PdfReadResult {
  const n = model.pages.length;
  const read: PdfReadInput = {
    ...(input.part === undefined ? {} : { part: input.part }),
    ...(input.pages === undefined ? {} : { pages: input.pages }),
    ...(input.from === undefined ? {} : { from: input.from }),
  };
  const part = input.part;
  if (
    input.from !== undefined &&
    (part === "facts" || part === "pages" || (part !== undefined && input.pages === undefined))
  )
    return { ok: false, refusal: FROM_TAKES };
  let pages = range(n);
  if (input.pages !== undefined) {
    const parsed = parsePages(input.pages, n);
    if (!parsed.ok)
      return {
        ok: false,
        refusal: {
          code: "page_not_found",
          given: parsed.given,
          pages: n,
          didYouMean: parsed.didYouMean,
        },
      };
    pages = [...new Set(parsed.spans.flatMap((s) => range(s.last).slice(s.first - 1)))].sort(
      (x, y) => x - y,
    );
  }
  const pieces = readPieces(model, ctx.arm);
  const w = windowOf({ model, ctx, read, pieces, pages, named: input.pages !== undefined });
  return "code" in w ? { ok: false, refusal: w } : { ok: true, ...w };
}
