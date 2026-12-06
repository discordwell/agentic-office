// pdf_find: exactly one of seven query kinds, `pages` to narrow it, and the exact total with up to `limit` hits, cut
// at whole pages so the next call, by the pages after, finds every hit once. A field hit carries its form-view line
// and, in fb, its section; plain has no label query and refuses one. Scanned pages are named as not searched.
import type {
  FieldModel,
  PdfFindHit,
  PdfFindInput,
  PdfFindOutput,
  PdfViewSwitches,
  RefusalReason,
} from "@agentic-office/contracts";
import { renderPdfFind } from "@agentic-office/contracts/pdf-view";
import { parsePages, type DraftRev } from "@agentic-office/types";
import { matchLabel, wordsOf } from "../form/index.ts";
import type { PdfModel } from "../read/index.ts";
import { hiddenHits, matchesIn, textHits } from "./find-text.ts";
import { spansText } from "./spans.ts";
import { readPieces, type ReadPieces } from "./views.ts";

export interface PdfFindContext {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly arm: PdfViewSwitches;
  readonly budgetChars: number;
  readonly render: Parameters<typeof renderPdfFind>[3];
}
export type PdfFindResult =
  | { readonly ok: true; readonly output: PdfFindOutput; readonly text: string }
  | {
      readonly ok: false;
      readonly refusal: Extract<RefusalReason, { code: "page_not_found" | "invalid_input" }>;
    };

export const FIND_LIMIT = 50;
const MOST = 500;
const quoted = (s: string): string => `"${s}"`;

function queryText(q: PdfFindInput["query"]): string {
  const kept = q.matchCase === true ? " (case kept)" : "";
  if (q.text !== undefined) return `${quoted(q.text)}${kept}`;
  if (q.anyText !== undefined) return `any of ${q.anyText.map(quoted).join(", ")}${kept}`;
  if (q.label !== undefined) return `fields labelled ${quoted(q.label)}`;
  if (q.value !== undefined) return `fields holding ${quoted(q.value)}`;
  if (q.empty !== undefined)
    return q.empty === "required" ? "required fields left empty" : "empty fields";
  if (q.note !== undefined) return `notes by or holding ${quoted(q.note)}`;
  return "hidden text";
}

const isEmpty = (f: FieldModel): boolean =>
  f.value.v === "empty" ||
  (f.value.v === "text" && f.value.text === "") ||
  (f.value.v === "state" && !f.value.on) ||
  (f.value.v === "chosen" && f.value.exports.length === 0);

/** Whether a field holds `value`: its value as shown or as stored holds the words, or a choice's export is it. */
function holds(f: FieldModel, shown: string, value: string): boolean {
  const want = wordsOf(value).join(" ");
  if (want === "") return false;
  if (f.kind === "checkbox" || f.kind === "radio") return wordsOf(shown).join(" ") === want;
  const stored =
    f.value.v === "text" ? f.value.text : f.value.v === "chosen" ? f.value.exports.join(" ") : "";
  return [shown, stored].some((t) => ` ${wordsOf(t).join(" ")} `.includes(` ${want} `));
}

function fieldHits(model: PdfModel, pieces: ReadPieces, q: PdfFindInput["query"]): PdfFindHit[] {
  const fields = model.form?.fields ?? [];
  const byAnchor = new Map(fields.map((f) => [f.anchor, f]));
  const lines = pieces.fields;
  let keep: (f: FieldModel, shown: string) => boolean;
  if (q.label !== undefined) {
    const hit = new Set(
      matchLabel(
        q.label,
        lines.map((l) => {
          const f = byAnchor.get(l.line.anchor);
          return {
            anchor: l.line.anchor,
            label: l.line.label,
            section: l.section,
            tooltip: f?.tooltip ?? null,
          };
        }),
      ),
    );
    keep = (f) => hit.has(f.anchor);
  } else if (q.value !== undefined) {
    const value = q.value;
    keep = (f, shown) => holds(f, shown, value);
  } else {
    const required = q.empty === "required";
    const fillable = (f: FieldModel): boolean =>
      f.kind !== "signature" && f.kind !== "push_button" && !f.flags.readOnly && f.calc === null;
    keep = (f) => isEmpty(f) && (required ? f.flags.required : fillable(f));
  }
  return lines.flatMap((l) => {
    const f = byAnchor.get(l.line.anchor);
    return f !== undefined && keep(f, l.line.shown)
      ? [{ hit: "field" as const, line: l.line, section: l.section }]
      : [];
  });
}

function noteHits(pieces: ReadPieces, query: string): PdfFindHit[] {
  return pieces.notes
    .filter((n) =>
      [n.author ?? "", n.text ?? ""].some((t) => matchesIn(t, query, false).length > 0),
    )
    .map((line) => ({ hit: "note" as const, line }));
}

const hitPage = (h: PdfFindHit): number =>
  h.hit === "field" ? h.line.page : h.hit === "note" ? h.line.page : h.page;

/** Every hit of the query on `pages`, and the scanned pages a text query could not search. */
function allHits(
  model: PdfModel,
  input: PdfFindInput,
  pages: readonly number[],
  pieces: ReadPieces,
  arm: PdfViewSwitches,
): { hits: PdfFindHit[]; notSearched: number[] } {
  const q = input.query;
  const on = new Set(pages);
  const scans = pages.filter((p) => model.pages[p - 1]?.text === "scanned");
  if (q.text !== undefined || q.anyText !== undefined || q.hidden === true) {
    const searched = pages.filter((p) => !scans.includes(p));
    const terms = q.text !== undefined ? [q.text] : (q.anyText ?? []);
    const hits = searched.flatMap((p) =>
      q.hidden === true
        ? hiddenHits(model, p - 1, arm)
        : terms.flatMap((t) => textHits(model, p - 1, t, q.matchCase === true, arm)),
    );
    return { hits, notSearched: scans };
  }
  const found = q.note !== undefined ? noteHits(pieces, q.note) : fieldHits(model, pieces, q);
  return { hits: found.filter((h) => on.has(hitPage(h))), notSearched: [] };
}

/** Hits of whole pages up to the limit, a prefix of them all; a first page that alone holds more shows the limit. */
function shownOf(hits: readonly PdfFindHit[], limit: number): PdfFindHit[] {
  const first = hits[limit];
  if (first === undefined) return [...hits];
  const whole = hits.slice(0, limit).filter((h) => hitPage(h) !== hitPage(first));
  return whole.length > 0 ? whole : hits.slice(0, limit);
}

/** The call for the hits after the shown prefix: the pages after its last, or that page again at the most hits. */
function nextOf(
  input: PdfFindInput,
  all: readonly PdfFindHit[],
  shown: readonly PdfFindHit[],
  pages: readonly number[],
): PdfFindInput | null {
  const after = all[shown.length];
  if (after === undefined) return null;
  const from = hitPage(after);
  const rest = spansText(pages.filter((p) => p >= from));
  const partial = shown.some((h) => hitPage(h) === from);
  if (!partial) return { ...input, pages: rest };
  return (input.limit ?? FIND_LIMIT) >= MOST ? null : { ...input, pages: rest, limit: MOST };
}

/** plain serves no label query: its wire schema has no `label`, and a call that reaches the core is refused. */
const NO_LABEL_QUERY: PdfFindResult = {
  ok: false,
  refusal: {
    code: "invalid_input",
    issues: [
      {
        path: "query.label",
        problem: "pdf_find takes no label query here",
        expected: "query with one of text, anyText, value, empty, note or hidden",
        didYouMean: null,
      },
    ],
  },
};

export function findPdf(model: PdfModel, input: PdfFindInput, ctx: PdfFindContext): PdfFindResult {
  if (ctx.arm.view === "plain" && input.query.label !== undefined) return NO_LABEL_QUERY;
  const n = model.pages.length;
  const every = Array.from({ length: n }, (_, i) => i + 1);
  let pages = every;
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
    pages = [...new Set(parsed.spans.flatMap((s) => every.slice(s.first - 1, s.last)))].sort(
      (a, b) => a - b,
    );
  }
  const pieces = readPieces(model, ctx.arm);
  const { hits, notSearched } = allHits(model, input, pages, pieces, ctx.arm);
  const output = (shown: readonly PdfFindHit[]): PdfFindOutput => ({
    doc: ctx.doc,
    draft: ctx.draft,
    query: queryText(input.query),
    total: hits.length,
    pagesWithHits: new Set(hits.map(hitPage)).size,
    notSearched,
    hits: shown,
    next: nextOf(input, hits, shown, pages),
  });
  let shown = shownOf(hits, Math.min(input.limit ?? FIND_LIMIT, MOST));
  let text = renderPdfFind(output(shown), ctx.arm, Number.MAX_SAFE_INTEGER, ctx.render);
  // Over the budget, whole pages of hits go from the end until it fits; a first page alone is cut by the renderer.
  while (text.length > ctx.budgetChars && new Set(shown.map(hitPage)).size > 1) {
    const last = shown.at(-1);
    shown = shown.filter((h) => last === undefined || hitPage(h) !== hitPage(last));
    text = renderPdfFind(output(shown), ctx.arm, Number.MAX_SAFE_INTEGER, ctx.render);
  }
  const out = output(shown);
  return { ok: true, output: out, text: renderPdfFind(out, ctx.arm, ctx.budgetChars, ctx.render) };
}
