// pdf.read as the model reads it: the facts header first and an END line last, which says complete or gives the next
// call. A whole read prints the form, then the pages with their blocks, then the notes; a read of some pages prints
// their fields, then each page with its blocks and notes; a part prints itself: "pages" one line a page, "blocks"
// each page with its blocks and notes. A page too long for one window is cut after a unit the END line names, and the
// window that reads on from the next unit says the page is continued. A page whose facts count text under a box or
// image says so on its line. fb and plain differ only in how a field is named and whether label lines fold.
import type { CallRenderer } from "@agentic-office/tools";
import type { PdfProjection, PdfViewSwitches } from "../pdf/projection.ts";
import { formHead, sectionLines } from "./form.ts";
import { factsLines } from "./header.ts";
import { blockLine, COVERED_PAGE, noteLine, pageLine, pageNoteLine, stampLine } from "./pages.ts";
import { pagesWords, plural } from "./words.ts";

/** The pages whose lines or blocks the window shows: "pages 1 to 3 of 3", "page 1 of 18"; none in a form window. */
function pagesText(p: PdfProjection): string[] {
  const shown = p.footer.pages;
  if (shown === null) return [];
  const { first, last, of } = shown;
  return [first === last ? `page ${first} of ${of}` : `pages ${first} to ${last} of ${of}`];
}

function endLine(p: PdfProjection, r: CallRenderer, cut: boolean): string {
  const f = p.footer;
  const part = p.read.part;
  const parts = [
    ...(f.complete && !cut ? ["complete"] : []),
    ...(f.fields === null || part === "facts" || part === "notes"
      ? []
      : [`${f.fields.shown} of ${plural(f.fields.of, "field")}`]),
    ...(part === "facts" || part === "form"
      ? []
      : part === "notes"
        ? [plural(p.notes.length, "note")]
        : pagesText(p)),
    ...(f.cut === null ? [] : [`page ${f.cut.page} is cut after {${f.cut.after}}`]),
    ...(cut ? [`cut: this result held more lines than fit`] : []),
    ...(f.next === null ? [] : [`next: ${r.call("pdf.read", { ...f.next })}`]),
  ];
  return `END read · ${[...parts, `draft ${p.facts.draft}`].join(" · ")}`;
}

function formLines(p: PdfProjection, arm: PdfViewSwitches, here: string | null): string[] {
  const form = p.form;
  if (form === null || form.sections.length === 0) return [];
  const shown = form.sections.reduce((n, s) => n + s.fields.length, 0);
  return [
    formHead(here === null ? (p.facts.form?.fields ?? shown) : shown, here, arm),
    ...sectionLines(form, arm),
  ];
}

/** Whether the window reads on inside its first page, from a block or note the previous window's END line named. */
function continues(p: PdfProjection): boolean {
  const from = p.read.from;
  return (
    from !== undefined &&
    !(p.form?.sections ?? []).some((s) => s.fields.some((f) => f.anchor === from))
  );
}

/** The pages whose facts count text under a box or image. */
const coveredPages = (p: PdfProjection): ReadonlySet<number> =>
  new Set(p.facts.hidden.flatMap((h) => (h.fact === "covered_text" ? [h.page] : [])));

/**
 * Each page with its blocks, and in a read of pages its notes under it. Its stamps print in the window that starts
 * the page: one at the top before the blocks, any other after them.
 */
function pageBlocks(p: PdfProjection, notesUnder: boolean): string[] {
  const continued = continues(p) ? p.pages[0]?.page : undefined;
  const covered = coveredPages(p);
  return p.pages.flatMap((page) => {
    const stamps = page.page === continued ? [] : (page.stamps ?? []);
    const top = stamps.filter((s) => s.at.startsWith("top"));
    return [
      page.page === continued
        ? [
            `page ${page.page}`,
            "continued",
            ...(covered.has(page.page) ? [COVERED_PAGE] : []),
          ].join(" · ")
        : pageLine(page, false, covered.has(page.page)),
      ...page.boxes.map((b) => `  black box {${b.anchor}}: ${b.words}`),
      ...top.map((s) => `  ${stampLine(s)}`),
      ...page.blocks.map((b) => `  ${blockLine(b)}`),
      ...stamps.filter((s) => !top.includes(s)).map((s) => `  ${stampLine(s)}`),
      ...(notesUnder
        ? p.notes.filter((n) => n.page === page.page).map((n) => `  ${pageNoteLine(n)}`)
        : []),
    ];
  });
}

function bodyLines(p: PdfProjection, arm: PdfViewSwitches): string[] {
  const { part, pages } = p.read;
  if (part === "facts") return [];
  if (part === "form") return formLines(p, arm, null);
  if (part === "notes")
    return p.notes.length === 0 ? [] : ["NOTES", ...p.notes.map((n) => `  ${noteLine(n)}`)];
  if (part === "pages") {
    const covered = coveredPages(p);
    return ["PAGES", ...p.pages.map((page) => pageLine(page, true, covered.has(page.page)))];
  }
  if (part === "blocks") return pageBlocks(p, true);
  if (pages !== undefined) return [...formLines(p, arm, pagesWords(pages)), ...pageBlocks(p, true)];
  return [
    ...formLines(p, arm, null),
    ...(p.pages.length === 0 ? [] : ["PAGES", ...pageBlocks(p, false)]),
    ...(p.notes.length === 0 ? [] : ["NOTES", ...p.notes.map((n) => `  ${noteLine(n)}`)]),
  ];
}

const size = (lines: readonly string[]): number => lines.reduce((n, l) => n + l.length + 1, 0);

export function renderPdfProjection(
  p: PdfProjection,
  arm: PdfViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  const head = factsLines(p.facts);
  const body = bodyLines(p, arm);
  const end = endLine(p, r, false);
  if (size([...head, ...body, end]) <= budgetChars) return [...head, ...body, end].join("\n");
  // The core sizes each window to fit; a value that still does not is cut here, and its END line says so.
  const cutEnd = endLine(p, r, true);
  const kept = [...body];
  while (kept.length > 0 && size([...head, ...kept, cutEnd]) > budgetChars) kept.pop();
  return [...head, ...kept, cutEnd].join("\n");
}
