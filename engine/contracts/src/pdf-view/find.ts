// pdf.find as the model reads it: the exact total first, then each hit with where it is and enough of its line to
// tell it from the others, then an END line that says complete or gives the call for the rest. Scanned pages are
// named as not searched, so zero hits never reads as absence there.
import type { CallRenderer } from "@agentic-office/tools";
import type { PdfFindHit, PdfFindOutput, PdfViewSwitches } from "../pdf/projection.ts";
import { DATA_NOTICE } from "../view/lines.ts";
import { fieldText } from "./form.ts";
import { noteLine } from "./pages.ts";
import { andList, plural } from "./words.ts";

function notSearchedText(pages: readonly number[]): string {
  if (pages.length === 0) return "";
  if (pages.length === 1) return ` · page ${pages[0]} is a scan and was not searched`;
  return ` · pages ${andList(pages.map(String))} are scans and were not searched`;
}

function hitLine(h: PdfFindHit, arm: PdfViewSwitches): string {
  switch (h.hit) {
    case "text": {
      const quoted = `${h.line.slice(0, h.match.from)}«${h.line.slice(h.match.from, h.match.to)}»${h.line.slice(h.match.to)}`;
      const label =
        h.labels.length === 0 ? "" : ` · the label of ${andList(h.labels.map((a) => `{${a}}`))}`;
      const covered = h.covered
        ? " · may be covered on the page: its page has text under a box; do not repeat it"
        : "";
      return `page ${h.page} · {${h.block}} · ${h.occurrence} of ${h.of} on page ${h.page} · "${quoted}"${label}${covered}`;
    }
    case "field": {
      const section = arm.view === "plain" || h.section === null ? "" : ` · ${h.section}`;
      return `page ${h.line.page}${section} · ${fieldText(h.line, arm)}`;
    }
    case "note":
      return noteLine(h.line);
  }
}

const size = (lines: readonly string[]): number => lines.reduce((n, l) => n + l.length + 1, 0);

function endLine(f: PdfFindOutput, shown: number, r: CallRenderer): string {
  const all = shown === f.total;
  const state = all
    ? f.notSearched.length === 0
      ? "complete"
      : "complete for pages with text"
    : `${shown} of ${f.total} shown`;
  const next = all || f.next === null ? "" : ` · next: ${r.call("pdf.find", { ...f.next })}`;
  return `END find · ${state}${all ? ` · ${f.total} of ${f.total}` : ""}${next} · draft ${f.draft}`;
}

export function renderPdfFind(
  f: PdfFindOutput,
  arm: PdfViewSwitches,
  budgetChars: number,
  r: CallRenderer,
): string {
  const head = [
    `FIND ${f.query} in "${f.doc}" · draft ${f.draft} · ${plural(f.total, "match", "matches")} on ${plural(f.pagesWithHits, "page")}${notSearchedText(f.notSearched)}`,
    DATA_NOTICE,
  ];
  const hits = f.hits.map((h) => hitLine(h, arm));
  const kept = [...hits];
  // The core sizes the hits to fit; a value that still does not loses hits from the end, and END counts them.
  while (kept.length > 0 && size([...head, ...kept, endLine(f, kept.length, r)]) > budgetChars)
    kept.pop();
  return [...head, ...kept, endLine(f, kept.length, r)].join("\n");
}
