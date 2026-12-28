// The workbooks behind the charts of a copy to send: each keeps only what its chart is drawn from, unless the workbooks are
// to stay, and goes without comments and names as the file does. One that cannot be trimmed stays, and `left` tells of it.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { chartTrimmed } from "@agentic-office/service/core/chart-book";
import { chartBooks } from "../check/chart-books.ts";
import { bareBook } from "./copy-book.ts";
import { replaced, type Asked } from "./copy-office.ts";

export function chartBooksBare(given: OpenDocument, asked: Asked): OpenDocument {
  let doc = given;
  for (const { chart } of asked.keep.has("charts") ? [] : chartBooks(given)) {
    const trimmed = chartTrimmed(doc, chart);
    if (trimmed.ok) doc = trimmed.doc;
  }
  return replaced(doc, chartBooks(doc).flatMap(({ part, bytes }) => {
    const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    return opened.ok ? [{ part, bytes: bareBook(opened.doc, asked).bytes }] : [];
  }));
}
