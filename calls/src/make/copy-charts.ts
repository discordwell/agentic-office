// The workbooks behind the charts of a copy to send: they go without comments and names as the file does. Their cells
// stay, as the chart is drawn from them by their places.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { chartBooks } from "../check/chart-books.ts";
import { bareBook } from "./copy-book.ts";
import { replaced, type Asked } from "./copy-office.ts";

export function chartBooksBare(doc: OpenDocument, asked: Asked): OpenDocument {
  return replaced(doc, chartBooks(doc).flatMap(({ part, bytes }) => {
    const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
    return opened.ok ? [{ part, bytes: bareBook(opened.doc, asked).bytes }] : [];
  }));
}
