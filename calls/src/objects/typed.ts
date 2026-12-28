// Words typed for a place that the file does not have yet, as a header, a note or a caption: read in the notation of a
// line, in the quotes the document has.
import { storedPages, viewOf } from "@agentic-office/service/core";
import { quotesOf, typedLines, type TypedLines } from "@agentic-office/service/folder";
import type { Layout } from "../layout.ts";

type Quotes = ReturnType<typeof quotesOf>;
const FOUND = new WeakMap<Layout, Quotes>();
function quotesIn(layout: Layout): Quotes {
  const had = FOUND.get(layout);
  if (had !== undefined) return had;
  const texts = viewOf(layout.doc).stories.flatMap((s) => s.blocks.flatMap(({ body }) => (body.k === "text" ? [{ text: body.text, style: body.style }] : [])));
  const made = quotesOf(texts, true);
  FOUND.set(layout, made);
  return made;
}

/** A line of `text` is a paragraph. `paged`: the place takes the fields of a page's number and how many there are. */
export const typedIn = (text: string, layout: Layout, paged = false): TypedLines =>
  typedLines(text.replace(/\r\n?/gu, "\n"), paged ? (storedPages(layout.doc) ?? 1) : null, quotesIn(layout));
