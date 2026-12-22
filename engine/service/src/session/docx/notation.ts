// The agent's text read at the boundary when the arm shows marks: a quote as the match text it names, new text as its
// match text with the spans it marked. A text the strict reading refuses and a link a write would add are invalid_input
// before any op is built, so nothing is written half-marked. A new cell reads as a new paragraph.
import type { EditItemByText, RefusalReason, SearchQuery } from "@agentic-office/contracts";
import { breaksOf, quoteOf, writtenOf, type Given } from "@agentic-office/contracts/marks";
import type { MarkSpan } from "@agentic-office/types";

/** How a write's texts are read: as the notation, or, with lineMarks off, as they came. */
export interface Notation {
  quote(text: string, path: string): Given<string>;
  /** New text with its spans. `links`: the link targets its quote holds, which it may keep. */
  written(
    text: string,
    path: string,
    links: readonly string[] | null,
  ): Given<{ readonly text: string; readonly marks: readonly MarkSpan[] }>;
  /** A new table cell's text with its spans, read as a new paragraph's. */
  cell(
    text: string,
    path: string,
  ): Given<{ readonly text: string; readonly marks: readonly MarkSpan[] }>;
  edit(
    e: EditItemByText,
    k: number,
  ): Given<{
    readonly expect: string;
    readonly replace: string;
    readonly marks: readonly MarkSpan[];
  }>;
}

const issue = (path: string, problem: string, expected: string): Given<never> => ({
  ok: false,
  issue: { path, problem, expected, didYouMean: null },
});

export const AS_SENT: Notation = {
  quote: (text) => ({ ok: true, value: text }),
  written: (text) => ({ ok: true, value: { text, marks: [] } }),
  cell: (text) => ({ ok: true, value: { text, marks: [] } }),
  edit: (e) => ({ ok: true, value: { expect: e.expect, replace: e.replace, marks: [] } }),
};

function exactly(text: string, spans: readonly MarkSpan[]): MarkSpan[] {
  const out: MarkSpan[] = [];
  let at = 0;
  for (const s of spans) {
    if (s.from > at) out.push({ from: at, to: s.from, marks: [] });
    out.push(s);
    at = s.to;
  }
  if (at < text.length) out.push({ from: at, to: text.length, marks: [] });
  return out;
}

function written(
  text: string,
  path: string,
  links: readonly string[] | null,
  quoteMarked = false,
): Given<{ readonly text: string; readonly marks: readonly MarkSpan[] }> {
  const w = writtenOf(text, path);
  if (!w.ok) return w;
  const added = w.value.links.find((l) => links === null || !links.includes(l.target))?.target;
  if (added !== undefined)
    return issue(
      path,
      `a link to ${added} that the text it replaces does not hold`,
      "the text without new links: a write keeps the links it replaces and adds none",
    );
  const marked = quoteMarked || w.value.marks.length > 0;
  return {
    ok: true,
    value: { text: w.value.text, marks: marked ? exactly(w.value.text, w.value.marks) : [] },
  };
}

export const NOTATION: Notation = {
  quote: quoteOf,
  written: (text, path, links) => written(text, path, links),
  cell: (text, path) => written(text, path, null),
  // A bare ¶ is a paragraph break here only; a pilcrow is \¶, as a line prints it.
  edit(e, k) {
    const expect = writtenOf(breaksOf(e.expect), `edits[${k}].expect`);
    if (!expect.ok) return expect;
    const replace = written(
      breaksOf(e.replace),
      `edits[${k}].replace`,
      expect.value.links.map((l) => l.target),
      expect.value.marks.length > 0,
    );
    if (!replace.ok) return replace;
    return {
      ok: true,
      value: { expect: expect.value.text, replace: replace.value.text, marks: replace.value.marks },
    };
  },
};

/** doc.search's text as the match text it names, when the arm shows marks: the query the core runs. */
export function queryIn(
  q: SearchQuery,
  marks: boolean,
):
  | { readonly ok: true; readonly query: SearchQuery }
  | { readonly ok: false; readonly reason: RefusalReason } {
  if (!marks || q.text === undefined) return { ok: true, query: q };
  const text = quoteOf(q.text, "query.text");
  return text.ok
    ? { ok: true, query: { ...q, text: text.value } }
    : { ok: false, reason: { code: "invalid_input", issues: [text.issue] } };
}
