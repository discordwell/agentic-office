// The notation as the agent sends it: a quote read as its match text, and new text as its match text with the
// spans its marks cover. A text the strict reading refuses is invalid_input, with where it fails and the text with
// that construct escaped as the call to send, so nothing is written half-marked.
import type { MarkSpan } from "@agentic-office/types";
import type { InlineToken, Mark } from "../projection.ts";
import type { InputIssue } from "../refusal.ts";
import { readInline, tokensMatchText, type Unclosed } from "./parse.ts";

export type Given<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly issue: InputIssue };

/** The words [from, to) of a text that lead to `target`. */
export interface LinkSpan {
  readonly from: number;
  readonly to: number;
  readonly target: string;
}

/** New text in the core's terms: its match text, the spans the agent marked, and its links. */
export interface Written {
  readonly text: string;
  readonly marks: readonly MarkSpan[];
  readonly links: readonly LinkSpan[];
}

const DELIMITERS = /^(\*+|~+)$/u;

function firstOpen(text: string): Unclosed | null {
  const r = readInline(text);
  const found = [r.unclosed, r.stray].filter((u): u is Unclosed => u !== null);
  return found.sort((a, b) => a.at - b.at)[0] ?? null;
}

/** The text with each construct a strict reading refuses escaped, a run of * or ~ char by char: it reads literally. */
export function escapedForm(text: string): string {
  let out = text;
  for (let u = firstOpen(out), n = 0; u !== null && n <= text.length; u = firstOpen(out), n++) {
    const width = DELIMITERS.test(u.what) ? u.what.length : 1;
    const run = out.slice(u.at, u.at + width).replace(/./gu, (c) => `\\${c}`);
    out = out.slice(0, u.at) + run + out.slice(u.at + width);
  }
  return out;
}

function refused(text: string, path: string, u: Unclosed): Given<never> {
  const what = DELIMITERS.test(u.what)
    ? `${u.what} that opens or closes no mark`
    : `unclosed ${u.what}`;
  return {
    ok: false,
    issue: {
      path,
      problem: `${what} at character ${u.at + 1}`,
      expected: "marks that open and close, or a backslash before each character meant literally",
      didYouMean: escapedForm(text),
    },
  };
}

const marksOnly = (path: string): Given<never> => ({
  ok: false,
  issue: {
    path,
    problem: "it holds marks and no text",
    expected: "the words, with or without their marks",
    didYouMean: null,
  },
});

function tokensOf(text: string, path: string): Given<readonly InlineToken[]> {
  const u = firstOpen(text);
  if (u !== null) return refused(text, path, u);
  const tokens = readInline(text).tokens;
  return text !== "" && tokensMatchText(tokens) === ""
    ? marksOnly(path)
    : { ok: true, value: tokens };
}

/** A quote of the document (doc.edit's expect, a search's text, a claim's now) as the match text it names. */
export function quoteOf(text: string, path: string): Given<string> {
  const t = tokensOf(text, path);
  return t.ok ? { ok: true, value: tokensMatchText(t.value) } : t;
}

const sameMarks = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length && a.every((m, i) => m === b[i]);

/** The marked spans of tokens by match-text offset, a link's words included, neighbours with one set merged. */
function spansOf(tokens: readonly InlineToken[]): { spans: MarkSpan[]; links: LinkSpan[] } {
  const spans: MarkSpan[] = [];
  const links: LinkSpan[] = [];
  let at = 0;
  const walk = (list: readonly InlineToken[]): void => {
    for (const t of list) {
      if (t.t === "link") {
        const from = at;
        walk(t.children);
        links.push({ from, to: at, target: t.target });
        continue;
      }
      const length = t.t === "text" ? t.text.length : t.t === "atom" ? t.token.length : 1;
      const last = spans.at(-1);
      if (t.t === "text" && t.marks.length > 0) {
        if (last !== undefined && last.to === at && sameMarks(last.marks, t.marks))
          spans[spans.length - 1] = { ...last, to: at + length };
        else spans.push({ from: at, to: at + length, marks: t.marks });
      }
      at += length;
    }
  };
  walk(tokens);
  return { spans, links };
}

/** New text (doc.edit's replace, doc.insert's text) as its match text and the spans its marks cover. */
export function writtenOf(text: string, path: string): Given<Written> {
  const t = tokensOf(text, path);
  if (!t.ok) return t;
  const { spans, links } = spansOf(t.value);
  return { ok: true, value: { text: tokensMatchText(t.value), marks: spans, links } };
}
