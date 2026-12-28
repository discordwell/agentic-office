// New words in the document's quotes, before the walk: a straight quote the agent typed in a new or changed line, a
// new cell paragraph or a new comment is written as Word's AutoFormat types it, each kind (double; single, with the
// apostrophe) as the document's own text has it. A comment's or a reply's words are no text of the document: where
// the document holds no curly quote to follow, they stay as typed. Kept words keep the document's characters anyway
// (text.ts pair), and a line whose text folds equal to its base is written as typed (text.ts exact): that is how a
// value whose own characters must stay keeps its straight quotes. Never in an object such as a field (an atom), a
// link's address, a run or a line in a monospace font, a paragraph whose style is named for code, or words of code in
// a line of prose (codeSpans).
import type { InlineToken, ProjectedBlock } from "@agentic-office/contracts";
import { foldMap } from "@agentic-office/contracts/fold";
import type { FolderBase } from "@agentic-office/contracts/folder";
import { faceIn, TOKENS, tokensMatchText } from "@agentic-office/contracts/marks";
import { readAttach } from "../parse/attach.ts";
import { keptWith } from "../../../core/kept.ts";
import { blocksIn, type BaseView } from "./base.ts";
import { tagOf } from "./block.ts";
import { likeOf } from "./like.ts";
import type { BlockLine, RowLine } from "./line.ts";
import { isOwn, type Entry, type Seq, type Sink } from "./seq.ts";
import { align, sameText, unitsOf } from "./units.ts";

/** The kinds a save types curly: double quotes, and single quotes with apostrophes. */
export interface QuoteKinds {
  readonly double: boolean;
  readonly single: boolean;
  /** The straight characters of the kinds the document's text holds none of, curly or straight: Word's default. */
  readonly unseen: ReadonlySet<string>;
}

const CODE_STYLE = /\bcode\b|preformatted|macro text|plain text/iu;
const MONO =
  /courier|consolas|menlo|monaco|lucida console|inconsolata|monospace|\bmono\b|\bcode\b/iu;
/** What Word types an opening quote after: a line's start, a space, an opening bracket, an opening quote or a dash. */
const OPENS = /^[\s([{<“‘–—]?$/u;

/** Where words of code start: a call's or a formula's "(" right after a word, or a "{" before a quote. */
const CODE_OPENS = /(?<=[\p{L}\p{N}_])\(|\{(?=\s?["'])/gu;
/** A value in quotes after "=", as NAME="value". */
const ASSIGNED = /(?<==\s?)(["']).*?\1/gu;

/** The end of the bracket that opens at `from`, past its closing one; -1 when it does not close in `s`. */
function closeOf(s: string, from: number): number {
  let depth = 0;
  for (let i = from; i < s.length; i++) {
    if ("({".includes(s.charAt(i))) depth++;
    else if (")}".includes(s.charAt(i)) && --depth === 0) return i + 1;
  }
  return -1;
}

/** The stretches of a text that are code by their form, whose quotes stay as typed: print("a"), {"a": 1}, NAME="a". */
function codeSpans(s: string): (readonly [number, number])[] {
  const brackets = [...s.matchAll(CODE_OPENS)].flatMap((m) => {
    const to = closeOf(s, m.index);
    return to < 0 || !/[({,=]\s?["']/u.test(s.slice(m.index, to)) ? [] : [[m.index, to] as const];
  });
  return [...brackets, ...[...s.matchAll(ASSIGNED)].map((m) => [m.index, m.index + m[0].length] as const)];
}

function count(text: string, chars: string): number {
  let n = 0;
  for (const c of chars) for (let at = text.indexOf(c); at >= 0; at = text.indexOf(c, at + 1)) n++;
  return n;
}

/**
 * Each kind is typed curly unless the document's own text, fields and code aside, holds more straight ones of it than
 * curly ones: a text with none of a kind takes Word's default, curly. `onlyAsked`: it stays as typed there.
 */
export function quoteKinds(base: FolderBase, onlyAsked = false): QuoteKinds {
  const parts = blocksIn(base).map((blocks) => quotesBy(blocks, [], () => quotesIn(textsIn(blocks))));
  // A text with half a token in it takes what stands up to the other half, wherever that is.
  const all = parts.some((p) => p.halved)
    ? quotesIn(textsIn(blocksIn(base).flat()))
    : parts.reduce((a, b) => ({ ...a, ...Object.fromEntries(QUOTES.map((q) => [q, a[q] + b[q]])) }), quotesIn([]));
  return kindsOf(all, onlyAsked);
}

/** A text, and the name of its style. */
interface Styled {
  readonly text: string;
  readonly style: string;
}
const textsIn = (blocks: readonly ProjectedBlock[]): Styled[] => blocks.flatMap((b) => ("text" in b ? [b] : []));

/** The same of the texts of a document, each with its style's name. */
export const quotesOf = (texts: readonly Styled[], onlyAsked: boolean): QuoteKinds => kindsOf(quotesIn(texts), onlyAsked);

const QUOTES = ['"', "“", "”", "'", "‘", "’"] as const;
type Quotes = Readonly<Record<(typeof QUOTES)[number], number>> & { readonly halved: boolean };
const quotesBy = keptWith<Quotes>();

function kindsOf(n: Quotes, onlyAsked: boolean): QuoteKinds {
  const unseen = new Set([...(n['"'] + n["“"] + n["”"] === 0 ? ['"'] : []), ...(n["'"] + n["‘"] + n["’"] === 0 ? ["'"] : [])]);
  const curly = (q: '"' | "'", pair: number): boolean => (onlyAsked && unseen.has(q) ? false : n[q] <= pair);
  return { double: curly('"', n["“"] + n["”"]), single: curly("'", n["‘"] + n["’"]), unseen };
}

/** How many of each quote the texts hold, fields and code aside. */
function quotesIn(texts: readonly Styled[]): Quotes {
  const text = texts
    .flatMap((b) => (CODE_STYLE.test(b.style) ? [] : [b.text]))
    .join("\n")
    .replace(TOKENS, "");
  const of = (q: (typeof QUOTES)[number]): number => count(text, q);
  return { '"': of('"'), "“": of("“"), "”": of("”"), "'": of("'"), "‘": of("‘"), "’": of("’"), halved: /[⟦⟧]/u.test(text) };
}

/** Typed quotes in tokens, unit by unit as units.ts counts them; `fresh` says which units are new words. */
class Curl {
  count = 0;
  /** Whether a quote it typed is of a kind the document holds none of. */
  unseen = false;
  private i = 0;
  private before = "";
  private readonly fresh: (i: number) => boolean;
  private readonly kinds: QuoteKinds;
  private readonly code: boolean;

  constructor(fresh: (i: number) => boolean, kinds: QuoteKinds, code: boolean) {
    this.fresh = fresh;
    this.kinds = kinds;
    this.code = code;
  }

  tokens(ts: readonly InlineToken[]): InlineToken[] {
    return ts.map((t) => this.token(t));
  }

  private token(t: InlineToken): InlineToken {
    if (t.t === "text")
      return { ...t, text: this.text(t.text, this.code || MONO.test(t.look?.font ?? t.look?.latin ?? "")) };
    if (t.t === "link") return { ...t, children: this.tokens(t.children) };
    this.i++;
    this.before = t.t === "atom" ? "⟧" : " ";
    return t;
  }

  private text(s: string, code: boolean): string {
    let out = "";
    let at = 0;
    const spans = code || !/["']/u.test(s) ? [] : codeSpans(s);
    for (const ch of s) {
      const kept = code || !this.fresh(this.i) || spans.some(([from, to]) => at >= from && at < to);
      const c = kept ? ch : this.typed(ch);
      at += ch.length;
      if (c !== ch) this.count++;
      if (c !== ch && this.kinds.unseen.has(ch)) this.unseen = true;
      out += c;
      this.before = c;
      this.i++;
    }
    return out;
  }

  private typed(ch: string): string {
    const open = OPENS.test(this.before);
    if (ch === '"' && this.kinds.double) return open ? "“" : "”";
    if (ch === "'" && this.kinds.single) return open ? "‘" : "’";
    return ch;
  }
}

const folded = (ts: readonly InlineToken[]): string => foldMap(tokensMatchText(ts)).folded;
const ALL = (): boolean => true;

/** The agent's units that pair with no word of `base`, as the diff pairs them (units.ts align). */
export function freshIn(
  base: readonly InlineToken[],
  now: readonly InlineToken[],
): (i: number) => boolean {
  const a = align(unitsOf(base), unitsOf(now));
  const end = a.now.units.length;
  const spans = a.stretches.map((s) => [a.now.from[s.n0] ?? end, a.now.from[s.n1] ?? end] as const);
  return (i) => spans.some(([from, to]) => i >= from && i < to);
}

/** What one line's typing came to: whether a quote it typed is of a kind the document holds none of. */
interface Said {
  unseen: boolean;
}

/** A paragraph's new tokens, or null when it holds no typed quote to change: its text folds equal to `base`'s. */
function typedIn(
  now: readonly InlineToken[],
  base: readonly InlineToken[] | null,
  kinds: QuoteKinds,
  said: Said,
  code = false,
): InlineToken[] | null {
  if (base !== null && (sameText(base, now) || folded(base) === folded(now))) return null;
  const c = new Curl(base === null ? ALL : freshIn(base, now), kinds, code);
  const out = c.tokens(now);
  said.unseen ||= c.unseen;
  return c.count === 0 ? null : out;
}

/** The tokens of a line typed for a place that has none, in the document's quotes. */
export const inQuotes = (now: readonly InlineToken[], kinds: QuoteKinds): InlineToken[] => typedIn(now, null, kinds, { unseen: false }) ?? [...now];

/** A line is code where its style is named for code or its font is a monospace one: its tag, its block's, or the like's. */
function codeLine(view: BaseView, seq: Seq, k: number, line: BlockLine): boolean {
  const e = seq.entries[k];
  const like = e?.base?.anchor ?? e?.from?.anchor ?? likeOf(seq.entries, k, line);
  const block = like === null ? undefined : view.entries.get(like)?.block;
  const face = like === null ? undefined : view.base.faces?.get(like);
  const styles = [tagOf(line.meta), block !== undefined && "style" in block ? block.style : null];
  const fonts = [faceIn(face?.style, "latin"), faceIn(face?.own, "latin"), ...line.meta];
  return (
    styles.some((s) => s !== null && CODE_STYLE.test(s)) || fonts.some((f) => MONO.test(f ?? ""))
  );
}

/** A row line's cell paragraphs, each against the base row's in its place. */
function typedRow(e: Entry, line: RowLine, kinds: QuoteKinds, said: Said): RowLine | null {
  const row = e.base?.line;
  const was = row?.kind === "row" ? row.cells : null;
  if (was === line.cells) return null;
  let changed = false;
  const cells = line.cells.map((place, p) =>
    place.map((para, j) => {
      const olds = was === null ? [] : (was[p] ?? []);
      if (olds.some((o) => folded(o) === folded(para))) return para;
      const typed = typedIn(para, was === null ? null : (olds[j] ?? null), kinds, said);
      changed ||= typed !== null;
      return typed ?? para;
    }),
  );
  return changed ? { ...line, cells } : null;
}

/** A new comment's or reply's words, typed; its quoted words stay as written, since they name the document's. */
function typedAttach(raw: string, kinds: QuoteKinds, said: Said): string | null {
  const fact = readAttach(raw);
  const fresh = fact.k === "new_comment" || (fact.k === "reply" && fact.author === null);
  if (!fresh || !raw.endsWith(fact.text)) return null;
  const first = typedIn([{ t: "text", text: fact.text, marks: [] }], null, kinds, said)?.[0];
  return first?.t === "text" ? `${raw.slice(0, raw.length - fact.text.length)}${first.text}` : null;
}

const noteOf = (said: Said) => (said.unseen ? "quotes_word" : "quotes_typed");

/**
 * Each line of the sequence whose new words hold a straight quote, typed as the document's, with a note on it that
 * says whether a kind it typed is one the document holds none of, typed as Word does.
 */
export function typeQuotes(view: BaseView, seq: Seq, kinds: QuoteKinds, out: Sink): void {
  seq.entries.forEach((e, k) => {
    if (e.refused || isOwn(e)) return;
    const line = e.line;
    const said = { unseen: false };
    let typed: Entry["line"] | null = null;
    if (line.kind === "row") typed = typedRow(e, line, kinds, said);
    else if (line.kind === "block") {
      const was = (e.base ?? e.from)?.line;
      const base = was?.kind === "block" ? was.text : null;
      if (base === line.text) return;
      const text = typedIn(line.text, base, kinds, said, codeLine(view, seq, k, line));
      typed = text === null ? null : { ...line, text };
    }
    if (typed === null) return;
    e.line = typed;
    out.notes.push({ note: noteOf(said), at: line.at });
  });
  const curly = { '"': kinds.double, "'": kinds.single };
  if (!Object.entries(curly).some(([q, typed]) => typed && !kinds.unseen.has(q))) return;
  seq.attach.forEach((a, i) => {
    const said = { unseen: false };
    const raw = typedAttach(a.raw, kinds, said);
    if (raw === null) return;
    seq.attach[i] = { ...a, raw };
    out.notes.push({ note: noteOf(said), at: a.at });
  });
}
