// The inline notation read into the core's InlineToken. Emphasis pairs as CommonMark's "process emphasis" does, rule of
// three included, except that a run's side is judged by whitespace alone and not by punctuation, so **(b)** marks
// "(b)" as a reader expects. An unpaired * or ~ is literal; ~ pairs only as ~~.
import type { AtomKind, InlineToken, Mark, RunLook } from "../projection.ts";
import { shownForm } from "./form.ts";
import { faceKey, readFace } from "./look.ts";
import { overLook } from "./scripts.ts";
import { PARAGRAPH_BREAK, scanInline, type Node, type Tag } from "./scan.ts";

/** The order the core lists marks in (core/styles/props.ts, marksOf). */
export const MARK_ORDER: readonly Mark[] = ["b", "i", "u", "s", "sup", "sub"];

export interface InlineParse {
  readonly tokens: readonly InlineToken[];
  /** The first construct left open, which the line reports as markup_unclosed. */
  readonly unclosed: string | null;
}

/** What a strict reading refuses: a construct left open, by its text and offset. */
export interface Unclosed {
  readonly what: string;
  readonly at: number;
}

interface Span {
  readonly from: number;
  readonly to: number;
  readonly mark: Mark;
}
interface Delim {
  readonly index: number;
  readonly ch: "*" | "~";
  readonly length: number;
  readonly canOpen: boolean;
  readonly canClose: boolean;
  readonly at: number;
  count: number;
  active: boolean;
}

function delimsOf(nodes: readonly Node[]): Delim[] {
  return nodes.flatMap((n, index) =>
    n.k === "delim" ? [{ ...n, index, count: n.length, active: true }] : [],
  );
}

/** CommonMark's rule of three, and ~ only as ~~ with ~~. */
function pairs(opener: Delim, closer: Delim): boolean {
  if (opener.ch !== closer.ch || !opener.active || !opener.canOpen || opener.count === 0)
    return false;
  if (closer.ch === "~") return opener.length === 2 && closer.length === 2;
  const either = opener.canClose || closer.canOpen;
  const sum = opener.length + closer.length;
  return !(either && sum % 3 === 0 && !(opener.length % 3 === 0 && closer.length % 3 === 0));
}

function emphasis(delims: Delim[]): Span[] {
  const spans: Span[] = [];
  for (let c = 0; c < delims.length; c++) {
    const closer = delims[c];
    if (closer === undefined || !closer.canClose || !closer.active) continue;
    while (closer.count > 0) {
      let o = c - 1;
      while (o >= 0 && !pairs(delims[o] as Delim, closer)) o--;
      const opener = delims[o];
      if (opener === undefined) break;
      const use = closer.ch === "~" || (opener.count >= 2 && closer.count >= 2) ? 2 : 1;
      const mark: Mark = closer.ch === "~" ? "s" : use === 2 ? "b" : "i";
      spans.push({ from: opener.index, to: closer.index, mark });
      opener.count -= use;
      closer.count -= use;
      for (let k = o + 1; k < c; k++) (delims[k] as Delim).active = false;
      if (opener.count === 0) opener.active = false;
    }
    if (closer.count === 0 || !closer.canOpen) closer.active = false;
  }
  return spans;
}

/**
 * A run left with delimiters that pair with nothing, which a mark could have opened or closed: "rates * 1.1" is
 * literal either way, "2*3" is not. A run of ~ other than ~~ never pairs, so it is literal.
 */
function stray(delims: readonly Delim[]): Unclosed | null {
  const d = delims.find(
    (x) => x.count > 0 && (x.canOpen || x.canClose) && (x.ch === "*" || x.length === 2),
  );
  return d === undefined ? null : { what: d.ch.repeat(d.length), at: d.at };
}

/** Tag spans, and the first tag that has no partner. */
function tags(nodes: readonly Node[]): {
  readonly spans: Span[];
  readonly unclosed: Unclosed | null;
} {
  const spans: Span[] = [];
  const open: { readonly tag: Tag; readonly index: number; readonly at: number }[] = [];
  let unclosed: Unclosed | null = null;
  nodes.forEach((n, index) => {
    if (n.k !== "tag") return;
    if (n.open) {
      open.push({ tag: n.tag, index, at: n.at });
      return;
    }
    const at = open.findLastIndex((o) => o.tag === n.tag);
    const from = open[at];
    if (from === undefined) unclosed ??= { what: `</${n.tag}>`, at: n.at };
    else {
      spans.push({ from: from.index, to: index, mark: n.tag });
      open.splice(at, 1);
    }
  });
  const left = open[0];
  return {
    spans,
    unclosed: unclosed ?? (left === undefined ? null : { what: `<${left.tag}>`, at: left.at }),
  };
}

function marksAt(spans: readonly Span[], index: number, outer: readonly Mark[]): Mark[] {
  const on = new Set<Mark>(outer);
  for (const s of spans) if (s.from < index && index < s.to) on.add(s.mark);
  return MARK_ORDER.filter((m) => on.has(m));
}

const same = (a: readonly Mark[], b: readonly Mark[]): boolean =>
  a.length === b.length && a.every((m, i) => m === b[i]);

function pushText(
  out: InlineToken[],
  text: string,
  marks: readonly Mark[],
  look: RunLook | null,
  signs = false,
): void {
  if (text === "") return;
  const last = out.at(-1);
  const own = { ...(look === null ? {} : { look }), ...(signs ? { signs } : {}) };
  const alike = last?.t === "text" && same(last.marks, marks) && faceKey(last.look) === faceKey(look);
  // Signs are said of one paragraph's number, so the next paragraph's words are no part of its token.
  if (alike && !(text.startsWith(PARAGRAPH_BREAK) && (signs || last.signs === true)))
    out[out.length - 1] = { ...last, ...own, text: last.text + text };
  else out.push({ t: "text", text, marks, ...own });
}

/** The atoms whose runs take the face of the words around them, as Word's do, and show it: a field. */
export const FACED: ReadonlySet<AtomKind> = new Set(["field"]);

/** An atom node as a token, a field with the face of the look span it is in. */
function atomOf(n: Extract<Node, { k: "atom" }>, face: RunLook | null): InlineToken {
  const look = face !== null && FACED.has(n.atom) ? { look: face } : {};
  return { t: "atom", atom: n.atom, token: shownForm(n.token), ...look };
}

export interface InlineRead {
  readonly tokens: readonly InlineToken[];
  readonly unclosed: Unclosed | null;
  readonly stray: Unclosed | null;
  /** The words of the first [words]{…} whose braces hold a word that is no face word. */
  readonly badLook?: string;
  /** The words of the first {…} of face words that stands after no [words] (scan.ts). */
  readonly looseLook?: string;
}

/** A look span's words: each text inside takes its face, over the face around it. */
function lookOf(n: Extract<Node, { k: "look" }>, outer: RunLook | null): RunLook | null {
  const face = readFace(n.words);
  return face === null ? outer : overLook(outer ?? {}, face);
}

/** A tab, with the face of the span around it, and underlined inside <u> where faces show. */
const tabOf = (face: RunLook | null, looks: boolean, marks: readonly Mark[]): InlineToken => ({
  t: "tab",
  ...(face === null ? {} : { look: face }),
  ...(looks && marks.includes("u") ? { marks: ["u" as const] } : {}),
});

/**
 * The nodes of one text as tokens, each text taking its spans' marks and the marks around it. `looks`: the folder's
 * reading, where a tab takes its underline.
 */
function tokensOf(
  nodes: readonly Node[],
  outer: readonly Mark[],
  face: RunLook | null = null,
  looks = false,
): InlineRead {
  const delims = delimsOf(nodes);
  const tagged = tags(nodes);
  const spans = [...emphasis(delims), ...tagged.spans];
  const left = new Map(delims.map((d) => [d.index, d]));
  const out: InlineToken[] = [];
  let unclosed = tagged.unclosed;
  let loose = stray(delims);
  let bad: string | undefined;
  nodes.forEach((n, index) => {
    const marks = marksAt(spans, index, outer);
    if (n.k === "text") pushText(out, n.text, marks, face, looks && n.signs === true);
    else if (n.k === "delim") pushText(out, n.ch.repeat(left.get(index)?.count ?? 0), marks, face);
    else if (n.k === "tab") out.push(tabOf(face, looks, marks));
    else if (n.k === "break") out.push({ t: "line_break" });
    else if (n.k === "atom") out.push(atomOf(n, face));
    else if (n.k === "link" || n.k === "look") {
      const inner = tokensOf(n.inner, marks, n.k === "look" ? lookOf(n, face) : face, looks);
      unclosed ??= inner.unclosed;
      loose ??= inner.stray;
      bad ??= n.k === "look" && readFace(n.words) === null ? n.words : inner.badLook;
      if (n.k === "link") out.push({ t: "link", target: n.target, children: inner.tokens });
      else for (const t of inner.tokens) appendToken(out, t);
    } else if (!tagged.spans.some((s) => s.from === index || s.to === index))
      pushText(out, `<${n.open ? "" : "/"}${n.tag}>`, marks, face);
  });
  return { tokens: out, unclosed, stray: loose, ...(bad === undefined ? {} : { badLook: bad }) };
}

/** A token at the end of `out`, a text joined to the text before it when they read alike. */
function appendToken(out: InlineToken[], t: InlineToken): void {
  if (t.t === "text") pushText(out, t.text, t.marks, t.look ?? null, t.signs === true);
  else out.push(t);
}

/**
 * A text in the notation as tokens, and the first construct a strict reading refuses: one left open, or a run of
 * * or ~~ that pairs with nothing. The folder reads the same tokens and lets the run stay literal.
 */
export function readInline(text: string, looks = false): InlineRead {
  const scanned = scanInline(text, 0, looks);
  const built = tokensOf(scanned.nodes, [], null, looks);
  const opened =
    scanned.unclosed === null ? null : { what: scanned.unclosed, at: scanned.unclosedAt ?? 0 };
  return {
    tokens: built.tokens,
    unclosed: opened ?? built.unclosed,
    stray: built.stray,
    ...(built.badLook === undefined ? {} : { badLook: built.badLook }),
    ...(scanned.looseLook === null ? {} : { looseLook: scanned.looseLook }),
  };
}

/**
 * A text in the folder's notation as tokens: marks, links, atoms, ⇥, ↵ and ⍽ read, escapes taken off. `looks`:
 * [words]{face words} gives its words that face (the folder's lines).
 */
export function parseInline(
  text: string,
  looks = false,
): InlineParse & Pick<InlineRead, "badLook" | "looseLook"> {
  const { tokens, unclosed, badLook, looseLook } = readInline(text, looks);
  return {
    tokens,
    unclosed: unclosed?.what ?? null,
    ...(badLook === undefined ? {} : { badLook }),
    ...(looseLook === undefined ? {} : { looseLook }),
  };
}

/** Tokens with a PARAGRAPH_BREAK in their texts as the tokens of each paragraph, a link cut by one as a link in each. */
export function paragraphsOf(tokens: readonly InlineToken[]): InlineToken[][] {
  const out: InlineToken[][] = [[]];
  const add = (parts: readonly (readonly InlineToken[])[]): void =>
    parts.forEach((part, i) => {
      if (i > 0) out.push([]);
      out.at(-1)?.push(...part);
    });
  for (const t of tokens) {
    if (t.t === "text")
      add(t.text.split(PARAGRAPH_BREAK).map((text) => (text === "" ? [] : [{ ...t, text }])));
    else if (t.t === "link")
      add(paragraphsOf(t.children).map((children) => (children.length === 0 ? [] : [{ ...t, children }])));
    else add([[t]]);
  }
  return out;
}

/** Tokens as the core's match text: marks and link targets dropped, ⇥ and ↵ as signs, atoms as their tokens. */
export function tokensMatchText(tokens: readonly InlineToken[]): string {
  return tokens
    .map((t) => {
      if (t.t === "text") return t.text;
      if (t.t === "tab") return "⇥";
      if (t.t === "line_break") return "↵";
      if (t.t === "link") return tokensMatchText(t.children);
      return t.token;
    })
    .join("");
}

/**
 * A claim's `now` or a question's quote, written in the folder's notation, as the core's match text: marks, link
 * targets and escapes dropped, ⍽ a no-break space, [^n] the atom ⟦fn n⟧.
 */
export function matchText(folderText: string): string {
  return tokensMatchText(parseInline(folderText).tokens);
}
