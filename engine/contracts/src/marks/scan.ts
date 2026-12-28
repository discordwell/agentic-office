// The first pass of the inline notation: a text as nodes. Escapes, atoms, note references, links, the tags and
// the signs ⍽ ⇥ ↵ are read here; runs of * and ~ stay delimiters for parse.ts to pair. The renderer escapes by
// the same reading, so the two cannot drift.
import type { AtomKind } from "../projection.ts";
import { readFace } from "./look.ts";

/**
 * A backslash before one of these makes it literal; before any other character the backslash is text. ^ is one so a
 * link whose words start "^1" reads as a link, not an unclosed note reference: [\^1aa](…).
 */
export const ESCAPABLE: ReadonlySet<string> = new Set("\\*~[]<⟦⟨⍽⇥↵#-|¶{^");
/**
 * The paragraph break a bare ¶ names in doc.edit's expect and replace, as the core's match text holds
 * it: U+FFFF, which XML 1.0 forbids, so no w:t holds it and a pilcrow (\¶ in a line) is always text.
 */
export const PARAGRAPH_BREAK = "￿";
/** The text with each ¶ that no backslash makes literal as PARAGRAPH_BREAK; every escape stays for the reader. */
export function breaksOf(text: string): string {
  if (!text.includes("¶")) return text;
  let out = "";
  for (let i = 0; i < text.length; i++) {
    const ch = text[i] ?? "";
    if (ch === "\\" && ESCAPABLE.has(text[i + 1] ?? "")) out += ch + (text[++i] ?? "");
    else out += ch === "¶" ? PARAGRAPH_BREAK : ch;
  }
  return out;
}
/** U+00A0, the no-break space the folder writes as ⍽. */
export const NBSP: string = String.fromCharCode(0xa0);
/** u, sup and sub have no Markdown form; b, i and s stand in for **, * and ~~ where those would pair wrongly. */
export const TAGS = ["u", "sup", "sub", "b", "i", "s"] as const;
export type Tag = (typeof TAGS)[number];

export type Node =
  | { readonly k: "text"; readonly text: string; readonly signs?: true }
  | { readonly k: "tab" }
  | { readonly k: "break" }
  | { readonly k: "atom"; readonly atom: AtomKind; readonly token: string }
  | {
      readonly k: "link";
      readonly target: string;
      readonly inner: readonly Node[];
    }
  /** [words]{face words}: a hand-set face on its words, read only where the caller asks. */
  | { readonly k: "look"; readonly words: string; readonly inner: readonly Node[] }
  /** at, here and on a delim: the offset in the text the first scan was given. */
  | { readonly k: "tag"; readonly tag: Tag; readonly open: boolean; readonly at: number }
  | {
      readonly k: "delim";
      readonly ch: "*" | "~";
      readonly length: number;
      readonly canOpen: boolean;
      readonly canClose: boolean;
      readonly at: number;
    };

export interface Scanned {
  readonly nodes: readonly Node[];
  /** The first construct left open: "⟦", "[^", "](", or a tag such as "<u>". */
  readonly unclosed: string | null;
  /** Where that construct starts: its ⟦ or its [. */
  readonly unclosedAt: number | null;
  /** The face words of the first {…} no [words] stand before, where looks are read: it marks no words. */
  readonly looseLook: string | null;
}

const isSpace = (ch: string | undefined): boolean => ch === undefined || /\s/u.test(ch);

/** The words in the { } at the start of `rest` when each is a face word, else null. */
function faceBraces(rest: string): string | null {
  const words = /^\{([^{}]*)\}/u.exec(rest)?.[1];
  return words === undefined || readFace(words) === null ? null : words;
}

/** The atom a token's words name, as core/projection spells each kind. */
export function atomKindOfToken(token: string): AtomKind {
  const label = token.slice(1, -1);
  if (/^(fn|en) \S+$/u.test(label)) return "note_ref";
  if (label.startsWith("field ")) return "field";
  if (label.startsWith("picture") || label.startsWith("embedded object")) return "picture";
  if (label.startsWith("hidden text")) return "hidden";
  if (label === "page break" || label === "column break") return "page_break";
  if (label.startsWith("symbol ") || label === "equation" || label.startsWith("equation "))
    return "symbol";
  return "control";
}

/** The index just past the ⟦…⟧ that opens at `from`, or -1. Nested ⟦ ⟧ in quoted words count; failing that, the first ⟧. */
export function atomEnd(text: string, from: number): number {
  let depth = 0;
  for (let i = from; i < text.length; i++) {
    if (text[i] === "⟦") depth++;
    else if (text[i] === "⟧" && --depth === 0) return i + 1;
  }
  const first = text.indexOf("⟧", from);
  return first < 0 ? -1 : first + 1;
}

/** The index of the ] that closes the [ at `from`, skipping escapes and atoms, or -1. */
export function bracketEnd(text: string, from: number): number {
  let depth = 0;
  for (let i = from; i < text.length; i++) {
    const ch = text[i];
    if (ch === "\\" && ESCAPABLE.has(text[i + 1] ?? "")) i++;
    else if (ch === "⟦") {
      const end = atomEnd(text, i);
      if (end < 0) return -1;
      i = end - 1;
    } else if (ch === "[") depth++;
    else if (ch === "]" && --depth === 0) return i;
  }
  return -1;
}

/** The target that starts at `from`, just after "](": `<…>` or balanced parentheses up to ")". */
function targetAt(
  text: string,
  from: number,
): { readonly target: string; readonly end: number } | null {
  if (text[from] === "<") {
    const close = text.indexOf(">)", from);
    return close < 0 ? null : { target: text.slice(from + 1, close), end: close + 2 };
  }
  let depth = 0;
  for (let i = from; i < text.length; i++) {
    const ch = text[i];
    if (ch === "(") depth++;
    else if (ch === ")") {
      if (depth === 0) return { target: text.slice(from, i), end: i + 1 };
      depth--;
    }
  }
  return null;
}

/** A link where it stands in a text: [from, to), its words [from + 1, close). */
export interface LinkAt {
  readonly from: number;
  readonly close: number;
  readonly to: number;
  readonly target: string;
}

/** Each [words](target) of a text, in its order, as a scan of it reads them. */
export function linksIn(text: string): LinkAt[] {
  const out: LinkAt[] = [];
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "\\" && ESCAPABLE.has(text[i + 1] ?? "")) i++;
    else if (ch === "⟦") i = Math.max(i, atomEnd(text, i) - 1);
    else if (ch === "[") {
      const close = bracketEnd(text, i);
      const target = close >= 0 && text[close + 1] === "(" ? targetAt(text, close + 2) : null;
      if (target === null) continue;
      out.push({ from: i, close, to: target.end, target: target.target });
      i = target.end - 1;
    }
  }
  return out;
}

const NOTE = /^\[\^(e?)([0-9]+|new)\]/u;
/** A paragraph's text up to the sign after the number it starts with, its marks before it: "2", "**(iv". */
const NUMBER_HEAD = /(?:^|\uffff)(?:[ *~]|<[a-z]+>)*\(?(?:\d{1,3}|[a-z]|[ivxlc]{1,5})$/iu;
/**
 * What a paragraph can start with that a line reads as a list's number or bullet, a clause's number or a caption's: "12.",
 * "(a)", "iv)", "3.1", "47A", "•", "C1", "Clause 4", "Appendix B". After a backslash there it is words.
 */
export const LABEL_HEAD: RegExp =
  /^(?:\(?(?:\p{N}|[A-Za-z]{1,5}[.)](?=[\s⇥⍽]|$))|[•·◦▪–—](?=[\s⇥⍽]|$)|↳|\p{L}{1,2}\p{N}|\p{Lu}[\p{L}\p{M}]*(?:\.|\.?[ \u00a0⍽])(?:\p{N}|\p{Lu}+(?=[\s⍽.:)–—-]|$)))/u;
const TAG = /^<(\/?)(u|sup|sub|b|i|s)>/u;
/** A stretch of a text that step() reads as itself, sign after sign. */
const PLAIN = /[^\\⟦[<*~⇥↵⍽{\uffff]+/uy;

class Scanner {
  private readonly text: string;
  /** This text's offset in the text the first scan was given: a link's words are scanned apart. */
  private readonly base: number;
  /** [words]{face words} is a span (the folder); elsewhere its signs are text. */
  private readonly looks: boolean;
  private at = 0;
  private buffer = "";
  private signs = false;
  readonly nodes: Node[] = [];
  unclosed: string | null = null;
  unclosedAt: number | null = null;
  looseLook: string | null = null;

  constructor(text: string, base: number, looks: boolean) {
    this.text = text;
    this.base = base;
    this.looks = looks;
  }

  private flush(): void {
    if (this.buffer === "") return;
    this.nodes.push({ k: "text", text: this.buffer, ...(this.signs ? { signs: true } : {}) });
    this.buffer = "";
    this.signs = false;
  }

  private push(node: Node, length: number): void {
    this.flush();
    this.nodes.push(node);
    this.at += length;
  }

  private open(what: string, at: number = this.base + this.at): void {
    if (this.unclosed !== null) return;
    this.unclosed = what;
    this.unclosedAt = at;
  }

  run(): Scanned {
    while (this.at < this.text.length) {
      this.plain();
      if (this.at < this.text.length) this.step();
    }
    this.flush();
    const { nodes, unclosed, unclosedAt, looseLook } = this;
    return { nodes, unclosed, unclosedAt, looseLook };
  }

  private plain(): void {
    PLAIN.lastIndex = this.at;
    const run = PLAIN.exec(this.text)?.[0] ?? "";
    this.buffer += run;
    this.at += run.length;
  }

  private step(): void {
    const ch = this.text[this.at] ?? "";
    const rest = this.text.slice(this.at);
    if (ch === "\\" && ESCAPABLE.has(rest[1] ?? "")) {
      // A bullet's sign, as a list's number after a backslash is.
      if (rest[1] === "-" && this.starts()) this.signs = true;
      this.buffer += rest[1] ?? "";
      this.at += 2;
    } else if (ch === "\\" && this.startsLabel(rest)) {
      this.signs = true;
      this.at += 1;
    } else if (ch === "\\" && this.numberSign(rest)) {
      this.signs = true;
      this.buffer += rest[1] ?? "";
      this.at += 2;
    } else if (ch === "⟦") this.atom();
    else if (ch === "[") this.bracket(rest);
    else if (ch === "<" && TAG.test(rest)) {
      const m = TAG.exec(rest);
      const tag = (m?.[2] ?? "u") as Tag;
      const at = this.base + this.at;
      this.push({ k: "tag", tag, open: m?.[1] !== "/", at }, m?.[0].length ?? 1);
    } else if (ch === "*" || ch === "~") this.delim(ch);
    else if (ch === "⇥") this.push({ k: "tab" }, 1);
    else if (ch === "↵") this.push({ k: "break" }, 1);
    else {
      if (ch === PARAGRAPH_BREAK && this.looks) this.flush();
      if (ch === "{" && this.looks) this.looseLook ??= faceBraces(rest);
      this.buffer += ch === "⍽" ? NBSP : ch;
      this.at += 1;
    }
  }

  /** The nodes of the text from `from` to `to`, what it leaves open noted here. */
  private inside(from: number, to: number): readonly Node[] {
    const inner = scanInline(this.text.slice(from, to), this.base + from, this.looks);
    if (inner.unclosed !== null) this.open(inner.unclosed, inner.unclosedAt ?? undefined);
    this.looseLook ??= inner.looseLook;
    return inner.nodes;
  }

  /** A backslash before what would number a paragraph, as in "\2. Deliveries" or "\Clause 4 says": it is words. */
  private startsLabel(rest: string): boolean {
    return this.starts() && LABEL_HEAD.test(rest.slice(1));
  }

  /** Whether a paragraph's words start here, after its spaces if it begins with some. */
  private starts(): boolean {
    let k = this.at;
    while (this.text[k - 1] === " ") k--;
    return this.base === 0 && (k === 0 || this.text[k - 1] === PARAGRAPH_BREAK);
  }

  /** A backslash before the sign after a paragraph's first number, as in "2\. Deliveries": the number is words. */
  private numberSign(rest: string): boolean {
    return /^\\[.)](?=[\s⇥]|$)/u.test(rest) && NUMBER_HEAD.test(this.text.slice(0, this.at));
  }

  private atom(): void {
    const end = atomEnd(this.text, this.at);
    if (end < 0) {
      this.open("⟦");
      this.buffer += "⟦";
      this.at += 1;
      return;
    }
    const token = this.text.slice(this.at, end);
    this.push({ k: "atom", atom: atomKindOfToken(token), token }, end - this.at);
  }

  private bracket(rest: string): void {
    const note = NOTE.exec(rest);
    if (note !== null) {
      const token = `⟦${note[1] === "e" ? "en" : "fn"} ${note[2] ?? ""}⟧`;
      this.push({ k: "atom", atom: "note_ref", token }, note[0].length);
      return;
    }
    if (/^\[\^e?[0-9]+(?![0-9\]])/u.test(rest)) this.open("[^");
    const close = bracketEnd(this.text, this.at);
    if (this.looks && close >= 0 && this.text[close + 1] === "{" && this.look(close)) return;
    if (close < 0 || this.text[close + 1] !== "(") {
      this.buffer += "[";
      this.at += 1;
      return;
    }
    const target = targetAt(this.text, close + 2);
    if (target === null) {
      this.open("](");
      this.buffer += "[";
      this.at += 1;
      return;
    }
    const inner = this.inside(this.at + 1, close);
    this.push({ k: "link", target: target.target, inner }, target.end - this.at);
  }

  /** A look span whose words close at `close`, its braces after; false when the braces never close. */
  private look(close: number): boolean {
    const end = this.text.indexOf("}", close + 2);
    if (end < 0) return false;
    const inner = this.inside(this.at + 1, close);
    this.push({ k: "look", words: this.text.slice(close + 2, end), inner }, end + 1 - this.at);
    return true;
  }

  private delim(ch: "*" | "~"): void {
    let end = this.at;
    while (this.text[end] === ch) end++;
    const before = this.text[this.at - 1];
    const after = this.text[end];
    // A cell's paragraphs are read as one text: the * that ends one, as in "Price*", opens nothing in the next.
    const edge = (c: string | undefined): boolean =>
      isSpace(c) || (this.looks && c === PARAGRAPH_BREAK);
    this.push(
      {
        k: "delim",
        ch,
        length: end - this.at,
        canOpen: !edge(after),
        canClose: !edge(before),
        at: this.base + this.at,
      },
      end - this.at,
    );
  }
}

/**
 * A text as nodes, before emphasis is paired. `base`: the text's offset in the one first scanned. `looks`: read
 * [words]{face words} as a span (the folder's lines).
 */
export function scanInline(text: string, base = 0, looks = false): Scanned {
  return new Scanner(text, base, looks).run();
}
