// The source-preserving XML tokenizer. Tokens are offsets into the decoded text and tile it exactly, so a part
// rewritten through the tokens keeps every byte the edit did not touch: whitespace, quote style, attribute
// order, prefixes, references. It is also the well-formedness check of every XML part the core opens,
// namespaces included, and it refuses any document type declaration.
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import { decodeAttribute } from "./escape.ts";
import { isNameChar, isNameStart, isSpace } from "./chars.ts";
import type { WorkMeter } from "./meter.ts";

export const TOKEN = {
  text: 0,
  start: 1,
  end: 2,
  empty: 3,
  comment: 4,
  cdata: 5,
  pi: 6,
  decl: 7,
} as const;
export type TokenKind = (typeof TOKEN)[keyof typeof TOKEN];

export interface XmlTokens {
  readonly source: string;
  readonly count: number;
  /** The TokenKind of each token. */
  readonly kind: Uint8Array;
  /** Token i is source.slice(start[i], start[i + 1]); start[count] is source.length. */
  readonly start: Uint32Array;
  /** For a start, empty or end tag: the offset just past its qualified name. */
  readonly nameEnd: Uint32Array;
  /** A start tag's end tag and an end tag's start tag. An empty tag is its own pair. Otherwise -1. */
  readonly pair: Int32Array;
  /** The start tag of the element that holds the token, or -1 outside the root element. */
  readonly parent: Int32Array;
  /** The root element's start or empty tag. */
  readonly root: number;
  /**
   * Behind each block of a Word document's body, and each row, stand ROOM empty text tokens, which say nothing. An edit
   * that adds tokens uses them up and one that takes some away leaves them (again.ts), so that the blocks after it stay
   * at the tokens they were at.
   */
  readonly roomy: boolean;
}
const ROOM = 4;
/** Whether token i is room for an edit. */
export const isRoom = (t: XmlTokens, i: number): boolean => t.kind[i] === TOKEN.text && t.start[i] === t.start[i + 1];

export interface XmlFault {
  readonly reason: "doctype_present" | "xml_malformed";
  readonly detail: string;
  readonly at: number;
}
export type TokenizeResult =
  | { readonly ok: true; readonly tokens: XmlTokens }
  | { readonly ok: false; readonly fault: XmlFault };

export const XML_NAMESPACE = "http://www.w3.org/XML/1998/namespace";
const XMLNS_NAMESPACE = "http://www.w3.org/2000/xmlns/";
const NAMED_ENTITIES = new Set(["lt", "gt", "amp", "apos", "quot"]);

class Stop extends Error {
  readonly reason: XmlFault["reason"];
  readonly at: number;
  readonly what: string;
  constructor(reason: XmlFault["reason"], at: number, what: string) {
    super(what);
    this.reason = reason;
    this.at = at;
    this.what = what;
  }
}

export const tokenizeXml = (source: string, meter?: WorkMeter): TokenizeResult => atOnce(tokenizeSteps(source, meter));

/** As tokenizeXml, in steps. */
export function* tokenizeSteps(source: string, meter?: WorkMeter): Steps<TokenizeResult> {
  const t = new Tokenizer(source);
  try {
    const tokens = yield* t.steps();
    if (meter !== undefined) meter.units += source.length + tokens.count + t.attributes + t.visited;
    return { ok: true, tokens };
  } catch (error) {
    if (!(error instanceof Stop)) throw error;
    if (meter !== undefined) meter.units += error.at;
    return {
      ok: false,
      fault: { reason: error.reason, detail: where(source, error), at: error.at },
    };
  }
}

/**
 * The tokens of a text that stands inside an element with these prefixes bound: elements whole, with what is between
 * them. Offsets are the text's own, and the parent of what stands in no element of it is -1. Null: not well formed.
 */
export function tokenizeInside(source: string, bound: ReadonlyMap<string, string>): XmlTokens | null {
  const t = new Tokenizer(source, bound);
  try {
    return atOnce(t.steps());
  } catch (error) {
    if (error instanceof Stop) return null;
    throw error;
  }
}

function where(source: string, stop: Stop): string {
  let line = 1;
  let lineStart = 0;
  for (let i = 0; i < stop.at && i < source.length; i++) {
    if (source.charCodeAt(i) === 0x0a) {
      line++;
      lineStart = i + 1;
    }
  }
  return `line ${line}, column ${stop.at - lineStart + 1}: ${stop.what}`;
}

/** A tag that was read once: how long its name is, whether it is empty, and what reading it counts. */
interface KnownTag {
  readonly name: string;
  readonly empty: boolean;
  readonly attributes: number;
  readonly visited: number;
}
/** A tag of at most so many characters is known again, and so many of them. */
const SHORT_TAG = 64;
const KNOWN_TAGS = 4096;
/** A tag looked for in vain costs as much as so many found save, and after so many more none is looked for: a sheet names each cell. */
const IN_VAIN = 3;
const PATIENCE = 1000;

/** So many characters are read at a time: about a millisecond's work. */
const STRETCH = 65_536;

class Tokenizer {
  private readonly s: string;
  private readonly n: number;
  private count = 0;
  private cap: number;
  private kind: Uint8Array;
  private start: Uint32Array;
  private nameEnd: Uint32Array;
  private pair: Int32Array;
  private parent: Int32Array;
  private readonly open: number[] = [];
  private readonly openNames: string[] = [];
  private readonly declared: (string[] | null)[] = [];
  private readonly bindings = new Map<string, string[]>();
  private readonly seen = new Set<string>();
  private readonly attrNames: string[] = [];
  private readonly attrStarts: number[] = [];
  private readonly attrValues: number[] = [];
  /** The short tags read under the namespaces that are bound: a part has few of them, each a thousand times. */
  private readonly known = new Map<string, KnownTag>();
  private patience = PATIENCE;
  private root = -1;
  /** How many elements are open round the whole text. */
  private around = 0;
  private roomy = false;
  attributes = 0;
  visited = 0;

  /** `inside`: the text stands in an element, which binds these prefixes, and is no part of its own. */
  constructor(s: string, inside: ReadonlyMap<string, string> | null = null) {
    this.s = s;
    this.n = s.length;
    this.cap = Math.max(64, this.n >>> 4);
    this.kind = new Uint8Array(this.cap);
    this.start = new Uint32Array(this.cap + 1);
    this.nameEnd = new Uint32Array(this.cap);
    this.pair = new Int32Array(this.cap);
    this.parent = new Int32Array(this.cap);
    if (inside !== null) {
      for (const [prefix, uri] of inside) this.bindings.set(prefix, [uri]);
      this.root = 0;
      this.open.push(-1);
      this.openNames.push("");
      this.around = 1;
    }
    this.bindings.set("xml", [XML_NAMESPACE]);
  }

  *steps(): Steps<XmlTokens> {
    let p = 0;
    while (p < this.n) {
      p = this.some(p);
      yield;
    }
    return this.tokens();
  }

  /** The tokens that begin in the next stretch of the text from `from` on; returns where the one after them begins. */
  private some(from: number): number {
    const s = this.s;
    const end = Math.min(this.n, from + STRETCH);
    let p = from;
    while (p < end) {
      if (s.charCodeAt(p) !== 0x3c) {
        p = this.open.length === 0 ? this.outsideText(p) : this.text(p);
        continue;
      }
      const c1 = s.charCodeAt(p + 1);
      if (c1 === 0x2f) {
        p = this.endTag(p);
      } else if (c1 === 0x3f) p = this.pi(p);
      else if (c1 === 0x21) p = this.bang(p);
      else {
        if (this.root !== -1 && this.open.length === 0) throw this.stop(p, "a second root element");
        p = this.startTag(p);
      }
    }
    return p;
  }

  private tokens(): XmlTokens {
    if (this.root === -1) throw this.stop(this.n, "no root element");
    if (this.open.length > this.around)
      throw this.stop(this.n, `element <${this.openNames.at(-1) ?? ""}> is not closed`);
    this.start[this.count] = this.n;
    const k = this.count;
    return {
      source: this.s,
      count: k,
      kind: this.kind.slice(0, k),
      start: this.start.slice(0, k + 1),
      nameEnd: this.nameEnd.slice(0, k),
      pair: this.pair.slice(0, k),
      parent: this.parent.slice(0, k),
      root: this.root,
      roomy: this.roomy,
    };
  }

  private stop(at: number, what: string, reason: XmlFault["reason"] = "xml_malformed"): Stop {
    return new Stop(reason, at, what);
  }

  private push(kind: TokenKind, at: number, nameEnd: number): number {
    if (this.count === this.cap) this.grow();
    const i = this.count++;
    this.kind[i] = kind;
    this.start[i] = at;
    this.nameEnd[i] = nameEnd;
    this.pair[i] = -1;
    this.parent[i] = this.open.at(-1) ?? -1;
    return i;
  }

  private grow(): void {
    const cap = this.cap * 2;
    const kind = new Uint8Array(cap);
    kind.set(this.kind);
    const start = new Uint32Array(cap + 1);
    start.set(this.start);
    const nameEnd = new Uint32Array(cap);
    nameEnd.set(this.nameEnd);
    const pair = new Int32Array(cap);
    pair.set(this.pair);
    const parent = new Int32Array(cap);
    parent.set(this.parent);
    this.cap = cap;
    this.kind = kind;
    this.start = start;
    this.nameEnd = nameEnd;
    this.pair = pair;
    this.parent = parent;
  }

  /** The width of the character at p, 1 or 2 code units, or a fault when the Char production refuses it. */
  private char(p: number): number {
    const c = this.s.charCodeAt(p);
    if ((c >= 0x20 && c < 0xd800) || c === 0x09 || c === 0x0a || c === 0x0d) return 1;
    if (c >= 0xd800 && c <= 0xdbff) {
      const d = this.s.charCodeAt(p + 1);
      if (d >= 0xdc00 && d <= 0xdfff) return 2;
    }
    if (c >= 0xe000 && c <= 0xfffd) return 1;
    throw this.stop(
      p,
      `character U+${c.toString(16).toUpperCase().padStart(4, "0")} is not allowed`,
    );
  }

  /** A Name at p, returning the offset just past it. */
  private name(p: number, what: string): number {
    const s = this.s;
    if (p >= this.n || !isNameStart(s.charCodeAt(p))) throw this.stop(p, `expected ${what}`);
    let q = p;
    while (q < this.n) {
      const c = s.charCodeAt(q);
      if (!isNameChar(c)) break;
      if (c >= 0xd800 && c <= 0xdbff) {
        const d = s.charCodeAt(q + 1);
        if (d < 0xdc00 || d > 0xdfff) throw this.stop(q, "a broken surrogate pair in a name");
        q += 2;
      } else if (c >= 0xdc00 && c <= 0xdfff)
        throw this.stop(q, "a broken surrogate pair in a name");
      else q++;
    }
    return q;
  }

  /**
   * The first colon in [from, to), or -1. Counted, because a search that runs past the name is quadratic in a
   * part whose names have no prefix.
   */
  private colonIn(from: number, to: number): number {
    const s = this.s;
    let q = from;
    while (q < to && s.charCodeAt(q) !== 0x3a) q++;
    this.visited += q - from;
    return q < to ? q : -1;
  }

  /** Namespaces in XML 1.0: a QName has at most one colon, with a name on each side. Returns the colon, or -1. */
  private qname(from: number, to: number): number {
    const s = this.s;
    const colon = this.colonIn(from, to);
    if (colon === -1) return -1;
    if (this.colonIn(colon + 1, to) !== -1)
      throw this.stop(from, `name ${s.slice(from, to)} has two colons`);
    if (colon === from || colon === to - 1 || !isNameStart(s.charCodeAt(colon + 1)))
      throw this.stop(from, `name ${s.slice(from, to)} is not a qualified name`);
    return colon;
  }

  private space(p: number): number {
    while (p < this.n && isSpace(this.s.charCodeAt(p))) p++;
    return p;
  }

  private expect(p: number, text: string, what: string): number {
    if (!this.s.startsWith(text, p)) throw this.stop(p, `expected ${what}`);
    return p + text.length;
  }

  /** A reference at p (an ampersand), returning the offset past its semicolon. */
  private reference(p: number): number {
    const s = this.s;
    if (s.charCodeAt(p + 1) === 0x23) {
      const hex = s.charCodeAt(p + 2) === 0x78;
      let q = p + (hex ? 3 : 2);
      const digits = q;
      while (q < this.n && (hex ? /[0-9A-Fa-f]/ : /[0-9]/).test(s.charAt(q))) q++;
      if (q === digits || s.charCodeAt(q) !== 0x3b)
        throw this.stop(p, "a character reference that does not end with ;");
      const cp = Number.parseInt(s.slice(digits, q), hex ? 16 : 10);
      const ok =
        cp === 0x09 ||
        cp === 0x0a ||
        cp === 0x0d ||
        (cp >= 0x20 && cp <= 0xd7ff) ||
        (cp >= 0xe000 && cp <= 0xfffd) ||
        (cp >= 0x10000 && cp <= 0x10ffff);
      if (!ok)
        throw this.stop(p, `character reference ${s.slice(p, q + 1)} names no allowed character`);
      return q + 1;
    }
    const end = this.name(p + 1, "an entity name after &");
    if (s.charCodeAt(end) !== 0x3b)
      throw this.stop(p, "an entity reference that does not end with ;");
    const entity = s.slice(p + 1, end);
    if (!NAMED_ENTITIES.has(entity))
      throw this.stop(p, `entity &${entity}; is not declared, and no declaration is allowed`);
    return end + 1;
  }

  /** Character data inside the root element. */
  private text(from: number): number {
    const s = this.s;
    let p = from;
    while (p < this.n) {
      const c = s.charCodeAt(p);
      if (c >= 0x20 && c < 0xd800 && c !== 0x3c && c !== 0x26 && c !== 0x5d) {
        p++;
        continue;
      }
      if (c === 0x3c) break;
      if (c === 0x26) {
        p = this.reference(p);
        continue;
      }
      if (c === 0x5d && s.startsWith("]]>", p)) throw this.stop(p, "]]> in character data");
      p += this.char(p);
    }
    this.push(TOKEN.text, from, from);
    return p;
  }

  /** Only white space may stand outside the root element. */
  private outsideText(from: number): number {
    const p = this.space(from);
    if (p < this.n && this.s.charCodeAt(p) !== 0x3c)
      throw this.stop(
        p,
        this.root === -1 ? "text before the root element" : "text after the root element",
      );
    this.push(TOKEN.text, from, from);
    return p;
  }

  private bang(p: number): number {
    const s = this.s;
    if (s.startsWith("<!--", p)) {
      let q = p + 4;
      for (;;) {
        if (q >= this.n) throw this.stop(p, "a comment that is not closed");
        if (s.charCodeAt(q) === 0x2d && s.charCodeAt(q + 1) === 0x2d) {
          if (s.charCodeAt(q + 2) !== 0x3e) throw this.stop(q, "-- inside a comment");
          break;
        }
        q += this.char(q);
      }
      this.push(TOKEN.comment, p, p);
      return q + 3;
    }
    if (s.startsWith("<![CDATA[", p)) {
      if (this.open.length === 0) throw this.stop(p, "a CDATA section outside the root element");
      let q = p + 9;
      for (;;) {
        if (q >= this.n) throw this.stop(p, "a CDATA section that is not closed");
        if (s.charCodeAt(q) === 0x5d && s.startsWith("]]>", q)) break;
        q += this.char(q);
      }
      this.push(TOKEN.cdata, p, p);
      return q + 3;
    }
    if (s.startsWith("<!DOCTYPE", p)) {
      if (this.root === -1) throw this.stop(p, "a document type declaration", "doctype_present");
      throw this.stop(p, "a document type declaration after the root element starts");
    }
    throw this.stop(p, "markup that starts with <! and is not a comment or CDATA section");
  }

  private pi(p: number): number {
    const s = this.s;
    const targetEnd = this.name(p + 2, "a processing instruction target");
    const target = s.slice(p + 2, targetEnd);
    if (target.toLowerCase() === "xml") {
      if (p !== 0 || this.around > 0) throw this.stop(p, "an XML declaration that is not at the start of the part");
      return this.decl(targetEnd);
    }
    if (target.includes(":"))
      throw this.stop(p, `processing instruction target ${target} has a colon`);
    let q = targetEnd;
    if (!s.startsWith("?>", q)) {
      if (!isSpace(s.charCodeAt(q))) throw this.stop(q, "expected white space after the target");
      for (;;) {
        if (q >= this.n) throw this.stop(p, "a processing instruction that is not closed");
        if (s.charCodeAt(q) === 0x3f && s.charCodeAt(q + 1) === 0x3e) break;
        q += this.char(q);
      }
    }
    this.push(TOKEN.pi, p, targetEnd);
    return q + 2;
  }

  /** The XML declaration (XML 1.0 2.8): version, then optional encoding and standalone, in that order. */
  private decl(from: number): number {
    const s = this.s;
    const pseudo = (p: number, name: string, value: RegExp, required: boolean): number => {
      const q = this.space(p);
      if (q === p || !s.startsWith(name, q)) {
        if (required) throw this.stop(q, `expected ${name} in the XML declaration`);
        return p;
      }
      let r = this.space(q + name.length);
      r = this.space(this.expect(r, "=", `= after ${name}`));
      const quote = s.charAt(r);
      if (quote !== '"' && quote !== "'") throw this.stop(r, `expected a quoted ${name}`);
      const close = s.indexOf(quote, r + 1);
      if (close === -1 || !value.test(s.slice(r + 1, close)))
        throw this.stop(r, `${name} in the XML declaration is not valid`);
      return close + 1;
    };
    let p = pseudo(from, "version", /^1\.[0-9]+$/, true);
    p = pseudo(p, "encoding", /^[A-Za-z][A-Za-z0-9._-]*$/, false);
    p = pseudo(p, "standalone", /^(?:yes|no)$/, false);
    p = this.expect(this.space(p), "?>", "?> to close the XML declaration");
    this.push(TOKEN.decl, 0, 5);
    return p;
  }

  private endTag(p: number): number {
    const s = this.s;
    const nameEnd = this.name(p + 2, "an element name after </");
    const top = this.open.at(-1);
    const expected = this.openNames.at(-1);
    if (top === undefined || expected === undefined)
      throw this.stop(p, `end tag </${s.slice(p + 2, nameEnd)}> with no open element`);
    if (nameEnd - (p + 2) !== expected.length || !s.startsWith(expected, p + 2))
      throw this.stop(p, `end tag </${s.slice(p + 2, nameEnd)}> does not close <${expected}>`);
    const q = this.expect(this.space(nameEnd), ">", "> to close the end tag");
    this.open.pop();
    this.openNames.pop();
    this.unbind(this.declared.pop() ?? null);
    const i = this.push(TOKEN.end, p, nameEnd);
    this.pair[top] = i;
    this.pair[i] = top;
    this.parent[i] = this.parent[top] ?? -1;
    if (this.roomy && (this.open.length === 2 || expected === "w:tr")) for (let k = 0; k < ROOM; k++) this.push(TOKEN.text, q, q);
    return q;
  }

  private startTag(p: number): number {
    if (this.patience < 0) return this.newTag(p);
    const end = this.s.indexOf(">", p) + 1;
    if (end === 0 || end - p > SHORT_TAG) return this.newTag(p);
    const known = this.known.get(this.s.slice(p, end));
    this.patience += known === undefined ? -IN_VAIN : 1;
    if (known === undefined) return this.newTag(p);
    this.attributes += known.attributes;
    this.visited += known.visited;
    this.opened(this.push(known.empty ? TOKEN.empty : TOKEN.start, p, p + 1 + known.name.length), known.name, known.empty, null);
    return end;
  }

  /** Element `i` is open, or whole where it is empty. */
  private opened(i: number, name: string, empty: boolean, declared: string[] | null): void {
    if (empty) {
      this.pair[i] = i;
      this.unbind(declared);
    } else {
      this.open.push(i);
      this.openNames.push(name);
      this.declared.push(declared);
    }
  }

  private newTag(p: number): number {
    const s = this.s;
    const [attributes, visited] = [this.attributes, this.visited];
    const nameEnd = this.name(p + 1, "an element name after <");
    const colon = this.qname(p + 1, nameEnd);
    this.attrNames.length = 0;
    this.attrStarts.length = 0;
    this.attrValues.length = 0;
    this.seen.clear();
    let q = nameEnd;
    let empty = false;
    for (;;) {
      const after = this.space(q);
      const c = s.charCodeAt(after);
      if (c === 0x3e) {
        q = after + 1;
        break;
      }
      if (c === 0x2f) {
        q = this.expect(after + 1, ">", "> after / in a tag");
        empty = true;
        break;
      }
      if (after >= this.n) throw this.stop(p, "a tag that is not closed");
      if (after === q) throw this.stop(after, "expected white space before an attribute");
      const attrEnd = this.name(after, "an attribute name");
      this.qname(after, attrEnd);
      const attr = s.slice(after, attrEnd);
      if (this.seen.has(attr)) throw this.stop(after, `attribute ${attr} appears twice`);
      this.seen.add(attr);
      let v = this.space(this.expect(this.space(attrEnd), "=", `= after attribute ${attr}`));
      const quote = s.charCodeAt(v);
      if (quote !== 0x22 && quote !== 0x27)
        throw this.stop(v, `expected a quoted value for ${attr}`);
      v++;
      const valueStart = v;
      for (;;) {
        if (v >= this.n) throw this.stop(valueStart, `the value of ${attr} is not closed`);
        const d = s.charCodeAt(v);
        if (d === quote) break;
        if (d === 0x3c) throw this.stop(v, `< in the value of ${attr}`);
        if (d === 0x26) v = this.reference(v);
        else v += this.char(v);
      }
      this.attrNames.push(attr);
      this.attrStarts.push(valueStart);
      this.attrValues.push(v);
      this.attributes++;
      q = v + 1;
    }
    const i = this.push(empty ? TOKEN.empty : TOKEN.start, p, nameEnd);
    if (this.root === -1) {
      this.root = i;
      this.roomy = s.startsWith("w:document", p + 1) && nameEnd === p + 11;
    }
    const declared = this.namespaces(p, colon);
    const name = s.slice(p + 1, nameEnd);
    if (declared === null && q - p <= SHORT_TAG && this.patience >= 0 && this.known.size < KNOWN_TAGS)
      this.known.set(s.slice(p, q), { name, empty, attributes: this.attributes - attributes, visited: this.visited - visited });
    this.opened(i, name, empty, declared);
    return q;
  }

  /** Binds this tag's declarations, then checks that every prefix it uses is bound (Namespaces in XML 1.0). */
  private namespaces(p: number, colon: number): string[] | null {
    const s = this.s;
    let declared: string[] | null = null;
    for (let k = 0; k < this.attrNames.length; k++) {
      const name = this.attrNames[k] ?? "";
      if (name !== "xmlns" && !name.startsWith("xmlns:")) continue;
      const prefix = name === "xmlns" ? "" : name.slice(6);
      const at = this.attrStarts[k] ?? p;
      const uri = decodeAttribute(s.slice(at, this.attrValues[k] ?? at));
      if (prefix === "xmlns") throw this.stop(at, "the prefix xmlns is declared");
      if (prefix !== "" && uri === "")
        throw this.stop(at, `prefix ${prefix} is bound to no namespace`);
      if ((prefix === "xml") !== (uri === XML_NAMESPACE))
        throw this.stop(at, "the xml prefix and its namespace go only together");
      if (uri === XMLNS_NAMESPACE) throw this.stop(at, "a prefix is bound to the xmlns namespace");
      this.known.clear();
      const stack = this.bindings.get(prefix);
      if (stack === undefined) this.bindings.set(prefix, [uri]);
      else stack.push(uri);
      (declared ??= []).push(prefix);
    }
    if (colon !== -1) {
      const prefix = s.slice(p + 1, colon);
      if (prefix === "xmlns") throw this.stop(p, "an element has the prefix xmlns");
      if (!this.bindings.has(prefix)) throw this.stop(p, `prefix ${prefix} is not bound`);
    }
    let expanded: Set<string> | null = null;
    for (let k = 0; k < this.attrNames.length; k++) {
      const name = this.attrNames[k] ?? "";
      const c = name.indexOf(":");
      if (c === -1 || name.startsWith("xmlns:")) continue;
      const uri = this.bindings.get(name.slice(0, c))?.at(-1);
      if (uri === undefined)
        throw this.stop(this.attrStarts[k] ?? p, `prefix ${name.slice(0, c)} is not bound`);
      expanded ??= new Set();
      const key = `${uri} ${name.slice(c + 1)}`;
      if (expanded.has(key))
        throw this.stop(
          this.attrStarts[k] ?? p,
          `attribute ${name} repeats a namespaced attribute`,
        );
      expanded.add(key);
    }
    return declared;
  }

  private unbind(declared: string[] | null): void {
    if (declared === null) return;
    this.known.clear();
    for (const prefix of declared) {
      const stack = this.bindings.get(prefix);
      stack?.pop();
      if (stack?.length === 0) this.bindings.delete(prefix);
    }
  }
}
