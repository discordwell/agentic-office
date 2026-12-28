// An XML part read at open: decoded and its prolog scanned then, tokenized on first use, so that opening a
// workbook of 40 sheets does not tokenize the sheets no read or write touches.
import type { PackageRefusal } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { madeFrom, tokenizeAgain } from "../xml/again.ts";
import { decodeXmlBytes, type XmlEncoding } from "../xml/codec.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import { tokenAt } from "../xml/access.ts";
import { hasOfficeNames, underOfficeNames } from "../xml/office-names.ts";
import { boundRound, joined, piecesOf, pieceTokens, sharing, TextPiece, type Pieced } from "../xml/pieces.ts";
import { prologDoctype } from "../xml/prolog.ts";
import { tokenizeSteps, tokenizeXml, type XmlTokens } from "../xml/tokenize.ts";
import { declaresOtherwise, namedOtherwise, underWordNames } from "./word-names.ts";

export interface XmlPart {
  readonly text: string;
  readonly encoding: XmlEncoding;
  readonly tokens: XmlTokens;
}
export type XmlRead =
  | { readonly ok: true; readonly xml: XmlPart }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** Thrown by LazyXml.tokens for a part that is not well formed. partXml returns the refusal instead. */
class PartNotWellFormed extends Error {
  readonly refusal: PackageRefusal;
  constructor(refusal: PackageRefusal) {
    super(`${refusal.reason}: ${refusal.detail}`);
    this.refusal = refusal;
  }
}

/** A declared encoding that not every character can be written in. */
const NARROW = /^[^>]*\bencoding\s*=\s*["'](?!utf)/iu;

export class LazyXml implements XmlPart {
  readonly name: PartName;
  readonly encoding: XmlEncoding;
  #text: string | null;
  /** The text in pieces (pieces.ts); undefined where nobody has asked yet. */
  #pieced: Pieced | null | undefined;
  /** The part an edit made this one of, whose pieces it shares. */
  #before: LazyXml | null = null;
  #round: LazyXml | null = null;
  #read: XmlRead | null = null;
  #office: LazyXml | null = null;
  #madeOf: LazyXml["madeOf"] = null;

  constructor(name: PartName, text: string | Pieced, encoding: XmlEncoding) {
    this.name = name;
    this.#text = typeof text === "string" ? text : null;
    this.#pieced = typeof text === "string" ? undefined : text;
    this.encoding = encoding;
  }

  get text(): string {
    return (this.#text ??= this.#pieced == null ? "" : joined(this.#pieced));
  }

  /** Whether its pieces were asked for, and it has some. */
  get isPieced(): boolean {
    return this.#pieced != null;
  }

  /** The text of a worksheet in pieces, those of the part it was made of where they are the same; null for no such part. */
  get pieced(): Pieced | null {
    if (this.#pieced === undefined) {
      const [own, was] = [piecesOf(this.text), this.#before?.pieced ?? null];
      this.#pieced = own === null || was === null ? own : sharing(own, was);
      this.#before = null;
    }
    return this.#pieced;
  }

  /** The text without its pieces, a part of its own: the same one while the text round the pieces is the same. */
  get round(): LazyXml {
    const p = this.pieced;
    return (this.#round ??= p === null ? this : new LazyXml(this.name, p.head + p.tail, this.encoding));
  }

  /** The pieces by the part's tokens, which know better than its look. */
  inOnePiece(pieced: Pieced): void {
    this.#pieced = pieced;
    this.#round = null;
  }

  /** The part with other pieces, each new one whole items; null where one is not, or the text round them is not well formed. */
  withPieces(pieced: Pieced, meter: WorkMeter): LazyXml | null {
    const was = this.pieced;
    if (was === null || NARROW.test(pieced.head.slice(0, 200))) return null;
    const made = new LazyXml(this.name, pieced, this.encoding);
    if (pieced.head === was.head && pieced.tail === was.tail) made.#round = this.round;
    const round = made.round.tokenize(meter);
    if (!round.ok) return null;
    const { tokens } = round.xml;
    const bound = boundRound(tokens, tokenAt(tokens, pieced.head.length - 1));
    const had = new Set(was.pieces);
    for (const p of pieced.pieces) {
      if (had.has(p)) continue;
      // What was put into a piece is looked at, and not the rest of it again.
      for (const text of p.put ?? [p.text]) {
        meter.units += text.length;
        if (!text.isWellFormed() || pieceTokens(new TextPiece(text), bound) === null) return null;
      }
    }
    return made;
  }

  /** The tokens of one of its pieces, whose rows stand in no other element of them. */
  pieceTokens(p: TextPiece): XmlTokens {
    const round = this.round.tokens;
    const read = pieceTokens(p, boundRound(round, tokenAt(round, (this.pieced?.head.length ?? 1) - 1)));
    if (read === null) throw new Error(`${this.name}: a piece of its rows is not well formed`);
    return read;
  }

  /** The part whose text an edit gave whole, which shares the pieces that are the same with this one. */
  before(now: LazyXml): LazyXml {
    if (now.#pieced === undefined && this.#pieced != null) now.#before = this;
    return now;
  }

  get tokenized(): boolean {
    return this.#read !== null;
  }

  /** What tokenizing it gave, where it was done; another call may have done it between two steps of this one. */
  private get made(): XmlRead | null {
    return this.#read;
  }

  /** Tokenizes the part once, charging meter; later calls return the same result at no cost. */
  tokenize(meter: WorkMeter): XmlRead {
    return this.#read ?? atOnce(this.tokenizeSteps(meter));
  }

  *tokenizeSteps(meter: WorkMeter): Steps<XmlRead> {
    if (this.#read !== null) return this.#read;
    const t = yield* tokenizeSteps(this.text, meter);
    const made = this.made;
    if (made !== null) return made;
    if (t.ok) {
      const tokens = t.tokens;
      this.#read = { ok: true, xml: { text: this.text, encoding: this.encoding, tokens } };
    } else
      this.#read = {
        ok: false,
        refusal: { reason: t.fault.reason, detail: `${this.name}: ${t.fault.detail}` },
      };
    return this.#read;
  }

  /**
   * The part with `text` in place of its own, as its bytes would be read (readPart), tokenized only where the two differ;
   * null where all of it is to be read anew.
   */
  withText(text: string, meter: WorkMeter): LazyXml | null {
    if (text === this.text) return this;
    if (NARROW.test(this.text.slice(0, 200))) return null;
    const own = this.#read?.ok === true ? this.#read.xml.tokens : null;
    // A sheet is read by its pieces: those that it shares with this one are read already.
    if (own === null) return this.isPieced && text.isWellFormed() && !declaresOtherwise(text) ? this.before(new LazyXml(this.name, text, this.encoding)) : null;
    const again = tokenizeAgain(own, text);
    if (again === null || again.fresh.some((x) => !x.isWellFormed() || declaresOtherwise(x))) return null;
    madeFrom(again.tokens, own, again.copied);
    for (const x of again.fresh) meter.units += x.length;
    const made = new LazyXml(this.name, text, this.encoding);
    made.#read = { ok: true, xml: { text, encoding: this.encoding, tokens: again.tokens } };
    made.#madeOf = { was: new WeakRef(this), fresh: again.fresh, gone: again.gone };
    return this.before(made);
  }

  /** The part an edit made this one of, with the text of each stretch that is new here, and of each gone from there. */
  get madeOf(): { readonly was: WeakRef<LazyXml>; readonly fresh: readonly string[]; readonly gone: readonly string[] } | null {
    return this.#madeOf;
  }

  /** The part under Office's prefixes (office-names.ts): itself where it has them, or is not well formed. */
  inOfficeNames(meter: WorkMeter): LazyXml {
    if (this.#office !== null) return this.#office;
    const read = hasOfficeNames(this.text) ? null : this.tokenize(meter);
    if (read?.ok === true) {
      this.#office = new LazyXml(this.name, underOfficeNames(read.xml.tokens), this.encoding);
      this.#office.#office = this.#office;
      return this.#office;
    }
    this.#office = this;
    return this;
  }

  /** A part that is not well formed throws here: code that may meet one calls partXml. */
  get tokens(): XmlTokens {
    const r = this.tokenize(workMeter());
    if (!r.ok) throw new PartNotWellFormed(r.refusal);
    return r.xml.tokens;
  }
}

export type LazyRead =
  | { readonly ok: true; readonly xml: LazyXml }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/** A Word part's text under Office's own prefixes (word-names.ts); one not well formed, or no Word part, as it is. */
function officeNamed(text: string, meter: WorkMeter): string {
  if (!namedOtherwise(text)) return text;
  const t = tokenizeXml(text, meter);
  return t.ok ? underWordNames(t.tokens) : text;
}

/** Decodes the part and scans its prolog. Bytes that are not their encoding, or a DTD, refuse it now. */
export function decodePart(name: PartName, bytes: Uint8Array, meter: WorkMeter): LazyRead {
  const decoded = decodeXmlBytes(bytes, meter);
  if (!decoded.ok)
    return {
      ok: false,
      refusal: { reason: "xml_malformed", detail: `${name}: ${decoded.detail}` },
    };
  const doctype = prologDoctype(decoded.text, meter);
  if (doctype !== -1)
    return {
      ok: false,
      refusal: {
        reason: "doctype_present",
        detail: `${name}: a document type declaration at character ${doctype + 1}`,
      },
    };
  return { ok: true, xml: new LazyXml(name, officeNamed(decoded.text, meter), decoded.encoding) };
}

/** Decodes and tokenizes now: a part that the open or the edit itself must read. */
export function readPart(name: PartName, bytes: Uint8Array, meter: WorkMeter): LazyRead {
  const d = decodePart(name, bytes, meter);
  if (!d.ok) return d;
  const t = d.xml.tokenize(meter);
  return t.ok ? d : t;
}
