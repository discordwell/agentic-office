// An XML part read at open: decoded and its prolog scanned then, tokenized on first use, so that opening a
// workbook of 40 sheets does not tokenize the sheets no read or write touches.
import type { PackageRefusal } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { madeFrom, tokenizeAgain } from "../xml/again.ts";
import { decodeXmlBytes, type XmlEncoding } from "../xml/codec.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import { hasOfficeNames, underOfficeNames } from "../xml/office-names.ts";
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
  readonly text: string;
  readonly encoding: XmlEncoding;
  #read: XmlRead | null = null;
  #office: LazyXml | null = null;
  #madeOf: LazyXml["madeOf"] = null;

  constructor(name: PartName, text: string, encoding: XmlEncoding) {
    this.name = name;
    this.text = text;
    this.encoding = encoding;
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
    const own = this.#read?.ok === true ? this.#read.xml.tokens : null;
    if (own === null || NARROW.test(this.text.slice(0, 200))) return null;
    const again = tokenizeAgain(own, text);
    if (again === null || again.fresh.some((x) => !x.isWellFormed() || declaresOtherwise(x))) return null;
    madeFrom(again.tokens, own, again.copied);
    for (const x of again.fresh) meter.units += x.length;
    const made = new LazyXml(this.name, text, this.encoding);
    made.#read = { ok: true, xml: { text, encoding: this.encoding, tokens: again.tokens } };
    made.#madeOf = { was: new WeakRef(this), fresh: again.fresh, gone: again.gone };
    return made;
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
