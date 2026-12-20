// The document's languages: the w:lang its default run properties carry (styles.xml's w:docDefaults), as Word's Set
// Proofing Language for the whole document sets it. Word keeps three apart: w:val for Latin text, w:eastAsia for
// Chinese, Japanese and Korean, w:bidi for complex scripts (Arabic, Hebrew, Thai, the Indic scripts); a tag goes in
// the slot of its kind. A style or a run whose w:lang carries the default's value in a slot carries a copy of it,
// which a change of that slot changes too; one in another language keeps it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, relationshipsOf } from "../opc/index.ts";
import { RPR_ORDER } from "../revisions/write/format.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
  prefixOf,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
} from "../xml/index.ts";
import { attr, child, children, nameElements, type Named } from "../wml/names.ts";
import { related } from "../wml/stories.ts";

/** w:lang's slots: Latin text, East Asian text, complex-script text, in the order Word writes them. */
export const LANGUAGE_SLOTS = ["val", "eastAsia", "bidi"] as const;
export type LanguageSlot = (typeof LANGUAGE_SLOTS)[number];
export type Languages = Readonly<Record<LanguageSlot, string>>;
/** A slot's change, from "" when the default names none. */
export interface LanguageChange {
  readonly slot: LanguageSlot;
  readonly from: string;
  readonly to: string;
}

const EAST_ASIAN = new Set(["zh", "ja", "ko", "yue"]);
const COMPLEX = new Set(
  "ar he iw fa ur yi ps sd ug dv syr prs ckb th lo km my bo hi bn pa gu or ta te kn ml mr sa kok ne si as".split(
    " ",
  ),
);
const EAST_SCRIPTS = new Set(["hans", "hant", "hani", "jpan", "kore", "hira", "kana", "hang"]);
const COMPLEX_SCRIPTS = new Set(
  "arab hebr syrc thaa thai laoo khmr mymr tibt deva beng guru gujr orya taml telu knda mlym sinh".split(
    " ",
  ),
);

/** The slot Word keeps a language tag in: by its script subtag where it names one, else by its language. */
export function languageSlot(tag: string): LanguageSlot {
  const [lang = "", ...rest] = tag.toLowerCase().split("-");
  const script = rest.find((s) => s.length === 4 && /^[a-z]{4}$/u.test(s));
  if (script !== undefined && script !== "latn" && script !== "cyrl")
    return EAST_SCRIPTS.has(script) ? "eastAsia" : COMPLEX_SCRIPTS.has(script) ? "bidi" : "val";
  if (script !== undefined) return "val";
  return EAST_ASIAN.has(lang) ? "eastAsia" : COMPLEX.has(lang) ? "bidi" : "val";
}

/** Text of a slot's scripts, whose language the slot sets: none for Latin, which every other text falls to. */
export const SLOT_TEXT: Readonly<Record<Exclude<LanguageSlot, "val">, RegExp>> = {
  eastAsia:
    /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Bopomofo}]/u,
  bidi: /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}\p{Script=Tibetan}\p{Script=Devanagari}\p{Script=Bengali}\p{Script=Gurmukhi}\p{Script=Gujarati}\p{Script=Oriya}\p{Script=Tamil}\p{Script=Telugu}\p{Script=Kannada}\p{Script=Malayalam}\p{Script=Sinhala}]/u,
};

/** "en-GB, ja-JP" read as each tag's slot; the problem when two tags are of one kind. */
export function slotsOf(list: string): Map<LanguageSlot, string> | string {
  const out = new Map<LanguageSlot, string>();
  for (const tag of list.split(",").map((t) => t.trim())) {
    const slot = languageSlot(tag);
    const had = out.get(slot);
    if (had !== undefined) return `${had} and ${tag} are languages of one kind`;
    out.set(slot, tag);
  }
  return out;
}

/** The styles part, or null when the package has none. */
export const stylesPart = (doc: OpenDocument): PartName | null =>
  related(relationshipsOf(doc, mainDocumentPart(doc)), "styles");

/** w:docDefaults' w:rPr, or -1. */
function defaultRunProps(n: Named): number {
  const defaults = child(n, n.t.root, "w:docDefaults");
  const rPrDefault = defaults < 0 ? -1 : child(n, defaults, "w:rPrDefault");
  return rPrDefault < 0 ? -1 : child(n, rPrDefault, "w:rPr");
}

/** A w:lang's slots, "" where it names none. */
const slotsIn = (n: Named, lang: number): Languages => ({
  val: attr(n, lang, "w", "val") ?? "",
  eastAsia: attr(n, lang, "w", "eastAsia") ?? "",
  bidi: attr(n, lang, "w", "bidi") ?? "",
});

const NONE: Languages = { val: "", eastAsia: "", bidi: "" };

/**
 * The document's languages: its default's slots, each "" when it names none (Word then proofs that text in the
 * reader's own language); undefined when the styles part does not read as XML.
 */
export function documentLanguages(doc: OpenDocument): Languages | undefined {
  const part = stylesPart(doc);
  if (part === null) return NONE;
  const xml = packagePart(doc, part)?.xml ?? null;
  if (xml === null) return undefined;
  const n = nameElements(xml.tokens);
  const rPr = defaultRunProps(n);
  const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
  return lang < 0 ? NONE : slotsIn(n, lang);
}

/** A name under the prefix of the element `el`. */
function prefixed(n: Named, el: number, local: string): string {
  const prefix = prefixOf(tagName(n.t, el));
  return prefix === "" ? local : `${prefix}:${local}`;
}

/** The splices that give the w:lang `lang` these slots: each value replaced in place, or the attribute added. */
export function langSplices(
  n: Named,
  lang: number,
  set: ReadonlyMap<LanguageSlot, string>,
): XmlSplice[] {
  const out: XmlSplice[] = [];
  let added = "";
  for (const [slot, to] of set) {
    const a = attributesOf(n.t, lang).find((x) => x.name === slot || x.name.endsWith(`:${slot}`));
    if (a !== undefined)
      out.push({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(to) });
    else added += ` ${prefixed(n, lang, slot)}="${escapeAttribute(to)}"`;
  }
  const at = n.t.nameEnd[lang] ?? 0;
  return added === "" ? out : [...out, { from: at, to: at, text: added }];
}

/**
 * The w:lang `lang` as it reads with these slots set and the `drop` slots taken out; "" when no slot is left, as a
 * style or a run then follows the language above it.
 */
export function relabelled(
  n: Named,
  lang: number,
  set: ReadonlyMap<LanguageSlot, string>,
  drop: ReadonlySet<LanguageSlot> = new Set(),
): string {
  const range = elementRange(n.t, lang);
  const src = n.t.source;
  const left = LANGUAGE_SLOTS.some(
    (s) => !drop.has(s) && (set.has(s) || attr(n, lang, "w", s) !== undefined),
  );
  if (!left) return "";
  const gone = attributesOf(n.t, lang).flatMap((a) => {
    const slot = LANGUAGE_SLOTS.find((s) => a.name === s || a.name.endsWith(`:${s}`));
    if (slot === undefined || !drop.has(slot)) return [];
    let from = src.lastIndexOf(a.name, a.valueStart);
    while (from > range.from && /\s/u.test(src.charAt(from - 1))) from--;
    return [{ from, to: a.valueEnd + 1, text: "" }];
  });
  const splices = [...langSplices(n, lang, set), ...gone].map((sp) => ({
    ...sp,
    from: sp.from - range.from,
    to: sp.to - range.from,
  }));
  return spliceXml(src.slice(range.from, range.to), splices);
}

/** Each style's own w:lang in the styles part `n`, by its id. */
export function styleLangs(n: Named): { readonly id: string; readonly lang: number }[] {
  return children(n, n.t.root).flatMap((style) => {
    if (n.name[style] !== "w:style") return [];
    const rPr = child(n, style, "w:rPr");
    const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
    return lang < 0 ? [] : [{ id: attr(n, style, "w", "styleId") ?? "", lang }];
  });
}

/** A w:lang's slots of `slots` that name another language than the default's in that slot, with their tags. */
export function otherSlots(
  n: Named,
  lang: number,
  slots: readonly LanguageSlot[],
  defaults: Languages,
): Map<LanguageSlot, string> {
  const out = new Map<LanguageSlot, string>();
  for (const s of slots) {
    const tag = attr(n, lang, "w", s) ?? "";
    if (tag !== "" && tag !== defaults[s]) out.set(s, tag);
  }
  return out;
}

/**
 * Languages taken off styles or runs (SetProperties.unmark): each tag a slot of `slots` holds where it is not the
 * default's (`defaults`) in that slot.
 */
export interface Unmark {
  readonly slots: readonly LanguageSlot[];
  readonly defaults: Languages;
  readonly styles: ReadonlySet<string>;
  readonly runs: ReadonlySet<string>;
}

/** The slots of a w:lang that hold a language of `tags`, which `unmark` takes off. */
export function droppedSlots(
  n: Named,
  lang: number,
  unmark: Unmark | undefined,
  tags: ReadonlySet<string> | undefined,
): Set<LanguageSlot> {
  if (unmark === undefined || tags === undefined || tags.size === 0) return new Set();
  const other = otherSlots(n, lang, unmark.slots, unmark.defaults);
  return new Set([...other].filter(([, tag]) => tags.has(tag)).map(([slot]) => slot));
}

/** The slots a w:lang that carried the old values takes: each change whose `from` it holds in its slot. */
export function carried(
  n: Named,
  lang: number,
  changes: readonly LanguageChange[],
): Map<LanguageSlot, string> {
  const now = slotsIn(n, lang);
  return new Map(
    changes.filter((c) => c.from !== "" && now[c.slot] === c.from).map((c) => [c.slot, c.to]),
  );
}

/** Where a new child named `name` goes in the run properties `rPr`, by RPR_ORDER: before the first one after it. */
function placeIn(n: Named, rPr: number, name: string): number {
  const rank = RPR_ORDER.indexOf(name);
  const later = children(n, rPr).find((c) => RPR_ORDER.indexOf(n.name[c] ?? "") > rank);
  return later === undefined ? (n.t.start[n.t.pair[rPr] ?? rPr] ?? 0) : (n.t.start[later] ?? 0);
}

/** The splices that give the default run properties these slots, made where the part lacks them. */
function defaultSplices(n: Named, set: ReadonlyMap<LanguageSlot, string>): XmlSplice[] {
  const q = (local: string): string => prefixed(n, n.t.root, local);
  const attrs = LANGUAGE_SLOTS.flatMap((s) => {
    const to = set.get(s);
    return to === undefined ? [] : [` ${q(s)}="${escapeAttribute(to)}"`];
  });
  const lang = `<${q("lang")}${attrs.join("")}/>`;
  const rPr = defaultRunProps(n);
  if (rPr >= 0) {
    const el = child(n, rPr, "w:lang");
    if (el >= 0) return langSplices(n, el, set);
    if (n.t.kind[rPr] === TOKEN.empty)
      return [{ ...elementRange(n.t, rPr), text: `<${q("rPr")}>${lang}</${q("rPr")}>` }];
    const at = placeIn(n, rPr, "w:lang");
    return [{ from: at, to: at, text: lang }];
  }
  const defaults = child(n, n.t.root, "w:docDefaults");
  const rPrDefault = defaults < 0 ? -1 : child(n, defaults, "w:rPrDefault");
  const props = `<${q("rPr")}>${lang}</${q("rPr")}>`;
  if (rPrDefault >= 0 && n.t.kind[rPrDefault] === TOKEN.start) {
    const at = n.t.start[n.t.pair[rPrDefault] ?? rPrDefault] ?? 0;
    return [{ from: at, to: at, text: props }];
  }
  const whole = `<${q("rPrDefault")}>${props}</${q("rPrDefault")}>`;
  if (rPrDefault >= 0) return [{ ...elementRange(n.t, rPrDefault), text: whole }];
  if (defaults >= 0 && n.t.kind[defaults] === TOKEN.start) {
    // w:rPrDefault is w:docDefaults' first child: right after its start tag.
    const at = n.t.start[defaults + 1] ?? 0;
    return [{ from: at, to: at, text: whole }];
  }
  const block = `<${q("docDefaults")}>${whole}</${q("docDefaults")}>`;
  if (defaults >= 0) return [{ ...elementRange(n.t, defaults), text: block }];
  // w:docDefaults is the styles part's first child.
  const first = children(n, n.t.root)[0];
  const at =
    first === undefined ? (n.t.start[n.t.pair[n.t.root] ?? 0] ?? 0) : (n.t.start[first] ?? 0);
  return [{ from: at, to: at, text: block }];
}

/** A style's w:lang relabelled, its w:rPr going with it where nothing else is left in it. */
function unlabelled(
  n: Named,
  lang: number,
  set: ReadonlyMap<LanguageSlot, string>,
  drop: ReadonlySet<LanguageSlot>,
): XmlSplice {
  const text = relabelled(n, lang, set, drop);
  const rPr = n.t.parent[lang] ?? -1;
  const alone = text === "" && rPr >= 0 && children(n, rPr).length === 1;
  return { ...elementRange(n.t, alone ? rPr : lang), text };
}

/**
 * The splices of the styles part that make these changes: the default's, each style's w:lang that carried an old
 * value in its slot, and each that holds a language `unmark` takes off styles. `skip`: styles whose run properties
 * another write of the batch replaces.
 */
export function languageSplices(
  n: Named,
  changes: readonly LanguageChange[],
  skip: ReadonlySet<string>,
  unmark?: Unmark,
): XmlSplice[] | string {
  const named = new Map(changes.map((c) => [c.slot, c.to]));
  const out = named.size === 0 ? [] : defaultSplices(n, named);
  for (const { id, lang } of styleLangs(n)) {
    const set = carried(n, lang, changes);
    const drop = droppedSlots(n, lang, unmark, unmark?.styles);
    if (set.size === 0 && drop.size === 0) continue;
    if (skip.has(id)) return `style ${id}'s look and the language changed in one batch`;
    if (drop.size === 0) out.push(...langSplices(n, lang, set));
    else out.push(unlabelled(n, lang, set, drop));
  }
  return out;
}
