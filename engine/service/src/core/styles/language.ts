// The document's language: the w:val of the w:lang its default run properties carry (styles.xml's w:docDefaults), as
// Word's Set Proofing Language for the whole document sets it. A style or a run whose w:lang carries the same value
// carries a copy of the default, which a change of the language changes too; one in another language keeps it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, relationshipsOf } from "../opc/index.ts";
import { RPR_ORDER } from "../revisions/write/format.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
  prefixOf,
  tagName,
  TOKEN,
  type XmlSplice,
} from "../xml/index.ts";
import { attr, child, children, nameElements, type Named } from "../wml/names.ts";
import { related } from "../wml/stories.ts";

/** The styles part, or null when the package has none. */
export const stylesPart = (doc: OpenDocument): PartName | null =>
  related(relationshipsOf(doc, mainDocumentPart(doc)), "styles");

/** w:docDefaults' w:rPr, or -1. */
function defaultRunProps(n: Named): number {
  const defaults = child(n, n.t.root, "w:docDefaults");
  const rPrDefault = defaults < 0 ? -1 : child(n, defaults, "w:rPrDefault");
  return rPrDefault < 0 ? -1 : child(n, rPrDefault, "w:rPr");
}

/**
 * The document's language: its default's w:val, "" when it names none (Word then proofs in the reader's own
 * language), undefined when the styles part does not read as XML.
 */
export function documentLanguage(doc: OpenDocument): string | undefined {
  const part = stylesPart(doc);
  if (part === null) return "";
  const xml = packagePart(doc, part)?.xml ?? null;
  if (xml === null) return undefined;
  const n = nameElements(xml.tokens);
  const rPr = defaultRunProps(n);
  const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
  return lang < 0 ? "" : (attr(n, lang, "w", "val") ?? "");
}

/** A w:lang element's w:val set to `to`: the value replaced in place, or the attribute added. */
export function langValSplice(n: Named, lang: number, to: string): XmlSplice {
  const val = attributesOf(n.t, lang).find((a) => /(?:^|:)val$/u.test(a.name));
  if (val !== undefined)
    return { from: val.valueStart, to: val.valueEnd, text: escapeAttribute(to) };
  const at = n.t.nameEnd[lang] ?? 0;
  return { from: at, to: at, text: ` ${prefixed(n, lang, "val")}="${escapeAttribute(to)}"` };
}

/** The value a w:lang carries, by its w:val. */
const valOf = (n: Named, lang: number): string => attr(n, lang, "w", "val") ?? "";

/** A name under the prefix of the element `el`. */
function prefixed(n: Named, el: number, local: string): string {
  const prefix = prefixOf(tagName(n.t, el));
  return prefix === "" ? local : `${prefix}:${local}`;
}

/** Where a new child named `name` goes in the run properties `rPr`, by RPR_ORDER: before the first one after it. */
function placeIn(n: Named, rPr: number, name: string): number {
  const rank = RPR_ORDER.indexOf(name);
  const later = children(n, rPr).find((c) => RPR_ORDER.indexOf(n.name[c] ?? "") > rank);
  return later === undefined ? (n.t.start[n.t.pair[rPr] ?? rPr] ?? 0) : (n.t.start[later] ?? 0);
}

/** The splice that gives the default run properties w:lang `to`, made where the part lacks it. */
function defaultSplice(n: Named, to: string): XmlSplice {
  const q = (local: string): string => prefixed(n, n.t.root, local);
  const lang = `<${q("lang")} ${q("val")}="${escapeAttribute(to)}"/>`;
  const rPr = defaultRunProps(n);
  if (rPr >= 0) {
    const el = child(n, rPr, "w:lang");
    if (el >= 0) return langValSplice(n, el, to);
    if (n.t.kind[rPr] === TOKEN.empty)
      return { ...elementRange(n.t, rPr), text: `<${q("rPr")}>${lang}</${q("rPr")}>` };
    const at = placeIn(n, rPr, "w:lang");
    return { from: at, to: at, text: lang };
  }
  const defaults = child(n, n.t.root, "w:docDefaults");
  const rPrDefault = defaults < 0 ? -1 : child(n, defaults, "w:rPrDefault");
  const props = `<${q("rPr")}>${lang}</${q("rPr")}>`;
  if (rPrDefault >= 0 && n.t.kind[rPrDefault] === TOKEN.start) {
    const at = n.t.start[n.t.pair[rPrDefault] ?? rPrDefault] ?? 0;
    return { from: at, to: at, text: props };
  }
  const whole = `<${q("rPrDefault")}>${props}</${q("rPrDefault")}>`;
  if (rPrDefault >= 0) return { ...elementRange(n.t, rPrDefault), text: whole };
  if (defaults >= 0 && n.t.kind[defaults] === TOKEN.start) {
    // w:rPrDefault is w:docDefaults' first child: right after its start tag.
    const at = n.t.start[defaults + 1] ?? 0;
    return { from: at, to: at, text: whole };
  }
  const block = `<${q("docDefaults")}>${whole}</${q("docDefaults")}>`;
  if (defaults >= 0) return { ...elementRange(n.t, defaults), text: block };
  // w:docDefaults is the styles part's first child.
  const first = children(n, n.t.root)[0];
  const at =
    first === undefined ? (n.t.start[n.t.pair[n.t.root] ?? 0] ?? 0) : (n.t.start[first] ?? 0);
  return { from: at, to: at, text: block };
}

/**
 * The splices of the styles part that change the document's language from `from` to `to`: the default's, and each
 * style's w:lang whose w:val is `from`. `skip`: styles whose run properties another write of the batch replaces.
 */
export function languageSplices(
  n: Named,
  from: string,
  to: string,
  skip: ReadonlySet<string>,
): XmlSplice[] | string {
  const out = [defaultSplice(n, to)];
  if (from === "") return out;
  for (const style of children(n, n.t.root)) {
    if (n.name[style] !== "w:style") continue;
    const rPr = child(n, style, "w:rPr");
    const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
    if (lang < 0 || valOf(n, lang) !== from) continue;
    const id = attr(n, style, "w", "styleId") ?? "";
    if (skip.has(id)) return `style ${id}'s look and the language changed in one batch`;
    out.push(langValSplice(n, lang, to));
  }
  return out;
}
