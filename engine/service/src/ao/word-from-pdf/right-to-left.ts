// A finished Word file's Hebrew and Arabic set to run right to left, as Word sets it: the paragraph (w:bidi), its runs
// but for the words of other letters among them (w:rtl, with the bold and italic of such text), and in a file mostly
// of such words the Normal style, the tables' columns (w:bidiVisual) and the sections, so that a paragraph typed next
// runs so too. The folder's lines have no word for a direction, so this is done to the parts the Word writer wrote,
// whose shape is the writer's own: one w: prefix, a text's runs directly in its paragraph.
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, packageParts, partXml, replaceParts, savePackage } from "../../core/opc/index.ts";
import { runsLeft } from "../../core/pdf/read/lines.ts";
import { letterCounts } from "./bidi.ts";
import { leftward } from "./direction.ts";

/** What stands after w:bidi in a paragraph's properties, after w:rtl in a run's, after w:bidi in a section's. */
const AFTER_BIDI = /<w:(?:adjustRightInd|snapToGrid|spacing|ind|contextualSpacing|mirrorIndents|suppressOverlap|jc|textDirection|textAlignment|textboxTightWrap|outlineLvl|divId|cnfStyle|rPr|sectPr|pPrChange)\b/u;
const AFTER_RTL = /<w:(?:cs|em|lang|eastAsianLayout|specVanish|oMath|rPrChange)\b/u;
const AFTER_SECTION_BIDI = /<w:(?:rtlGutter|docGrid|printerSettings|sectPrChange)\b/u;

/** `xml` put into an element's content before the first of what the schema has after it. */
function placed(content: string, xml: string, after: RegExp): string {
  const at = after.exec(content)?.index ?? content.length;
  return `${content.slice(0, at)}${xml}${content.slice(at)}`;
}

/** Run properties with the bold and italic of letters that run left beside those of others. */
const bothScripts = (rPr: string): string =>
  rPr.replace(/<w:(b|i)( w:val="[^"]*")?\/>(?!<w:\1Cs\b)/gu, (all, el: string, val: string | undefined) => `${all}<w:${el}Cs${val ?? ""}/>`);

const ofLeft = (rPr: string): string => placed(bothScripts(rPr), "<w:rtl/>", AFTER_RTL);

/** Which of a paragraph's characters are set to run left: all but other words, or only the words that do. */
function setLeft(text: string, whole: boolean): boolean[] {
  const out = [...text].map(() => whole);
  const chars = [...text];
  const starts = (ch: string): boolean => /\p{L}/u.test(ch) && runsLeft(ch) !== whole;
  const not = (ch: string): boolean => /\p{L}/u.test(ch) && runsLeft(ch) === whole;
  for (let k = 0; k < chars.length; k++) {
    if (!starts(chars[k] ?? "")) continue;
    let end = k;
    for (let j = k; j < chars.length && !not(chars[j] ?? ""); j++)
      if (starts(chars[j] ?? "") || (whole && /\p{Nd}/u.test(chars[j] ?? ""))) end = j;
    out.fill(!whole, k, end + 1);
    k = end;
  }
  return out;
}

const RUN = /<w:r>(?:<w:rPr>([\s\S]*?)<\/w:rPr>)?([\s\S]*?)<\/w:r>/gu;
const TEXT = /<w:t(?: [^>]*)?>([^<]*)<\/w:t>/gu;
const charOf = (raw: string): string => (raw.length > 1 && raw.startsWith("&") ? "&" : raw);
/** The characters of a part's text, an entity counted as one. */
const charsIn = (text: string): string[] => text.match(/&[^;]+;|[\ud800-\udbff][\udc00-\udfff]|[\s\S]/gu) ?? [];

const textOf = (xml: string): string => [...xml.matchAll(TEXT)].flatMap((m) => charsIn(m[1] ?? "").map(charOf)).join("");

/** A paragraph's runs, each cut where its words change direction; `other`: what a run of other words says of its own. */
function runsSet(p: string, whole: boolean, other: string): string {
  const flags = setLeft(textOf(p), whole);
  let at = 0;
  return p.replace(RUN, (_, rPr: string | undefined, content: string) => {
    const pieces: { xml: string; left: boolean }[] = [];
    const put = (xml: string, left: boolean): void => {
      const last = pieces.at(-1);
      if (last?.left === left) last.xml += xml;
      else pieces.push({ xml, left });
    };
    for (const part of content.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>|<[^>]+>|[^<]+/gu) ?? []) {
      const text = new RegExp(TEXT.source, "u").exec(part);
      if (text === null) {
        put(part, pieces.at(-1)?.left ?? flags[at] ?? whole);
        continue;
      }
      let words = "";
      const chars = charsIn(text[1] ?? "");
      chars.forEach((ch, k) => {
        words += ch;
        const left = flags[at + k] ?? whole;
        if (k + 1 < chars.length && (flags[at + k + 1] ?? whole) === left) return;
        put(`<w:t xml:space="preserve">${words}</w:t>`, left);
        words = "";
      });
      at += chars.length;
    }
    return pieces
      .map(({ xml, left }) => {
        const props = left ? ofLeft(rPr ?? "") : placed(rPr ?? "", other, AFTER_RTL);
        return `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}${xml}</w:r>`;
      })
      .join("");
  });
}

/** A paragraph with `bidi` in its properties, and its mark set to run left where it does. */
function withBidi(p: string, bidi: string, mark: boolean): string {
  const m = /^(<w:p(?: [^>]*)?>)(?:<w:pPr>([\s\S]*?)<\/w:pPr>)?/u.exec(p);
  if (m === null) return p;
  let inner = placed(m[2] ?? "", bidi, AFTER_BIDI);
  if (mark) {
    const own = /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(inner);
    const set = `<w:rPr>${ofLeft(own?.[1] ?? "")}</w:rPr>`;
    inner = own === null ? placed(inner, set, /<w:(?:sectPr|pPrChange)\b/u) : inner.replace(own[0], () => set);
  }
  return `${m[1]}${inner === "" ? "" : `<w:pPr>${inner}</w:pPr>`}${p.slice(m[0].length)}`;
}

/** One paragraph, in a table's cell or not, of a file mostly of words that run left (`most`) or not. */
function paragraphSet(p: string, cell: boolean, most: boolean): string {
  const text = textOf(p);
  const whole = leftward(text, most) && /\S/u.test(text);
  const own = letterCounts(text);
  const runs = own.left > 0 || most ? runsSet(p, whole, most ? '<w:rtl w:val="0"/>' : "") : p;
  if (most) return whole || cell || own.right === 0 ? withBidi(runs, "", whole) : withBidi(runs, '<w:bidi w:val="0"/>', false);
  if (!whole) return runs;
  if (!cell) return withBidi(runs, "<w:bidi/>", true);
  // Word turns left and right over in such a paragraph: a cell that stands right does so by its direction.
  const right = /<w:jc w:val="(?:right|end)"\/>/u;
  if (right.test(p)) return withBidi(runs.replace(right, ""), "<w:bidi/>", true);
  return /<w:jc w:val="center"\/>/u.test(p) ? withBidi(runs, "<w:bidi/>", true) : runs;
}

/** A story part's paragraphs, tables and sections. */
function storySet(xml: string, most: boolean): string {
  let depth = 0;
  const out = xml.replace(/<w:tbl>|<\/w:tbl>|<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu, (part) => {
    if (part === "<w:tbl>") depth++;
    else if (part === "</w:tbl>") depth--;
    else return paragraphSet(part, depth > 0, most);
    return part;
  });
  if (!most) return out;
  return out
    .replace(/<w:tblPr>(<w:tblStyle [^>]*\/>)?/gu, (all) => `${all}<w:bidiVisual/>`)
    .replace(/(<w:sectPr(?: [^>]*)?>)([\s\S]*?)(<\/w:sectPr>)/gu, (_, open: string, inner: string, close: string) => `${open}${placed(inner, "<w:bidi/>", AFTER_SECTION_BIDI)}${close}`);
}

/** `xml` put into a style's properties of that name, or into new ones before what the schema has after them. */
function inElement(style: string, name: string, xml: string, after: RegExp, next: RegExp): string {
  const own = new RegExp(`<w:${name}>([\\s\\S]*?)</w:${name}>`, "u").exec(style);
  if (own === null) return placed(style, `<w:${name}>${xml}</w:${name}>`, next);
  return style.replace(own[0], () => `<w:${name}>${placed(own[1] ?? "", xml, after)}</w:${name}>`);
}

/** The styles: bold and italic for both kinds of letters, the language checked, and Normal's direction. */
function stylesSet(xml: string, most: boolean, hebrew: boolean): string {
  const both = xml.replace(/<w:rPr>([\s\S]*?)<\/w:rPr>/gu, (_, inner: string) => `<w:rPr>${bothScripts(inner)}</w:rPr>`);
  const language = hebrew ? both.replace(/(<w:lang [^>]*w:bidi=")ar-SA"/u, '$1he-IL"') : both;
  if (!most) return language;
  return language.replace(/<w:style [^>]*w:default="1"[^>]*w:styleId="Normal">[\s\S]*?<\/w:style>/u, (style) => {
    const paragraph = inElement(style, "pPr", "<w:bidi/>", AFTER_BIDI, /<w:rPr>|<\/w:style>/u);
    return inElement(paragraph, "rPr", "<w:rtl/>", AFTER_RTL, /<\/w:style>/u);
  });
}

const STORY = /(?:^|\/)(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/u;

/**
 * A finished Word file with its Hebrew and Arabic set to run right to left; null where it has none. `most`: most of its words
 * run so, and its columns, margins and tabs were written from the right.
 */
export function setRightToLeft(bytes: Uint8Array, most: boolean): Uint8Array | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS);
  if (!opened.ok) return null;
  const parts = packageParts(opened.doc).flatMap((p) => {
    const read = p.xml === null ? undefined : partXml(opened.doc, p.name);
    return read?.ok === true ? [{ part: p.name, text: read.xml.text }] : [];
  });
  const main = parts.find((p) => p.part === mainDocumentPart(opened.doc));
  const words = parts.filter((p) => STORY.test(p.part)).map((p) => textOf(p.text)).join(" ");
  if (main === undefined || letterCounts(words).left === 0) return null;
  const hebrew = (words.match(/\p{Script=Hebrew}/gu) ?? []).length > (words.match(/\p{Script=Arabic}/gu) ?? []).length;
  const edits = parts.flatMap(({ part, text }) => {
    const next = STORY.test(part) ? storySet(text, most) : /\/styles\.xml$/u.test(part) ? stylesSet(text, most, hebrew) : text;
    return next === text ? [] : [{ part, text: next }];
  });
  const made = replaceParts(opened.doc, edits);
  return made.ok ? savePackage(made.doc) : null;
}
