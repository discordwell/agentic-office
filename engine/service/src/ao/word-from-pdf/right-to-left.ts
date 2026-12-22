// A finished Word file's Hebrew and Arabic set to run right to left, as Word sets it: the paragraph (w:bidi), its runs
// but for the words of other letters among them (w:rtl, with the bold and italic of such text), and in a file mostly
// of such words the Normal style, the tables' columns (w:bidiVisual) and the sections, so that a paragraph typed next
// runs so too. The folder's lines have no word for a direction, so this is done to the parts the Word writer wrote,
// whose shape is the writer's own (markup.ts).
import { runsLeft } from "../../core/pdf/read/spaces.ts";
import { letterCounts } from "./bidi.ts";
import { leftward } from "./direction.ts";
import { AFTER_BIDI, AFTER_RTL, AFTER_SECTION_BIDI, inProperties, placed } from "./markup.ts";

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

export const textOf = (xml: string): string => [...xml.matchAll(TEXT)].flatMap((m) => charsIn(m[1] ?? "").map(charOf)).join("");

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
const withBidi = (p: string, bidi: string, mark: boolean): string =>
  inProperties(p, (own) => {
    const inner = placed(own, bidi, AFTER_BIDI);
    if (!mark) return inner;
    const rPr = /<w:rPr>([\s\S]*?)<\/w:rPr>/u.exec(inner);
    const set = `<w:rPr>${ofLeft(rPr?.[1] ?? "")}</w:rPr>`;
    return rPr === null ? placed(inner, set, /<w:(?:sectPr|pPrChange)\b/u) : inner.replace(rPr[0], () => set);
  });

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

/**
 * A story part's paragraphs, tables and sections. `stops`: a header's or a footer's, whose lines keep the direction
 * their tab stops are measured in, as a table's cells keep their column's side.
 */
export function storySet(xml: string, most: boolean, stops = false): string {
  let depth = stops ? 1 : 0;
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
export function stylesSet(xml: string, most: boolean, hebrew: boolean): string {
  const both = xml.replace(/<w:rPr>([\s\S]*?)<\/w:rPr>/gu, (_, inner: string) => `<w:rPr>${bothScripts(inner)}</w:rPr>`);
  const language = hebrew ? both.replace(/(<w:lang [^>]*w:bidi=")ar-SA"/u, '$1he-IL"') : both;
  if (!most) return language;
  return language.replace(/<w:style [^>]*w:default="1"[^>]*w:styleId="Normal">[\s\S]*?<\/w:style>/u, (style) => {
    const paragraph = inElement(style, "pPr", "<w:bidi/>", AFTER_BIDI, /<w:rPr>|<\/w:style>/u);
    return inElement(paragraph, "rPr", "<w:rtl/>", AFTER_RTL, /<\/w:style>/u);
  });
}
