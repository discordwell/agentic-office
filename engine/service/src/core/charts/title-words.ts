// A chart's or an axis' title given other words with its look kept: its size, weight, colour, face and slant stand on
// the words' run, its paragraph or, for a title the program words itself, in the title's c:txPr, and its place and fill
// beside them. Only the words change; what stood after the first run goes with the old words.
import { kid, kids } from "../sml/xml.ts";
import { elementRange, prefixOf, tagName, tokenText } from "../xml/access.ts";
import { escapeText } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { drawingMl } from "./colours.ts";
import { A, CHART } from "./read.ts";

/** The runs of `text`, a line break between two of its lines; `run` writes the words of one, escaped. */
export const lineRuns = (text: string, a: string, run: (words: string) => string): string => text.split(/\r\n?|\n/u).map((x) => run(escapeText(x))).join(`<${a}br/>`);

const slice = (t: XmlTokens, el: number | undefined): string => {
  if (el === undefined) return "";
  const r = elementRange(t, el);
  return t.source.slice(r.from, r.to);
};

/** The words of a rich text's first run set and all after them taken out; null where it has no run. */
function inFirstRun(t: XmlTokens, rich: number, text: string): XmlSplice[] | null {
  const paras = kids(t, rich, "p", A);
  const para = paras.find((p) => kid(t, p, "r", A) !== undefined);
  const run = para === undefined ? undefined : kid(t, para, "r", A);
  const words = run === undefined ? undefined : kid(t, run, "t", A);
  if (para === undefined || run === undefined || words === undefined) return null;
  const others = ["r", "br", "fld"].flatMap((name) => kids(t, para, name, A)).filter((k) => k !== run);
  const open = tokenText(t, words).replace(/\s*\/?>$/u, ">");
  const [whole, said] = [elementRange(t, run), elementRange(t, words)];
  const like = (line: string): string => `${t.source.slice(whole.from, said.from)}${open}${line}</${tagName(t, words)}>${t.source.slice(said.to, whole.to)}`;
  return [
    { ...whole, text: lineRuns(text, tagName(t, run).slice(0, -1), like) },
    ...[...others, ...paras.filter((p) => p !== para)].map((k) => ({ ...elementRange(t, k), text: "" })),
  ];
}

/** A c:tx of `text` in the look of a text body with no run of its own. */
function worded(t: XmlTokens, body: number, c: string, text: string): string {
  const { a, ns } = drawingMl(t, c);
  const para = kid(t, body, "p", A);
  const ppr = para === undefined ? undefined : kid(t, para, "pPr", A);
  const look = slice(t, ppr === undefined ? undefined : kid(t, ppr, "defRPr", A)).replaceAll(/^(<[^\s/>]*?)defRPr|(<\/[^\s>]*?)defRPr(?=\s*>$)/gu, "$1$2rPr");
  const run = lineRuns(text, a, (line) => `<${a}r>${look}<${a}t>${line}</${a}t></${a}r>`);
  const before = slice(t, kid(t, body, "bodyPr", A)) + slice(t, kid(t, body, "lstStyle", A));
  return `<${c}tx${ns}><${c}rich>${before}<${a}p>${slice(t, ppr)}${run}</${a}p></${c}rich></${c}tx>`;
}

/** The splices that give a c:title the words `text` in the look it has; null where it states none to keep. */
export function titleWords(t: XmlTokens, title: number, text: string): XmlSplice[] | null {
  const tx = kid(t, title, "tx", CHART);
  const rich = tx === undefined ? undefined : kid(t, tx, "rich", CHART);
  const said = rich === undefined ? null : inFirstRun(t, rich, text);
  if (said !== null) return said;
  const own = kid(t, title, "txPr", CHART);
  const body = rich ?? own;
  if (body === undefined) return null;
  const prefix = prefixOf(tagName(t, title));
  const made = worded(t, body, prefix === "" ? "" : `${prefix}:`, text);
  const first = t.start[title + 1] ?? 0;
  const put = tx === undefined ? { from: first, to: first, text: made } : { ...elementRange(t, tx), text: made };
  return own === undefined ? [put] : [put, { ...elementRange(t, own), text: "" }];
}
