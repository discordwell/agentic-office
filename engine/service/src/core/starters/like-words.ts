// The font and size that most of a document's words have, where its people set them on the words and left the usual style
// as Word had it: written into the usual style of a file made like it, so that new words, and those typed later, look
// like the old ones. What its headers and footers show in the style's own font keeps that, set on the words there.
import type { OpenDocument } from "@agentic-office/contracts";
import { withProp } from "../onto/props.ts";
import { mainDocumentPart, relationshipsOf, replaceParts, type PartEdit } from "../opc/index.ts";
import { effectiveProps, type RunProps } from "../styles/index.ts";
import { attr, child, namedPart, placesOf, readDocument, related, type Named, type Piece, type WBlock, type WDoc, type WPara } from "../wml/index.ts";
import { elementRange, escapeAttribute, spliceXml, type XmlSplice } from "../xml/index.ts";

interface Look extends Pick<RunProps, "font" | "sz"> {
  /** The font of its Chinese, Japanese and Korean letters. */
  readonly east?: string;
}
const eastOf = ({ fonts }: RunProps): { readonly east?: string } => ((f) => (f !== undefined && "face" in f ? { east: f.face } : {}))(fonts?.eastAsia);
const EAST = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/gu;
export interface UsualWords {
  /** What the usual style gives by itself, and what most words have. */
  readonly was: Look;
  readonly now: Look;
}

const paragraphs = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : "blocks" in b ? paragraphs(b.blocks) : []));
type Text = Extract<Piece, { k: "text" }>;
const textsOf = (pieces: readonly Piece[]): Text[] => pieces.flatMap((p) => (p.k === "text" ? [p] : p.k === "field" ? textsOf(p.result) : p.k === "link" || p.k === "control" ? textsOf(p.children) : []));

/** Null where the usual style has it already, or where no look has more than half of the words. `letter`: the tokens of the body between which the letter itself stands, without a schedule or terms behind it. */
export function wordsUsed({ stories, sheet }: WDoc, letter: { readonly from: number; readonly to: number }): UsualWords | null {
  const usual = sheet.defaultParagraph;
  const plain = effectiveProps(sheet, usual, null, {});
  const was: Look = { ...(plain.font === undefined ? {} : { font: plain.font }), ...(plain.sz === undefined ? {} : { sz: plain.sz }), ...eastOf(plain) };
  const eastern = new Map<string, number>();
  const count = new Map<string, { readonly look: Look; n: number }>();
  let all = 0;
  for (const p of paragraphs(stories.find((s) => s.scope === "body")?.blocks ?? [])) {
    if ((p.styleId ?? usual) !== usual || p.at < letter.from || p.at >= letter.to) continue;
    for (const { props, text } of textsOf(p.pieces)) {
      const n = text.replace(/\s/gu, "").length;
      const { east } = eastOf(props);
      if (east !== undefined) eastern.set(east, (eastern.get(east) ?? 0) + (text.match(EAST)?.length ?? 0));
      const key = `${props.font ?? ""} ${props.sz ?? ""}`;
      const own = count.get(key) ?? { look: { ...(props.font === undefined ? {} : { font: props.font }), ...(props.sz === undefined ? {} : { sz: props.sz }) }, n: 0 };
      own.n += n;
      all += n;
      count.set(key, own);
    }
  }
  const most = [...count.values()].find((c) => c.n * 2 > all);
  if (most === undefined) return null;
  const east = [...eastern].find(([, n]) => n * 2 > all)?.[0];
  const now: Look = { ...most.look, ...(east === undefined ? {} : { east }) };
  return now.font === was.font && now.sz === was.sz && (east === undefined || east === was.east) ? null : { was, now };
}

/** The properties of a run or a style with this font and size among them. */
function withLook(rPr: string, { font, sz, east }: Look): string {
  // The fonts of the letters that this says nothing of stay as they are.
  const had = [.../<w:rFonts\b([^>]*)>/u.exec(rPr)?.[1]?.matchAll(/ w:(\w+)="([^"]*)"/gu) ?? []].map((m) => [m[1] ?? "", m[2] ?? ""] as const);
  const kept = had.filter(([slot]) => (slot === "hint" ? true : /^eastAsia/u.test(slot) ? east === undefined : font === undefined));
  const fonts = [...kept, ...(font === undefined ? [] : ["ascii", "hAnsi", "cs"].map((slot) => [slot, escapeAttribute(font)] as const)), ...(east === undefined ? [] : [["eastAsia", escapeAttribute(east)] as const])];
  const fonted = font === undefined && east === undefined ? rPr : withProp("rPr", rPr, { name: "w:rFonts", xml: `<w:rFonts${fonts.map(([slot, face]) => ` w:${slot}="${face}"`).join("")}/>` });
  return sz === undefined ? fonted : withProp("rPr", withProp("rPr", fonted, { name: "w:sz", xml: `<w:sz w:val="${escapeAttribute(sz)}"/>` }), { name: "w:szCs", xml: `<w:szCs w:val="${escapeAttribute(sz)}"/>` });
}

/** The splice that gives a run or a style these: its w:rPr anew, or one put in where `at` says. */
function given(n: Named, el: number, look: Look, at: number): XmlSplice {
  const rPr = child(n, el, "w:rPr");
  if (rPr < 0) return { from: at, to: at, text: withLook("", look) };
  const { from, to } = elementRange(n.t, rPr);
  return { from, to, text: withLook(n.t.source.slice(from, to), look) };
}

/** The document with these words its usual style's, and what its heads and feet show in the style's own look set on them. Only a file in the usual prefix is written: any other keeps its style. */
export function inWords(doc: OpenDocument, { was, now }: UsualWords): OpenDocument {
  const part = related(relationshipsOf(doc, mainDocumentPart(doc)), "styles");
  const styles = namedPart(doc, part);
  if (part === null || styles === null || !styles.t.source.includes("<w:styles")) return doc;
  const usual = placesOf(styles, "w:style").find((el) => attr(styles, el, "w", "type") === "paragraph" && /^(?:1|true|on)$/u.test(attr(styles, el, "w", "default") ?? ""));
  const end = usual === undefined ? undefined : styles.t.start[styles.t.pair[usual] ?? -1];
  if (usual === undefined || end === undefined) return doc;
  const edits: PartEdit[] = [{ part, text: spliceXml(styles.t.source, [given(styles, usual, now, end)]) }];
  for (const story of readDocument(doc).stories) {
    if (!/^(?:hdr|ftr)/u.test(story.scope)) continue;
    const n = story.named;
    const splices = new Map<number, XmlSplice>();
    for (const { run, direct, props } of paragraphs(story.blocks).flatMap((p) => textsOf(p.pieces))) {
      if (n.name[run] !== "w:r") continue;
      const own: Look = {
        ...(direct.font === undefined && props.font !== undefined && props.font === was.font ? { font: props.font } : {}),
        ...(direct.fonts?.eastAsia === undefined && now.east !== undefined && was.east !== undefined && eastOf(props).east === was.east ? { east: was.east } : {}),
        ...(direct.sz === undefined && props.sz !== undefined && props.sz === was.sz ? { sz: props.sz } : {}),
      };
      if (own.font !== undefined || own.sz !== undefined || own.east !== undefined) splices.set(run, given(n, run, own, n.t.start[run + 1] ?? 0));
    }
    if (splices.size > 0) edits.push({ part: story.part, text: spliceXml(n.t.source, [...splices.values()].toSorted((a, b) => a.from - b.from)) });
  }
  const made = replaceParts(doc, edits);
  return made.ok ? made.doc : doc;
}
