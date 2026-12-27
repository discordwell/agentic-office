// Paragraphs that stand right under the one above since a change closed the space between the two, to win a line for the
// page or because a script wrote the one above anew without it, while the others of the text are parted as before.
import type { OpenDocument } from "@agentic-office/contracts";
import { child, mainDocumentPart, mergePara, namedPart, styleParaProps, type ParaProps } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { breaks, pairedParas, wordRead, type TextPara, type WordRead } from "./word-read.ts";

/** In twentieths of a point: a space that a reader sees, 3 pt. */
const SEEN = 60;
/** The fewest paragraphs that are parted as before, and how many of them to each that is not. */
const [OTHERS, EACH] = [5, 4];
/** Places named one by one; past this many they are counted. */
const NAMED = 3;

const propsOf = (r: WordRead, p: TextPara): ParaProps => mergePara(styleParaProps(r.view.wdoc.sheet, p.para.styleId), p.para.para);
const isText = (p: TextPara | undefined): p is TextPara => p !== undefined && p.body !== null && !p.cell && p.words !== "";

interface Gap {
  readonly over: TextPara;
  readonly under: TextPara;
  /** What the one above has under it, and the one below over it. */
  readonly after: number;
  readonly before: number;
}
/** The space over each paragraph that has another right above it on the same page. */
function gapsIn(r: WordRead): Map<TextPara, Gap> {
  const n = namedPart(r.doc, mainDocumentPart(r.doc));
  const close = (p: TextPara): boolean => {
    const pr = n === null ? -1 : child(n, p.para.at, "w:pPr");
    return n !== null && pr >= 0 && child(n, pr, "w:contextualSpacing") >= 0;
  };
  return new Map(
    r.paras.flatMap((under, k): [TextPara, Gap][] => {
      const over = r.paras[k - 1];
      if (!isText(under) || !isText(over) || breaks(over.para) || breaks(under.para) || close(over) || close(under)) return [];
      return [[under, { over, under, after: propsOf(r, over).after ?? 0, before: propsOf(r, under).before ?? 0 }]];
    }),
  );
}
const size = (g: Gap): number => Math.max(g.after, g.before);

export function closedGaps(old: OpenDocument, doc: OpenDocument): Finding[] {
  const [was, now] = [wordRead(old), wordRead(doc)];
  const from = new Map([...pairedParas(was, now).to].map(([o, n]) => [n, o] as const));
  const [had, has] = [gapsIn(was), gapsIn(now)];
  const same = (n: TextPara): TextPara | null => {
    const o = from.get(n);
    return o?.words === n.words && o.para.styleId === n.para.styleId ? o : null;
  };
  /** The nearest paragraph above that is as it was. */
  const above = (all: readonly TextPara[], p: TextPara, is: (x: TextPara) => boolean): TextPara | undefined => all.slice(0, p.index).findLast(is);
  const kept = new Set(now.paras.flatMap((p) => same(p) ?? []));
  const both = [...has.values()].flatMap((g) => {
    const o = same(g.under);
    const gap = o === null ? undefined : had.get(o);
    return o === null || gap === undefined ? [] : [{ o, was: gap, now: g }];
  });
  const closed = both.filter(({ o, was: w, now: g }) => {
    if (size(w) < SEEN || size(g) > 0 || g.over.para.styleId !== w.over.para.styleId || g.over.heading !== null) return false;
    // As it was in every place but that one: a line moved to another stands as its new neighbours do.
    const [a, b] = [above(was.paras, o, (x) => kept.has(x)), above(now.paras, g.under, (x) => same(x) !== null)];
    if (a !== (b === undefined ? undefined : same(b))) return false;
    const over = same(g.over);
    return over === null || (propsOf(was, over).after ?? 0) !== g.after || w.before !== g.before;
  });
  const [first] = closed;
  if (first === undefined) return [];
  const others = both.filter(({ was: w, now: g }) => size(w) >= SEEN && size(g) >= SEEN && closed.some((c) => c.was.under.para.styleId === w.under.para.styleId));
  if (others.length < Math.max(OTHERS, closed.length * EACH)) return [];
  const pt = String(Math.round(size(first.was) / 2) / 10);
  const names = closed.slice(0, NAMED).map((c) => `"${cut(c.now.under.said, 40)}"`);
  const many = closed.length > 1;
  const isOver = first.was.before > first.was.after;
  return [
    {
      key: `closed gaps ${closed.map((c) => c.now.under.words.slice(0, 20)).join("|")}`,
      at: names.join(", ") + (closed.length > NAMED ? ` and ${closed.length - NAMED} more` : ""),
      seen: `${many ? "stand" : "stands"} right under the paragraph above now, where ${pt} pt parted ${many ? "each from it" : "the two"} before, as they part the others still`,
      fix: `Give ${many ? "each" : "it"} that space again, ${pt} pt ${isOver ? "over it" : "under the paragraph above"} (python-docx: paragraph_format.${isOver ? "space_before" : "space_after"} = Pt(${pt})); where its page needs the room, take a little off each gap of that page, so that none closes`,
      rank: 2,
    },
  ];
}
