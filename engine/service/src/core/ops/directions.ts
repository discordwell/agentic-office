// Which way new words run. Word draws a paragraph of Hebrew or Arabic from its right edge, its full stop at the left,
// only where the paragraph (w:bidi) and its words' runs (w:rtl) say so, and a table's first column at the right where
// the table does (w:bidiVisual). A batch's new paragraphs and tables of such words are written so, and a paragraph
// whose words it replaced by such words, as a change of its own beside theirs. What stands in the file keeps its
// direction, and a file whose own words of such a script all stand from the left gets its new ones as those are.
import type { ApplyContext, DocState, OpEffect, OpenDocument, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, RevisionKey } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { packagePart, replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { nextParagraphProps, nextRunProps, paragraphFormat } from "../revisions/write/format.ts";
import { rewriteFormattedRun } from "../revisions/write/format-runs.ts";
import { idFloor, RevisionIds } from "../revisions/write/index.ts";
import { madeProperties, ownInserted, type PropertyWrite } from "../revisions/write/props.ts";
import { wAt } from "../revisions/write/xml.ts";
import { leftLanguage, runsLeft, runsToLeft, stretches, type Stretch } from "../styles/direction.ts";
import { documentLanguages, languageSplices, SLOT_TEXT, stylesPart } from "../styles/language.ts";
import { styleParaProps, type StyleSheet } from "../styles/index.ts";
import { child, children, type Named, type WBlock, type WDoc, type WPara, type WTable } from "../wml/index.ts";
import { nameElements, toggleOn } from "../wml/names.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { layoutOf, type CharSeg, type Layout, type TextSeg } from "./layout.ts";
import { TBLPR_ORDER } from "./table-format.ts";

type Context = Pick<ApplyContext, "mode" | "stamp" | "floor">;
interface Written {
  readonly effect: OpEffect;
  readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
}
export type Directed = Written & { readonly state: DocState; readonly notes: readonly ReceiptNote[] };

/** One figure alone with its marks, as 340 ₪ or (12): its sign stands at its left there. One with + or - before it, or a phone number's groups, would be turned round. */
const ONE_FIGURE = /^[^\d+\u2212-]*\d[\d.,:/\u2010\u2011-]*[^\d+\u2212-]*$/u;

const holdsLeft = (text: string): boolean => [...text].some(runsLeft);

/** A paragraph's words over its layout, each object and field that shows no words as spaces. */
function wordsOf(layout: Layout): string {
  return layout.segments
    .map((s) => (s.k === "text" ? s.text : s.k === "gone" ? "" : " ".repeat(s.to - s.from)))
    .join("");
}

const parasIn = (blocks: readonly WBlock[]): WPara[] =>
  blocks.flatMap((b) =>
    b.k === "p"
      ? [b]
      : b.k === "sdt"
        ? parasIn(b.blocks)
        : b.rows.flatMap((r) => r.cells.flatMap((c) => parasIn(c.blocks))),
  );

const isBidi = (sheet: StyleSheet, p: WPara): boolean =>
  (p.para.bidi ?? styleParaProps(sheet, p.styleId).bidi) === true;

const layoutIn = (n: Named, p: WPara, wdoc: WDoc): Layout | null =>
  layoutOf(p, wdoc, (el) => n.name[el] === "w:t");

/** Whether the file's own paragraphs of such words all stand from the left, as a program that knows none leaves them. */
function standFromLeft(wdoc: WDoc): boolean {
  const theirs = wdoc.stories.flatMap((s) =>
    parasIn(s.blocks).filter((p) => {
      const layout = layoutIn(s.named, p, wdoc);
      return layout !== null && runsToLeft(wordsOf(layout)) === true;
    }),
  );
  return theirs.length > 0 && theirs.every((p) => !isBidi(wdoc.sheet, p));
}

/** What a paragraph of the batch was and is: a new one, or its words before the batch. */
type Was = { readonly k: "new" } | { readonly k: "words"; readonly before: string };

class Turner {
  readonly ids: RevisionIds;
  /** Whether a paragraph was turned. */
  turned = false;
  private readonly wdoc: WDoc;
  private readonly ctx: Context;

  constructor(wdoc: WDoc, ids: RevisionIds, ctx: Context) {
    this.wdoc = wdoc;
    this.ids = ids;
    this.ctx = ctx;
  }

  /**
   * Whether table `table`'s columns stand from the right. A new one's (`made`) do where its words run left; with none
   * that say, or with a row the batch took out of another table (`gone`), they stand as those of the table it follows.
   */
  table(n: Named, table: WTable, made: boolean, gone: ReadonlySet<string>, out: XmlSplice[]): boolean {
    const tblPr = child(n, table.at, "w:tblPr");
    const own = child(n, tblPr, "w:bidiVisual");
    const stands = own >= 0 && toggleOn(n, own);
    if (!made || tblPr < 0) return stands;
    const rows = table.rows.map((r) => r.cells.map((c) => this.words(n, c.blocks)).join(" | "));
    const left = runsToLeft(rows.join(" ")) ?? stands;
    if (left === stands || (stands && rows.some((r) => gone.has(r)))) return stands;
    const w = wAt(n.t, tblPr);
    const bidi = TBLPR_ORDER.indexOf("w:bidiVisual");
    const items = children(n, tblPr).filter((c) => c !== own).map((c) => {
      const r = elementRange(n.t, c);
      return { late: TBLPR_ORDER.indexOf(n.name[c] ?? "") > bidi, xml: n.t.source.slice(r.from, r.to) };
    });
    const [early, late] = [items.filter((x) => !x.late), items.filter((x) => x.late)];
    const turn = left ? [{ xml: `<${w.el("bidiVisual")}/>` }] : [];
    out.push(madeProperties(n, table.at, "w:tblPr", [...early, ...turn, ...late].map((x) => x.xml).join("")));
    return left;
  }

  private words(n: Named, blocks: readonly WBlock[]): string {
    return parasIn(blocks).map((p) => {
      const layout = layoutIn(n, p, this.wdoc);
      return layout === null ? "" : wordsOf(layout);
    }).join(" ");
  }

  /** Paragraph `p` turned where its words run left, or, with none that say, where its new table does (`inLeft`). */
  paragraph(n: Named, p: WPara, was: Was, inLeft: boolean, out: XmlSplice[]): void {
    const layout = layoutIn(n, p, this.wdoc);
    if (layout === null || (was.k === "words" && runsToLeft(was.before) === true)) return;
    const words = wordsOf(layout);
    const way = runsToLeft(words);
    const bidi = isBidi(this.wdoc.sheet, p);
    const turns = !bidi && (way ?? inLeft);
    if (turns) {
      const pPr = this.properties(n, p.at, was);
      if (pPr === null) return;
      out.push(pPr);
      this.turned = true;
    }
    const whole = turns || bidi;
    const parts = way === null ? (whole && ONE_FIGURE.test(words) ? stretches(words, true) : []) : stretches(words, way && whole);
    out.push(...this.runs(n, layout, parts, was));
  }

  /**
   * A paragraph's w:pPr that runs left, and its mark's, whose way its number takes; the mark of one the file had is
   * left in a tracked save, where a rejection would leave it turned.
   */
  private properties(n: Named, p: number, was: Was): XmlSplice | null {
    const { stamp, mode } = this.ctx;
    const direct = mode === "direct";
    const next = { leftward: true } as const;
    const made: PropertyWrite =
      was.k === "new"
        ? { ok: true, splice: madeProperties(n, p, "w:pPr", nextParagraphProps(n, p, next)) }
        : paragraphFormat(n, p, next, this.ids, stamp, direct);
    if (!made.ok) return null;
    if (was.k !== "new" && !direct) return made.splice;
    const w = wAt(n.t, p);
    const pPr = child(n, p, "w:pPr");
    const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
    const { splice } = made;
    if (rPr >= 0) {
      const had = elementRange(n.t, rPr);
      const mark = madeProperties(n, pPr, "w:rPr", nextRunProps(n, pPr, next)).text;
      return { ...splice, text: splice.text.replace(n.t.source.slice(had.from, had.to), () => mark) };
    }
    const after = new RegExp(`(?=<${w.el("(?:sectPr|pPrChange)")}[ >]|</${w.el("pPr")}>$)`, "u");
    const mark = `<${w.el("rPr")}><${w.el("rtl")}/></${w.el("rPr")}>`;
    return { ...splice, text: splice.text.replace(after, () => mark) };
  }

  /** The runs the batch wrote cut where the words turn, each part that runs left told so. */
  private runs(n: Named, layout: Layout, parts: readonly Stretch[], was: Was): XmlSplice[] {
    const segs = new Map<number, TextSeg | CharSeg>();
    const spans = new Map<number, { from: number; to: number }>();
    for (const s of layout.segments) {
      if (s.k !== "text" && s.k !== "char") continue;
      const run = n.t.parent[s.leaf.el] ?? -1;
      if (n.name[run] !== "w:r" || (was.k === "words" && !ownInserted(n, run, this.ctx.stamp))) continue;
      segs.set(s.leaf.el, s);
      spans.set(run, { from: Math.min(spans.get(run)?.from ?? s.from, s.from), to: s.to });
    }
    return [...spans].flatMap(([run, r]) => {
      const rPr = madeProperties(n, run, "w:rPr", nextRunProps(n, run, { leftward: true })).text;
      const cuts = parts
        .map((x) => ({ from: Math.max(x.from, r.from), to: Math.min(x.to, r.to), rPr, left: x.left }))
        .filter((x) => x.left && x.from < x.to);
      if (cuts.length === 0) return [];
      return [{ ...elementRange(n.t, run), text: rewriteFormattedRun(n, wAt(n.t, run), { run, cuts }, segs) }];
    });
  }
}

const spliced = (n: Named, splices: readonly XmlSplice[]): string =>
  spliceXml(n.t.source, [...splices].sort((a, b) => a.from - b.from || a.to - b.to));

/**
 * The document checked in the language of its first words that run left (`words`), where its default names one written in
 * other letters: a word in Hebrew is checked as Arabic else. Null when the styles part no longer reads.
 */
function markedAs(
  was: OpenDocument,
  doc: OpenDocument,
  words: string,
): { readonly doc: OpenDocument; readonly parts: readonly PartName[]; readonly language: string | null } | null {
  const same = { doc, parts: [], language: null };
  const part = stylesPart(doc);
  const xml = part === null ? null : (packagePart(doc, part)?.xml ?? null);
  const from = documentLanguages(doc)?.bidi;
  const to = from === undefined ? null : leftLanguage(words, from);
  const stood = viewOf(was).wdoc.stories.some((s) => SLOT_TEXT.bidi.test(s.named.t.source));
  if (part === null || xml === null || from === undefined || to === null || stood) return same;
  const n = nameElements(xml.tokens);
  const splices = languageSplices(n, [{ slot: "bidi", from, to }], new Set());
  if (typeof splices === "string") return same;
  const done = replaceParts(doc, [{ part, text: spliced(n, splices) }]);
  return done.ok ? { doc: done.doc, parts: [part], language: to } : null;
}

/**
 * A written draft with the directions of its new words written. Its texts stay; the turns of paragraphs the file had
 * are revisions of the operation that wrote their words. Null when a part no longer reads.
 */
export function withDirections(base: DocState, draft: DocState, w: Written, ctx: Context): Directed | null {
  const same: Directed = { ...w, state: draft, notes: [] };
  const was = new Map<AnchorId, Was>(
    w.effect.changed.map((c) => [c.anchor, { k: "words", before: c.before }]),
  );
  for (const x of w.effect.inserted) if (x.moved !== true) was.set(x.anchor, { k: "new" });
  const texts = [...w.effect.changed.map((c) => c.after), ...w.effect.inserted.map((x) => x.text)];
  // A new table of other words may have taken the look of one whose columns stand from the right.
  const turnable = texts.some(holdsLeft) || w.effect.inserted.some((x) => x.kind === "table");
  if (!turnable || standFromLeft(viewOf(base.doc).wdoc)) return same;
  const view = viewOf(draft.doc);
  const turner = new Turner(view.wdoc, new RevisionIds(idFloor(draft.doc, ctx.floor)), ctx);
  const perOp = new Map(w.perOp);
  const gone = new Set(w.effect.deleted.map((d) => d.text).filter((t) => /[\p{L}\p{N}]/u.test(t)));
  const opOf = new Map(w.effect.changed.map((c) => [c.anchor, c.op]));
  const parts = new Map<PartName, XmlSplice[]>();
  for (const s of bindAnchors(view, draft.anchors).stories) {
    const story = view.wdoc.stories.find((x) => x.part === s.story.part && x.scope === s.story.scope);
    if (story === undefined) continue;
    const out = parts.get(story.part) ?? [];
    const tables = new Set<WPara>();
    s.story.blocks.forEach(({ source }, i) => {
      const made = was.get(s.anchors[i] as AnchorId)?.k === "new";
      if (source.k === "tbl" && turner.table(story.named, source.table, made, gone, out))
        for (const p of parasIn([source.table])) tables.add(p);
    });
    s.story.blocks.forEach(({ source }, i) => {
      const anchor = s.anchors[i] as AnchorId;
      const old = was.get(anchor);
      if (source.k !== "p" || old === undefined) return;
      const from = turner.ids.keys.length;
      turner.paragraph(story.named, source.para, old, tables.has(source.para), out);
      const op = opOf.get(anchor);
      const keys = turner.ids.keys.slice(from);
      if (op !== undefined && keys.length > 0) perOp.set(op, [...(perOp.get(op) ?? []), ...keys]);
    });
    if (out.length > 0) parts.set(story.part, out);
  }
  if (parts.size === 0) return same;
  const named = (part: PartName): Named | undefined => view.wdoc.stories.find((s) => s.part === part)?.named;
  const done = replaceParts(
    draft.doc,
    [...parts].flatMap(([part, t]) => {
      const n = named(part);
      return n === undefined ? [] : [{ part, text: spliced(n, t) }];
    }),
  );
  if (!done.ok) return null;
  const marked = markedAs(base.doc, done.doc, texts.join(" "));
  if (marked === null) return null;
  const effect: OpEffect = {
    ...w.effect,
    revisions: [...w.effect.revisions, ...turner.ids.keys],
    parts: [...new Set([...w.effect.parts, ...parts.keys(), ...marked.parts])],
  };
  const { language } = marked;
  const notes: ReceiptNote[] = turner.turned
    ? [{ note: "runs_left", ...(language === null ? {} : { language }) }]
    : [];
  return { effect, perOp, state: { doc: marked.doc, anchors: draft.anchors }, notes };
}
