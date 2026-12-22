// Which way new words run. Word draws a paragraph of Hebrew or Arabic from its right edge, its full stop at the left,
// only where the paragraph (w:bidi) and its words' runs (w:rtl) say so, and a table's first column at the right where
// the table does (w:bidiVisual). A batch's new paragraphs and tables of such words are written so, and a paragraph
// or a table whose words it replaced by such words, as a change of its own beside theirs; one whose words of such a
// script it replaced by others is turned back. What stands in the file keeps its direction, and a file whose own words of
// such a script all stand from the left gets its new ones as those are.
import type { ApplyContext, DocState, OpEffect, OpenDocument, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, RevisionKey } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { packagePart, replaceParts } from "../opc/index.ts";
import { viewOf } from "../projection/view.ts";
import { nextParagraphProps, nextRunProps, paragraphFormat } from "../revisions/write/format.ts";
import { rewriteFormattedRun } from "../revisions/write/format-runs.ts";
import { idFloor, RevisionIds } from "../revisions/write/index.ts";
import type { Way } from "../revisions/write/leftward.ts";
import {
  earlier,
  madeProperties,
  ownInserted,
  undoesChange,
  untrackedProperties,
  type PropertyWrite,
} from "../revisions/write/props.ts";
import { wAt } from "../revisions/write/xml.ts";
import { holdsLeft, leftLanguage, runsToLeft, stretches, tableTurns, turnsRight, type Stretch } from "../styles/direction.ts";
import { documentLanguages, languageSplices, SLOT_TEXT, stylesPart } from "../styles/language.ts";
import { styleParaProps, type StyleSheet } from "../styles/index.ts";
import { child, type Named, type WBlock, type WDoc, type WPara, type WTable } from "../wml/index.ts";
import { nameElements, toggleOn } from "../wml/names.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { layoutOf, type CharSeg, type Layout, type TextSeg } from "./layout.ts";
import { columnsFromRight, turnColumns } from "./directions-table.ts";

type Context = Pick<ApplyContext, "mode" | "stamp" | "floor">;
interface Written {
  readonly effect: OpEffect;
  readonly perOp: ReadonlyMap<OpId, readonly RevisionKey[]>;
}
export type Directed = Written & { readonly state: DocState; readonly notes: readonly ReceiptNote[] };

/** One figure alone with its marks, as 340 ₪ or (12): its sign stands at its left there. One with + or - before it, or a phone number's groups, would be turned round. */
const ONE_FIGURE = /^[^\d+\u2212-]*\d[\d.,:/\u2010\u2011-]*[^\d+\u2212-]*$/u;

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

/** What a paragraph of the batch was: a new one, or its words before the batch, which operation `op` replaced. */
type Was = { readonly k: "new" } | { readonly k: "words"; readonly before: string; readonly op: OpId };

/** What the batch did in a story: the paragraphs it wrote, and the words of what it deleted. */
interface Done {
  readonly was: ReadonlyMap<WPara, Was>;
  readonly gone: ReadonlySet<string>;
}

class Turner {
  readonly ids: RevisionIds;
  /** The ways paragraphs were turned. */
  readonly turned = new Set<"left" | "right">();
  private readonly wdoc: WDoc;
  private readonly ctx: Context;

  constructor(wdoc: WDoc, ids: RevisionIds, ctx: Context) {
    this.wdoc = wdoc;
    this.ids = ids;
    this.ctx = ctx;
  }

  /** Whether table `table`'s columns stand from the right, once turned with the words the batch wrote in it. */
  table(n: Named, table: WTable, made: boolean, done: Done, out: XmlSplice[]): boolean {
    const right = columnsFromRight(n, table.at);
    const turns = made ? this.newTurns(n, table, right, done) : this.oldTurns(n, table, right, done);
    if (!turns || child(n, table.at, "w:tblPr") < 0) return right;
    const { mode, stamp } = this.ctx;
    const how = { made, direct: mode === "direct", ids: this.ids, stamp };
    return turnColumns(n, table.at, !right, how, out) ? !right : right;
  }

  /** A new table stands as its words run; with none that say, or a row that came out of another, as the one it follows. */
  private newTurns(n: Named, table: WTable, right: boolean, { gone }: Done): boolean {
    const cell = (blocks: readonly WBlock[]): string => parasIn(blocks).map((p) => this.words(n, p)).join(" ");
    const rows = table.rows.map((r) => r.cells.map((c) => cell(c.blocks)).join(" | "));
    return (runsToLeft(rows.join(" ")) ?? right) !== right && !(right && rows.some((r) => gone.has(r)));
  }

  private oldTurns(n: Named, table: WTable, right: boolean, { was }: Done): boolean {
    const paras = parasIn([table]);
    if (!paras.some((p) => was.get(p)?.k === "words")) return false;
    const now = paras.map((p) => this.words(n, p));
    const before = paras.map((p, k) => {
      const w = was.get(p);
      return w === undefined ? (now[k] ?? "") : w.k === "words" ? w.before : "";
    });
    return tableTurns(right, before, now);
  }

  private words(n: Named, p: WPara): string {
    const layout = layoutIn(n, p, this.wdoc);
    return layout === null ? "" : wordsOf(layout);
  }

  /**
   * Paragraph `p` turned to the left where its words run so, or, with none that say, where its new table does (`inLeft`),
   * and to the right where they took the place of such words.
   */
  paragraph(n: Named, p: WPara, was: Was, at: { readonly inLeft: boolean; readonly cell: boolean }, out: XmlSplice[]): void {
    const layout = layoutIn(n, p, this.wdoc);
    if (layout === null) return;
    const words = wordsOf(layout);
    const way = runsToLeft(words);
    const bidi = isBidi(this.wdoc.sheet, p);
    const stood = was.k === "words" && runsToLeft(was.before) === true;
    const turns = bidi ? was.k === "words" && turnsRight(was.before, words) : !stood && (way ?? at.inLeft);
    if (turns) {
      const styled = styleParaProps(this.wdoc.sheet, p.styleId).bidi === true;
      const pPr = this.properties(n, p.at, was, { left: !bidi, styled, cell: at.cell });
      if (pPr === null) return;
      out.push(pPr);
      this.turned.add(bidi ? "right" : "left");
    }
    const whole = turns !== bidi;
    const figure = whole && ONE_FIGURE.test(words) ? stretches(words, true) : [];
    const parts = way === null ? figure : stretches(words, whole && (way || stood));
    out.push(...this.runs(n, layout, parts, was, turns));
  }

  /**
   * A paragraph's w:pPr that runs `way`, and its mark's, whose way its number takes; the mark of one the file had is
   * left in a tracked save, where a rejection would leave it turned. One turned back as it was before the author's own
   * pending change takes what that change recorded, and the change goes where nothing else is left of it.
   */
  private properties(n: Named, p: number, was: Was, way: Way): XmlSplice | null {
    const { stamp, mode } = this.ctx;
    const direct = mode === "direct";
    const pPr = child(n, p, "w:pPr");
    const next = { way: { ...way, ...this.turnedFrom(n, pPr, way) } };
    const props = nextParagraphProps(n, p, next);
    const made: PropertyWrite =
      was.k === "new"
        ? { ok: true, splice: madeProperties(n, p, "w:pPr", props) }
        : undoesChange(n, p, "w:pPr", props)
          ? { ok: true, splice: untrackedProperties(n, pPr, props) }
          : paragraphFormat(n, p, next, this.ids, stamp, direct);
    if (!made.ok) return null;
    if (was.k !== "new" && !direct) return made.splice;
    const w = wAt(n.t, p);
    const rPr = pPr < 0 ? -1 : child(n, pPr, "w:rPr");
    const { splice } = made;
    if (rPr >= 0) {
      const had = elementRange(n.t, rPr);
      const mark = madeProperties(n, pPr, "w:rPr", nextRunProps(n, pPr, { leftward: way.left })).text;
      return { ...splice, text: splice.text.replace(n.t.source.slice(had.from, had.to), () => mark) };
    }
    if (!way.left) return splice;
    const after = new RegExp(`(?=<${w.el("(?:sectPr|pPrChange)")}[ >]|</${w.el("pPr")}>$)`, "u");
    const mark = `<${w.el("rPr")}><${w.el("rtl")}/></${w.el("rPr")}>`;
    return { ...splice, text: splice.text.replace(after, () => mark) };
  }

  /** The w:bidi and w:jc that the author's own pending change of a w:pPr recorded, where the paragraph ran `way` then. */
  private turnedFrom(n: Named, pPr: number, way: Way): Pick<Way, "was"> {
    const change = pPr < 0 ? -1 : child(n, pPr, "w:pPrChange");
    const had = change < 0 || earlier(n, pPr, this.ctx.stamp) === null ? -1 : child(n, change, "w:pPr");
    if (had < 0) return {};
    const [bidi, jc] = [child(n, had, "w:bidi"), child(n, had, "w:jc")];
    if ((bidi < 0 ? way.styled : toggleOn(n, bidi)) !== way.left) return {};
    const xml = (el: number): string => {
      if (el < 0) return "";
      const r = elementRange(n.t, el);
      return n.t.source.slice(r.from, r.to);
    };
    return { was: { bidi: xml(bidi), jc: xml(jc) } };
  }

  /**
   * The runs the batch wrote cut where the words turn, each part that runs left told so, and none other; and in a direct
   * save the runs the file had in a paragraph that `turns`, as the full stop its new words left there.
   */
  private runs(n: Named, layout: Layout, parts: readonly Stretch[], was: Was, turns: boolean): XmlSplice[] {
    const all = was.k === "new" || (turns && this.ctx.mode === "direct");
    const segs = new Map<number, TextSeg | CharSeg>();
    const spans = new Map<number, { from: number; to: number }>();
    for (const s of layout.segments) {
      if (s.k !== "text" && s.k !== "char") continue;
      const run = n.t.parent[s.leaf.el] ?? -1;
      if (n.name[run] !== "w:r" || (!all && !ownInserted(n, run, this.ctx.stamp))) continue;
      segs.set(s.leaf.el, s);
      spans.set(run, { from: Math.min(spans.get(run)?.from ?? s.from, s.from), to: s.to });
    }
    return [...spans].flatMap(([run, r]) => {
      const said = child(n, child(n, run, "w:rPr"), "w:rtl") >= 0;
      const rPr = (leftward: boolean): string => madeProperties(n, run, "w:rPr", nextRunProps(n, run, { leftward })).text;
      const cuts = parts
        .map((x) => ({ from: Math.max(x.from, r.from), to: Math.min(x.to, r.to), left: x.left }))
        .filter((x) => (x.left || said) && x.from < x.to)
        .map((x) => ({ ...x, rPr: rPr(x.left) }));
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
    w.effect.changed.map((c) => [c.anchor, { k: "words", before: c.before, op: c.op }]),
  );
  for (const x of w.effect.inserted) if (x.moved !== true) was.set(x.anchor, { k: "new" });
  const texts = [...w.effect.changed.map((c) => c.after), ...w.effect.inserted.map((x) => x.text)];
  // A new table of other words may have taken the look of one whose columns stand from the right.
  const turnable =
    [...texts, ...w.effect.changed.map((c) => c.before)].some(holdsLeft) ||
    w.effect.inserted.some((x) => x.kind === "table");
  if (!turnable || standFromLeft(viewOf(base.doc).wdoc)) return same;
  const view = viewOf(draft.doc);
  const turner = new Turner(view.wdoc, new RevisionIds(idFloor(draft.doc, ctx.floor)), ctx);
  const perOp = new Map(w.perOp);
  const gone = new Set(w.effect.deleted.map((d) => d.text).filter((t) => /[\p{L}\p{N}]/u.test(t)));
  const parts = new Map<PartName, XmlSplice[]>();
  for (const s of bindAnchors(view, draft.anchors).stories) {
    const story = view.wdoc.stories.find((x) => x.part === s.story.part && x.scope === s.story.scope);
    if (story === undefined) continue;
    const out = parts.get(story.part) ?? [];
    const wrote = new Map<WPara, Was>();
    s.story.blocks.forEach(({ source }, i) => {
      const old = was.get(s.anchors[i] as AnchorId);
      if (source.k === "p" && old !== undefined) wrote.set(source.para, old);
    });
    /** `turn`'s revisions as those of the operation that wrote the words of `by`. */
    const under = (by: readonly WPara[], turn: () => void): void => {
      const from = turner.ids.keys.length;
      turn();
      const old = by.map((p) => wrote.get(p)).find((x) => x?.k === "words");
      const keys = turner.ids.keys.slice(from);
      if (old?.k === "words" && keys.length > 0) perOp.set(old.op, [...(perOp.get(old.op) ?? []), ...keys]);
    };
    const cells = new Map<WPara, boolean>();
    s.story.blocks.forEach(({ source }, i) => {
      if (source.k !== "tbl") return;
      const made = was.get(s.anchors[i] as AnchorId)?.k === "new";
      const paras = parasIn([source.table]);
      under(paras, () => {
        const right = turner.table(story.named, source.table, made, { was: wrote, gone }, out);
        for (const p of paras) cells.set(p, right || cells.get(p) === true);
      });
    });
    for (const [p, old] of wrote)
      under([p], () => turner.paragraph(story.named, p, old, { inLeft: cells.get(p) === true, cell: cells.has(p) }, out));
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
  const notes: ReceiptNote[] = [
    ...(turner.turned.has("left") ? [{ note: "runs_left" as const, ...(language === null ? {} : { language }) }] : []),
    ...(turner.turned.has("right") ? [{ note: "runs_right" as const }] : []),
  ];
  return { effect, perOp, state: { doc: marked.doc, anchors: draft.anchors }, notes };
}
