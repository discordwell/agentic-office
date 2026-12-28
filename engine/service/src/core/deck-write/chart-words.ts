// replace_words on a chart piece: `expect` names the words by what they say among the chart's texts (its title, axis
// titles, series names, text categories, data labels' own text) and its alt text, which read as one text, a line each,
// in the view's order; or in the one text that `place` names. The words land where they were: a rich text's runs, every cache of a cell's text and the cell
// itself in the chart's embedded workbook, or the frame's alt text. A chart text's line break reads as ↵ and a tab as
// ⇥, in expect and in new words, as a paragraph's do; a rich text takes no new line break.
import type { RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import {
  chartSource,
  chartTextItems,
  itemSplices,
  openEmbedded,
  readChart,
  writtenBook,
  type ChartRead,
  type ChartTextItem,
} from "../charts/index.ts";
import { kid, P } from "../pml/xml.ts";
import { attributesOf } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { pickSpan, signed } from "./expect.ts";
import { composed, placed, took, type Span } from "./passages.ts";
import type { Unit } from "./units.ts";
import type { DeckWork, Passage, Passages } from "./work.ts";

type PieceUnit = Extract<Unit, { kind: "piece" | "member" }>;

/** New words as a chart text holds them: ↵ a line break, ⇥ a tab. */
const unsigned = (s: string): string => s.replaceAll("↵", "\n").replaceAll("⇥", "\t");

/** The chart piece an anchor names, or null when it names anything else. */
export function chartUnit(u: Unit): PieceUnit | null {
  return (u.kind === "piece" || u.kind === "member") &&
    u.piece.kind === "chart" &&
    !u.piece.alternate
    ? u
    : null;
}

const ALT = "alt text";
const words = (s: string): number => s.split(/\s+/u).filter((w) => w !== "").length;
const invalid = (
  index: number,
  problem: string,
  expected: string,
  field: "expect" | "replace" = "expect",
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

/** The chart part's tokens and reading, or null when its part does not read as a chart this version edits. */
export function chartOf(
  w: DeckWork,
  u: PieceUnit,
): { readonly part: PartName; readonly read: ChartRead } | null {
  const part = u.piece.kept?.parts[0];
  if (part === undefined) return null;
  let read: ChartRead;
  try {
    read = readChart(w.plan.tokens(part));
  } catch {
    return null;
  }
  return read.ex || read.plots.length === 0 ? null : { part, read };
}

/** The splice that makes the frame's alt text `alt`. */
function altSplice(w: DeckWork, u: PieceUnit, alt: string): XmlSplice[] | RefusalReason {
  const t = w.plan.tokens(u.slide.part);
  const nv = kid(t, u.piece.src.token, "nvGraphicFramePr", P);
  const c = nv === undefined ? undefined : kid(t, nv, "cNvPr", P);
  const descr = c === undefined ? undefined : attributesOf(t, c).find((a) => a.name === "descr");
  if (descr === undefined)
    return { code: "core_fault", guard: "post_write_check", id: `alt text of {${u.anchor}}` };
  return [{ from: descr.valueStart, to: descr.valueEnd, text: escapeAttribute(alt, '"') }];
}

/** A cell a text is cached from goes into the chart's own workbook; one outside the file is not written. */
function cellWrite(
  w: DeckWork,
  u: PieceUnit,
  chart: { readonly part: PartName; readonly read: ChartRead },
  item: ChartTextItem,
  after: string,
): RefusalReason | null {
  if (item.write.kind !== "values" || item.write.cell === null) return null;
  const src = chartSource(w.state.doc, chart.part, chart.read);
  if (src.kind === "none") return null;
  if (src.kind === "linked")
    return chart.read.autoUpdate
      ? {
          code: "chart_not_editable",
          anchor: u.anchor,
          why: "linked",
          detail: `its ${item.place} comes from ${src.target}, which PowerPoint reloads`,
        }
      : null;
  w.chartBook(src.part, u.anchor, [
    { ref: item.write.cell.ref, index: item.write.cell.index, value: after },
  ]);
  return null;
}

/** What an op writes across a chart's part, which no other op of the batch may touch: its data, or its look. */
const WHOLE = new Set(["data", "look"]);

/** Data or a look written beside a text of the same chart, or beside each other: batch_overlap. */
function heldBeside(
  w: DeckWork,
  part: PartName,
  what: string,
  index: number,
  anchor: AnchorId,
): RefusalReason | null {
  const head = `chart:${part}:`;
  for (const [key, had] of w.claims)
    if (
      key.startsWith(head) &&
      had.op !== index &&
      (WHOLE.has(what) || WHOLE.has(key.slice(head.length)))
    )
      return { code: "batch_overlap", first: had.op, second: index, anchor };
  return null;
}

/** A chart's data claimed for op `index`: data written beside any text of the same chart is batch_overlap. */
export function chartClash(
  w: DeckWork,
  part: PartName,
  what: string,
  index: number,
  anchor: AnchorId,
): RefusalReason | null {
  const head = heldBeside(w, part, what, index, anchor);
  return head ?? w.claim(`chart:${part}:${what}`, index, anchor);
}

/** The chart's texts, its alt text last, as one text a line each, or the one `place` names; and the one text `expect` names with its span. */
function located(
  w: DeckWork,
  texts: readonly ChartTextItem[],
  op: ChartWords,
  index: number,
  anchor: AnchorId,
): { ok: true; item: ChartTextItem; span: Span } | { ok: false; reason: RefusalReason } {
  const all = op.place === undefined ? texts : texts.filter((x) => x.place === op.place);
  // A text's own line breaks read as ↵, as the expect that names them does; each still takes one character.
  const joined = all.map((x) => signed(x.text)).join("\n");
  const opts = { exact: op.exact === true, occurrence: op.occurrence, anchor, index };
  const picked = pickSpan(joined, op.expect, opts, w.bound);
  if (!picked.ok) return picked;
  let from = 0;
  for (const item of all) {
    const to = from + item.text.length;
    const span = { from: picked.span.from - from, to: picked.span.to - from };
    if (picked.span.from >= from && picked.span.to <= to) return { ok: true, item, span };
    from = to + 1;
  }
  const problem = "the words run over two of the chart's texts";
  return { ok: false, reason: invalid(index, problem, "words from one of them") };
}

/**
 * The splices that write a chart text with every passage in place: each passage's own, or one over all of them where
 * two would write one element, as a cached value always does.
 */
function textSplices(
  t: XmlTokens,
  item: ChartTextItem,
  p: Passages,
  index: number,
): XmlSplice[] | RefusalReason {
  const own: XmlSplice[] = [];
  for (const x of p.taken) {
    const s = itemSplices(t, item, x, x.words);
    if (typeof s === "string") return invalid(index, s, "words inside one line of it");
    own.push(...s);
  }
  const sorted = [...own].sort((a, b) => a.from - b.from);
  if (sorted.every((s, k) => k === 0 || (sorted[k - 1]?.to ?? 0) <= s.from)) return own;
  const cover = {
    from: Math.min(...p.taken.map((x) => x.from)),
    to: Math.max(...p.taken.map((x) => x.to)),
  };
  const all = composed(p);
  const fresh = all.slice(cover.from, all.length - (p.before.length - cover.to));
  const s = itemSplices(t, item, cover, fresh);
  return typeof s === "string" ? invalid(index, s, "words inside one line of it") : s;
}

type ChartWords = {
  readonly expect: string;
  readonly replace: string;
  readonly occurrence?: number;
  readonly exact?: boolean;
  readonly place?: string;
};

export function planChartWords(
  w: DeckWork,
  u: PieceUnit,
  op: ChartWords,
  index: number,
  id: OpId,
): RefusalReason | null {
  const anchor: AnchorId = u.anchor;
  const chart = chartOf(w, u);
  if (chart === null)
    return { code: "read_only_piece", anchor, why: "chart", capability: "chart_data" };
  const t = w.plan.tokens(chart.part);
  const alt = u.piece.alt;
  const all = [
    ...chartTextItems(t, chart.read),
    ...(alt === null
      ? []
      : [{ place: ALT, text: alt, write: { kind: "values" as const, vs: [], cell: null } }]),
  ];
  const found = located(w, all, op, index, anchor);
  if (!found.ok) return found.reason;
  const { item, span } = found;
  const replace = unsigned(op.replace);
  if (item.write.kind === "rich" && replace !== op.replace)
    return invalid(
      index,
      `a line break or tab in new words of the chart's ${item.place}`,
      "words without ↵ or ⇥: this text of the chart takes no new line",
      "replace",
    );
  return wroteText(w, u, { chart, t, item }, { ...span, op: index, words: replace }, id);
}

/** One op's passage of a chart text, written with the passages earlier ops of the batch took in that text. */
function wroteText(
  w: DeckWork,
  u: PieceUnit,
  c: {
    readonly chart: { readonly part: PartName; readonly read: ChartRead };
    readonly t: XmlTokens;
    readonly item: ChartTextItem;
  },
  passage: Passage,
  id: OpId,
): RefusalReason | null {
  const { chart, item } = c;
  const anchor = u.anchor;
  const key = `chart:${chart.part}:${item.place}`;
  const had = w.passages.get(key);
  const now = had === undefined ? item.text : composed(had);
  const taken = [...(had?.taken ?? []), passage];
  const all: Passages = { kind: "words", before: item.text, taken };
  const after = composed(all);
  if (after === now) return { code: "no_change", index: passage.op, why: "same_text" };
  const at =
    heldBeside(w, chart.part, item.place, passage.op, anchor) ??
    placedReason(w, key, anchor, passage);
  if (at !== null) return at;
  const alt = item.place === ALT;
  const splices = alt ? altSplice(w, u, after) : textSplices(c.t, item, all, passage.op);
  if (!Array.isArray(splices)) return splices;
  const cell = cellWrite(w, u, chart, item, after);
  if (cell !== null) return cell;
  w.chartTexts.set(key, { part: alt ? u.slide.part : chart.part, splices });
  took(w, key, "words", item.text, passage);
  w.facts.words.push({
    op: id,
    anchor,
    before: signed(now),
    after: signed(after),
    landed: {
      inserted: words(passage.words),
      deleted: words(item.text.slice(passage.from, passage.to)),
    },
  });
  w.declare({ op: id, anchor, kind: u.kind, text: null, box: null });
  return null;
}

/** placed()'s refusal for a chart text, or null once the passage is claimed. */
function placedReason(
  w: DeckWork,
  key: string,
  anchor: AnchorId,
  p: Passage,
): RefusalReason | null {
  const at = placed(w, { key, kind: "words", anchor }, p, p.op);
  return at.ok ? null : at.reason;
}

/** Each chart text and workbook the batch wrote: the texts spliced into the plan, the workbooks saved again. */
export function writeCharts(w: DeckWork): RefusalReason | null {
  for (const { part, splices } of w.chartTexts.values())
    for (const s of splices) w.plan.splice(part, s);
  for (const [part, { anchor, cells, moves }] of w.chartCells) {
    const book = openEmbedded(w.state.doc, part);
    const r =
      typeof book === "string"
        ? { ok: false as const, kept: "workbook" as const, why: book }
        : writtenBook(book, cells, moves);
    if (!r.ok)
      return {
        code: "chart_not_editable",
        anchor,
        why: r.kept,
        detail: `its workbook: ${r.why}`,
      };
    w.plan.copy(part, r.bytes, null);
  }
  return null;
}
