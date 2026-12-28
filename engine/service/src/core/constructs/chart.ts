// set_chart resolved: the chart the op names, as set_picture names it, and what its part and the workbook packed with it
// hold then. Word tracks none of it, so set_chart is direct in either mode. A chart with no workbook in the file, or with
// one that it does not read, has its figures in its part alone, and only they change.
import type { DocState, OpenDocument, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, ChartFigures, OpId, PartName, SetChart } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import {
  allStay,
  byX,
  categoriesShown,
  categoryPoints,
  chartShown,
  dressed,
  figuresWritten,
  kindKept,
  openEmbedded,
  ownX,
  paintOf,
  pointText,
  pointsByX,
  readChart,
  standsFor,
  themeGround,
  titleShown,
  writtenBook,
  type ChartRead,
  type ChartShown,
  type FigureRow,
  type Figures,
  type NotWritten,
  type PointsFrom,
} from "../charts/index.ts";
import { mainDocumentPart, nextPartName, packagePart, packageParts, partXml, relationshipsOf, relationshipsPartOf, type PartEdit } from "../opc/index.ts";
import { found, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import { viewOf } from "../projection/view.ts";
import { chartIdOf, frameOf, type Frame, type Named } from "../wml/index.ts";
import { attributesOf, childElements, escapeAttribute, spliceXml, tokenizeXml, type XmlTokens } from "../xml/index.ts";
import { picturesOf } from "./alt.ts";
import { pictureAt } from "./picture.ts";
import { issue } from "./words.ts";

export interface ChartPlan {
  readonly k: "chart";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly target: Target;
  /** The chart's part, and the workbook it reads where that changes. */
  readonly part: PartName;
  readonly book: PartName | null;
  /** What those parts hold then. */
  readonly edits: readonly PartEdit[];
}

/** The part that a frame in the part `story` draws a chart of; null for a frame of none. */
export function chartPartOf(doc: OpenDocument, story: PartName, n: Named, f: Frame): PartName | null {
  const id = chartIdOf(n, f);
  return id === null ? null : (relationshipsOf(doc, story).find((r) => r.id === id)?.part ?? null);
}

/** The blocks that draw the chart of `part`: one part may be drawn in several places, which all change with it. */
export function chartBlocks(state: DocState, part: PartName): AnchorId[] {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return bound.stories.flatMap((s) => {
    const n = bound.view.wdoc.stories.find((x) => x.scope === s.story.scope)?.named;
    return s.story.blocks.flatMap((b, i) => {
      const anchor = s.anchors[i];
      const draws = picturesOf(b.source).some((p) => {
        const f = n === undefined ? null : frameOf(n, p.el);
        return n !== undefined && f !== null && chartPartOf(state.doc, s.story.part, n, f) === part;
      });
      return draws && anchor !== undefined ? [anchor] : [];
    });
  });
}

/** The chart's part that an op names, in a state of the document; null where it names none there. */
export function chartNamed(state: DocState, op: Pick<SetChart, "anchor" | "picture">): PartName | null {
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  const at = bound.at.get(op.anchor);
  const story = at === undefined ? undefined : bound.stories[at.story];
  const block = at === undefined ? undefined : story?.story.blocks[at.block];
  const n = bound.view.wdoc.stories.find((x) => x.scope === story?.story.scope)?.named;
  const picture = block === undefined ? undefined : picturesOf(block.source)[op.picture - 1];
  const frame = n === undefined || picture === undefined ? null : frameOf(n, picture.el);
  return story === undefined || n === undefined || frame === null ? null : chartPartOf(state.doc, story.story.part, n, frame);
}

const same = (a: readonly unknown[], b: readonly unknown[]): boolean => a.length === b.length && a.every((x, i) => x === b[i]);

/** Which of the chart's series each one asked for is (standsFor). */
const seriesFrom = (was: ChartShown["series"], asked: readonly ChartFigures[]): (number | null)[] => standsFor<Pick<ChartFigures, "name">>(was, asked, (s) => s.name);

/** The row that gives the series `i` of the chart these values; `k`: its place among those asked for. */
function rowOf(read: ChartRead, shown: ChartShown, s: ChartFigures, i: number | null, k: number, n: number): FigureRow {
  const old = i === null ? undefined : shown.series[i];
  // A series the chart holds shorter than the rest keeps its length where nothing is given past its end.
  const count = i === null ? s.values.length : (read.series[i]?.values.count ?? s.values.length);
  const values = n === old?.values.length && s.values.slice(count).every((v) => v === null) ? s.values.slice(0, count) : s.values;
  const stays = old !== undefined && same(old.values, s.values) ? { stays: true as const } : {};
  // One with no name of its own is called by its place, and by a name once it stands at another.
  const called = old?.name === s.name && (i === k || (i !== null && read.series[i]?.name != null));
  return { name: called ? null : s.name, values, from: i, ...stays };
}

const unmoved = (read: ChartRead, series: readonly FigureRow[]): boolean =>
  series.length === read.series.length && series.every((s, i) => s.stays === true && s.x === undefined && s.name === null && s.from === i);

/** `from`, which of `count` points each one is, where any stands otherwise than before. */
const movedFrom = (from: PointsFrom, count: number): PointsFrom | undefined => (allStay(from, count) ? undefined : from);

/** The points asked of a scatter, each series at x values: those given, else those it has, else those all share. */
function pointsAsked(read: ChartRead, shown: ChartShown, asked: readonly ChartFigures[], path: string): Figures | null | RefusalReason | NotWritten {
  const [from, own] = [seriesFrom(shown.series, asked), ownX(read)];
  const all = shown.series[0]?.x ?? [];
  const xs: (readonly (number | null)[])[] = [];
  const series: FigureRow[] = [];
  for (const [k, s] of asked.entries()) {
    const n = s.values.length;
    const i = from[k] ?? null;
    const was = i === null ? undefined : shown.series[i];
    const had = was?.x;
    const x = s.x ?? [had, own ? undefined : all].find((v) => v?.length === n);
    if (x === undefined || x.length !== n || n === 0) return issue(`${path}.series`, `"${s.name}" has ${n} values and ${x?.length ?? "no"} x values for them`, "an x for each value");
    const others = !same(x, had ?? all);
    if (others && x.includes(null)) return issue(`${path}.series`, `"${s.name}" has a value at no x`, "a number for each x");
    xs.push(x);
    series.push({ ...rowOf(read, shown, s, i, k, n), ...(own && others ? { x } : {}), points: was && movedFrom(pointsByX(was, { x, values: s.values }), was.values.length) });
  }
  const [first = []] = xs;
  if (!own && xs.some((x) => !same(x, first))) return { why: "x", detail: "its series all stand at one line of x values, and these stand at several" };
  const categories = own || same(first, all) ? null : first.flatMap((x) => x ?? []);
  return categories === null && unmoved(read, series) ? null : { categories, series };
}

/** The figures the op leaves the chart with; null where they are those it has. */
function figuresAsked(t: XmlTokens, read: ChartRead, op: SetChart, path: string): Figures | null | RefusalReason | NotWritten {
  const shown = chartShown(t, read);
  if (byX(read)) {
    if (op.categories !== undefined) return issue(`${path}.categories`, "categories for a chart of x values", "an `x` in each series");
    return pointsAsked(read, shown, op.series ?? shown.series, path);
  }
  const had = read.series[0]?.categories;
  const names = categoriesShown(t, read);
  const given = op.categories ?? names;
  const n = given.length;
  if (n === 0 || op.series?.length === 0) return issue(path, "no figures", "at least one category and one series");
  if (op.series === undefined && n !== names.length)
    return issue(`${path}.categories`, `${n} categories for series of ${names.length} values`, `series with ${n} values each`);
  const from = seriesFrom(shown.series, op.series ?? shown.series);
  // Those the application counts for a chart that has none of its own are none to write.
  const counted = had?.kind === "none" && given.every((c, i) => c === String(i + 1));
  const written = categoryPoints(had, given, read.date1904);
  const drawn = written.map((c) => pointText(c, had?.formatCode ?? null, read.date1904));
  const points = movedFrom(standsFor(names, drawn, (c) => c), names.length);
  const series: FigureRow[] = [];
  for (const [k, s] of (op.series ?? shown.series).entries()) {
    if (s.values.length !== n)
      return issue(`${path}.series`, `"${s.name}" has ${s.values.length} values for ${n} categories`, `${n} values`);
    series.push({ ...rowOf(read, shown, s, from[k] ?? null, k, n === names.length ? n : -1), points });
  }
  // The page names the categories of the first series: where another is first, it takes them.
  const first = series[0]?.from ?? 0;
  const others = !same(had?.points ?? [], read.series[first]?.categories.points ?? []) && had?.kind !== "multi";
  const categories = counted || (same(given, names) && !others) ? null : written;
  return categories === null && unmoved(read, series) ? null : { categories, series };
}

/**
 * The title to write in a chart part whose figures are written: the one asked for, else the one the page had where it
 * would go or come by itself, as the name of a chart's one series goes when there are two; undefined for none to write.
 */
function titleAfter(t: XmlTokens, read: ChartRead, xml: string, asked: string | null | undefined): string | null | undefined {
  const then = tokenizeXml(xml);
  if (!then.ok) return asked;
  const [was, now] = [titleShown(t, read), titleShown(then.tokens, readChart(then.tokens))];
  const follows = was.of === "application" || was.of === now.of;
  const want = asked === undefined ? (follows ? now.text : was.text) : asked;
  return want === now.text ? undefined : want;
}

/**
 * The workbook of the chart in `part` holding `bytes`. One that another chart reads as well stays as it is for that one,
 * and this chart gets the new one as a workbook of its own.
 */
function bookEdits(doc: OpenDocument, part: PartName, book: PartName, bytes: Uint8Array): PartEdit[] {
  const shared = packageParts(doc).some((p) => p.name !== part && !p.name.endsWith(".rels") && relationshipsOf(doc, p.name).some((r) => r.part === book));
  const rels = relationshipsPartOf(part);
  const t = shared ? packagePart(doc, rels)?.xml?.tokens : undefined;
  if (t === undefined) return [{ part: book, bytes }];
  const slash = book.lastIndexOf("/") + 1;
  const [stem, ext] = [book.slice(slash, book.lastIndexOf(".")).replace(/\d+$/u, ""), book.slice(book.lastIndexOf(".") + 1)];
  const own = nextPartName(doc, book.slice(0, slash), stem, ext, []);
  const ids = new Set(relationshipsOf(doc, part).flatMap((r) => (r.part === book ? [r.id] : [])));
  const splices = childElements(t, t.root).flatMap((el) => {
    const attributes = attributesOf(t, el);
    const target = attributes.find((a) => a.name === "Target");
    return target !== undefined && attributes.some((a) => a.name === "Id" && ids.has(a.raw)) ? [{ from: target.valueStart, to: target.valueEnd, text: escapeAttribute(own) }] : [];
  });
  return [{ part: rels, text: spliceXml(t.source, splices) }, { part: own, bytes }];
}

export function resolveChart(c: Context, op: SetChart, index: number, id: OpId): Found<ChartPlan> {
  const at = pictureAt(c, op, index);
  if (!at.ok) return at;
  const { target, n, frame } = at.value;
  const { doc } = c.state;
  const part = chartPartOf(doc, target.story.story.part, n, frame);
  const xml = part === null ? undefined : partXml(doc, part);
  if (part === null || xml?.ok !== true)
    return refuse(issue(`ops[${index}].picture`, `picture ${op.picture} of {${op.anchor}} draws no chart`, "a picture that is a chart"));
  const kept = ({ why, detail }: NotWritten): Found<ChartPlan> => refuse({ code: "chart_not_editable", anchor: op.anchor, why, detail });
  const t = xml.xml.tokens;
  const read = readChart(t);
  const asked = op.categories !== undefined || op.series !== undefined;
  const not = read.ex || asked ? kindKept(t, read) : null;
  if (not !== null) return kept(not);
  const figures = asked ? figuresAsked(t, read, op, `ops[${index}]`) : null;
  if (figures !== null && "code" in figures) return refuse(figures);
  if (figures !== null && "why" in figures) return kept(figures);
  const out =
    figures === null
      ? null
      : figuresWritten({ doc, part, tokens: t, read, figures, colours: "series", ground: themeGround(doc), program: "Word", over: true });
  if (out !== null && "why" in out) return kept(out);
  const themed = relationshipsOf(doc, mainDocumentPart(doc)).some((r) => r.type.endsWith("/theme"));
  const spliced = out === null ? t.source : spliceXml(t.source, out.splices);
  const figured = out?.then == null ? spliced : out.then(spliced);
  const title = titleAfter(t, read, figured, op.title);
  const text = title === undefined ? figured : dressed(figured, { title }, { paint: paintOf(themed), themed });
  if (text === t.source) return refuse({ code: "no_change", index, why: "same_text" });
  const plan = { k: "chart" as const, index, op: id, notes: [], target, part };
  if (out === null || out.book === null) return found({ ...plan, book: null, edits: [{ part, text }] });
  const book = openEmbedded(doc, out.book.part);
  const wrote = typeof book === "string" ? { ok: false as const, kept: "workbook" as const, why: book } : writtenBook(book, out.book.cells, out.book.moves, true);
  if (!wrote.ok) return kept({ why: wrote.kept, detail: `its workbook: ${wrote.why}` });
  return found({ ...plan, book: out.book.part, edits: [{ part, text }, ...bookEdits(doc, part, out.book.part, wrote.bytes)] });
}
