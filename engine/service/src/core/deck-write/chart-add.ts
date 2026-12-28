// add_chart: a new bar, column, line, pie or scatter chart on a slide, in an empty placeholder of the slide (which it
// takes the place of, as PowerPoint puts a chart into a content placeholder) or at a box, where the slide's empty
// content placeholder under the box goes; with neither named, in the largest part of its place no other piece's ink
// reaches that holds a chart's least size, refused where none does. Its part comes from core/charts' new chart, in
// the theme's accents and body face; its workbook is the workbook core's starter with the categories and series
// written by the cell writer. A text placeholder that is not a content one gives only its box. Its number format, its
// labels and its title's unit follow chart-look.ts.
import type { RefusalReason } from "@agentic-office/contracts";
import {
  columnLetters,
  type Box,
  type ChartSeriesPlace,
  type DeckChartOp,
  type Emu,
  type OpId,
  type PartName,
} from "@agentic-office/types";
import {
  labelsFitted,
  newChartXml,
  newRefs,
  placeSeries,
  NEW_SHEET,
  writtenBook,
  type BookCell,
  type Ground,
  type OnDark,
} from "../charts/index.ts";
import { prefixFor } from "../deck-refs/run-rels.ts";
import type { Faces } from "../charts/paint.ts";
import { intersect } from "../fit/index.ts";
import { nextPartName } from "../opc/edits.ts";
import { DEFAULT_LIMITS, openPackage } from "../opc/index.ts";
import { masterOf } from "../pml/index.ts";
import { A, P } from "../pml/xml.ts";
import { readWorkbook } from "../sml/index.ts";
import { xlsxStarter } from "../starters/xlsx.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { inPoints, sayCrowded } from "./chart-crowd.ts";
import { darkLook, groundOf, readable } from "./chart-ink.ts";
import { likeChart, type LikeChart } from "./chart-like.ts";
import { chartLook, drawable, type ChartLook } from "./chart-look.ts";
import { CLEAR, crowdedBy, freeParts, underTitle } from "./content-area.ts";
import { deletePiece } from "./delete.ts";
import { facesOn } from "./east-asian-face.ts";
import { relType } from "./parts.ts";
import { wrongUnit } from "./target.ts";
import { nameOf, unitAt, type Unit } from "./units.ts";
import type { DeckWork } from "./work.ts";
import { slideLang } from "./shapes/add.ts";

type AddOp = Extract<DeckChartOp, { op: "add_chart" }>;
type SlideUnit = Extract<Unit, { kind: "slide" }>;

const CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const BOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const CHART_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** The placeholder types a chart takes the place of, keeping their p:ph; any other gives its box alone. */
const CONTENT = new Set(["obj", "chart"]);
/** The layout's placeholders whose place a chart may take when the slide no longer holds them. */
const ROOM = new Set(["obj", "chart", "body", "tbl"]);
const WORDS = {
  bar: "bar",
  column: "column",
  line: "line",
  pie: "pie",
  scatter: "scatter",
} as const;
/** A scatter's category as the x number it names; null for one that names none. */
const xOf = (c: string): number | null => {
  const n = c.trim() === "" ? Number.NaN : Number(c);
  return Number.isFinite(n) ? n : null;
};

const invalid = (
  index: number,
  field: string,
  problem: string,
  expected: string,
): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});

const isEmpty = (p: SlideUnit["slide"]["pieces"][number]): boolean =>
  p.text === null ||
  p.text.paragraphs.every((x) => x.runs.every((r) => r.kind === "text" && r.text.trim() === ""));

interface Place {
  readonly box: Box;
  /** The placeholder it takes the place of, with its index on the slide; -1 for the layout's, which the slide lacks. */
  readonly ph: { readonly i: number; readonly type: string; readonly idx: number } | null;
  /** The index of the slide's empty content placeholder a box sent lies over, which goes; null for none. */
  readonly under: number | null;
}

/**
 * Where the chart goes: the empty placeholder named, else the box, else the slide's first empty content placeholder,
 * else a content placeholder of the layout the slide lacks, else the middle of the slide.
 */
function placeOf(w: DeckWork, slide: SlideUnit, op: AddOp): Place | RefusalReason {
  const empties = slide.slide.pieces
    .map((p, i) => ({ p, i, name: nameOf(w.bound, slide.slide, p) }))
    .filter((x) => x.p.placeholder !== null && x.p.kind === "text" && isEmpty(x.p));
  const pick =
    op.into !== null
      ? empties.find((x) => x.name === op.into)
      : op.box === null
        ? empties.find((x) => CONTENT.has(x.p.placeholder?.type ?? ""))
        : undefined;
  if (op.into !== null && pick === undefined) {
    const layout = w.state.deck.masters
      .flatMap((m) => m.layouts)
      .find((l) => l.part === slide.slide.layout);
    return {
      code: "placeholder_not_found",
      layout: layout?.name ?? "",
      name: op.into,
      placeholders: empties.flatMap((x) => (x.name === null ? [] : [x.name])),
    };
  }
  if (pick !== undefined && pick.p.placeholder !== null)
    return {
      box: underTitle(w, slide, pick.p.box),
      ph: { i: pick.i, type: pick.p.placeholder.type, idx: pick.p.placeholder.idx },
      under: null,
    };
  if (op.box !== null) {
    // A box sent over the slide's empty content placeholder is kept, and the placeholder goes, as a table's does.
    const box = op.box;
    const under = empties.find(
      (x) => CONTENT.has(x.p.placeholder?.type ?? "") && intersect(box, x.p.box) !== null,
    );
    return { box, ph: null, under: under?.i ?? null };
  }
  // A content placeholder of the layout that the slide no longer holds (its piece was deleted) is where it has room.
  const layout = w.state.deck.masters
    .flatMap((m) => m.layouts)
    .find((l) => l.part === slide.slide.layout);
  const held = new Set(slide.slide.pieces.map((p) => p.placeholder?.idx));
  const free = layout?.placeholders.find((x) => ROOM.has(x.type) && !held.has(x.idx));
  // A layout's placeholder with no box of its own takes its master's body placeholder's.
  const room =
    free?.box ??
    masterOf(w.state.deck, slide.slide)?.placeholders.find((p) => p.type === "body")?.box;
  if (free !== undefined && room != null)
    return { box: room, ph: { i: -1, type: free.type, idx: free.idx }, under: null };
  const s = w.state.deck.size;
  return {
    box: {
      x: Math.round(s.cx * 0.1) as Emu,
      y: Math.round(s.cy * 0.25) as Emu,
      w: Math.round(s.cx * 0.8) as Emu,
      h: Math.round(s.cy * 0.62) as Emu,
    },
    ph: null,
    under: null,
  };
}

/** A chart's least height: its plot, its axis labels and its legend. */
export const MIN_CHART: number = Math.round(2.4 * 914_400);
/** A chart's least width: its value axis' labels beside a plot as wide as it is high. */
const MIN_CHART_W = MIN_CHART;

/**
 * The largest part of the chart's place no other piece's ink reaches that holds a chart's least width and height, or
 * the refusal, named by the largest part, when none does.
 */
function clearPlace(w: DeckWork, slide: SlideUnit, p: Place, index: number): Place | RefusalReason {
  const i = p.ph === null || p.ph.i < 0 ? p.under : p.ph.i;
  const taken = i === null ? null : { path: [i] };
  const parts = freeParts(w, { slide, box: p.box, placeholder: taken }, CLEAR);
  if (parts[0] === p.box) return p;
  const box = parts.find((b) => b.w >= MIN_CHART_W && b.h >= MIN_CHART);
  if (box !== undefined) return { ...p, box };
  return crowdedBy(parts[0] ?? { ...p.box, h: 0 as Emu }, index, "a chart", MIN_CHART, MIN_CHART_W);
}

/** The new workbook: the starter with the block's cells written by the workbook core. */
function bookOf(op: AddOp): Uint8Array | string {
  const pkg = openPackage(xlsxStarter(), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = pkg.ok ? readWorkbook(pkg.doc) : null;
  if (!pkg.ok || read?.ok !== true) return "the starter workbook does not open";
  const cell = (col: number, row: number, value: string | number | null): BookCell => ({
    ref: `${NEW_SHEET}!$${columnLetters(col)}$${row}`,
    index: 0,
    value,
  });
  const cells = [
    ...op.categories.map((c, j) => cell(1, j + 2, op.kind === "scatter" ? xOf(c) : c)),
    ...op.series.flatMap((s, i) => [
      cell(i + 2, 1, s.name),
      ...s.values.map((v, j) => cell(i + 2, j + 2, v)),
    ]),
  ];
  const r = writtenBook({ doc: pkg.doc, model: read.model }, cells);
  return r.ok ? r.bytes : r.why;
}

function frameXml(
  w: DeckWork,
  part: PartName,
  place: Place,
  at: { readonly id: number; readonly rid: string; readonly alt: string },
): string | null {
  const t = w.plan.tokens(part);
  const p = prefixFor(t, P);
  const a = prefixFor(t, A);
  if (p === null || a === null) return null;
  const ph =
    place.ph === null || !CONTENT.has(place.ph.type)
      ? `<${p}:nvPr/>`
      : `<${p}:nvPr><${p}:ph${place.ph.type === "obj" ? "" : ` type="${place.ph.type}"`} idx="${place.ph.idx}"/></${p}:nvPr>`;
  const b = place.box;
  return (
    `<${p}:graphicFrame><${p}:nvGraphicFramePr><${p}:cNvPr id="${at.id}" name="Chart ${at.id - 1}" descr="${escapeAttribute(at.alt, '"')}"/>` +
    `<${p}:cNvGraphicFramePr><${a}:graphicFrameLocks noGrp="1"/></${p}:cNvGraphicFramePr>${ph}</${p}:nvGraphicFramePr>` +
    `<${p}:xfrm><${a}:off x="${b.x}" y="${b.y}"/><${a}:ext cx="${b.w}" cy="${b.h}"/></${p}:xfrm>` +
    `<${a}:graphic><${a}:graphicData uri="${CHART_URI}"><c:chart xmlns:c="${CHART_URI}" xmlns:r="${R}" r:id="${at.rid}"/></${a}:graphicData></${a}:graphic></${p}:graphicFrame>`
  );
}

/**
 * The chart part, reading the block its own workbook holds, in its look; a deck always has a theme. A chart the deck
 * holds gives its legend, its title's look, its gridlines, tick marks and axis lines, and, when it draws a value axis,
 * that axis and its data labels; one with no value axis leaves a few bars labelled with none (chart-like.ts). Stacked
 * bars keep their value axis, which reads each stack's total, and a 100% stack's axis reads in percent.
 */
function chartXml(
  op: AddOp,
  look: ChartLook,
  { h: height, w: width }: Box,
  book: string,
  like: LikeChart | null,
  { dark, ground, faces }: { readonly dark: OnDark | null; readonly ground: Ground; readonly faces: Faces },
): string {
  const refs = newRefs(op.categories.length, op.series.length);
  const axis = like?.valueAxis === true;
  const bare = look.labelled && op.stack === undefined;
  const xml = newChartXml({
    kind: op.kind,
    title: look.title,
    categories:
      op.kind === "scatter"
        ? { ref: refs.cats, points: op.categories.map((c) => xOf(c)) }
        : { ref: refs.cats, points: op.categories },
    series: op.series.map((s, i) => ({
      name: { ref: refs.names[i] ?? null, text: s.name },
      values: { ref: refs.values[i] ?? "", points: s.values, formatCode: s.format ?? look.format },
      ...(s.format === undefined ? {} : { labelCode: s.format }),
    })),
    height,
    width,
    book,
    themed: true,
    ground,
    numberFormat: op.stack === "percent" ? null : look.axis,
    labels: op.axes === true ? false : axis ? like?.look.labels === true : bare,
    onLabels: !axis && bare,
    stack: op.stack ?? null,
    ...(like?.legend == null ? {} : { legendAt: like.legend }),
    ...(like === null ? {} : { like: like.look }),
    ...(dark === null ? {} : { dark }),
    faces: like === null ? faces : { eastAsia: faces.eastAsia },
  });
  const places = placesIn(op);
  return labelsFitted(places === null ? xml : placeSeries(xml, places), inPoints({ w: width, h: height }));
}

/** Each series' place where the op draws one otherwise than its kind; null where it draws none so. */
function placesIn(op: AddOp): readonly ChartSeriesPlace[] | null {
  const { kind } = op;
  if ((op.places ?? []).length === 0 || (kind !== "column" && kind !== "line")) return null;
  return op.series.map((s) => op.places?.findLast((x) => x.series === s.name) ?? { as: kind, second: false });
}

/** What a chart is called in its alt text: "Column", "Column and line". */
function kindWords(op: AddOp): string {
  const kinds = [WORDS[op.kind], ...new Set((placesIn(op) ?? []).map((x) => x.as).filter((k) => k !== op.kind))].join(" and ");
  return `${kinds[0]?.toUpperCase() ?? ""}${kinds.slice(1)}`;
}

function checkData(op: AddOp, index: number): RefusalReason | null {
  if (op.categories.length === 0)
    return invalid(
      index,
      "categories",
      "empty",
      "the chart's categories, such as its regions or years",
    );
  if (op.series.length === 0)
    return invalid(index, "series", "empty", 'one or more {"name":…,"values":[…]}');
  const notX = op.kind === "scatter" ? op.categories.find((c) => xOf(c) === null) : undefined;
  if (notX !== undefined)
    return invalid(
      index,
      "categories",
      `"${notX}" in a scatter`,
      "a scatter's categories are its x values: numbers, such as [5, 20, 65]",
    );
  if (op.kind === "pie" && op.series.length > 1)
    return invalid(
      index,
      "series",
      `${op.series.length} series in a pie`,
      "one series: a pie draws one",
    );
  if (op.stack !== undefined && op.kind !== "bar" && op.kind !== "column")
    return invalid(
      index,
      "stack",
      `a ${op.kind} chart's series do not stack`,
      "a bar or column chart",
    );
  const places = placesIn(op);
  if ((op.places ?? []).length > 0 && places === null)
    return invalid(index, "seriesPlaces", `a ${op.kind} chart draws no series as another kind`, "a column or line chart");
  if (places?.every((x) => x.second) === true)
    return invalid(index, "seriesPlaces", "every series on the second axis", "one series at least on the first");
  const bad = op.series.find((s) => s.values.length !== op.categories.length);
  if (bad !== undefined)
    return invalid(
      index,
      "series",
      `"${bad.name}" has ${bad.values.length} values for ${op.categories.length} categories`,
      "one value per category, in order",
    );
  const code = [op.numberFormat, ...op.series.map((s) => s.format)].find((x) => x != null && !drawable(x));
  return code == null
    ? null
    : invalid(
        index,
        "numberFormat",
        `"${code}"`,
        'an Excel code: "#,##0", "$#,##0" or "0.0%"',
      );
}

export function planAddChart(
  w: DeckWork,
  op: AddOp,
  index: number,
  id: OpId,
): RefusalReason | null {
  const r = unitAt(w.bound, op.slide);
  if (!r.ok) return r.reason;
  if (r.value.kind !== "slide") return wrongUnit(r.value, "a slide, for a new chart", null);
  const slide = r.value;
  const data = checkData(op, index);
  if (data !== null) return data;
  const placed = placeOf(w, slide, op);
  if ("code" in placed) return placed;
  const place = op.box === null && op.into === null ? clearPlace(w, slide, placed, index) : placed;
  if ("code" in place) return place;
  const book = bookOf(op);
  if (typeof book === "string") return { code: "core_fault", guard: "post_write_check", id: book };
  const used = [...w.ctx.usedParts, ...w.newNames];
  const chartPart = nextPartName(w.state.doc, "/ppt/charts/", "chart", "xml", used);
  const bookPart = nextPartName(
    w.state.doc,
    "/ppt/embeddings/",
    "Microsoft_Excel_Worksheet",
    "xlsx",
    used,
  );
  w.newNames.push(chartPart, bookPart);
  const part = slide.slide.part;
  const shapeId = w.shapeIds.next(part, w.plan.tokens(part));
  const rid = w.plan.relate(part, relType("chart"), { part: chartPart });
  const bookRid = w.plan.relate(chartPart, relType("package"), { part: bookPart });
  const words = WORDS[op.kind];
  const look = chartLook(op);
  const alt =
    op.alt ??
    `${kindWords(op)} chart${look.title === null ? "" : ` of ${look.title}`}`;
  const xml = frameXml(w, part, place, { id: shapeId, rid, alt });
  if (xml === null)
    return { code: "core_fault", guard: "post_write_check", id: `prefixes of ${part}` };
  const taken = place.ph !== null && place.ph.i >= 0 ? place.ph.i : null;
  const clears = taken ?? place.under;
  if (clears !== null) {
    const a = w.bound.anchorOf(slide.slide.key, "piece", [clears]);
    const ph = a === null ? null : unitAt(w.bound, a);
    if (ph?.ok === true && ph.value.kind === "piece") {
      const gone = deletePiece(w, ph.value, index, id, taken === null);
      if (gone !== null) return gone;
    }
  }
  const held = likeChart(w, slide.slide, words);
  const like = held === null ? null : readable(w, slide.slide, held);
  const on = {
    dark: darkLook(w, slide.slide),
    ground: groundOf(w, slide.slide),
    faces: facesOn(w.state.deck, slide.slide),
  };
  // A chart is written for any file as in en-US.
  const made = chartXml(op, look, place.box, bookRid, like, on).replaceAll(/ lang="en-US"/gu, () => ` lang="${escapeAttribute(slideLang(w, slide.slide.part), '"')}"`);
  w.plan.add(chartPart, made, CHART_TYPE);
  w.plan.copy(bookPart, book, BOOK_TYPE);
  const anchor = w.mint(id);
  sayCrowded(w, anchor, made, place.box);
  w.pieces.push({ op: id, slide: slide.slide, xml, anchor, paragraphs: [], id: shapeId });
  w.facts.made.push({
    op: id,
    anchor,
    kind: "piece",
    slide: w.slideNumber(slide.slide),
    label: `chart, ${words}${look.title === null ? "" : `, "${look.title}"`}`,
    from: null,
  });
  w.declare({ op: id, anchor, kind: "piece", text: null, box: place.box });
  return null;
}
