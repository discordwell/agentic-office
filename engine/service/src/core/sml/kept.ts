// Kept parts: every part the reader does not model, with the sheet whose relationships reach it, the cells it
// reads and occupies, whether its scan is complete, and whether a reference holder shifts it.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type Area, type PartName, type SheetKey } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  packageParts,
  partBytes,
  partKey,
  partXml,
  relationshipsOf,
  relationshipsSource,
  transitionalType,
} from "../opc/index.ts";
import type { WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { isPlainOther, keptKindOf, lastSegment } from "./kept-kinds.ts";
import type { RefWorld } from "./kept-refs.ts";
import {
  anchored,
  NOTHING,
  OPAQUE,
  pivotLocation,
  readsOf,
  scanActiveX,
  scanCacheSource,
  scanChart,
  scanComments,
  scanControlProps,
  scanDrawing,
  scanSingleCells,
  scanVml,
  type Scan,
} from "./kept-scan.ts";
import type { KeptPart, SheetArea, TableModel } from "./model.ts";
import { THREADED } from "./notes.ts";
import { SML } from "./strict.ts";
import { attr } from "./xml.ts";

export interface Reach {
  readonly part: PartName;
  /** The transitional type of the first relationship that reached it. */
  readonly type: string;
  readonly source: PartName | null;
  readonly sheet: SheetKey | null;
}

/** Every part a relationship reaches, breadth first from the package, with the sheet at the root of its path. */
export function reachAll(
  doc: OpenDocument,
  sheetParts: ReadonlyMap<string, SheetKey>,
): Map<string, Reach> {
  const out = new Map<string, Reach>();
  const queue: { source: PartName | null; sheet: SheetKey | null }[] = [
    { source: null, sheet: null },
  ];
  for (let q = 0; q < queue.length; q++) {
    const at = queue[q];
    if (at === undefined) break;
    for (const r of relationshipsOf(doc, at.source)) {
      if (r.part === null) continue;
      const key = partKey(r.part);
      if (out.has(key)) continue;
      const sheet = sheetParts.get(key) ?? at.sheet;
      out.set(key, { part: r.part, type: transitionalType(r.type), source: at.source, sheet });
      queue.push({ source: r.part, sheet });
    }
  }
  return out;
}

export interface KeptContext {
  readonly doc: OpenDocument;
  readonly world: RefWorld;
  /** Part keys of the parts the reader models. */
  readonly modeled: ReadonlySet<string>;
  readonly reach: ReadonlyMap<string, Reach>;
  readonly tablesByPart: ReadonlyMap<string, TableModel>;
  /** OLE objects' and controls' anchors on their sheet, by the part key of the object. */
  readonly anchors: ReadonlyMap<string, Area>;
  readonly sheetName: (key: SheetKey) => string;
  readonly meter: WorkMeter;
}

function tokens(ctx: KeptContext, part: PartName): XmlTokens | null {
  const r = partXml(ctx.doc, part, ctx.meter);
  return r?.ok === true ? r.xml.tokens : null;
}

function withXml(ctx: KeptContext, part: PartName, scan: (t: XmlTokens) => Scan): Scan {
  const t = tokens(ctx, part);
  return t === null ? OPAQUE : scan(t);
}

function pivotTable(ctx: KeptContext, part: PartName, host: SheetKey | null): Scan {
  const t = tokens(ctx, part);
  const occupies = t === null ? null : pivotLocation(t, host);
  if (occupies === null) return OPAQUE;
  const cache = relationshipsOf(ctx.doc, part).find(
    (r) => lastSegment(r.type) === "pivotCacheDefinition",
  );
  const source =
    cache?.part == null ? OPAQUE : withXml(ctx, cache.part, (c) => scanCacheSource(c, ctx.world));
  return { reads: source.reads, occupies, opaque: source.opaque };
}

function control(ctx: KeptContext, part: PartName, reach: Reach): Scan {
  const type = lastSegment(reach.type);
  const occupies = anchored(reach.sheet, ctx.anchors.get(partKey(part)));
  if (type === "activeXControlBinary") return { ...OPAQUE, occupies };
  const scan =
    type === "ctrlProp"
      ? withXml(ctx, part, (t) => scanControlProps(t, ctx.world, reach.sheet))
      : withXml(ctx, part, (t) => scanActiveX(t, ctx.world, reach.sheet));
  return { ...scan, occupies };
}

function vmlText(ctx: KeptContext, part: PartName): string | null {
  const b = partBytes(ctx.doc, part);
  return b?.ok === true ? new TextDecoder("utf-8").decode(b.bytes) : null;
}

interface Scanned {
  readonly scan: Scan;
  readonly shifts: KeptPart["shifts"];
}
type Scanner = (ctx: KeptContext, part: PartName, reach: Reach) => Scanned;

/** A query table that fills a table sits on the table's range and holds no cell reference of its own: a row change
 * moves the table, and the names holder moves its name with it. One with no table is read through its name. */
function queryTable(ctx: KeptContext, part: PartName, reach: Reach): Scanned {
  const table = reach.source === null ? undefined : ctx.tablesByPart.get(partKey(reach.source));
  if (table !== undefined) {
    const { sheet, ...range } = table.range;
    return { scan: { reads: [], occupies: [{ sheet, range }], opaque: false }, shifts: "rows" };
  }
  const t = tokens(ctx, part);
  const name = t === null ? undefined : attr(t, t.root, "name");
  if (name === undefined) return { scan: OPAQUE, shifts: "no" };
  const found = readsOf(ctx.world, [name], reach.sheet);
  const opaque = found.opaque || found.reads.length === 0;
  return { scan: { reads: [], occupies: found.reads, opaque }, shifts: "no" };
}

function vml(ctx: KeptContext, part: PartName, reach: Reach): Scanned {
  const text = vmlText(ctx, part);
  if (text === null) return { scan: OPAQUE, shifts: "no" };
  const v = scanVml(text, ctx.world, reach.sheet);
  return { scan: v, shifts: v.controls ? "no" : "yes" };
}

const fixed =
  (scan: Scan): Scanner =>
  () => ({ scan, shifts: "no" });

/** Each kind's scanner; a kind with none holds no reference to a cell. */
const SCANNERS: Partial<Readonly<Record<KeptPart["kind"], Scanner>>> = {
  drawing: (ctx, part, reach) =>
    lastSegment(reach.type) === "chartUserShapes"
      ? { scan: NOTHING, shifts: "yes" }
      : { scan: withXml(ctx, part, (t) => scanDrawing(t, ctx.world, reach.sheet)), shifts: "yes" },
  chart: (ctx, part) => ({
    scan: withXml(ctx, part, (t) => scanChart(t, ctx.world)),
    shifts: "yes",
  }),
  vml,
  comments: (ctx, part, reach) => ({
    scan: withXml(ctx, part, (t) => scanComments(t, reach.sheet, "comment", SML)),
    shifts: "yes",
  }),
  threaded_comments: (ctx, part, reach) => ({
    scan: withXml(ctx, part, (t) => scanComments(t, reach.sheet, "threadedComment", THREADED)),
    shifts: "yes",
  }),
  pivot_table: (ctx, part, reach) => ({ scan: pivotTable(ctx, part, reach.sheet), shifts: "no" }),
  pivot_cache: (ctx, part, reach) => ({
    scan:
      lastSegment(reach.type) === "pivotCacheDefinition"
        ? withXml(ctx, part, (t) => scanCacheSource(t, ctx.world))
        : NOTHING,
    shifts: "no",
  }),
  query_table: queryTable,
  control: (ctx, part, reach) => ({ scan: control(ctx, part, reach), shifts: "no" }),
  ole: (ctx, part, reach) => ({
    scan: { ...NOTHING, occupies: anchored(reach.sheet, ctx.anchors.get(partKey(part))) },
    shifts: "no",
  }),
  slicer: fixed(OPAQUE),
  timeline: fixed(OPAQUE),
  other: (ctx, part, reach) => {
    if (lastSegment(reach.type) === "tableSingleCells")
      return { scan: withXml(ctx, part, (t) => scanSingleCells(t, reach.sheet)), shifts: "no" };
    return { scan: isPlainOther(reach.type) ? NOTHING : OPAQUE, shifts: "no" };
  },
};

/** The scan of one kept part, and whether a holder shifts it. A part no relationship reaches is never loaded. */
function scanOf(ctx: KeptContext, part: PartName, reach: Reach | undefined): Scanned {
  if (reach === undefined) return { scan: NOTHING, shifts: "no" };
  const scanner = SCANNERS[keptKindOf(reach.type)];
  return scanner === undefined ? { scan: NOTHING, shifts: "no" } : scanner(ctx, part, reach);
}

const WORDS: Readonly<Record<string, string>> = {
  pivot_table: "pivot table",
  pivot_cache: "pivot cache",
  query_table: "query table",
  threaded_comments: "threaded comments",
  external_link: "external link",
  custom_xml: "custom XML",
  rich_value: "rich values",
  printer_settings: "printer settings",
  calc_chain: "calculation chain",
  cell_metadata: "cell metadata",
  doc_props: "document properties",
  vml: "legacy drawing (VML)",
};

function listed(ctx: KeptContext, areas: readonly SheetArea[]): string {
  const shown = areas.slice(0, 6).map((a) => formatA1(a.range, ctx.sheetName(a.sheet)));
  return areas.length > 6 ? `${shown.join(", ")} and ${areas.length - 6} more` : shown.join(", ");
}

function describe(
  ctx: KeptContext,
  kind: KeptPart["kind"],
  host: SheetKey | null,
  scan: Scan,
): string {
  let out = WORDS[kind] ?? kind;
  if (host !== null) out += ` on ${ctx.sheetName(host)}`;
  if (scan.occupies.length > 0) out += ` at ${listed(ctx, scan.occupies)}`;
  if (scan.reads.length > 0) out += `, reads ${listed(ctx, scan.reads)}`;
  if (scan.opaque) out += ", not fully read";
  return out;
}

export function keptParts(ctx: KeptContext): KeptPart[] {
  const out: KeptPart[] = [];
  for (const p of packageParts(ctx.doc)) {
    const key = partKey(p.name);
    if (
      ctx.modeled.has(key) ||
      key === partKey(CONTENT_TYPES_PART) ||
      relationshipsSource(p.name) !== undefined
    )
      continue;
    const reach = ctx.reach.get(key);
    const kind = keptKindOf(reach?.type ?? null);
    const { scan, shifts } = scanOf(ctx, p.name, reach);
    const host = reach?.sheet ?? null;
    out.push({
      part: p.name,
      kind,
      sheet: host,
      reads: scan.reads,
      occupies: scan.occupies,
      scan: scan.opaque ? "opaque" : "complete",
      shifts,
      description: describe(ctx, kind, host, scan),
    });
  }
  return out;
}
