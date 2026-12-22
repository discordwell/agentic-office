// The scanners of kept parts: just enough of each part to learn which cells it reads and which it occupies. Drawing
// anchors are 0-based (xdr:col 0 is column A), as are VML's x:Row, x:Column and x:Anchor.
import type { Area, SheetKey } from "@agentic-office/types";
import { attributesOf, localName, tagName, textContent } from "../xml/access.ts";
import { decodeAttribute, decodeText } from "../xml/escape.ts";
import { TOKEN, type XmlTokens } from "../xml/tokenize.ts";
import { areasOf, type RefWorld } from "./kept-refs.ts";
import type { SheetArea } from "./model.ts";
import { areaOf } from "./ranges.ts";
import { REL, SML, XDR } from "./strict.ts";
import { attr, descendants, int, kid, kids, nsAttr } from "./xml.ts";

export interface Scan {
  readonly reads: SheetArea[];
  readonly occupies: SheetArea[];
  readonly opaque: boolean;
}

export const NOTHING: Scan = { reads: [], occupies: [], opaque: false };
export const OPAQUE: Scan = { reads: [], occupies: [], opaque: true };

function dedupe(list: readonly SheetArea[]): SheetArea[] {
  const seen = new Set<string>();
  return list.filter((a) => {
    const key = `${a.sheet}:${a.range.top}:${a.range.left}:${a.range.bottom}:${a.range.right}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

/** A list of formula texts read on `host`; a text that cannot be placed makes the scan opaque, and the rest still count. */
export function readsOf(world: RefWorld, texts: readonly string[], host: SheetKey | null): Scan {
  const reads: SheetArea[] = [];
  let opaque = false;
  for (const text of texts) {
    const a = areasOf(world, text, host);
    if (a === null) opaque = true;
    else reads.push(...a);
  }
  return { reads: dedupe(reads), occupies: [], opaque };
}

function corner(t: XmlTokens, el: number | undefined): { row: number; col: number } | null {
  if (el === undefined) return null;
  const col = kid(t, el, "col", XDR);
  const row = kid(t, el, "row", XDR);
  if (col === undefined || row === undefined) return null;
  const c = int(textContent(t, col));
  const r = int(textContent(t, row));
  return c === null || r === null ? null : { row: r + 1, col: c + 1 };
}

/** A spreadsheet drawing: each cell anchor's cells, and each shape's textlink. */
export function scanDrawing(t: XmlTokens, world: RefWorld, host: SheetKey | null): Scan {
  if (host === null) return NOTHING;
  const areas: SheetArea[] = [];
  for (const local of ["twoCellAnchor", "oneCellAnchor"]) {
    for (const a of descendants(t, t.root, local, XDR)) {
      const from = corner(t, kid(t, a, "from", XDR));
      const to = local === "twoCellAnchor" ? corner(t, kid(t, a, "to", XDR)) : from;
      if (from === null || to === null) return OPAQUE;
      areas.push({
        sheet: host,
        range: { top: from.row, left: from.col, bottom: to.row, right: to.col },
      });
    }
  }
  const links = descendants(t, t.root, "sp", XDR).flatMap((sp) => {
    const link = attr(t, sp, "textlink");
    return link === undefined || link === "" ? [] : [link];
  });
  const linked = readsOf(world, links, host);
  return { reads: dedupe([...areas, ...linked.reads]), occupies: [], opaque: linked.opaque };
}

/** A chart: every series, category, title and label reference, whatever its namespace (c:f, c15:f, cx:f). */
export function scanChart(t: XmlTokens, world: RefWorld): Scan {
  const texts: string[] = [];
  for (let i = 0; i < t.count; i++)
    if (
      (t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty) &&
      localName(tagName(t, i)) === "f"
    )
      texts.push(textContent(t, i));
  return readsOf(
    world,
    texts.filter((x) => x.trim() !== ""),
    null,
  );
}

const CLIENT = /<(?:([\w.-]+):)?ClientData\b([^>]*)>([\s\S]*?)<\/(?:[\w.-]+:)?ClientData>/gu;
const FIELD = (name: string): RegExp =>
  new RegExp(`<(?:[\\w.-]+:)?${name}(?:\\s[^>]*)?>([^<]*)</(?:[\\w.-]+:)?${name}>`, "u");
const FORMULA_FIELDS = ["FmlaLink", "FmlaRange", "FmlaGroup", "FmlaTxbx", "FmlaPict"];

/** One VML shape's cells: its note's x:Row and x:Column, and its x:Anchor box (left col, top row, right, bottom). */
function shapeAreas(body: string): Area[] {
  const out: Area[] = [];
  const row = int(FIELD("Row").exec(body)?.[1]);
  const col = int(FIELD("Column").exec(body)?.[1]);
  if (row !== null && col !== null)
    out.push({ top: row + 1, left: col + 1, bottom: row + 1, right: col + 1 });
  const anchor = (FIELD("Anchor").exec(body)?.[1] ?? "").split(",").map((s) => int(s.trim()));
  const [l, , t, , r, , b] = anchor;
  if (anchor.length === 8 && l != null && t != null && r != null && b != null)
    out.push({ top: t + 1, left: l + 1, bottom: b + 1, right: r + 1 });
  return out;
}

/** One VML shape's links to cells: a control's x:FmlaLink, x:FmlaRange and the like. */
function shapeLinks(body: string): string[] {
  return FORMULA_FIELDS.flatMap((name) => {
    const raw = FIELD(name).exec(body)?.[1]?.trim();
    const f = raw === undefined ? "" : decodeText(raw);
    return f === "" ? [] : [f];
  });
}

/** Legacy VML, read as text: a VML part need not be well formed (BrNotClosed.xlsx in POI holds an open <br>). */
export function scanVml(
  text: string,
  world: RefWorld,
  host: SheetKey | null,
): Scan & { readonly controls: boolean } {
  if (host === null) return { ...NOTHING, controls: false };
  const reads: SheetArea[] = [];
  const links: string[] = [];
  let controls = false;
  for (const m of text.matchAll(CLIENT)) {
    const body = m[3] ?? "";
    for (const range of shapeAreas(body)) reads.push({ sheet: host, range });
    const own = shapeLinks(body);
    links.push(...own);
    if (own.length > 0 && /ObjectType\s*=\s*["']([^"']*)["']/u.exec(m[2] ?? "")?.[1] !== "Note")
      controls = true;
  }
  const linked = readsOf(world, links, host);
  return {
    reads: dedupe([...reads, ...linked.reads]),
    occupies: [],
    opaque: linked.opaque,
    controls,
  };
}

export function scanComments(
  t: XmlTokens,
  host: SheetKey | null,
  local: string,
  uri: string,
): Scan {
  if (host === null) return NOTHING;
  const reads = descendants(t, t.root, local, uri).flatMap((c): SheetArea[] => {
    const a = areaOf(attr(t, c, "ref"));
    return a === null ? [] : [{ sheet: host, range: a }];
  });
  return { reads: dedupe(reads), occupies: [], opaque: false };
}

/** A pivot cache's source: a range of a sheet, a name or a table, or ranges to consolidate. */
export function scanCacheSource(t: XmlTokens, world: RefWorld): Scan {
  const source = kid(t, t.root, "cacheSource");
  if (source === undefined) return OPAQUE;
  const type = attr(t, source, "type") ?? "worksheet";
  if (type === "external") return NOTHING;
  const ranges =
    type === "consolidation"
      ? descendants(t, source, "rangeSet", SML)
      : type === "worksheet"
        ? kids(t, source, "worksheetSource")
        : null;
  if (ranges === null) return OPAQUE;
  const texts: string[] = [];
  let unread = false;
  for (const r of ranges) {
    // A source with its own r:id is another workbook's range, which reads no cell here.
    if (nsAttr(t, r, REL, "id") !== undefined) continue;
    const name = attr(t, r, "name");
    const sheet = attr(t, r, "sheet");
    const text =
      name ??
      (sheet === undefined
        ? undefined
        : `'${sheet.replaceAll("'", "''")}'!${attr(t, r, "ref") ?? ""}`);
    if (text === undefined) unread = true;
    else texts.push(text);
  }
  const scan = readsOf(world, texts, null);
  return { ...scan, opaque: scan.opaque || unread };
}

/** A pivot table's <location>, and the page fields Excel draws above it with one empty row between (inferred). */
export function pivotLocation(t: XmlTokens, host: SheetKey | null): SheetArea[] | null {
  const loc = kid(t, t.root, "location");
  const a = loc === undefined ? null : areaOf(attr(t, loc, "ref"));
  if (host === null || loc === undefined || a === null) return null;
  const out: SheetArea[] = [{ sheet: host, range: a }];
  const pages = int(attr(t, loc, "rowPageCount")) ?? 0;
  const across = int(attr(t, loc, "colPageCount")) ?? 1;
  if (pages > 0 && a.top - pages - 1 >= 1)
    out.push({
      sheet: host,
      range: {
        top: a.top - pages - 1,
        left: a.left,
        bottom: a.top - 2,
        right: a.left + 2 * across - 1,
      },
    });
  return out;
}

/** A form control's properties part: its linked cell and its list range. */
export function scanControlProps(t: XmlTokens, world: RefWorld, host: SheetKey | null): Scan {
  const texts = ["fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx"].flatMap((n) => {
    const v = attr(t, t.root, n);
    return v === undefined || v === "" ? [] : [v];
  });
  return readsOf(world, texts, host);
}

/** An ActiveX control kept as a property bag names its linked cells; one kept as a binary stream cannot be read. */
export function scanActiveX(t: XmlTokens, world: RefWorld, host: SheetKey | null): Scan {
  const bag = attributesOf(t, t.root).find((a) => localName(a.name) === "persistence");
  if (bag === undefined || decodeAttribute(bag.raw) !== "persistPropertyBag") return OPAQUE;
  const texts: string[] = [];
  for (let i = 0; i < t.count; i++) {
    if (t.kind[i] !== TOKEN.empty && t.kind[i] !== TOKEN.start) continue;
    const attrs = attributesOf(t, i);
    const name = attrs.find((a) => localName(a.name) === "name");
    const value = attrs.find((a) => localName(a.name) === "value");
    if (
      name !== undefined &&
      value !== undefined &&
      /^(LinkedCell|ListFillRange)$/u.test(decodeAttribute(name.raw))
    )
      texts.push(decodeAttribute(value.raw));
  }
  return readsOf(
    world,
    texts.filter((x) => x !== ""),
    host,
  );
}

/** xl/tables/tableSingleCells: each cell an XML map fills on the host sheet. */
export function scanSingleCells(t: XmlTokens, host: SheetKey | null): Scan {
  if (host === null) return OPAQUE;
  const occupies = descendants(t, t.root, "singleXmlCell", SML).flatMap((c): SheetArea[] => {
    const a = areaOf(attr(t, c, "r"));
    return a === null ? [] : [{ sheet: host, range: a }];
  });
  return { reads: [], occupies, opaque: false };
}

export function anchored(host: SheetKey | null, anchor: Area | undefined): SheetArea[] {
  return host === null || anchor === undefined ? [] : [{ sheet: host, range: anchor }];
}
