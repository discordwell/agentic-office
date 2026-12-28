// The parts a sheet has of its own, taken from `theirs`: its charts, each with its frame over the cells where those stand
// in the file made and its series reading them there, and its tables.
import type { Area, PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { nextPartName, relationshipsOf, XML_DECLARATION } from "../opc/index.ts";
import type { HolderBook } from "../refs/index.ts";
import { descendantsNamed } from "../refs/parts/xml.ts";
import { areaText, attrAt, attrSplice, childNamed, childrenNamed, listSplices, localOf, removal, sqrefAreas, textOf, textSplice, tokensOf } from "../refs/sheet-xml.ts";
import { dropFilter, takenFilter, takesFilter } from "../sheet-ops/filter-taken.ts";
import { drawingOf, writeDrawings, type Drawings } from "../sheet-write/charts.ts";
import { relElement } from "../sheet-write/rows.ts";
import type { ChartModel, SheetModel, TableModel } from "../sml/index.ts";
import { SML } from "../sml/strict.ts";
import { relOfType } from "../sml/book-parts.ts";
import { relId } from "../sml/xml.ts";
import { attribute, childElements, elementRange, resolvePrefix, spliceXml, textContent, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import { asksOf, calledNow, calledTheirs, isOne, ledAreas, meets, type KindOf, type Onto } from "./asks.ts";
import type { Carrier } from "./carry.ts";
import { filledFormula, ledFormula, united, type Led, type Routes } from "./formulas.ts";
import { grafted, settingsSaid } from "./graft.ts";
import type { Looks } from "./ink.ts";
import { isTableRead } from "./tables.ts";

export type FrameWhy = "over_another" | "name_taken" | "holds_values" | "read_by_formulas" | "filled_by_query";
export interface FrameOutcome {
  readonly clashed: (item: string, its: string | null, over: readonly Area[]) => "now" | "theirs";
  readonly left: (item: string, why: FrameWhy, over: readonly Area[]) => void;
}

const CHARTS: KindOf<ChartModel> = { name: "charts", alone: false, changes: (t) => t.charts, all: (s) => s.charts, areas: (c) => (c.at === null ? [] : [c.at]) };
export const TABLES: KindOf<TableModel> = { name: "tables", alone: true, changes: (t) => t.tables, all: (s) => s.tables, areas: (t) => [t.range] };
const RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The number that the next shape put into a drawing has: every one in it has its own, those in a group too. */
const nextId = (d: { readonly top: number; readonly frames: readonly string[] }): number => d.top + 1 + d.frames.reduce((n, f) => n + (f.match(/<(?:[\w.-]+:)?cNvPr\b/gu) ?? []).length, 0);

export class Frames {
  readonly #plan: PartPlan;
  readonly #book: HolderBook;
  readonly #theirs: HolderBook;
  /** The files the two sides made theirs from, and what `now` is. */
  readonly #sides: { readonly base: HolderBook; readonly now: HolderBook };
  readonly #carrier: Carrier;
  readonly #looks: Looks;
  readonly #used: string[];
  readonly #drawings: Drawings = new Map();
  /** By a sheet's part: the relationships of its new tables, and its table elements that go. */
  readonly #tabled = new Map<PartName, { readonly rids: string[]; readonly gone: number[] }>();
  #tableId: number;

  constructor(plan: PartPlan, book: HolderBook, sides: { readonly base: HolderBook; readonly theirs: HolderBook; readonly now: HolderBook }, carrier: Carrier, looks: Looks, used: string[]) {
    [this.#plan, this.#book, this.#theirs, this.#sides, this.#carrier, this.#looks, this.#used] = [plan, book, sides.theirs, sides, carrier, looks, used];
    this.#tableId = Math.max(0, ...book.model.sheets.flatMap((s) => s.tables.map((t) => Number(attribute(tokensOf(book.doc, t.part), tokensOf(book.doc, t.part).root, "id") ?? 0))));
  }

  /** `isFilterGone`: the sheet's filter goes with the same write. */
  bring(o: Onto, outcome: FrameOutcome, isFilterGone: boolean): void {
    const made = this.#book.model.sheets.find((s) => s.key === o.key);
    if (made?.part == null) return;
    this.#charts(o, made, made.part, outcome);
    if (o.meanwhile === null) this.#pictures(o, made.part);
    this.#tables(o, made, made.part, outcome, isFilterGone);
  }

  /** What each sheet's new frames and tables are named by, once all are there. */
  finish(): void {
    writeDrawings(this.#plan, this.#drawings);
    for (const [part, { rids, gone }] of this.#tabled) {
      const t = this.#plan.tokens(part);
      const list = childNamed(t, t.root, "tableParts");
      const count = (list === undefined ? 0 : childrenNamed(t, list, "tablePart").length) - gone.length + rids.length;
      const splices =
        count === 0 && list !== undefined
          ? [removal(t, list)]
          : [
              ...gone.map((el) => removal(t, el)),
              ...(rids.length > 0 ? listSplices(t, "tableParts", rids.map((rid) => relElement(t, "tablePart", rid)).join(""), ["extLst"], count) : list === undefined ? [] : [attrSplice(t, list, "count", String(count))]),
            ];
      for (const s of splices) this.#plan.splice(part, s);
    }
  }

  #tablesOf(sheet: PartName): { readonly rids: string[]; readonly gone: number[] } {
    const had = this.#tabled.get(sheet) ?? { rids: [], gone: [] };
    this.#tabled.set(sheet, had);
    return had;
  }

  // Charts.

  #charts(o: Onto, made: SheetModel, part: PartName, outcome: FrameOutcome): void {
    const standing = (c: ChartModel): ChartModel | undefined => made.charts.find((x) => x.part === c.part);
    for (const a of asksOf(CHARTS, o)) {
      const at = a.cut.flatMap((c) => standing(c) ?? [])[0];
      if (a.grew !== null) {
        if (at !== undefined && a.put !== null) this.#spread(at, a.put, o, a.grew === "both" || a.its !== null);
        continue;
      }
      const over = ledAreas(o.routes.theirs, o.sheet.key, a.put?.at == null ? [] : [a.put.at]);
      if (a.put === null && at === undefined) continue;
      const said = a.put === null ? "" : this.#says(a.put, o.routes.theirs, o.sheet);
      const isThere = a.put !== null && made.charts.some((c) => (at === undefined || c === at) && this.#says(c, null, made) === said);
      if (isThere) continue;
      if (a.its !== null && outcome.clashed(a.item, a.its, over.length > 0 ? over : at?.at == null ? [] : [at.at]) === "now") continue;
      if (a.its === null && a.old !== null && a.cut[0] !== undefined && this.#isElsewise(a.old, a.cut[0]) && outcome.clashed(a.item, null, over.length > 0 ? over : at?.at == null ? [] : [at.at]) === "now") continue;
      if (at !== undefined) this.#takeOut(at, a.put, o, a.old !== null && a.put !== null && a.put.series.length === a.old.series.length && a.put.series.every((s, k) => s.values === a.old?.series[k]?.values));
      else if (a.put !== null) {
        const d = drawingOf(this.#plan, part, { used: this.#used, drawings: this.#drawings });
        d.frames.push(this.#frame(a.put, o, d.name, nextId(d)));
      }
    }
  }

  /** The pictures and shapes of a sheet that `theirs` put in, each over the cells it is on there. */
  #pictures(o: Onto, part: PartName): void {
    const from = o.sheet.part === null ? null : (relOfType(relationshipsOf(this.#theirs.doc, o.sheet.part), "drawing")?.part ?? null);
    if (from === null) return;
    const t = tokensOf(this.#theirs.doc, from);
    const anchors = childElements(t, t.root).filter((el) => /Anchor$/u.test(localOf(t, el)) && descendantsNamed(t, "chart", el).length === 0);
    if (anchors.length === 0) return;
    const d = drawingOf(this.#plan, part, { used: this.#used, drawings: this.#drawings });
    // A line between two shapes names them by their numbers.
    const shapes = new Map(anchors.flatMap((el) => descendantsNamed(t, "cNvPr", el)).map((el, k) => [attrAt(t, el, "id")?.value ?? "", String(nextId(d) + k)]));
    for (const anchor of anchors) d.frames.push(this.#anchored(from, anchor, o, d.name, nextId(d), null, shapes));
  }

  /** What a chart shows, with the cells it reads where they stand in the file made. */
  #says(c: ChartModel, routes: Routes | null, on: SheetModel): string {
    const led = (f: string | null): string | null => (f === null || routes === null ? f : (ledFormula(f, on.key, routes)?.text ?? f))?.replaceAll("$", "") ?? null;
    return JSON.stringify([c.kind, c.plots, led(c.title), c.series.map((s) => [led(s.name), led(s.categories), led(s.values)])]);
  }

  /** A chart that stands over what its series read in `theirs`, and where `both` changed it, on both sides, unless one of them has it read other cells. */
  #spread(at: ChartModel, its: ChartModel, o: Onto, both: boolean): void {
    const [t, from] = [this.#plan.tokens(at.part), tokensOf(this.#theirs.doc, its.part)];
    const [mine, others] = [descendantsNamed(t, "f"), descendantsNamed(from, "f")];
    if (mine.length !== others.length) return;
    for (const [k, f] of mine.entries()) {
      const had = textOf(t, f);
      const [led, still] = [ledFormula(textContent(from, others[k] ?? 0), o.sheet.key, o.routes.theirs), had === null ? null : ledFormula(had.text, o.key, o.routes.made)];
      const isOne = (a: Led, b: Led): boolean => { const [x, y] = [a, b].map((l) => [...l.targets.values()][0]?.rect); return x !== undefined && y !== undefined && x.sheet === y.sheet && x.left === y.left && x.right === y.right && x.top <= y.bottom && y.top <= x.bottom; };
      const text = led === null || still === null ? null : !both ? led.text : isOne(still, led) ? united(still, led) : null;
      if (had !== null && text !== null && text !== had.text) this.#plan.splice(at.part, textSplice(had, text));
    }
  }

  /** The frame of a chart that stands goes, or has the other's in its place; `isStill`: that one reads what base's did. */
  #takeOut(at: ChartModel, put: ChartModel | null, o: Onto, isStill: boolean): void {
    const t = this.#plan.tokens(at.drawing);
    const anchor = anchorOf(t, at.rid);
    if (anchor === undefined) return;
    const id = Number(attrAt(t, descendantsNamed(t, "cNvPr", anchor)[0] ?? anchor, "id")?.value ?? 2);
    const frame = frameIn(t, anchor, at.rid);
    // What stands in one group with it is somebody's own: its frame alone goes, or shows the other chart.
    const isGrouped = ["sp", "pic", "cxnSp", "graphicFrame"].flatMap((n) => descendantsNamed(t, n, anchor)).some((el) => el !== frame);
    if (isGrouped && put !== null) {
      const rel = relationshipsOf(this.#plan.doc, at.drawing).find((r) => r.id === at.rid);
      if (rel !== undefined) this.#plan.retarget(at.drawing, rel, this.#carrier.part(put.part, (p) => this.#reading(p, o, isStill ? at : null)));
      return;
    }
    const gone = isGrouped && frame !== undefined ? frame : anchor;
    this.#plan.splice(at.drawing, put === null ? removal(t, gone) : { ...elementRange(t, anchor), text: this.#frame(put, o, at.drawing, id, isStill ? at : null) });
    this.#plan.unrelate(at.drawing, at.rid);
  }

  /** Whether `now` changed something of a chart that its line does not say, as the gap between its bars. */
  #isElsewise(old: ChartModel, its: ChartModel): boolean {
    const { base, now } = this.#sides;
    if (JSON.stringify(base.model.savedBy) !== JSON.stringify(now.model.savedBy)) return false;
    const said = (b: HolderBook, c: ChartModel): string => { const t = tokensOf(b.doc, c.part); return settingsSaid(t, t.root, (local) => local === "title" || local === "legend"); };
    return JSON.stringify([old.kind, old.series.length]) === JSON.stringify([its.kind, its.series.length]) && said(base, old) !== said(now, its);
  }

  /** `over`: the chart that stands in its place, whose lines its series read too. */
  #frame(c: ChartModel, o: Onto, drawing: PartName, id: number, over: ChartModel | null = null): string {
    const t = tokensOf(this.#theirs.doc, c.drawing);
    const anchor = anchorOf(t, c.rid);
    return anchor === undefined ? "" : this.#anchored(c.drawing, anchor, o, drawing, id, over);
  }

  /** An anchor of a drawing of `theirs` as it stands in one of the file made, with the parts it shows. */
  #anchored(from_: PartName, anchor: number, o: Onto, drawing: PartName, id: number, over: ChartModel | null, shapes?: ReadonlyMap<string, string>): string {
    const t = tokensOf(this.#theirs.doc, from_);
    const { theirs } = o.routes;
    const rels = relationshipsOf(this.#theirs.doc, from_);
    const line = (corner: number, axis: "row" | "col"): number => Number(textContent(t, childNamed(t, corner, axis) ?? corner).trim());
    const corners = childrenNamed(t, anchor, "from").concat(childrenNamed(t, anchor, "to"));
    const [from, to] = [corners[0], corners.at(-1)];
    const lines = new Map<number, string>();
    if (from !== undefined && to !== undefined) {
      const area = { top: line(from, "row") + 1, left: line(from, "col") + 1, bottom: line(to, "row") + 1, right: line(to, "col") + 1 };
      const [ends] = ledAreas(theirs, o.sheet.key, [area]);
      // One that keeps its size goes with its first corner.
      const isSized = /^(?:oneCell|absolute)$/u.test(attrAt(t, anchor, "editAs")?.value ?? "");
      const led = ends === undefined || !isSized ? ends : { ...ends, bottom: ends.top + area.bottom - area.top, right: ends.left + area.right - area.left };
      if (led !== undefined)
        for (const [corner, row, col] of [[from, led.top, led.left], [to, led.bottom, led.right]] as const) {
          if (corner === from && corner === to && row !== led.top) continue;
          lines.set(childNamed(t, corner, "row") ?? -1, String(row - 1));
          lines.set(childNamed(t, corner, "col") ?? -1, String(col - 1));
        }
      // One corner and a size hold it: the corner is the first cell's.
      if (led !== undefined && corners.length === 1) {
        lines.set(childNamed(t, from, "row") ?? -1, String(led.top - 1));
        lines.set(childNamed(t, from, "col") ?? -1, String(led.left - 1));
      }
    }
    const kept = new Map<string, string>();
    let ids = id;
    return grafted(t, anchor, {
      prefix: null,
      attr: (el, name, value) => {
        const colon = name.indexOf(":");
        if (localOf(t, el) === "cNvPr" && name === "id") return String(ids++);
        if (name === "id" && /^(?:st|end)Cxn$/u.test(localOf(t, el))) return shapes?.get(value) ?? value;
        if (colon < 0 || resolvePrefix(t, el, name.slice(0, colon)) !== RELS) return value;
        const r = rels.find((x) => x.id === value);
        if (r === undefined) return value;
        const own = kept.get(value) ?? this.#plan.relate(drawing, r.type, r.part === null || r.external ? { url: r.target } : { part: this.#carrier.part(r.part, (p) => this.#reading(p, o, over)) });
        kept.set(value, own);
        return own;
      },
      text: (el, text) => lines.get(el) ?? text,
    });
  }

  /** A chart's part with what its series read where that stands in the file made. */
  #reading(part: PartName, o: Onto, over: ChartModel | null): string | null {
    const source = this.#carrier.source(part);
    if (source === null) return null;
    const t = tokensOf(this.#theirs.doc, part);
    const own = over === null ? null : this.#plan.tokens(over.part);
    const [reads, theirs] = [own === null ? [] : descendantsNamed(own, "f"), descendantsNamed(t, "f")];
    const splices = theirs.flatMap((f, k): XmlSplice[] => {
      const body = textOf(t, f);
      const led = body === null || body.text.trim() === "" ? null : ledFormula(body.text, o.sheet.key, o.routes.theirs);
      if (body === null || led === null) return [];
      const still = own === null || reads.length !== theirs.length ? null : ledFormula(textContent(own, reads[k] ?? 0), o.key, o.routes.made);
      const text = (still === null ? null : united(led, still)) ?? led.text;
      return text === body.text ? [] : [textSplice(body, text)];
    });
    return spliceXml(source, splices);
  }

  // Tables.

  #tables(o: Onto, made: SheetModel, part: PartName, outcome: FrameOutcome, isFilterGone: boolean): void {
    const { model } = this.#book;
    const isRead = (t: TableModel): boolean => isTableRead(this.#book, t);
    const heading = (row: number, col: number): string => { const c = made.cells.get(row, col); return c?.input.kind === "text" ? c.input.s : c?.cached?.kind === "text" ? c.cached.s : c?.cached?.kind === "number" ? String(c.cached.n) : ""; };
    for (const a of asksOf(TABLES, o)) {
      const at = a.cut.flatMap((c) => made.tables.find((x) => x.name === calledNow(o, c.name)) ?? [])[0];
      const [area] = ledAreas(o.routes.theirs, o.sheet.key, a.put === null ? [] : [a.put.range]);
      // One that both have was given its range before (things.ts).
      if ((a.put === null && at === undefined) || a.grew !== null || (a.put !== null && at !== undefined && calledTheirs(o, a.put.name) === at.name)) continue;
      const over = area === undefined ? (at === undefined ? [] : [at.range]) : [area];
      if (a.its !== null && (a.put === null || a.cut.length > 0) && outcome.clashed(a.item, a.its, over) === "now") continue;
      if (at !== undefined && isRead(at)) {
        outcome.left(a.item, "read_by_formulas", over);
        continue;
      }
      if (a.put !== null) {
        const { put } = a;
        if (area === undefined) continue;
        const isStanding = made.tables.some((t) => t.name === calledTheirs(o, put.name) && isOne(t.range, area));
        if (isStanding) continue;
        const filter = isFilterGone ? null : made.autoFilter;
        const taken = filter === null || !meets(filter, area) ? null : takesFilter(filter, area) ? takenFilter(this.#book.doc, made, { ...area, sheet: made.key }) : undefined;
        // A list whose buttons somebody chose rows by keeps them; plain ones are the table's.
        const isInWay = taken === undefined || (taken !== null && taken.columns + taken.sort !== "");
        const why = put.query !== null ? "filled_by_query" : isInWay || this.#isOver(made, at, area, put) || put.columns.some((c, k) => put.header && heading(area.top, area.left + k) !== c.name) ? "over_another" : null;
        if (why !== null) {
          outcome.left(a.item, why, over);
          continue;
        }
        if (taken != null) dropFilter(this.#plan, model, [made]);
        this.#table(put, o, area, part);
      }
      if (at !== undefined) this.#dropTable(at, part);
    }
  }

  #isOver(made: SheetModel, own: TableModel | undefined, area: Area, put: TableModel): boolean {
    return area.right - area.left + 1 !== put.columns.length || made.tables.some((t) => t !== own && meets(t.range, area)) || made.merges.some((m) => meets(m, area));
  }

  #table(put: TableModel, o: Onto, area: Area, sheet: PartName): void {
    const t = tokensOf(this.#theirs.doc, put.part);
    const { theirs } = o.routes;
    const text = grafted(t, t.root, {
      prefix: "",
      attr: (el, name, value) => {
        if (el === t.root && name === "id") return String(++this.#tableId);
        if (el === t.root && (name === "name" || name === "displayName")) return calledTheirs(o, value);
        if (name === "ref") return el === t.root ? areaText(area) : (ledAreas(theirs, o.sheet.key, sqrefAreas(value) ?? []).map(areaText).join(" ") || value);
        if (/dxfId$/iu.test(name)) return String(this.#looks.rule(Number(value)) ?? "") || null;
        return value;
      },
      text: (el, f) => (/Formula$/u.test(localOf(t, el)) ? (filledFormula(f, o.sheet.key, put.range.top + 1, area.top + 1, theirs) ?? f) : f),
    });
    const part = nextPartName(this.#plan.doc, "/xl/tables/", "table", "xml", this.#used);
    this.#used.push(part);
    this.#plan.add(part, `${XML_DECLARATION}${text.replace(/^<table/u, `<table xmlns="${SML}"`)}`, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
    this.#tablesOf(sheet).rids.push(this.#plan.relate(sheet, `${RELS}/table`, { part }));
  }

  #dropTable(at: TableModel, sheet: PartName): void {
    const t = this.#plan.tokens(sheet);
    const list = childNamed(t, t.root, "tableParts");
    const rel = relationshipsOf(this.#plan.doc, sheet).find((r) => r.part === at.part);
    const own = list === undefined ? undefined : childrenNamed(t, list, "tablePart").find((el) => relId(t, el) === rel?.id);
    if (rel === undefined || own === undefined) return;
    this.#plan.unrelate(sheet, rel.id);
    this.#tablesOf(sheet).gone.push(own);
  }
}

/** The frame of the chart `rid` itself, which may stand in a group. */
function frameIn(t: XmlTokens, anchor: number, rid: string): number | undefined {
  return descendantsNamed(t, "graphicFrame", anchor).find((f) => descendantsNamed(t, "chart", f).some((c) => relId(t, c) === rid));
}

/** The anchor of a drawing that holds the frame of the chart `rid`. */
function anchorOf(t: XmlTokens, rid: string): number | undefined {
  let el = descendantsNamed(t, "chart").find((c) => relId(t, c) === rid);
  while (el !== undefined && t.parent[el] !== t.root) el = t.parent[el] ?? undefined;
  return el;
}
