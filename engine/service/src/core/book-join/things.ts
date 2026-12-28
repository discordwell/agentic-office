// What `theirs` did beside the cells brought into the file made, once every line and cell stands: looks, sizes, what is
// hidden, filters, merged cells, rules, links, comments, charts and tables, then the names and the sheets' own settings.
import { formatA1, MAX_COLS, MAX_ROWS, type Area, type SheetKey, type XfIndex } from "@agentic-office/types";
import { itemOf, lookPairs, namesOf, partsOf, printedAreas, settingsOf, thingsOf, type BookDiff, type BookThings, type SettingDiff, type SheetDiff, type ThingsDiff } from "../book-pairs/index.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { relationshipsOf, type PartEdit } from "../opc/index.ts";
import type { HolderBook } from "../refs/index.ts";
import { descendantsNamed } from "../refs/parts/xml.ts";
import { areaText, attrAt, attrSplice, childNamed, childrenNamed, listSplices, removal, rowsOf, sheetDataOf, tokensOf } from "../refs/sheet-xml.ts";
import { written } from "../refs/step.ts";
import { moveStep } from "../sheet-ops/tabs/index.ts";
import { AFTER_NAMES, printEdits } from "../sheet-write/print.ts";
import { rowTagSplices } from "../sheet-write/row-tags.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import { openedEdits, StringTable, visibilityEdits, writeCells, type CellChange } from "../sheet-write/index.ts";
import { colsSplice, layoutEdit, type LineHidden, type RowHeight } from "../sheet-write/layout.ts";
import { readWorkbook, type CellModel, type DefinedName, type PrintFacts, type SheetModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { elementRange, escapeAttribute, spliceXml, type XmlSplice } from "../xml/index.ts";
import { asksOf, calledNow, calledTheirs, isOne, ledAreas, meets, union, type Onto } from "./asks.ts";
import { bringBeside } from "./beside.ts";
import { Carrier } from "./carry.ts";
import { commentsOf, hasWork, putOn, takeOff, type CommentWork } from "./comments.ts";
import { ledFormula, rowsOn, STILL, united, type Routes } from "./formulas.ts";
import { nowOf } from "./parts.ts";
import { Frames, TABLES, type FrameWhy } from "./frames.ts";
import { grafted } from "./graft.ts";
import { Looks } from "./ink.ts";
import type { LeftOut, Spot, ThingClash } from "./join.ts";
import type { MergedLines } from "./lines.ts";
import { headed, resizedTables, untabled } from "./tables.ts";

export interface ThingsAsk {
  readonly book: HolderBook;
  readonly base: HolderBook;
  readonly theirs: HolderBook;
  readonly now: HolderBook;
  readonly did: BookDiff;
  readonly meanwhile: BookDiff;
  readonly prefer: "now" | "theirs";
  readonly wants: (item: string) => boolean;
  /** The sheets that all three have. */
  readonly trios: readonly {
    readonly t: SheetDiff;
    readonly n: SheetDiff;
    readonly rows: MergedLines;
    readonly cols: MergedLines;
    /** Whether the row that a cell of `theirs` stands in comes over as a new one, and the change that put it in, null for one that was there. */
    readonly isFresh: (row: number, col: number) => boolean;
    readonly rowPutIn: (row: number, col: number) => string | null;
  }[];
  /** The sheets that `theirs` put in, by their keys there, where the join made them. */
  readonly added: ReadonlyMap<SheetKey, SheetKey>;
  readonly routes: { readonly theirs: Routes; readonly now: Routes };
  /** The sheet of the file made that the one before a sheet of `theirs` is. */
  readonly before: (s: SheetModel) => SheetKey | null;
}
export interface ThingsMade {
  readonly book: HolderBook;
  readonly clashes: readonly ThingClash[];
  readonly left: readonly LeftOut[];
}

/** Widths in characters, and heights in points, that no reader tells apart. */
const NEAR = 0.35;
const NOTHING: ThingsDiff = { looks: [], widths: [], heights: [], hidden: { rows: [], cols: [] }, merges: [], filter: null, colours: [], lists: [], notes: [], links: [], tables: [], charts: [], shown: [], bare: { rows: [], cols: [] }, stands: new Map() };

export function joinThings(ask: ThingsAsk): ThingsMade {
  const j = new ThingsJoin(ask);
  return { book: j.made(), clashes: j.clashes, left: j.left };
}

class ThingsJoin {
  readonly clashes: ThingClash[] = [];
  readonly left: LeftOut[] = [];
  readonly #ask: ThingsAsk;
  readonly #did: BookThings;
  readonly #meanwhile: BookThings;
  readonly #met = new Set<string>();
  #book: HolderBook;

  constructor(ask: ThingsAsk) {
    this.#ask = ask;
    this.#book = ask.book;
    [this.#did, this.#meanwhile] = [thingsOf(ask.did), thingsOf(ask.meanwhile)];
  }

  made(): HolderBook {
    this.#ranges(this.#ontos());
    this.#bare();
    const ontos = this.#ontos();
    this.#looks();
    this.#sizes();
    if (ontos.length > 0) this.#standing(ontos);
    this.#untabled(ontos);
    this.#names();
    this.#pivots();
    this.#shown();
    this.#places();
    return this.#book;
  }

  #sheet(key: SheetKey): SheetModel | undefined {
    return this.#book.model.sheets.find((s) => s.key === key);
  }
  #write(edits: readonly PartEdit[], what: string): void {
    const book = written(this.#book, edits, what);
    if ("code" in book) throw new Error(`the join does not write ${what}: ${JSON.stringify(book)}`);
    this.#book = book;
  }
  #built(plan: PartPlan, what: string): void {
    const built = plan.build();
    if (!built.ok) throw new Error(`the join does not write ${what}: ${built.refusal.detail}`);
    if (built.parts.length === 0) return;
    const read = readWorkbook(built.doc);
    if (!read.ok) throw new Error(`the join does not read ${what}: ${read.refusal.detail}`);
    this.#book = { doc: built.doc, model: read.model };
  }

  /** Both sides changed one thing: told once, and which of the two stands. */
  #clash(item: string, its: string | null, sheet: SheetKey | null, over: ThingClash["over"]): "now" | "theirs" {
    const { prefer } = this.#ask;
    if (!this.#met.has(item)) this.clashes.push({ item, of: "thing", its, sheet, over, stands: prefer });
    this.#met.add(item);
    return prefer;
  }

  /** Each sheet that has things to bring, with the one it goes on. */
  #ontos(): Onto[] {
    const { trios, added, wants, theirs } = this.#ask;
    const routes = { ...this.#ask.routes, made: stillIn(this.#book) };
    const kept = trios.map(({ t, n, cols, isFresh, rowPutIn }): Onto => ({
      sheet: t.now,
      did: this.#did.sheets.get(t) ?? NOTHING,
      lines: t.map,
      isNew: (row, col) => isFresh(row, col) || cols.fresh.has(col),
      newLine: (row, col) => [rowPutIn(row, col) ?? "", t.map.cols.from(col) === null ? itemOf.added(t, "cols", col) : ""].find((x) => x !== "" && wants(x)) ?? null,
      meanwhile: { s: n, did: this.#meanwhile.sheets.get(n) ?? NOTHING },
      key: n.now.key,
      routes,
      item: (kind, k) => { const item = itemOf.thing(t, kind, k); return wants(item) ? item : null; },
    }));
    const news = [...added].flatMap(([its, key]): Onto[] => {
      const sheet = theirs.model.sheets.find((s) => s.key === its);
      return sheet === undefined ? [] : [{ sheet, did: NOTHING, lines: null, isNew: () => true, newLine: () => null, meanwhile: null, key, routes, item: () => null }];
    });
    return [...kept, ...news];
  }

  /** The tables that both have over the cells of both, and a heading over each column of every one. */
  #ranges(ontos: readonly Onto[]): void {
    const asks = [];
    for (const o of ontos) {
      const made = this.#sheet(o.key);
      for (const a of made === undefined ? [] : asksOf(TABLES, o)) {
        const table = a.cut.flatMap((c) => made?.tables.find((x) => x.name === calledNow(o, c.name)) ?? [])[0];
        const [area] = ledAreas(o.routes.theirs, o.sheet.key, a.put === null ? [] : [a.put.range]);
        if (made === undefined || a.put === null || table === undefined || area === undefined || calledTheirs(o, a.put.name) !== table.name) continue;
        const range = a.grew === "theirs" || (a.grew === null && a.its === null && !a.isLedNow) ? area : union(table.range, area);
        if (isOne(range, table.range)) continue;
        const others = made.tables.some((t) => t !== table && meets(t.range, range)) || made.merges.some((m) => meets(m, range) && !meets(m, table.range));
        if (range.top !== table.range.top || range.left !== table.range.left || others) this.left.push({ item: a.item, sheet: o.key, at: spotOf(o, [range]), why: "over_another" });
        else asks.push({ sheet: made, table, range });
      }
    }
    this.#book = resizedTables(this.#book, asks);
    for (const o of ontos) {
      const s = this.#sheet(o.key);
      // A sheet that nothing came to keeps what it has.
      if (s !== undefined && s.tables.length > 0 && this.#ask.now.model.sheets.find((x) => x.key === o.key)?.cells !== s.cells) this.#book = headed(this.#book, o.key);
    }
  }

  /** The last lines that `theirs` took out: emptied by now, they leave no size and no look behind. */
  #bare(): void {
    const { trios, wants, routes } = this.#ask;
    for (const { t, n } of trios) {
      const { rows, cols } = this.#did.sheets.get(t)?.bare ?? NOTHING.bare;
      if (rows.length + cols.length === 0) continue;
      const [made, route] = [this.#sheet(n.now.key), routes.now.sheets.get(n.now.key)];
      if (made?.part == null || route === undefined) continue;
      const isFilled = (c: CellModel | undefined): boolean => c !== undefined && (c.input.kind !== "empty" || c.cached !== null);
      const lines = (axis: "rows" | "cols", from: readonly number[]): Set<number> =>
        new Set(from.flatMap((base) => {
          const own = n.map[axis].to(base);
          const line = own === null || !wants(itemOf.removed(t, axis, base)) ? null : (axis === "rows" ? route.rows : route.cols).at(own);
          const holds = line !== null && (axis === "rows" ? made.cells.row(line).some(isFilled) : made.cells.rowNumbers().some((r) => isFilled(made.cells.get(r, line))));
          return line === null || holds ? [] : [line];
        }));
      const [goneRows, goneCols] = [lines("rows", rows), lines("cols", cols)];
      const tokens = tokensOf(this.#book.doc, made.part);
      const splices: XmlSplice[] = rowsOf(tokens, sheetDataOf(tokens)).flatMap((r) => (goneRows.has(r.row) ? [removal(tokens, r.el)] : r.cells.filter((c) => goneCols.has(c.col)).map((c) => removal(tokens, c.el))));
      const sized = [...goneCols].filter((c) => made.cols.has(c));
      if (sized.length > 0) splices.push(colsSplice(tokens, new Map(sized.map((c) => [c, (a) => { a.clear(); a.set("width", String(made.defaultWidth)); }])), cellPrefix(tokens)));
      if (splices.length > 0) this.#write([{ part: made.part, text: spliceXml(tokens.source, splices) }], "lines that are gone");
    }
  }

  // Looks of cells.

  #looks(): void {
    const { trios, theirs, wants, routes, did, meanwhile, prefer, added } = this.#ask;
    const looks = new Looks(theirs, this.#book);
    const [dressed, others] = [lookPairs(did), lookPairs(meanwhile)];
    const writes: CellChange[] = [];
    const lines: LineLook[] = [];
    for (const { t, n } of trios) {
      const [route, made] = [routes.theirs.sheets.get(t.now.key), this.#sheet(n.now.key)];
      const own = this.#meanwhile.sheets.get(n)?.looks ?? [];
      if (route === undefined || made === undefined) continue;
      const xfOf = (s: SheetModel, row: number, col: number): XfIndex => s.cells.get(row, col)?.xf ?? s.rows.get(row)?.xf ?? s.cols.get(col)?.xf ?? (0 as XfIndex);
      for (const [k, l] of (this.#did.sheets.get(t)?.looks ?? []).entries()) {
        const item = itemOf.thing(t, "looks", k);
        if (!wants(item)) continue;
        const parts = dressed.changed(l.was, l.is);
        const its = partsOf(theirs.model.styles, l.is);
        const [isCols, isRows] = [l.now.top === 1 && l.now.bottom === MAX_ROWS, l.now.left === 1 && l.now.right === MAX_COLS];
        if (isCols || isRows) {
          this.#wholeLines(made, isCols ? "cols" : "rows", isCols ? [l.now.left, l.now.right] : [l.now.top, l.now.bottom], isCols ? route.cols.at : route.rows.at, (xf) => looks.onto(xf, l.is, parts), writes, lines);
          continue;
        }
        for (let row = l.now.top; row <= l.now.bottom; row++)
          for (let col = l.now.left; col <= l.now.right; col++) {
            const [r, c] = [rowsOn(route, col).at(row), route.cols.at(col)];
            if (r === null || c === null) continue;
            const was = { row: l.old.top + row - l.now.top, col: l.old.left + col - l.now.left };
            const its_ = nowOf(n, was);
            let bring = parts;
            if (its_ !== null) {
              const { row: nr, col: nc } = its_;
              const xf = xfOf(n.now, nr, nc);
              const mine = partsOf(meanwhile.now.styles, xf);
              const both = others.changed(xfOf(n.old, was.row, was.col), xf).filter((p) => parts.includes(p) && JSON.stringify(mine.get(p) ?? null) !== JSON.stringify(its.get(p) ?? null));
              const at = own.findIndex((x) => nr >= x.now.top && nr <= x.now.bottom && nc >= x.now.left && nc <= x.now.right);
              if (both.length > 0 && at >= 0) {
                this.#clash(item, itemOf.thing(n, "looks", at), made.key, ledAreas(routes.theirs, t.now.key, [l.now]));
                if (prefer === "now") bring = parts.filter((p) => !both.includes(p));
              }
            }
            const had = xfOf(made, r, c);
            const xf = looks.onto(had, l.is, bring);
            if (xf !== had) writes.push({ at: { sheet: made.key, row: r, col: c }, xf });
          }
      }
    }
    // A line that is new, and those of a sheet that is, have the looks that cells nobody has filled yet take.
    const own = (s: SheetModel, key: SheetKey, axis: "rows" | "cols", from: readonly number[], at: (n: number) => number | null): void => {
      for (const n of from) {
        const [xf, line] = [s[axis].get(n)?.xf ?? null, at(n)];
        if (xf !== null && line !== null) lines.push({ sheet: key, axis, line, xf: looks.of(xf) });
      }
    };
    for (const { t, n, rows, cols } of trios) {
      const route = routes.theirs.sheets.get(t.now.key);
      if (route === undefined || this.#sheet(n.now.key) === undefined) continue;
      own(t.now, n.now.key, "rows", [...rows.fresh], route.rows.at);
      own(t.now, n.now.key, "cols", [...cols.fresh], route.cols.at);
    }
    for (const [its, key] of added) {
      const s = theirs.model.sheets.find((x) => x.key === its);
      if (s === undefined) continue;
      own(s, key, "rows", [...s.rows.keys()], (x) => x);
      own(s, key, "cols", [...s.cols.keys()], (x) => x);
    }
    if (writes.length + lines.length === 0) return;
    const { doc, model } = this.#book;
    const styles = looks.writer.edit();
    // One cell may have the look of its column and one of its own: the last holds.
    const cells = [...new Map(writes.map((w) => [`${w.at.sheet} ${w.at.row},${w.at.col}`, w])).values()];
    this.#write([...writeCells(doc, model, cells, new StringTable(doc, model)), ...(styles === null ? [] : [styles])], "looks");
    for (const [key, own] of Map.groupBy(lines, (l) => l.sheet)) {
      const part = this.#sheet(key)?.part;
      if (part == null) continue;
      const t = tokensOf(this.#book.doc, part);
      const cols = new Map(own.filter((l) => l.axis === "cols").map((l) => [l.line, (a: Map<string, string>) => { a.set("style", String(l.xf)); if (!a.has("width")) a.set("width", String(this.#sheet(key)?.defaultWidth ?? 9)); }] as const));
      const rows = new Map(own.filter((l) => l.axis === "rows").map((l) => [l.line, { s: String(l.xf), customFormat: "1" }] as const));
      this.#write([{ part, text: spliceXml(t.source, [...(cols.size === 0 ? [] : [colsSplice(t, cols, cellPrefix(t))]), ...(rows.size === 0 ? [] : rowTagSplices(t, rows, cellPrefix(t)))]) }], "looks of lines");
    }
  }

  /** Whole columns or rows given a look, and with them the cells that stand in them. */
  #wholeLines(made: SheetModel, axis: "rows" | "cols", [first, last]: readonly [number, number], at: (n: number) => number | null, onto: (xf: XfIndex) => XfIndex, writes: CellChange[], lines: LineLook[]): void {
    for (let n = first; n <= last; n++) {
      const line = at(n);
      if (line === null) continue;
      const had = made[axis].get(line)?.xf ?? (0 as XfIndex);
      const xf = onto(had);
      if (xf !== had) lines.push({ sheet: made.key, axis, line, xf });
      const cells = axis === "rows" ? made.cells.row(line) : made.cells.rowNumbers().flatMap((r) => made.cells.get(r, line) ?? []);
      for (const c of cells) { const to = onto(c.xf); if (to !== c.xf) writes.push({ at: c.at, xf: to }); }
    }
  }

  // Widths, heights, what is hidden.

  #sizes(): void {
    const { trios, added, theirs, wants, routes } = this.#ask;
    for (const { t, n, rows, cols } of trios) {
      const [route, made, d, own] = [routes.theirs.sheets.get(t.now.key), this.#sheet(n.now.key), this.#did.sheets.get(t), this.#meanwhile.sheets.get(n)];
      if (route === undefined || made === undefined || d === undefined) continue;
      const set = new Sizes();
      const s = t.now;
      const byItem = <T>(kind: "widths" | "heights", lines: readonly { readonly old: number; readonly now: number; readonly is: T }[], its: readonly { readonly old: number; readonly is: T }[] | undefined, alike: (a: T, b: T) => boolean, put: (line: number, is: T, from: number) => void): void => {
        const item = itemOf.thing(t, kind, 0);
        if (!wants(item)) return;
        for (const l of lines) {
          const to = (kind === "widths" ? route.cols : route.rows).at(l.now);
          const mine = its?.find((x) => x.old === l.old);
          if (to === null || (mine !== undefined && alike(mine.is, l.is))) continue;
          if (mine !== undefined && this.#clash(item, itemOf.thing(n, kind, 0), made.key, []) === "now") continue;
          put(to, l.is, l.now);
        }
      };
      const near = (a: number | null, b: number | null): boolean => a === b || (a !== null && b !== null && Math.abs(a - b) <= NEAR);
      byItem("widths", d.widths, own?.widths, near, (c, w) => void set.widths.set(c, w));
      for (const [axis, kind, at] of [["cols", "hidden-cols", route.cols.at], ["rows", "hidden-rows", route.rows.at]] as const)
        for (const [k, l] of d.hidden[axis].entries()) {
          if (!wants(itemOf.thing(t, kind, k))) continue;
          for (let n = 0; n < l.count; n++) {
            const line = at(l.now + n);
            if (line !== null && (made[axis].get(line)?.hidden ?? false) !== l.hidden) set.hidden.push({ axis, line, hidden: l.hidden });
          }
        }
      byItem("heights", d.heights, own?.heights, near, (r, h, from) => void set.heights.set(r, h === null ? { to: s.rows.get(from)?.size ?? s.defaultHeight ?? USUAL, custom: false, by: "fit" } : { to: h, custom: true }));
      // A line that is new comes with its size.
      set.take(s, made, [...rows.fresh], [...cols.fresh], route.rows.at, route.cols.at);
      this.#layout(made, set, undefined);
    }
    for (const [its, key] of added) {
      const [s, made] = [theirs.model.sheets.find((x) => x.key === its), this.#sheet(key)];
      if (s === undefined || made?.part == null || s.part === null) continue;
      const set = new Sizes();
      set.take(s, made, [...s.rows.keys()], [...s.cols.keys()], (r) => r, (c) => c);
      this.#layout(made, set, s.frozen ?? undefined);
      this.#settings(s, key);
    }
  }

  #layout(s: SheetModel, set: Sizes, frozen: SheetModel["frozen"] | undefined): void {
    if (set.isEmpty && frozen === undefined) return;
    this.#write([layoutEdit(this.#book.doc, s, set.widths, frozen ?? undefined, set.heights, set.hidden)], "sizes");
  }

  /** A sheet that is new has its pages, its usual sizes, its tab's colour and its grid as they are in `theirs`. */
  #settings(s: SheetModel, key: SheetKey): void {
    const made = this.#sheet(key);
    if (made?.part == null || s.part === null) return;
    const [t, from] = [tokensOf(this.#book.doc, made.part), tokensOf(this.#ask.theirs.doc, s.part)];
    const p = cellPrefix(t);
    const splices: XmlSplice[] = [];
    const [usual, its] = [childNamed(t, t.root, "sheetFormatPr"), childNamed(from, from.root, "sheetFormatPr")];
    if (usual !== undefined && its !== undefined) splices.push({ ...elementRange(t, usual), text: grafted(from, its, { prefix: p }) });
    const tab = childNamed(from, from.root, "sheetPr");
    const colour = tab === undefined ? undefined : childNamed(from, tab, "tabColor");
    const first = t.start[t.root + 1] ?? 0;
    if (colour !== undefined && childNamed(t, t.root, "sheetPr") === undefined) splices.push({ from: first, to: first, text: `<${p}sheetPr>${grafted(from, colour, { prefix: p })}</${p}sheetPr>` });
    const views = childNamed(from, from.root, "sheetViews");
    const [view, own] = [views === undefined ? undefined : childNamed(from, views, "sheetView"), childNamed(t, childNamed(t, t.root, "sheetViews") ?? t.root, "sheetView")];
    if (view !== undefined && own !== undefined) {
      const at = t.nameEnd[own] ?? 0;
      const shows = ["showGridLines", "showRowColHeaders", "showZeros", "rightToLeft", "zoomScale", "zoomScaleNormal", "view"].flatMap((name) => { const v = attrAt(from, view, name)?.value; return v === undefined || attrAt(t, own, name) !== null ? [] : [` ${name}="${escapeAttribute(v, '"')}"`]; });
      if (shows.length > 0) splices.push({ from: at, to: at, text: shows.join("") });
    }
    const lock = childNamed(from, from.root, "sheetProtection");
    const data = childNamed(t, t.root, "sheetData");
    if (lock !== undefined && data !== undefined && childNamed(t, t.root, "sheetProtection") === undefined) { const { to } = elementRange(t, data); splices.push({ from: to, to, text: grafted(from, lock, { prefix: p }) }); }
    if (splices.length > 0) this.#write([{ part: made.part, text: spliceXml(t.source, splices) }], "settings");
    const now = this.#sheet(key);
    if (now !== undefined) this.#printed(now, s.print);
  }

  // What stands on the cells.

  #standing(ontos: readonly Onto[]): void {
    const { base, theirs, now } = this.#ask;
    const sides = { base, theirs, now };
    const plan = new PartPlan(this.#book.doc);
    const looks = new Looks(theirs, this.#book);
    const used: string[] = [];
    const outcomeOn = (o: Onto) => ({
      clashed: (item: string, its: string | null, over: ThingClash["over"]) => this.#clash(item, its, o.key, over),
      left: (item: string, why: FrameWhy, over: ThingClash["over"]) => void this.left.push({ item, sheet: o.key, at: spotOf(o, over), why }),
    });
    const frames = new Frames(plan, this.#book, sides, new Carrier(plan, theirs.doc, used), looks, used);
    const comments: CommentWork[] = [];
    const last: (() => void)[] = [];
    for (const o of ontos) {
      const outcome = outcomeOn(o);
      const { last: ext, isFilterGone } = bringBeside(plan, this.#book, sides, o, looks, outcome);
      const part = this.#sheet(o.key)?.part;
      if (part != null) last.push(() => { for (const s of ext) plan.splice(part, s); });
      frames.bring(o, outcome, isFilterGone);
      comments.push(commentsOf(o, this.#book, outcome.clashed));
    }
    const work = comments.filter(hasWork);
    takeOff(plan, this.#book, work);
    // A sheet's part has its tables after its drawings, and its extensions after those.
    frames.finish();
    for (const put of last) put();
    const styles = looks.writer.edit();
    if (styles !== null && "text" in styles) plan.copy(styles.part, new TextEncoder().encode(styles.text), null);
    this.#built(plan, "what stands on the cells");
    if (work.length === 0) return;
    const next = new PartPlan(this.#book.doc);
    putOn(next, this.#book, theirs, work);
    this.#built(next, "comments");
  }

  /** Formulas of `theirs` that name a table which `now` has not, and which could not be put there, read its cells. */
  #untabled(ontos: readonly Onto[]): void {
    for (const o of ontos)
      for (const table of o.sheet.tables) {
        const name = calledTheirs(o, table.name);
        const [on, [area]] = [this.#sheet(o.key), ledAreas(o.routes.theirs, o.sheet.key, [table.range])];
        if (on === undefined || area === undefined || this.#book.model.sheets.some((s) => s.tables.some((t) => t.name.toLowerCase() === name.toLowerCase()))) continue;
        this.#book = untabled(this.#book, on, name, table, area);
      }
  }

  // Names.

  #names(): void {
    const { theirs, wants, routes, added, did } = this.#ask;
    const asks: { readonly item: string; readonly put: DefinedName | null; readonly old: DefinedName | null; readonly grew: boolean }[] = this.#did.names.flatMap((c, k) => (wants(itemOf.name(k)) ? [{ item: itemOf.name(k), put: c.now, old: c.old, grew: c.grew === true }] : []));
    for (const n of theirs.model.names) if (n.scope !== null && added.has(n.scope) && n.builtin === null) asks.push({ item: "", put: n, old: null, grew: false });
    if (asks.length === 0) return;
    const { doc, model } = this.#book;
    const [t, from] = [tokensOf(doc, model.part), tokensOf(theirs.doc, theirs.model.part)];
    const elements = (x: typeof t): number[] => { const list = childNamed(x, x.root, "definedNames"); return list === undefined ? [] : childrenNamed(x, list, "definedName"); };
    const [els, itsEls] = [elements(t), elements(from)];
    /** The sheet of the file made that a name of a version is for; undefined where that is not there. */
    const scoped = (n: DefinedName, by: Routes): SheetKey | null | undefined => (n.scope === null ? null : (by.sheets.get(n.scope)?.to?.key ?? undefined));
    const find = (name: string, scope: SheetKey | null): DefinedName | undefined => model.names.find((x) => x.name.toLowerCase() === name.toLowerCase() && x.scope === scope);
    const splices: XmlSplice[] = [];
    const fresh: string[] = [];
    let gone = 0;
    for (const a of asks) {
      const its = this.#meanwhile.names.findIndex((x) => (a.old !== null ? x.old === a.old : x.old === null && x.now?.name.toLowerCase() === a.put?.name.toLowerCase()));
      const mine = its < 0 ? undefined : this.#meanwhile.names[its];
      const host = (n: DefinedName): SheetKey => n.scope ?? theirs.model.sheets[0]?.key ?? (0 as SheetKey);
      const scope = a.put === null ? (a.old === null ? null : baseScope(did, a.old)) : a.put.scope;
      const to = scope === null ? null : routes.theirs.sheets.get(scope)?.to?.key;
      if (to === undefined) continue;
      const standing = mine?.now != null && scoped(mine.now, routes.now) !== undefined ? find(mine.now.name, scoped(mine.now, routes.now) ?? null) : find(a.old?.name ?? a.put?.name ?? "", to);
      const led = a.put === null ? null : ledFormula(a.put.formula, host(a.put), routes.theirs);
      const el = standing === undefined ? undefined : els[model.names.indexOf(standing)];
      if (a.put !== null && standing === undefined && model.sheets.some((s) => s.tables.some((x) => x.name.toLowerCase() === a.put?.name.toLowerCase()))) {
        this.left.push({ item: a.item, sheet: null, at: null, why: "name_taken" });
        continue;
      }
      if (a.put !== null && led !== null && standing?.formula === led.text && standing.name === a.put.name) continue;
      if (a.grew) {
        const still = standing === undefined ? null : ledFormula(standing.formula, standing.scope ?? model.sheets[0]?.key ?? (0 as SheetKey), stillIn(this.#book));
        // Where `now` left it alone it is over what `theirs` has it over, and that may be less.
        const both = led === null || still === null ? null : mine === undefined ? led.text : united(led, still);
        if (both === null || el === undefined || both === standing?.formula) continue;
        splices.push({ ...elementRange(t, el), text: grafted(t, el, { prefix: cellPrefix(t), text: () => both }) });
        continue;
      }
      if (mine !== undefined && mine.grew !== true && !(a.put === null && mine.now === null) && this.#clash(a.item, itemOf.name(its), null, []) === "now") continue;
      const own = a.put === null ? undefined : itsEls[theirs.model.names.indexOf(a.put)];
      const place = to === null ? null : model.sheets.findIndex((s) => s.key === to);
      const text = a.put === null || own === undefined || led === null ? "" : grafted(from, own, { prefix: cellPrefix(t), attr: (_, name, value) => (name === "localSheetId" ? String(place ?? value) : value), text: () => led.text });
      if (el !== undefined) {
        splices.push(text === "" ? removal(t, el) : { ...elementRange(t, el), text });
        if (text === "") gone++;
      } else if (text !== "") fresh.push(text);
    }
    const list = childNamed(t, t.root, "definedNames");
    if (list !== undefined && gone === els.length && fresh.length === 0 && gone > 0) this.#write([{ part: model.part, text: spliceXml(t.source, [removal(t, list)]) }], "names");
    else if (splices.length + fresh.length > 0) this.#write([{ part: model.part, text: spliceXml(t.source, [...splices, ...(fresh.length === 0 ? [] : listSplices(t, "definedNames", fresh.join(""), AFTER_NAMES))]) }], "names");
  }

  // The sheets themselves.

  #shown(): void {
    const { trios, added, theirs, wants } = this.#ask;
    for (const { t, n } of trios) {
      const item = itemOf.sheet(t);
      const d = this.#did.sheets.get(t)?.shown ?? [];
      if (d.length === 0 || !wants(item)) continue;
      const own = this.#meanwhile.sheets.get(n)?.shown ?? [];
      const [key, route] = [n.now.key, this.#ask.routes.theirs.sheets.get(t.now.key)];
      const printed = new Map<string, unknown>();
      for (const x of d) {
        const mine = own.find((y) => y.key === x.key);
        const is = route === undefined ? x.is : ledSetting(x, (areas) => ledAreas(this.#ask.routes.theirs, t.now.key, areas));
        const made = this.#sheet(key);
        const has = made === undefined ? undefined : settingsOf(made).get(x.key);
        if (JSON.stringify(is ?? null) === JSON.stringify(has ?? null)) continue;
        if (mine !== undefined && mine.grew !== true && x.grew !== true && this.#clash(item, itemOf.sheet(n), key, []) === "now") continue;
        if (mine !== undefined && x.grew === true && mine.grew !== true) continue;
        if (x.key === "visible") this.#visible(key, is === true);
        else if (x.key === "frozen") this.#frozen(key, is as SheetModel["frozen"]);
        else printed.set(x.key, x.grew === true && mine?.grew === true ? bothOver(x.key, is, has) : is);
      }
      const s = this.#sheet(key);
      if (printed.size > 0 && s !== undefined) this.#printed(s, withSettings(s.print, printed));
    }
    for (const [its, key] of added) if (theirs.model.sheets.find((s) => s.key === its)?.state !== "visible") this.#visible(key, false);
  }

  #visible(key: SheetKey, on: boolean): void {
    const { doc, model } = this.#book;
    // A workbook shows one sheet at least.
    if (!on && !model.sheets.some((s) => s.key !== key && s.state === "visible")) return;
    this.#write(visibilityEdits(doc, model, key, on ? "visible" : "hidden"), "what is hidden");
  }
  #frozen(key: SheetKey, frozen: SheetModel["frozen"]): void {
    const s = this.#sheet(key);
    if (s !== undefined) this.#write([layoutEdit(this.#book.doc, s, new Map(), frozen ?? { rows: 0, cols: 0 })], "panes");
  }
  #printed(s: SheetModel, to: PrintFacts): void {
    const { doc, model } = this.#book;
    if (s.part !== null) this.#write(printEdits(doc, model, [{ sheet: s, index: model.sheets.indexOf(s), to }]), "pages");
  }

  // What pivot tables count.

  #pivots(): void {
    const { wants, routes } = this.#ask;
    for (const [k, p] of this.#did.pivots.entries()) {
      const item = itemOf.pivot(k);
      if (!wants(item)) continue;
      const on = p.now === null ? undefined : routes.theirs.sheets.get(p.now.at.sheet)?.to?.key;
      const own = this.#meanwhile.pivots.findIndex((x) => p.old !== null && x.old?.part === p.old.part);
      const mine = own < 0 ? undefined : this.#meanwhile.pivots[own];
      const standing = this.#book.model.kept.find((x) => x.kind === "pivot_table" && x.part === (mine === undefined ? p.old?.part : mine.now?.part));
      const counts = p.now?.counts ?? null;
      const [area] = counts === null ? [] : ledAreas(routes.theirs, counts.sheet, [counts.range]);
      const sheet = counts === null ? undefined : this.#sheet(routes.theirs.sheets.get(counts.sheet)?.to?.key ?? (-1 as SheetKey));
      if (p.old === null || p.now === null || standing === undefined || area === undefined || sheet === undefined) {
        this.left.push({ item, sheet: on ?? null, at: null, why: "pivot_made" });
        continue;
      }
      if (mine !== undefined && this.#clash(item, itemOf.pivot(own), on ?? null, [area]) === "now") continue;
      const cache = relOfType(relationshipsOf(this.#book.doc, standing.part), "pivotCacheDefinition")?.part;
      const t = cache == null ? null : tokensOf(this.#book.doc, cache);
      const source = t === null ? undefined : descendantsNamed(t, "worksheetSource")[0];
      if (cache == null || t === null || source === undefined || attrAt(t, source, "ref") === null) {
        this.left.push({ item, sheet: on ?? null, at: null, why: "pivot_made" });
        continue;
      }
      const splices = [attrSplice(t, source, "ref", areaText(area)), ...(attrAt(t, source, "sheet") === null ? [] : [attrSplice(t, source, "sheet", sheet.name)])];
      this.#write([{ part: cache, text: spliceXml(t.source, splices) }], "what a pivot table counts");
    }
  }

  #places(): void {
    const { wants, trios, before, routes } = this.#ask;
    for (const { sheet: t } of this.#did.places) {
      const n = trios.find((x) => x.t === t)?.n;
      const item = itemOf.thing(t, "place", 0);
      if (n === undefined || !wants(item)) continue;
      const own = this.#meanwhile.places.find((p) => p.sheet === n);
      if (own !== undefined && this.#clash(item, itemOf.thing(n, "place", 0), n.now.key, []) === "now") continue;
      const r = moveStep(this.#book, { op: "move_sheet", sheet: n.now.key, after: before(t.now) }, { id: 0 as never, index: 0 });
      if (!("code" in r)) this.#book = r.book;
      else if (r.code !== "no_change") this.left.push({ item, sheet: n.now.key, at: null, why: r });
    }
    const opens = this.#did.opens;
    const key = opens === null ? undefined : routes.theirs.sheets.get(opens.now.key)?.to?.key;
    if (key === undefined || !wants(itemOf.opens) || this.#book.model.opens === key) return;
    if (this.#meanwhile.opens !== null && this.#clash(itemOf.opens, itemOf.opens, key, []) === "now") return;
    if (this.#sheet(key)?.state === "visible") this.#write(openedEdits(this.#book.doc, this.#book.model, key), "the sheet it opens on");
  }
}

/** The look of a whole column or row. */
interface LineLook {
  readonly sheet: SheetKey;
  readonly axis: "rows" | "cols";
  readonly line: number;
  readonly xf: XfIndex;
}
/** The usual height of a row, in points. */
const USUAL = 15;

class Sizes {
  readonly widths = new Map<number, number>();
  readonly heights = new Map<number, RowHeight>();
  readonly hidden: LineHidden[] = [];

  get isEmpty(): boolean {
    return this.widths.size + this.heights.size + this.hidden.length === 0;
  }

  /** The sizes of lines of a sheet of `theirs` for where they stand on `made`, where that has others. */
  take(s: SheetModel, made: SheetModel, rows: readonly number[], cols: readonly number[], rowAt: (n: number) => number | null, colAt: (n: number) => number | null): void {
    for (const r of rows) {
      const [own, to] = [s.rows.get(r), rowAt(r)];
      if (own === undefined || to === null) continue;
      if (s.heightsByHand.has(r) && own.size !== null && made.rows.get(to)?.size !== own.size) this.heights.set(to, { to: own.size, custom: true });
      if (own.hidden && made.rows.get(to)?.hidden !== true) this.hidden.push({ axis: "rows", line: to, hidden: true });
    }
    for (const c of cols) {
      const [own, to] = [s.cols.get(c), colAt(c)];
      if (own === undefined || to === null) continue;
      if (own.size !== null && made.cols.get(to)?.size !== own.size) this.widths.set(to, own.size);
      if (own.hidden && made.cols.get(to)?.hidden !== true) this.hidden.push({ axis: "cols", line: to, hidden: true });
    }
  }
}

/** A setting as it is to be there: rows, columns and cells it names led to where they stand. */
function ledSetting({ key, is }: SettingDiff, led: (areas: readonly Area[]) => Area[]): unknown {
  if (key === "area") { const areas = printedAreas(is); return areas === null ? is : led(areas).map((a) => formatA1(a, null)).join(", ") || null; }
  if (is === null || (key !== "titleRows" && key !== "titleCols")) return is;
  const { first, last } = is as { readonly first: number; readonly last: number };
  const isRows = key === "titleRows";
  const [a] = led([isRows ? { top: first, bottom: last, left: 1, right: MAX_COLS } : { top: 1, bottom: MAX_ROWS, left: first, right: last }]);
  return a === undefined ? null : isRows ? { first: a.top, last: a.bottom } : { first: a.left, last: a.right };
}
/** A print area over the lines that both sides gave it. */
function bothOver(key: string, a: unknown, b: unknown): unknown {
  const [x, y] = [printedAreas(a), printedAreas(b)];
  return key !== "area" || x === null || y === null || x.length !== y.length ? a : x.map((p, k) => formatA1(union(p, y[k] ?? p), null)).join(", ");
}
function withSettings(p: PrintFacts, set: ReadonlyMap<string, unknown>): PrintFacts {
  const out = { ...p, page: { ...p.page } } as Record<string, unknown> & { page: Record<string, unknown> };
  for (const [key, is] of set) if (["titleRows", "titleCols", "fitWidth", "landscape"].includes(key)) out[key] = is; else out.page[key] = is;
  return out as unknown as PrintFacts;
}

const spotOf = (o: Onto, over: ThingClash["over"]): Spot | null => (over[0] === undefined ? null : { sheet: o.sheet.key, row: over[0].top, col: over[0].left });

/** The sheet of `theirs` that a name of base is for. */
const baseScope = (did: BookDiff, n: DefinedName): SheetKey | null => (n.scope === null ? null : (did.sheets.get(n.scope)?.now.key ?? null));

/** The routes of a file to itself. */
function stillIn(book: HolderBook): Routes {
  return { names: namesOf(book.model), sheets: new Map(book.model.sheets.map((s) => [s.key, { to: { key: s.key, name: s.name }, rows: STILL, cols: STILL }])) };
}
