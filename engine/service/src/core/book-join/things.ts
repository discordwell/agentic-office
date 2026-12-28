// What `theirs` did beside the cells brought into the file made, once every line and cell stands: looks, sizes, what is
// hidden, filters, merged cells, rules, links, comments, charts and tables, then the names and the sheets' own settings.
import type { SheetKey, XfIndex } from "@agentic-office/types";
import { itemOf, lookPairs, namesOf, partsOf, thingsOf, type BookDiff, type BookThings, type SheetDiff, type ThingsDiff } from "../book-pairs/index.ts";
import { PartPlan } from "../deck-write/parts.ts";
import type { PartEdit } from "../opc/index.ts";
import type { HolderBook } from "../refs/index.ts";
import { attrAt, childNamed, childrenNamed, listSplices, removal, tokensOf } from "../refs/sheet-xml.ts";
import { written } from "../refs/step.ts";
import { moveStep } from "../sheet-ops/tabs/index.ts";
import { AFTER_NAMES } from "../sheet-write/print.ts";
import { pageSplices } from "../sheet-write/page-settings.ts";
import { cellPrefix } from "../sheet-write/rows.ts";
import { openedEdits, StringTable, visibilityEdits, writeCells, type CellChange } from "../sheet-write/index.ts";
import { layoutEdit, type LineHidden, type RowHeight } from "../sheet-write/layout.ts";
import { readWorkbook, type DefinedName, type SheetModel } from "../sml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { ledAreas, type Onto } from "./asks.ts";
import { bringBeside } from "./beside.ts";
import { Carrier } from "./carry.ts";
import { commentsOf, hasWork, putOn, takeOff, type CommentWork } from "./comments.ts";
import { ledFormula, united, type Routes } from "./formulas.ts";
import { Frames, type FrameWhy } from "./frames.ts";
import { grafted } from "./graft.ts";
import { Looks } from "./ink.ts";
import type { LeftOut, Spot, ThingClash } from "./join.ts";
import type { MergedLines } from "./lines.ts";

export interface ThingsAsk {
  readonly book: HolderBook;
  readonly theirs: HolderBook;
  readonly did: BookDiff;
  readonly meanwhile: BookDiff;
  readonly prefer: "now" | "theirs";
  readonly wants: (item: string) => boolean;
  /** The sheets that all three have. */
  readonly trios: readonly { readonly t: SheetDiff; readonly n: SheetDiff; readonly rows: MergedLines; readonly cols: MergedLines }[];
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
const NOTHING: ThingsDiff = { looks: [], widths: [], heights: [], hidden: { rows: [], cols: [] }, merges: [], filter: null, colours: [], lists: [], notes: [], links: [], tables: [], charts: [], shown: null, stands: new Map() };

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
    const ontos = this.#ontos();
    this.#looks();
    this.#sizes();
    if (ontos.length > 0) this.#standing(ontos);
    this.#names();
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
  #clash(item: string, its: string, sheet: SheetKey | null, over: ThingClash["over"]): "now" | "theirs" {
    const { prefer } = this.#ask;
    if (!this.#met.has(item)) this.clashes.push({ item, of: "thing", its, sheet, over, stands: prefer });
    this.#met.add(item);
    return prefer;
  }

  /** Each sheet that has things to bring, with the one it goes on. */
  #ontos(): Onto[] {
    const { trios, added, wants, theirs } = this.#ask;
    const routes = { ...this.#ask.routes, made: stillIn(this.#book) };
    const kept = trios.map(({ t, n, rows, cols }): Onto => ({
      sheet: t.now,
      did: this.#did.sheets.get(t) ?? NOTHING,
      lines: t.map,
      isNew: (row, col) => rows.fresh.has(row) || cols.fresh.has(col),
      meanwhile: { s: n, did: this.#meanwhile.sheets.get(n) ?? NOTHING },
      key: n.now.key,
      routes,
      item: (kind, k) => { const item = itemOf.thing(t, kind, k); return wants(item) ? item : null; },
    }));
    const news = [...added].flatMap(([its, key]): Onto[] => {
      const sheet = theirs.model.sheets.find((s) => s.key === its);
      return sheet === undefined ? [] : [{ sheet, did: NOTHING, lines: null, isNew: () => true, meanwhile: null, key, routes, item: () => null }];
    });
    return [...kept, ...news];
  }

  // Looks of cells.

  #looks(): void {
    const { trios, theirs, wants, routes, did, meanwhile, prefer } = this.#ask;
    const looks = new Looks(theirs, this.#book);
    const [dressed, others] = [lookPairs(did), lookPairs(meanwhile)];
    const writes: CellChange[] = [];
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
        for (let row = l.now.top; row <= l.now.bottom; row++)
          for (let col = l.now.left; col <= l.now.right; col++) {
            const [r, c] = [route.rows.at(row), route.cols.at(col)];
            if (r === null || c === null) continue;
            const was = { row: l.old.top + row - l.now.top, col: l.old.left + col - l.now.left };
            const [nr, nc] = [n.map.rows.to(was.row), n.map.cols.to(was.col)];
            let bring = parts;
            if (nr !== null && nc !== null) {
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
    if (writes.length === 0) return;
    const { doc, model } = this.#book;
    const styles = looks.writer.edit();
    this.#write([...writeCells(doc, model, writes, new StringTable(doc, model)), ...(styles === null ? [] : [styles])], "looks");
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
      byItem("widths", d.hidden.cols, own?.hidden.cols, (a, b) => a === b, (line, hidden) => {
        set.hidden.push({ axis: "cols", line, hidden });
      });
      byItem("heights", d.heights, own?.heights, near, (r, h, from) => void set.heights.set(r, h === null ? { to: s.rows.get(from)?.size ?? s.defaultHeight ?? USUAL, custom: false, by: "fit" } : { to: h, custom: true }));
      byItem("heights", d.hidden.rows, own?.hidden.rows, (a, b) => a === b, (line, hidden) => {
        set.hidden.push({ axis: "rows", line, hidden });
      });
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
    const splices: XmlSplice[] = pageSplices(t, p, made.print, s.print);
    const [usual, its] = [childNamed(t, t.root, "sheetFormatPr"), childNamed(from, from.root, "sheetFormatPr")];
    if (usual !== undefined && its !== undefined) splices.push({ ...elementRange(t, usual), text: grafted(from, its, { prefix: p }) });
    const tab = childNamed(from, from.root, "sheetPr");
    const colour = tab === undefined ? undefined : childNamed(from, tab, "tabColor");
    const first = t.start[t.root + 1] ?? 0;
    if (colour !== undefined && childNamed(t, t.root, "sheetPr") === undefined) splices.push({ from: first, to: first, text: `<${p}sheetPr>${grafted(from, colour, { prefix: p })}</${p}sheetPr>` });
    const views = childNamed(from, from.root, "sheetViews");
    const [view, own] = [views === undefined ? undefined : childNamed(from, views, "sheetView"), childNamed(t, childNamed(t, t.root, "sheetViews") ?? t.root, "sheetView")];
    if (view !== undefined && own !== undefined && attrAt(from, view, "showGridLines")?.value === "0") {
      const at = t.nameEnd[own] ?? 0;
      splices.push({ from: at, to: at, text: ' showGridLines="0"' });
    }
    if (splices.length > 0) this.#write([{ part: made.part, text: spliceXml(t.source, splices) }], "settings");
  }

  // What stands on the cells.

  #standing(ontos: readonly Onto[]): void {
    const { theirs } = this.#ask;
    const plan = new PartPlan(this.#book.doc);
    const looks = new Looks(theirs, this.#book);
    const used: string[] = [];
    const outcomeOn = (o: Onto) => ({
      clashed: (item: string, its: string, over: ThingClash["over"]) => this.#clash(item, its, o.key, over),
      left: (item: string, why: FrameWhy, over: ThingClash["over"]) => void this.left.push({ item, sheet: o.key, at: spotOf(o, over), why }),
    });
    const frames = new Frames(plan, this.#book, theirs, new Carrier(plan, theirs.doc, used), looks, used);
    const comments: CommentWork[] = [];
    const last: (() => void)[] = [];
    for (const o of ontos) {
      const outcome = outcomeOn(o);
      const ext = bringBeside(plan, this.#book, theirs, o, looks, outcome);
      const part = this.#sheet(o.key)?.part;
      if (part != null) last.push(() => { for (const s of ext) plan.splice(part, s); });
      frames.bring(o, outcome);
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

  // Names.

  #names(): void {
    const { theirs, wants, routes, added, did } = this.#ask;
    const asks: { readonly item: string; readonly put: DefinedName | null; readonly old: DefinedName | null; readonly grew: boolean }[] = this.#did.names.flatMap((c, k) => (wants(itemOf.name(k)) ? [{ item: itemOf.name(k), put: c.now, old: c.old, grew: c.grew === true }] : []));
    for (const n of theirs.model.names) if (n.scope !== null && added.has(n.scope) && n.builtin !== "filter_database") asks.push({ item: "", put: n, old: null, grew: false });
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
      if (a.put !== null && led !== null && standing?.formula === led.text && standing.name === a.put.name) continue;
      if (a.grew) {
        const still = standing === undefined ? null : ledFormula(standing.formula, standing.scope ?? model.sheets[0]?.key ?? (0 as SheetKey), stillIn(this.#book));
        const both = led === null || still === null ? null : united(led, still);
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
      const d = this.#did.sheets.get(t)?.shown;
      if (d == null || !wants(item)) continue;
      const [was, is, its] = [t.old, t.now, n.now];
      const facts = [
        [(s: SheetModel): unknown => s.state === "visible", () => this.#visible(its.key, is.state === "visible")],
        [(s: SheetModel): unknown => [s.frozen?.rows ?? 0, s.frozen?.cols ?? 0], () => this.#frozen(its.key, is.frozen)],
        [(s: SheetModel): unknown => s.print.landscape, () => this.#landscape(its.key, is.print.landscape)],
      ] as const;
      for (const [of, bring] of facts) {
        const [a, b, c] = [was, is, its].map((s) => JSON.stringify(of(s)));
        if (a === b || b === c) continue;
        if (c !== a && this.#clash(item, itemOf.sheet(n), its.key, []) === "now") continue;
        bring();
      }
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
  #landscape(key: SheetKey, landscape: boolean): void {
    const s = this.#sheet(key);
    if (s?.part == null) return;
    const t = tokensOf(this.#book.doc, s.part);
    this.#write([{ part: s.part, text: spliceXml(t.source, pageSplices(t, cellPrefix(t), s.print, { ...s.print, landscape })) }], "pages");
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

const spotOf = (o: Onto, over: ThingClash["over"]): Spot | null => (over[0] === undefined ? null : { sheet: o.sheet.key, row: over[0].top, col: over[0].left });

/** The sheet of `theirs` that a name of base is for. */
const baseScope = (did: BookDiff, n: DefinedName): SheetKey | null => (n.scope === null ? null : (did.sheets.get(n.scope)?.now.key ?? null));

/** The routes of a file to itself. */
function stillIn(book: HolderBook): Routes {
  const still = { at: (n: number) => n, span: (a: number, b: number) => [a, b] as const };
  return { names: namesOf(book.model), sheets: new Map(book.model.sheets.map((s) => [s.key, { to: { key: s.key, name: s.name }, rows: still, cols: still }])) };
}
