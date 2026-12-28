// Cells cut and put elsewhere, as Excel does it: what reads nothing but them reads them where they go, in formulas,
// names, rules, charts, tables and pivot sources, and what lies on them goes along: joined cells, rules, links,
// comments, filter buttons and whole tables. The cells go as they stand, with their looks and values, over what was there;
// what counts blank or other cells since is worked out by whoever asks.
import { quoteSheet, type Area, type CellAt, type PartName, type SheetKey } from "@agentic-office/types";
import { graphOf } from "../calc/index.ts";
import { printWith, refText, tokenizeFormula, translateFormula, type FormulaSite } from "../formula/index.ts";
import type { PartEdit } from "../opc/index.ts";
import { formulasOfKind, rowOf, sheetXml, type CellModel, type SheetModel } from "../sml/index.ts";
import { elementRange, spliceXml, type XmlSplice, type XmlTokens } from "../xml/index.ts";
import type { TextPiece } from "../xml/pieces.ts";
import { siteOf } from "./formulas.ts";
import { laidOn } from "./holders.ts";
import { noteShapes, boxField } from "./parts/note-shapes.ts";
import { descendantsNamed, keptOn, partSource } from "./parts/xml.ts";
import { elementFormula, ruleFormulas } from "./rules.ts";
import { areaOfText, areaText, attrAt, attrSplice, cellText, childNamed, childrenNamed, removal, roundTokens, rowsFrom, sheetDataOf, sqrefAreas, textOf, textSplice, tokensOf, type CellEl, type RowEl } from "./sheet-xml.ts";
import { EditsBuilder, type HolderBook } from "./types.ts";

export interface Cut {
  readonly sheet: SheetKey;
  readonly area: Area;
  readonly to: SheetKey;
  /** How far down and to the right they go. */
  readonly down: number;
  readonly along: number;
}
/** What keeps cells from going: `things` lie on them and go to no other sheet, `taken` lies where they go, `parted` only part of which goes. */
export interface CutRefusal {
  readonly why: "things" | "taken" | "parted" | "pivot";
  readonly cut: Cut;
  /** "a comment", "joined cells", in words. */
  readonly what: readonly string[];
}

const meets = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const within = (a: Area, b: Area): boolean => a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right;
const both = (a: Area, b: Area): Area => ({ top: Math.max(a.top, b.top), bottom: Math.min(a.bottom, b.bottom), left: Math.max(a.left, b.left), right: Math.min(a.right, b.right) });
/** `a` without the cells of `b`: up to four areas, over it, at its sides and under it. */
function without(a: Area, b: Area): Area[] {
  if (!meets(a, b)) return [a];
  const m = both(a, b);
  return [
    { ...a, bottom: m.top - 1 },
    { top: m.top, bottom: m.bottom, left: a.left, right: m.left - 1 },
    { top: m.top, bottom: m.bottom, left: m.right + 1, right: a.right },
    { ...a, top: m.bottom + 1 },
  ].filter((x) => x.top <= x.bottom && x.left <= x.right);
}
const movedBy = <A extends Area>(a: A, c: Cut): A => ({ ...a, top: a.top + c.down, bottom: a.bottom + c.down, left: a.left + c.along, right: a.right + c.along });
/** The cells they stand on then. */
export const landing = (c: Cut): Area => movedBy(c.area, c);

class Cutting {
  readonly #book: HolderBook;
  readonly #cuts: readonly Cut[];
  readonly #out = new EditsBuilder();
  readonly #names: ReadonlyMap<SheetKey, string>;
  /** The formula cells with a cut cell among what they read. */
  readonly #read: readonly CellAt[];

  constructor(book: HolderBook, cuts: readonly Cut[]) {
    this.#book = book;
    this.#cuts = cuts;
    this.#names = new Map(book.model.sheets.map((s) => [s.key, s.name]));
    this.#read = cuts.flatMap((c) => graphOf(book.model).reading(c.sheet, (r) => meets(r, c.area)));
  }

  /** The cut that takes every cell of an area of a sheet. */
  #of(sheet: SheetKey | null, a: Area): Cut | undefined {
    return this.#cuts.find((c) => c.sheet === sheet && within(a, c.area));
  }

  /**
   * A formula with each reference to nothing but cut cells at where they go; null where none is. `cells`: the size of the
   * block of cells it stands for, each of which reads as far from itself, as a colour rule's do.
   */
  #through(text: string, site: FormulaSite, cells: { readonly rows: number; readonly cols: number } = { rows: 1, cols: 1 }): string | null {
    const t = tokenizeFormula(text);
    if (!t.ok) return null;
    const next = printWith(t.tokens, ({ prefix: p, target: g }) => {
      if ((g.kind !== "cell" && g.kind !== "area") || (p !== null && (p.book !== null || p.last !== null || p.first === null))) return null;
      const on = p === null || p.first === null ? site.host : site.sheets.key(p.first);
      const [a, b] = g.kind === "cell" ? [g.a, g.a] : [g.a, g.b];
      const read = {
        top: Math.min(a.row.n, b.row.n),
        bottom: Math.max(a.row.n + (a.row.abs ? 0 : cells.rows - 1), b.row.n + (b.row.abs ? 0 : cells.rows - 1)),
        left: Math.min(a.col.n, b.col.n),
        right: Math.max(a.col.n + (a.col.abs ? 0 : cells.cols - 1), b.col.n + (b.col.abs ? 0 : cells.cols - 1)),
      };
      const c = this.#of(on, read);
      if (c === undefined) return null;
      const moved = <C extends typeof a>(x: C): C => ({ ...x, row: { ...x.row, n: x.row.n + c.down }, col: { ...x.col, n: x.col.n + c.along } });
      const target = g.kind === "cell" ? { ...g, a: moved(g.a) } : { ...g, a: moved(g.a), b: moved(g.b) };
      const name = this.#names.get(c.to) ?? "";
      return refText(c.to === c.sheet || (p === null && c.to === site.host) ? p : { book: null, first: name, last: null, quoted: quoteSheet(name) !== name }, target);
    });
    return next === text ? null : next;
  }

  #text(part: PartName, t: XmlTokens, el: number, site: FormulaSite): void {
    const body = textOf(t, el);
    const next = body === null || body.text.trim() === "" ? null : this.#through(body.text, site);
    if (body !== null && next !== null) this.#out.splice(part, textSplice(body, next));
  }

  /** The formulas of some rows as they are to read, by the element of each; one of a group that share a formula is written out with the others of it, where `opened` names the group. */
  #formulas(s: SheetModel, t: XmlTokens, rows: readonly RowEl[], opened: ReadonlySet<number>): ReadonlyMap<number, XmlSplice> {
    const site = siteOf(this.#book.model, s.key);
    const fs = rows.flatMap((r) => r.cells.flatMap((c) => {
      const stored = c.f === undefined ? undefined : s.cells.get(c.row, c.col)?.formula?.stored;
      if (c.f === undefined || stored === undefined || attrAt(t, c.f, "t")?.value === "dataTable") return [];
      const gone = this.#at(s.key, c.row, c.col);
      const next = this.#through(stored, site);
      const there = gone === undefined || gone.to === s.key ? next : this.#landing(next ?? stored, s.key, gone.to);
      const kind = attrAt(t, c.f, "t")?.value;
      return [{ c, f: c.f, gone, stored, next: there, shared: kind === "shared" ? Number(attrAt(t, c.f, "si")?.value ?? Number.NaN) : null, isArray: kind === "array" }];
    }));
    return new Map(fs.flatMap((x): (readonly [number, XmlSplice])[] => {
      const range = elementRange(t, x.f);
      const tag = /^<([^\s/>]+)/u.exec(t.source.slice(range.from, range.to))?.[1] ?? "f";
      const written = (head: string): readonly [number, XmlSplice] => [x.c.el, { ...range, text: `${head}${textSplice(range, x.next ?? x.stored).text}</${tag}>` }];
      if (x.shared !== null) return opened.has(x.shared) ? [written(`<${tag}>`)] : [];
      if (x.next === null && (x.gone === undefined || !x.isArray)) return [];
      const ref = attrAt(t, x.f, "ref");
      const area = ref === null || x.gone === undefined ? null : areaOfText(ref.value);
      const head = t.source.slice(range.from, t.source.indexOf(">", range.from) + 1).replace(/\/>$/u, ">");
      return [written(area === null || x.gone === undefined ? head : head.replace(/\sref="[^"]*"/u, ` ref="${areaText(movedBy(area, x.gone))}"`))];
    }));
  }

  /** The formula cells of a sheet that may name a cut cell, and those that go themselves. */
  #readers(s: SheetModel): readonly Pick<CellAt, "row" | "col">[] {
    const own = this.#cuts.filter((c) => c.sheet === s.key).map((c) => c.area);
    return [
      ...this.#read.filter((at) => at.sheet === s.key),
      ...s.cells.parts.flatMap((p) => {
        const { columns: c } = p;
        if (c === undefined || p.forms === undefined) return [];
        const at = (n: number): Pick<CellAt, "row" | "col"> => ({ row: rowOf(c, n), col: c.cols[n] ?? 0 });
        const near = own.filter((a) => a.top <= c.bottom && a.bottom >= c.top);
        // What one that does not read names is not known to the graph.
        const unread = [...p.forms].flatMap(([form, places]) => (form.parsed ? [] : places.map(at)));
        return near.length === 0 ? unread : [...unread, ...[...c.formulas.keys()].map(at).filter((x) => near.some((a) => x.row >= a.top && x.row <= a.bottom && x.col >= a.left && x.col <= a.right))];
      }),
    ];
  }

  /** The shared groups of a sheet of which one formula goes, or comes to read otherwise. */
  #opened(s: SheetModel, readers: readonly Pick<CellAt, "row" | "col">[]): ReadonlySet<number> {
    const site = siteOf(this.#book.model, s.key);
    const out = new Set<number>();
    for (const { row, col } of readers) {
      const f = s.cells.get(row, col)?.formula;
      if (f?.shared != null && (this.#at(s.key, row, col) !== undefined || this.#through(f.stored, site) !== null)) out.add(f.shared.si);
    }
    return out;
  }

  /** The cut that takes a cell. */
  #at(sheet: SheetKey, row: number, col: number): Cut | undefined {
    return this.#of(sheet, { top: row, bottom: row, left: col, right: col });
  }

  /** A formula that goes from one sheet to another: what names no sheet reads the first one still, and says so there. */
  #landing(text: string, from: SheetKey, to: SheetKey): string {
    const t = tokenizeFormula(text);
    if (!t.ok) return text;
    const [was, is] = [this.#names.get(from) ?? "", this.#names.get(to) ?? ""];
    return printWith(t.tokens, ({ prefix: p, target: g }) => {
      if (g.kind === "name" || g.kind === "structured" || g.kind === "error") return null;
      if (p === null) return refText({ book: null, first: was, last: null, quoted: quoteSheet(was) !== was }, g);
      return p.book === null && p.last === null && p.first?.toLowerCase() === is.toLowerCase() ? refText(null, g) : null;
    });
  }

  /**
   * The cells of every sheet: the formulas that read cut cells, and the cut cells out of their rows and into those they go
   * to. Of a long sheet only the pieces of its rows are gone through that hold one of these.
   */
  #cells(): void {
    const sheets = this.#book.model.sheets.flatMap((s) => {
      if (s.part === null || s.kind !== "worksheet") return [];
      const { part, xml, pieced } = sheetXml(this.#book.doc, s);
      const { parts } = s.cells;
      const readers = this.#readers(s);
      const opened = this.#opened(s, readers);
      const asked = new Set(readers.map((at) => s.cells.pieceOf(at.row)));
      const lands = this.#cuts.filter((c) => c.to === s.key).map(landing);
      const rows = [...this.#cuts.filter((c) => c.sheet === s.key).map((c) => c.area), ...lands];
      for (const [k, p] of parts.entries()) {
        const [top, bottom] = [p.columns?.top ?? 1, p.columns?.bottom ?? Infinity];
        if (rows.some((a) => a.top <= bottom && a.bottom >= top) || (opened.size > 0 && [...(p.columns?.formulas.values() ?? [])].some((f) => f.si !== null && opened.has(f.si)))) asked.add(k);
      }
      // A row that is not there yet goes before the next one, or under the last.
      if (parts.length > 0) for (const a of lands) for (const row of [a.top, a.bottom]) asked.add(s.cells.pieceOf(row));
      const stretches = new Map([...asked].sort((a, b) => a - b).map((k) => {
        const t = xml.pieceTokens(pieced.pieces[k] as TextPiece);
        const rows = rowsFrom(t, 0, t.count);
        return [k, { t, rows, formulas: this.#formulas(s, t, rows, opened), splices: [] as XmlSplice[] }] as const;
      }));
      return [{ s, part, pieced, lands, stretches }];
    });
    type Stretch = { readonly t: XmlTokens; readonly rows: readonly RowEl[]; readonly formulas: ReadonlyMap<number, XmlSplice>; readonly splices: XmlSplice[] };
    const textOfCell = ({ t, formulas }: Stretch, c: CellEl, at: string): string => {
      const range = elementRange(t, c.el);
      const f = formulas.get(c.el);
      const own = t.source.slice(range.from, range.to);
      const text = f === undefined ? own : spliceXml(own, [{ ...f, from: f.from - range.from, to: f.to - range.from }]);
      const end = text.search(/\/?>/u);
      const head = text.slice(0, end);
      return `${/\sr="/u.test(head) ? head.replace(/\sr="[^"]*"/u, ` r="${at}"`) : head.replace(/^<[^\s/>]+/u, (tag) => `${tag} r="${at}"`)}${text.slice(end)}`;
    };
    /** What lands on each sheet, by its row. */
    const landed = new Map<SheetKey, Map<number, { readonly col: number; readonly text: string }[]>>();
    for (const { s, stretches } of sheets)
      for (const x of stretches.values())
        for (const row of x.rows)
          for (const c of row.cells) {
            const cut = this.#at(s.key, c.row, c.col);
            if (cut === undefined) continue;
            const by = landed.get(cut.to) ?? new Map<number, { readonly col: number; readonly text: string }[]>();
            landed.set(cut.to, by);
            const [r, col] = [c.row + cut.down, c.col + cut.along];
            by.set(r, [...(by.get(r) ?? []), { col, text: textOfCell(x, c, cellText(r, col)) }]);
          }
    for (const { s, part, pieced, lands, stretches } of sheets) {
      const taken = [...this.#cuts.filter((c) => c.sheet === s.key).map((c) => c.area), ...lands];
      const isIn = (row: number, col: number): boolean => taken.some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right);
      const fresh = new Map(landed.get(s.key) ?? []);
      const round = roundTokens(this.#book.doc, part);
      const data = sheetDataOf(round);
      const p = /^<((?:[^\s:/>]+:)?)sheetData/u.exec(round.source.slice(elementRange(round, data).from))?.[1] ?? "";
      const line = (cells: readonly { readonly col: number; readonly text: string }[]): string => [...cells].sort((a, b) => a.col - b.col).map((c) => c.text).join("");
      for (const x of stretches.values()) {
        const { t, rows, formulas, splices } = x;
        const rebuilt = new Set<number>();
        for (const row of rows) {
          if (!fresh.has(row.row) && !row.cells.some((c) => isIn(c.row, c.col))) continue;
          rebuilt.add(row.el);
          const range = elementRange(t, row.el);
          const head = t.source.slice(range.from, t.source.indexOf(">", range.from) + 1).replace(/\s*\/?>$/u, "").replace(/\s(?:spans|r)="[^"]*"/gu, "").replace(/^<[^\s/>]+/u, (tag) => `${tag} r="${row.row}"`);
          const cells = row.cells.filter((c) => !isIn(c.row, c.col)).map((c) => ({ col: c.col, text: textOfCell(x, c, cellText(c.row, c.col)) }));
          splices.push({ ...range, text: `${head}>${line([...cells, ...(fresh.get(row.row) ?? [])])}</${p}row>` });
          fresh.delete(row.row);
        }
        for (const row of rows) {
          if (rebuilt.has(row.el)) continue;
          // A row counted by its place says its number, now that others go in between.
          if (fresh.size > 0 && attrAt(t, row.el, "r") === null) splices.push(attrSplice(t, row.el, "r", String(row.row)));
          for (const c of row.cells) { const f = formulas.get(c.el); if (f !== undefined) splices.push(f); }
        }
      }
      const news = [...fresh].sort((a, b) => a[0] - b[0]);
      const text = (n: number, cells: readonly { readonly col: number; readonly text: string }[]): string => `<${p}row r="${n}">${line(cells)}</${p}row>`;
      if (pieced.pieces.length === 0 && news.length > 0) {
        const range = elementRange(round, data);
        this.#out.splice(part, { ...range, text: `<${p}sheetData>${news.map(([n, c]) => text(n, c)).join("")}</${p}sheetData>` });
      } else for (const [n, cells] of news) {
        const x = stretches.get(s.cells.pieceOf(n));
        if (x === undefined) throw new RangeError("a row goes into a piece that was not gone through");
        const next = x.rows.find((r) => r.row > n);
        const at = next === undefined ? x.t.source.length : elementRange(x.t, next.el).from;
        x.splices.push({ from: at, to: at, text: text(n, cells) });
      }
      for (const [piece, { splices }] of stretches) if (splices.length > 0) this.#out.pieces.push({ part, piece, splices: () => splices });
      const dimension = lands.length === 0 ? undefined : childNamed(round, round.root, "dimension");
      const ref = dimension === undefined ? null : areaOfText(attrAt(round, dimension, "ref")?.value ?? "");
      if (dimension !== undefined && ref !== null) this.#out.splice(part, attrSplice(round, dimension, "ref", areaText(lands.reduce((a, b) => ({ top: Math.min(a.top, b.top), bottom: Math.max(a.bottom, b.bottom), left: Math.min(a.left, b.left), right: Math.max(a.right, b.right) }), { top: ref.top, bottom: ref.bottom, left: ref.left, right: ref.right }))));
    }
  }

  /** The rules of a sheet: each on the cells it has left, and once more on those of it that went. */
  #rules(s: SheetModel, part: PartName): void {
    const t = roundTokens(this.#book.doc, part);
    const site = siteOf(this.#book.model, s.key);
    const own = this.#cuts.filter((c) => c.sheet === s.key);
    const lands = this.#cuts.filter((c) => c.to === s.key);
    const list = childNamed(t, t.root, "dataValidations");
    const rules = [
      ...childrenNamed(t, t.root, "conditionalFormatting").map((el) => ({ el, fs: childrenNamed(t, el, "cfRule").flatMap((r) => ruleFormulas(t, r)) })),
      ...(list === undefined ? [] : childrenNamed(t, list, "dataValidation")).map((el) => ({ el, fs: ["formula1", "formula2"].flatMap((n) => { const f = childNamed(t, el, n); return f === undefined ? [] : elementFormula(t, f); }) })),
    ];
    const had = list === undefined ? 0 : childrenNamed(t, list, "dataValidation").length;
    let left = had;
    const splices: XmlSplice[] = [];
    for (const { el, fs } of rules) {
      const sqref = attrAt(t, el, "sqref");
      const areas = sqref === null ? null : sqrefAreas(sqref.value);
      const [first] = areas ?? [];
      if (areas === null || first === undefined || sqref === null) continue;
      const taken = [...own.map((c) => c.area), ...lands.map(landing)];
      const stay = taken.reduce<Area[]>((left, a) => left.flatMap((x) => without(x, a)), [...areas]);
      const groups = [
        ...(stay.length === 0 ? [] : [{ from: stay, to: stay }]),
        ...own.flatMap((c) => { const from = areas.filter((a) => meets(a, c.area)).map((a) => both(a, c.area)); return from.length === 0 ? [] : [{ from, to: from.map((a) => movedBy(a, c)) }]; }),
      ];
      const isWhole = groups.length === 1 && groups[0]?.from === stay && !areas.some((a) => taken.some((x) => meets(a, x)));
      const range = elementRange(t, el);
      const was = t.source.slice(range.from, range.to);
      const written = groups.map(({ from, to }) => {
        const [a] = from;
        const inside: XmlSplice[] = isWhole ? [] : [attrSplice(t, el, "sqref", to.map(areaText).join(" "))];
        const cells = { rows: Math.max(...from.map((x) => x.bottom)) - (a?.top ?? 1) + 1, cols: Math.max(...from.map((x) => x.right)) - (a?.left ?? 1) + 1 };
        for (const f of fs) {
          const here = a === undefined || (a.top === first.top && a.left === first.left) ? f.text : (translateFormula(f.text, { row: first.top, col: first.left }, { row: a.top, col: a.left })?.text ?? f.text);
          const next = this.#through(here, site, cells) ?? here;
          if (next !== f.text) inside.push(f.write(next));
        }
        return spliceXml(was, inside.map((x) => ({ ...x, from: x.from - range.from, to: x.to - range.from })));
      });
      if (written.length === 1 && written[0] === was) continue;
      if (list !== undefined && el > list && el < (t.pair[list] ?? list)) left += written.length - 1;
      splices.push({ ...range, text: written.join("") });
    }
    // A list of rules holds one at the least, and says how many.
    const of = list === undefined ? null : elementRange(t, list);
    if (list !== undefined && of !== null && had > 0 && left === 0) this.#out.spliceAll(part, [...splices.filter((x) => x.from < of.from || x.from >= of.to), removal(t, list)]);
    else {
      this.#out.spliceAll(part, splices);
      if (list !== undefined && left !== had && attrAt(t, list, "count") !== null) this.#out.splice(part, attrSplice(t, list, "count", String(left)));
    }
  }

  /** What lies on the cells of a sheet and goes with them: joined cells, links and the filter's buttons. */
  #onSheet(s: SheetModel, part: PartName): void {
    const t = roundTokens(this.#book.doc, part);
    const put = (el: number): void => {
      const ref = attrAt(t, el, "ref");
      const a = ref === null ? null : areaOfText(ref.value);
      const c = a === null ? undefined : this.#of(s.key, a);
      if (a !== null && c !== undefined) this.#out.splice(part, attrSplice(t, el, "ref", areaText(movedBy(a, c))));
    };
    for (const [list, item] of [["mergeCells", "mergeCell"], ["hyperlinks", "hyperlink"]] as const) {
      const el = childNamed(t, t.root, list);
      if (el !== undefined) for (const k of childrenNamed(t, el, item)) put(k);
    }
    const filter = childNamed(t, t.root, "autoFilter");
    if (filter !== undefined) put(filter);
    for (const kind of ["comments", "threaded_comments"] as const)
      for (const p of keptOn(this.#book.model, s.key, [kind])) {
        const x = tokensOf(this.#book.doc, p.part);
        for (const el of descendantsNamed(x, kind === "comments" ? "comment" : "threadedComment")) {
          const ref = attrAt(x, el, "ref");
          const a = ref === null ? null : areaOfText(ref.value);
          const c = a === null ? undefined : this.#of(s.key, a);
          if (a !== null && c !== undefined) this.#out.splice(p.part, attrSplice(x, el, "ref", areaText(movedBy(a, c))));
        }
      }
    for (const p of keptOn(this.#book.model, s.key, ["vml"]))
      for (const shape of noteShapes(partSource(this.#book.doc, p.part))) {
        const [row, col, box] = [boxField(shape, "Row"), boxField(shape, "Column"), boxField(shape, "Anchor")];
        if (row === null || col === null) continue;
        const at = { row: Number(row.value.trim()) + 1, col: Number(col.value.trim()) + 1 };
        const c = this.#of(s.key, { top: at.row, bottom: at.row, left: at.col, right: at.col });
        if (c === undefined) continue;
        this.#out.splice(p.part, { from: row.from, to: row.to, text: String(at.row - 1 + c.down) }, { from: col.from, to: col.to, text: String(at.col - 1 + c.along) });
        const v = box === null ? [] : box.value.split(",").map((x) => Number(x.trim()));
        // Two corners, each a column with its offset and a row with its own.
        if (box !== null && v.length === 8 && v.every((n) => Number.isInteger(n))) this.#out.splice(p.part, { from: box.from, to: box.to, text: v.map((n, k) => (k % 4 === 0 ? Math.max(0, n + c.along) : k % 4 === 2 ? Math.max(0, n + c.down) : n)).join(", ") });
      }
  }

  /** The tables: those that go whole, and what the formulas of any read. */
  #tables(s: SheetModel): void {
    for (const table of s.tables) {
      const t = tokensOf(this.#book.doc, table.part);
      const c = this.#of(s.key, table.range);
      if (c !== undefined)
        for (const el of [t.root, ...childrenNamed(t, t.root, "autoFilter")]) {
          const ref = attrAt(t, el, "ref");
          const a = ref === null ? null : areaOfText(ref.value);
          if (a !== null) this.#out.splice(table.part, attrSplice(t, el, "ref", areaText(movedBy(a, c))));
        }
      for (const name of ["calculatedColumnFormula", "totalsRowFormula"]) for (const f of descendantsNamed(t, name)) this.#text(table.part, t, f, siteOf(this.#book.model, s.key));
    }
  }

  /** What else holds a reference: names, charts, shapes, and rules that Excel keeps apart. */
  #beside(): void {
    const { doc, model } = this.#book;
    const t = tokensOf(doc, model.part);
    const names = childNamed(t, t.root, "definedNames");
    for (const el of names === undefined ? [] : childrenNamed(t, names, "definedName")) this.#text(model.part, t, el, siteOf(model, model.sheets[Number(attrAt(t, el, "localSheetId")?.value ?? Number.NaN)]?.key ?? null));
    for (const k of model.kept) {
      if (k.kind === "chart" && k.shifts === "yes") {
        const x = tokensOf(doc, k.part);
        for (const f of descendantsNamed(x, "f")) this.#text(k.part, x, f, siteOf(model, null));
      }
      if (k.kind === "drawing" && k.shifts === "yes" && k.sheet !== null) {
        const x = tokensOf(doc, k.part);
        for (const sp of descendantsNamed(x, "sp")) {
          const link = attrAt(x, sp, "textlink");
          const next = link === null || link.value === "" ? null : this.#through(link.value, siteOf(model, k.sheet));
          if (next !== null) this.#out.splice(k.part, attrSplice(x, sp, "textlink", next));
        }
      }
    }
    for (const s of model.sheets) {
      if (s.part === null || s.kind !== "worksheet") continue;
      const x = roundTokens(doc, s.part);
      const ext = childNamed(x, x.root, "extLst");
      if (ext !== undefined) for (const f of descendantsNamed(x, "f", ext)) this.#text(s.part, x, f, siteOf(model, s.key));
    }
  }

  /** Why some of the cells cannot go; null where all can. */
  #refused(): CutRefusal | null {
    const { model } = this.#book;
    for (const cut of this.#cuts) {
      const [from, to] = [cut.sheet, cut.to].map((key) => model.sheets.find((s) => s.key === key));
      if (from === undefined || to === undefined) continue;
      const lands = landing(cut);
      const no = (why: CutRefusal["why"], what: readonly (string | false)[]): CutRefusal | null => { const own = what.filter((x) => x !== false); return own.length === 0 ? null : { why, cut, what: own }; };
      const on = (areas: readonly Area[], cells = cut.area): boolean => areas.some((a) => meets(a, cells));
      const part = (areas: readonly Area[], cells = cut.area): boolean => areas.some((a) => meets(a, cells) && !within(a, cells));
      const at = (x: { readonly at: { readonly row: number; readonly col: number } }): Area => ({ top: x.at.row, bottom: x.at.row, left: x.at.col, right: x.at.col });
      const filter = (s: SheetModel): Area[] => (s.autoFilter === null ? [] : [s.autoFilter]);
      /** What stands on the cells they go to and does not go itself. */
      const stays = (areas: readonly Area[], own: boolean): Area[] => areas.filter((a) => !(own && within(a, cut.area)));
      const same = from.key === to.key;
      const isIn = (a: Area, c: CellModel): boolean => c.at.row >= a.top && c.at.row <= a.bottom && c.at.col >= a.left && c.at.col <= a.right;
      /** The areas that one formula fills, or a what-if table. */
      const filled = (s: SheetModel): Area[] => s.cells.parts.flatMap((p) => [...formulasOfKind(p, "array"), ...formulasOfKind(p, "dataTable")].flatMap((c) => { const a = c.formula?.spill ?? c.formula?.dataTable?.ref ?? null; return a === null ? [] : [a]; }));
      const pivots = model.kept.some((k) => (k.kind === "pivot_table" || k.kind === "pivot_cache") && [...k.reads, ...k.occupies].some((a) => (a.sheet === from.key && meets(a.range, cut.area)) || (a.sheet === to.key && k.kind === "pivot_table" && k.occupies.includes(a) && meets(a.range, lands))));
      const refusal =
        no("pivot", [pivots && "a pivot table or the list it counts"]) ??
        no("things", [on([...from.conditional, ...from.validations].filter((x) => x.from === "x14").flatMap((x) => x.at)) && "a rule that reads another sheet"]) ??
        no("parted", [part(filled(from)) && "the cells that one formula fills", part(from.merges) && "joined cells", part(from.hyperlinks.map((h) => h.at)) && "a link", filter(from).some((a) => meets(a, cut.area) && a.top >= cut.area.top && a.top <= cut.area.bottom && !within(a, cut.area)) && "a list's filter buttons", from.tables.some((x) => meets(x.range, cut.area) && !within(x.range, cut.area) && cut.area.top <= x.range.top) && "the headings of a table"]) ??
        (same ? null : no("things", [on(from.merges) && "joined cells", on(from.hyperlinks.map((h) => h.at)) && "a link", on(from.notes.map(at)) && "a comment", on(from.conditional.flatMap((x) => x.at)) && "a colour rule", on(from.validations.flatMap((x) => x.at)) && "a rule for what may be typed", from.tables.some((x) => within(x.range, cut.area)) && "a table", filter(from).some((a) => within(a, cut.area)) && "a list's filter buttons"])) ??
        no("taken", [[...filled(to)].some((a) => meets(a, lands) && !(same && within(a, cut.area))) && "a formula that fills several cells",on(stays(to.merges, same), lands) && "joined cells", on(stays(to.hyperlinks.map((h) => h.at), same), lands) && "a link", on(stays(to.notes.map(at), same), lands) && "a comment", to.tables.some((x) => meets(x.range, lands) && !(same && within(x.range, cut.area)) && (lands.top <= x.range.top || from.tables.some((y) => within(y.range, cut.area)))) && "a table"]);
      if (refusal !== null) return refusal;
    }
    return null;
  }

  edits(): readonly PartEdit[] | CutRefusal {
    const refused = this.#refused();
    if (refused !== null) return refused;
    this.#cells();
    for (const s of this.#book.model.sheets) {
      if (s.part === null || s.kind !== "worksheet") continue;
      this.#rules(s, s.part);
      this.#onSheet(s, s.part);
      this.#tables(s);
    }
    this.#beside();
    const { splices, pieces } = this.#out.done();
    return laidOn(this.#book.doc, new Map(splices.map((x) => [x.part, x.splices])), pieces);
  }
}

/** The workbook's parts with everything that reads or lies on these cells at where they go; or what keeps them. */
export const cutCells = (book: HolderBook, cuts: readonly Cut[]): readonly PartEdit[] | CutRefusal => new Cutting(book, cuts).edits();
