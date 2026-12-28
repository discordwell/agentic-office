// A story of a cut: its units in their order, in the tables and controls that hold them, with what goes beside them. A
// unit's own markup stays as it is but for the splices it is given.
import { markupAt, type Markup } from "../constructs/xml.ts";
import type { Source } from "../join/source.ts";
import { child, children, collect, wVal, type Named } from "../wml/index.ts";
import { attributesOf, elementRange, localName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { looseEnds } from "./loose.ts";
import { elementsOf, isProperty, paragraphsBefore, type Unit } from "./units.ts";

/** Where a unit's paragraphs stand: the first one's number in the file and in the cut, and how many. */
export interface PlacedUnit {
  /** Its elements in the file, side by side: itself, and the struck ones that go with it. */
  readonly elements: readonly number[];
  readonly at: number;
  readonly count: number;
  readonly cutAt: number;
}

export class CutStory {
  readonly placed: PlacedUnit[] = [];
  readonly m: Markup;
  private readonly n: Named;
  private readonly source: Source;
  private readonly before: Int32Array;
  private readonly units: ReadonlyMap<number, Unit>;
  private readonly elements: readonly number[];
  private readonly held = new Map<Unit, { at: number; count: number; cutAt: number }>();
  private readonly out: string[] = [];
  private written = 0;
  /** The last block ends with a table, with which no story ends and which no other follows; so at the start. */
  private open = true;

  constructor(n: Named, root: number, source: Source, units: readonly Unit[]) {
    this.n = n;
    this.source = source;
    this.m = markupAt(n, root);
    this.before = paragraphsBefore(n);
    this.units = new Map(units.flatMap((u) => [u.el, ...u.beside].map((el) => [el, u] as const)));
    this.elements = elementsOf(units);
  }

  private end(el: number): number {
    return this.n.t.pair[el] ?? el;
  }

  /** The element taken that comes first after a token. */
  private firstFrom(token: number): number | undefined {
    let [lo, hi] = [0, this.elements.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((this.elements[mid] ?? 0) < token) lo = mid + 1;
      else hi = mid;
    }
    return this.elements[lo];
  }

  /** Whether the cut has a token of the story: one in an element taken. */
  private holds = (token: number): boolean => {
    let [lo, hi] = [0, this.elements.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((this.elements[mid] ?? 0) <= token) lo = mid + 1;
      else hi = mid;
    }
    const el = this.elements[lo - 1];
    return el !== undefined && token <= this.end(el);
  };

  /** An element's markup with what is taken of it alone; "" for nothing. */
  private markup(el: number): string {
    const { n } = this;
    const unit = this.units.get(el);
    if (unit !== undefined) {
      const [at, end] = [this.before[el] ?? 0, this.before[this.end(el) + 1] ?? 0];
      const own = this.held.get(unit) ?? { at, count: 0, cutAt: this.written };
      this.held.set(unit, { ...own, count: own.count + end - at });
      this.written += end - at;
      return this.source.element(el, n.name[el] === "w:tr" ? this.mergesOf(el) : []);
    }
    const first = this.firstFrom(el);
    if (first === undefined || first > this.end(el) || n.t.kind[el] === TOKEN.empty) return "";
    const inside = children(n, el).map((c) => (n.name[c] === "w:tblPr" ? this.source.element(c, this.lookOf(el, c)) : isProperty(n.name[c] ?? "") ? this.source.element(c) : this.markup(c)));
    const [open, close] = [n.t.start[el] ?? 0, n.t.start[this.end(el)] ?? 0];
    return `${n.t.source.slice(open, n.t.start[el + 1])}${inside.join("")}${n.t.source.slice(close, n.t.start[this.end(el) + 1])}`;
  }

  /** A row whose cells go on a merge from a row that is not in the cut starts it there. */
  private mergesOf(row: number): XmlSplice[] {
    const { n } = this;
    const rows = children(n, n.t.parent[row] ?? -1).filter((c) => n.name[c] === "w:tr");
    const above = rows[rows.indexOf(row) - 1];
    if (above !== undefined && this.holds(above)) return [];
    return collect(n, row, "w:tc").flatMap((cell) => {
      const merge = child(n, child(n, cell, "w:tcPr"), "w:vMerge");
      return merge < 0 || wVal(n, merge) === "restart" ? [] : [{ ...elementRange(n.t, merge), text: this.m.tag("vMerge", [["w:val", "restart"]], true) }];
    });
  }

  /** A table that comes without its first or its last row gives no other row that one's look. */
  private lookOf(table: number, tblPr: number): XmlSplice[] {
    const { n } = this;
    const look = child(n, tblPr, "w:tblLook");
    const rows = collect(n, table, "w:tr");
    const off = [...(this.holds(rows[0] ?? -1) ? [] : ["firstRow"]), ...(this.holds(rows.at(-1) ?? -1) ? [] : ["lastRow"])];
    if (look < 0 || off.length === 0) return [];
    const bits = (off.includes("firstRow") ? 0x20 : 0) | (off.includes("lastRow") ? 0x40 : 0);
    return attributesOf(n.t, look).flatMap((a) => {
      const name = localName(a.name);
      const mask = Number.parseInt(a.raw, 16);
      const now = off.includes(name) ? "0" : name === "val" && !Number.isNaN(mask) ? (mask & ~bits).toString(16).toUpperCase().padStart(4, "0") : a.raw;
      return now === a.raw ? [] : [{ from: a.valueStart, to: a.valueEnd, text: now }];
    });
  }

  /** Whether a block is a table, or a control or the like whose first (0) or last (-1) block is one. */
  private tableAt(el: number, which: 0 | -1): boolean {
    const name = this.n.name[el] ?? "";
    if (name === "w:tbl") return true;
    const inner = name === "w:sdt" || name === "w:sdtContent" || name === "w:customXml" ? children(this.n, el).filter((c) => /^w:(?:p|tbl|sdt|sdtContent|customXml)$/u.test(this.n.name[c] ?? "")).at(which) : undefined;
    return inner !== undefined && this.tableAt(inner, which);
  }

  /** A paragraph of the cut's own, which stands in no place of the file. */
  paragraph(inner = ""): void {
    const p = this.m.w.el("p");
    this.out.push(inner === "" ? `<${p}/>` : `<${p}>${inner}</${p}>`);
    this.written += 1;
    this.open = false;
  }

  /** The blocks of a container that hold units, with what stands beside them. `start`: before the first; `then`: after each. */
  blocks(
    container: number,
    then: (block: number, next: number | undefined) => void = () => undefined,
    start: (first: number) => void = () => undefined,
  ): void {
    const { n } = this;
    const blocks = children(n, container).filter((c) => {
      const first = this.firstFrom(c);
      return first !== undefined && first <= this.end(c);
    });
    const loose = looseEnds(n, blocks, this.holds);
    if (blocks[0] !== undefined) start(blocks[0]);
    blocks.forEach((c, k) => {
      const around = loose.get(c);
      for (const p of around?.before.paragraphs ?? []) this.paragraph(p);
      // Two tables with nothing between them are one to Word.
      if (this.open && k > 0 && this.tableAt(c, 0)) this.paragraph();
      this.out.push(...(around?.before.marks ?? []), this.markup(c), ...(around?.after.marks ?? []));
      this.open = this.tableAt(c, -1);
      for (const p of around?.after.paragraphs ?? []) this.paragraph(p);
      then(c, blocks[k + 1]);
    });
  }

  /** What was written, ended with a paragraph as a story is. */
  text(): string {
    if (this.open) this.paragraph();
    for (const [{ el, beside }, place] of this.held) this.placed.push({ elements: [el, ...beside].sort((a, b) => a - b), ...place });
    return this.out.join("");
  }
}
