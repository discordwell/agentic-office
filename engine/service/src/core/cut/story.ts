// A story of a cut: its units in their order, in the controls that hold them, with what goes beside them. A
// unit's own markup stays as it is but for the splices it is given.
import { markupAt, type Markup } from "../constructs/xml.ts";
import type { Source } from "../join/source.ts";
import { child, children, type Named } from "../wml/index.ts";
import { TOKEN } from "../xml/index.ts";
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
  /** The last block is a paragraph that waits to go: Word has none at the end of a story, and nothing says there what waits. */
  private waits = false;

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
      return this.source.element(el);
    }
    const first = this.firstFrom(el);
    if (first === undefined || first > this.end(el) || n.t.kind[el] === TOKEN.empty) return "";
    const inside = children(n, el).map((c) => (isProperty(n.name[c] ?? "") ? this.source.element(c) : this.markup(c)));
    const [open, close] = [n.t.start[el] ?? 0, n.t.start[this.end(el)] ?? 0];
    return `${n.t.source.slice(open, n.t.start[el + 1])}${inside.join("")}${n.t.source.slice(close, n.t.start[this.end(el) + 1])}`;
  }

  /** Whether a block is a table, or a control or the like whose first (0) or last (-1) block is one. */
  private tableAt(el: number, which: 0 | -1): boolean {
    const name = this.n.name[el] ?? "";
    if (name === "w:tbl") return true;
    const inner = name === "w:sdt" || name === "w:sdtContent" || name === "w:customXml" ? children(this.n, el).filter((c) => /^w:(?:p|tbl|sdt|sdtContent|customXml)$/u.test(this.n.name[c] ?? "")).at(which) : undefined;
    return inner !== undefined && this.tableAt(inner, which);
  }

  /** Whether a block is a paragraph that a tracked change takes away with its end. */
  private goes(el: number): boolean {
    const { n } = this;
    const mark = n.name[el] === "w:p" ? child(n, child(n, el, "w:pPr"), "w:rPr") : -1;
    return child(n, mark, "w:del") >= 0 || child(n, mark, "w:moveFrom") >= 0;
  }

  /** A paragraph of the cut's own, which stands in no place of the file. */
  paragraph(inner = ""): void {
    const p = this.m.w.el("p");
    this.out.push(inner === "" ? `<${p}/>` : `<${p}>${inner}</${p}>`);
    this.written += 1;
    this.open = false;
    this.waits = false;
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
      this.waits = this.goes(c);
      for (const p of around?.after.paragraphs ?? []) this.paragraph(p);
      then(c, blocks[k + 1]);
    });
  }

  /** What was written, ended with a paragraph as a story is. */
  text(): string {
    if (this.open || this.waits) this.paragraph();
    for (const [{ el, beside }, place] of this.held) this.placed.push({ elements: [el, ...beside].sort((a, b) => a - b), ...place });
    return this.out.join("");
  }
}
