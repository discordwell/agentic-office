// A document's body as the bring lines it up: its paragraphs, tables and rows in reading order, each read with its
// own tracked changes rejected, as Reject All in Word would leave it. Paragraphs an inserted mark ends join the next
// one, as Reject joins them; a row a pending change inserts is left out, and kept beside the row before it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart } from "../opc/index.ts";
import { children, nameElements, type Named } from "../wml/names.ts";
import { elementRange } from "../xml/index.ts";
import {
  atomsOf,
  inRejected,
  paraOf,
  rangeMark,
  revOf,
  type Atom,
  type Para,
  type Rev,
} from "./atoms.ts";

/** Paragraphs that are one paragraph in the rejected view: each but the last ends in an inserted mark. */
export interface Group {
  readonly paras: readonly Para[];
  /** Their atoms, a split between each two. */
  readonly atoms: readonly Atom[];
  /** Source offsets from the first paragraph's start through the last one's end. */
  readonly from: number;
  readonly to: number;
}

export interface Unit {
  readonly index: number;
  readonly cls: "text" | "table" | "row";
  readonly nested: boolean;
  /** The rejected view's text, for the aligner. */
  readonly text: string;
  readonly key: string;
  /** The unit index of the row that holds it, or -1; its cell's index in that row, or -1. */
  readonly row: number;
  readonly column: number;
  readonly group: Group | null;
  /** The w:tbl or w:tr token of a table or row unit; a text unit's first paragraph. */
  readonly el: number;
  /** A row's own pending insertion or deletion (trPr). */
  readonly rowMark: Rev | null;
  /** A row: the rows a pending change inserts just after it, by w:tr token; a table: those before its first row. */
  readonly added: number[];
  readonly anchor: null;
}

export interface Body {
  readonly name: string;
  readonly doc: OpenDocument;
  readonly part: PartName;
  readonly n: Named;
  readonly units: readonly Unit[];
}

const INSERTED = new Set(["ins", "moveTo"]);
const MOVE_RANGES = new Set([
  "w:moveFromRangeStart",
  "w:moveFromRangeEnd",
  "w:moveToRangeStart",
  "w:moveToRangeEnd",
]);

/** The move range marks that stand directly before and after a paragraph, between blocks. */
interface Around {
  readonly before: number[];
  readonly after: number[];
}

/**
 * A moved paragraph's atoms, with the end of its move's range after its last words read as standing after the
 * paragraph, where Word writes it: LibreOffice writes it inside.
 */
function endsAfter(p: Para, atoms: readonly Atom[]): Atom[] {
  const side = p.mark?.kind === "moveFrom" ? "From" : p.mark?.kind === "moveTo" ? "To" : null;
  let k = atoms.length;
  while (k > 0 && atoms[k - 1]?.k === "mark") k--;
  return atoms.map((a, i): Atom =>
    side !== null && i >= k && a.k === "mark" && a.xml.startsWith(`<w:move${side}RangeEnd`)
      ? { ...a, outside: "after" }
      : a,
  );
}

/** The rejected view's keys of a group: one per character or item; a field code's characters marked apart. */
export const rejectedKeys = (atoms: readonly Atom[]): string[] =>
  atoms
    .filter(inRejected)
    .map((a) => (a.k === "char" ? (a.code ? `\u0001${a.ch}` : a.ch) : a.k === "item" ? a.key : ""));

/** The rejected view's words of a group, field codes left out. */
export const rejectedText = (atoms: readonly Atom[]): string =>
  atoms
    .filter(inRejected)
    .map((a) => (a.k === "char" ? (a.code ? "" : a.ch) : a.k === "item" ? a.key : ""))
    .join("");

class Units {
  readonly out: Unit[] = [];
  private readonly n: Named;
  private readonly side: string;

  constructor(n: Named, side: string) {
    this.n = n;
    this.side = side;
  }

  private push(u: Omit<Unit, "index" | "key" | "anchor">): Unit {
    const unit: Unit = {
      ...u,
      index: this.out.length,
      anchor: null,
      key: `${u.cls}\u0000${u.text}`,
    };
    this.out.push(unit);
    return unit;
  }

  /**
   * The blocks of a body, a cell or a block content control. A move range's mark between paragraphs is read with the
   * paragraph it stands directly before, or an end with the one it directly follows.
   */
  blocks(parent: number, row: number, column: number): void {
    const n = this.n;
    let pending: number[] = [];
    let ready = false;
    let lead: number[] = [];
    let after: number | null = null;
    const around = new Map<number, Around>();
    const of = (p: number): Around => {
      const a = around.get(p) ?? { before: [], after: [] };
      around.set(p, a);
      return a;
    };
    const flush = (): void => {
      if (pending.length > 0) this.group(pending, row, column, around);
      pending = [];
      ready = false;
    };
    for (const c of children(n, parent)) {
      const name = n.name[c] ?? "";
      if (MOVE_RANGES.has(name)) {
        if (name.endsWith("End") && after !== null && lead.length === 0) of(after).after.push(c);
        else lead.push(c);
        continue;
      }
      if (ready) flush();
      after = name === "w:p" ? c : null;
      if (name === "w:p") {
        if (lead.length > 0) of(c).before.push(...lead);
        pending.push(c);
        ready = !INSERTED.has(paraOf(n, c).mark?.kind ?? "");
      } else if (name === "w:tbl") {
        flush();
        this.table(c, row >= 0);
      } else if (name === "w:sdt" || name === "w:customXml") {
        flush();
        const inner = children(n, c).find((k) => n.name[k] === "w:sdtContent");
        this.blocks(inner ?? c, row, column);
      }
      lead = [];
    }
    flush();
  }

  private group(
    ps: readonly number[],
    row: number,
    column: number,
    around: ReadonlyMap<number, Around>,
  ): void {
    const n = this.n;
    const paras = ps.map((p) => paraOf(n, p));
    const atoms: Atom[] = [];
    paras.forEach((p, k) => {
      const marks = around.get(p.at);
      atoms.push(...(marks?.before ?? []).map((c) => rangeMark(n, c, "before")));
      atoms.push(...endsAfter(p, atomsOf(n, p.at, this.side)));
      atoms.push(...(marks?.after ?? []).map((c) => rangeMark(n, c, "after")));
      if (k < paras.length - 1) atoms.push({ k: "split", p, chain: [] });
    });
    const first = ps[0] ?? 0;
    const last = ps.at(-1) ?? first;
    const group: Group = {
      paras,
      atoms,
      from: elementRange(n.t, around.get(first)?.before[0] ?? first).from,
      to: elementRange(n.t, around.get(last)?.after.at(-1) ?? last).to,
    };
    this.push({
      cls: "text",
      nested: row >= 0,
      text: rejectedText(atoms),
      row,
      column,
      group,
      el: first,
      rowMark: null,
      added: [],
    });
  }

  private table(tbl: number, nested: boolean): void {
    const n = this.n;
    const added: number[] = [];
    const table = this.push({
      cls: "table",
      nested,
      text: "",
      row: -1,
      column: -1,
      group: null,
      el: tbl,
      rowMark: null,
      added,
    });
    let last: Unit = table;
    const texts: string[] = [];
    for (const tr of children(n, tbl).filter((c) => n.name[c] === "w:tr")) {
      const mark = rowMarkOf(n, tr);
      if (mark !== null && INSERTED.has(mark.kind)) {
        last.added.push(tr);
        continue;
      }
      const row = this.push({
        cls: "row",
        nested,
        text: "",
        row: -1,
        column: -1,
        group: null,
        el: tr,
        rowMark: mark,
        added: [],
      });
      last = row;
      const from = this.out.length;
      children(n, tr)
        .filter((c) => n.name[c] === "w:tc")
        .forEach((tc, k) => this.blocks(tc, row.index, k));
      const text = this.out
        .slice(from)
        .filter((u) => u.cls === "text")
        .map((u) => u.text)
        .join("\n");
      this.out[row.index] = { ...row, text, key: `row\u0000${text}` };
      texts.push(text);
    }
    const text = texts.join("\n");
    this.out[table.index] = { ...table, text, key: `table\u0000${text}` };
  }
}

/** A row's own revision: trPr's w:ins or w:del. */
export function rowMarkOf(n: Named, tr: number): Rev | null {
  const trPr = children(n, tr).find((c) => n.name[c] === "w:trPr");
  const at =
    trPr === undefined
      ? undefined
      : children(n, trPr).find((c) => n.name[c] === "w:ins" || n.name[c] === "w:del");
  return at === undefined ? null : revOf(n, at);
}

/** The units of the blocks under an element that is no body: a footnote's or an endnote's. */
export function unitsUnder(n: Named, el: number, side: string): readonly Unit[] {
  const u = new Units(n, side);
  u.blocks(el, -1, -1);
  return u.out;
}

/** The body of a Word document, read for the bring. `side` names it apart from the other documents read with it. */
export function bodyOf(name: string, doc: OpenDocument, side: string): Body {
  const part = mainDocumentPart(doc);
  const xml = packagePart(doc, part)?.xml;
  if (xml === null || xml === undefined) throw new Error(`${part} is not an XML part`);
  const n = nameElements(xml.tokens);
  const u = new Units(n, side);
  const body = children(n, n.t.root).find((c) => n.name[c] === "w:body");
  if (body !== undefined) u.blocks(body, -1, -1);
  return { name, doc, part, n, units: u.out };
}
