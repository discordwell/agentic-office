// The outline's construct counts, over the main document part: every paragraph of the body, its tables, its block
// content controls and its text boxes. Headers, footers, notes and comments count as stories, notes and comments.
// A count counts elements as a reader would, so it can be held against a file's own declaration.
import type { ConstructId } from "@agentic-office/contracts";
import { headingLevel, hasDirectMark, otherSignature, styleNumbering } from "../styles/index.ts";
import type { Piece, Revision, Story, WBlock, WDoc, WPara } from "../wml/index.ts";
import type { DocView } from "./model.ts";

type Counts = { [K in ConstructId]?: number };
const LOOKALIKE = new Set("‘’“”–—   ​…‑­");
const COMPLEX = /\p{M}|[\p{L}--\p{sc=Latin}]/v;
const LETTER = /\p{L}/u;

class Tally {
  readonly counts: Record<string, number> = {};
  private readonly seen = new Set<string>();
  add(c: ConstructId, n = 1): void {
    if (n > 0) this.counts[c] = (this.counts[c] ?? 0) + n;
  }
  /** Counts once per key, however often it is met. */
  once(c: ConstructId, key: string): void {
    if (this.seen.has(`${c}|${key}`)) return;
    this.seen.add(`${c}|${key}`);
    this.add(c);
  }
}

type Leaf = Extract<Piece, { k: "text" | "tab" | "break" | "object" }>;

function* leaves(
  pieces: readonly Piece[],
): Generator<Leaf | Extract<Piece, { k: "field" | "link" | "control" }>> {
  for (const p of pieces) {
    if (p.k === "mark") continue;
    yield p;
    if (p.k === "link" || p.k === "control") yield* leaves(p.children);
    else if (p.k === "field") yield* leaves(p.result);
  }
}

class DocCounter {
  readonly t: Tally = new Tally();
  private readonly wdoc: WDoc;
  private readonly author: string;

  constructor(wdoc: WDoc, author: string) {
    this.wdoc = wdoc;
    this.author = author;
  }

  blocks(blocks: readonly WBlock[], depth: number): void {
    for (const b of blocks) {
      if (b.k === "p") this.paragraph(b);
      else if (b.k === "sdt") {
        this.t.add("control.block");
        this.blocks(b.blocks, depth);
      } else {
        const merged = b.rows.some((r) => r.cells.some((c) => c.span > 1 || c.vmerge !== null));
        if (merged) this.t.add("table.merged");
        if (depth > 0) this.t.add("table.nested");
        if (depth === 0 && !merged) this.t.add("table.simple");
        for (const r of b.rows) {
          this.structure(r.mark);
          for (const c of r.cells) {
            this.structure(c.mark);
            this.blocks(c.blocks, depth + 1);
          }
        }
      }
    }
  }

  /** A row's or a cell's own revision, counted as a run's would be. */
  private structure(rev: Revision | null): void {
    if (rev === null) return;
    if (rev.kind === "format") this.t.once("revision.format", String(rev.at));
    else if (rev.author !== this.author)
      this.t.once(rev.kind === "ins" ? "revision.ins_other" : "revision.del_other", String(rev.at));
  }

  private paragraph(p: WPara): void {
    const sheet = this.wdoc.sheet;
    const pStyle = p.styleId ?? sheet.defaultParagraph;
    if (headingLevel(sheet, pStyle, p.outlineLvl) !== null) this.t.add("paragraph.heading");
    const numId = p.numPr?.numId ?? null;
    if (numId !== null && numId !== 0) {
      this.t.add("list.numbered");
      const restarts = [...(this.wdoc.numbering.nums.get(numId)?.overrides.values() ?? [])].some(
        (o) => o.start !== null,
      );
      if ((p.numPr?.ilvl ?? 0) >= 1 || restarts) this.t.add("list.nested_restart");
    }
    if (p.numPr === null && styleNumbering(sheet, pStyle) !== null) this.t.add("list.styled");
    if (p.sect >= 0) this.t.add("section.break");
    if (p.markFormat !== null) this.t.add("revision.format");
    for (const [c, n] of Object.entries(p.counted)) this.t.add(c as ConstructId, n);
    this.pieces(p);
  }

  private pieces(p: WPara): void {
    let prev: Leaf | null = null;
    let revised = false;
    let plain = false;
    for (const x of leaves(p.pieces)) {
      if (x.k === "field" || x.k === "link" || x.k === "control") {
        this.wrapper(x);
        continue;
      }
      this.leaf(x);
      if (x.revs.some((r) => r.kind === "ins" || r.kind === "del")) revised = true;
      if (x.k === "text" && x.revs.length === 0) plain = true;
      if (x.k === "text" && prev?.k === "text" && prev.run !== x.run && meets(prev.text, x.text))
        this.t.add("run.split");
      prev = x;
    }
    if (revised && plain) this.t.add("revision.near_other");
  }

  private wrapper(x: Extract<Piece, { k: "field" | "link" | "control" }>): void {
    if (x.k === "link") this.t.add("hyperlink");
    else if (x.k === "control") this.t.add("control.inline");
    else if (x.construct === "field.simple") this.t.add("field.simple");
    else this.t.once("field.complex", String(x.at));
  }

  private leaf(x: Leaf): void {
    for (const r of x.revs) {
      if (r.author === this.author) continue;
      if (r.kind === "ins") this.t.once("revision.ins_other", String(r.at));
      if (r.kind === "del") this.t.once("revision.del_other", String(r.at));
      if (r.kind === "moveFrom") this.t.once("revision.move", String(r.at));
    }
    if (x.format !== null) this.t.once("revision.format", String(x.format.at));
    if (x.k === "text") this.text(x);
    else if (x.k === "tab") this.t.add("tab");
    else if (x.k === "break") this.t.add("break.line");
    else {
      if (x.note === null || !x.note.own) this.t.add(x.construct);
      this.blocks(x.inner, 0);
    }
  }

  private text(x: Extract<Piece, { k: "text" }>): void {
    if (hasDirectMark(x.direct)) this.t.once("run.format.basic", String(x.run));
    if (otherSignature(x.direct) !== "") this.t.once("run.format.mixed", String(x.run));
    if (x.direct.vanish === true) this.t.once("run.hidden", String(x.run));
    for (const ch of x.text) {
      if (LOOKALIKE.has(ch)) this.t.add("chars.lookalike");
      if (COMPLEX.test(ch)) this.t.add("chars.complex");
    }
  }
}

function meets(a: string, b: string): boolean {
  return LETTER.test(a.at(-1) ?? "") && LETTER.test(b.charAt(0));
}

function notes(stories: readonly Story[]): number {
  const ids = new Set<string>();
  for (const s of stories) {
    if (s.scope !== "fn" && s.scope !== "en") continue;
    for (const b of s.blocks)
      if (b.k === "p")
        for (const x of leaves(b.pieces))
          if (x.k === "object" && x.note?.own === true) ids.add(`${s.scope}:${x.note.id}`);
  }
  return ids.size;
}

const cache = new WeakMap<DocView, Map<string, Counts>>();

export function constructCounts(view: DocView, author: string): Counts {
  const hit = cache.get(view)?.get(author);
  if (hit !== undefined) return hit;
  const wdoc = view.wdoc;
  const counter = new DocCounter(wdoc, author);
  const body = wdoc.stories.find((s) => s.scope === "body");
  if (body !== undefined) {
    for (const b of body.blocks)
      if (b.k === "p" && b.styleId === null && b.numPr === null) counter.t.add("paragraph.plain");
    counter.blocks(body.blocks, 0);
    for (const [c, n] of Object.entries(body.counted)) counter.t.add(c as ConstructId, n);
  }
  const t = counter.t;
  t.add("header_footer", wdoc.stories.filter((s) => /^(hdr|ftr)\d+$/.test(s.scope)).length);
  t.add("note.body", notes(wdoc.stories));
  t.add("comment.thread", wdoc.comments.size);
  const out = t.counts as Counts;
  const byAuthor = cache.get(view) ?? new Map<string, Counts>();
  byAuthor.set(author, out);
  cache.set(view, byAuthor);
  return out;
}
