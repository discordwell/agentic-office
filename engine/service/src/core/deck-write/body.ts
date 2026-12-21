// A text body as one batch edits it: its paragraphs as slots in order. A slot keeps its source text until an op
// writes it; a deleted or moved-out slot stays as a tombstone at its place in the draft before the batch, so a move
// or an insert that names it lands where it stood. The body is written back as one splice over the range of its
// paragraphs. A body left with none keeps one empty paragraph, as PowerPoint keeps an emptied placeholder or text
// box (inferred from its saves of emptied boxes).
import type { AnchorId, OpId } from "@agentic-office/types";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { withAttr, PPR_ATTRS } from "./el.ts";
import { emptyPara, paraText, readPara, writePara, type Para } from "./para.ts";
import type { BodyLoc } from "./units.ts";
import { proofed } from "./words.ts";

export interface Slot {
  /** Its index in the draft before the batch; null for a paragraph the batch added or moved in. */
  readonly origin: number | null;
  para: Para;
  /** The paragraph's source text while no op wrote it. */
  raw: string | null;
  gone: "deleted" | "moved" | null;
  /** The op that wrote, added or moved it. */
  by: OpId | null;
  /** A paragraph an insert made: its new anchor. */
  readonly made: AnchorId | null;
  /** A paragraph moved in: the anchor it keeps, and where it came from. */
  readonly moved: {
    readonly anchor: AnchorId | null;
    readonly from: BodyLoc;
    readonly origin: number;
  } | null;
}

/** A paragraph with nothing a viewer reads. */
export const blank = (s: Slot): boolean => paraText(s.para).trim() === "";

export class BodyWork {
  readonly loc: BodyLoc;
  readonly slots: Slot[];
  private readonly region: { readonly from: number; readonly to: number };
  private readonly sep: string;
  private readonly pfx: string;

  constructor(loc: BodyLoc, t: XmlTokens) {
    this.loc = loc;
    const ps = loc.body.paragraphs;
    this.slots = ps.map((p, origin) => ({
      origin,
      para: readPara(t, p.src.token),
      raw: t.source.slice(p.src.from, p.src.to),
      gone: null,
      by: null,
      made: null,
      moved: null,
    }));
    const first = ps[0];
    const last = ps.at(-1);
    const end = t.start[t.pair[loc.body.src.token] ?? loc.body.src.token] ?? loc.body.src.to;
    this.region =
      first === undefined || last === undefined
        ? { from: end, to: end }
        : { from: first.src.from, to: last.src.to };
    const second = ps[1];
    const gap =
      first === undefined || second === undefined
        ? ""
        : t.source.slice(first.src.to, second.src.from);
    this.sep = /^\s*$/u.test(gap) ? gap : "";
    const tag = t.source.slice(t.start[loc.body.src.token], t.nameEnd[loc.body.src.token]).slice(1);
    const c = tag.indexOf(":");
    this.pfx = this.slots[0]?.para.pfx ?? (c === -1 ? "" : "a:");
  }

  get prefix(): string {
    return this.pfx;
  }

  /** The slot of the paragraph at `origin` in the draft before the batch. */
  at(origin: number): Slot {
    const s = this.slots.find((x) => x.origin === origin);
    if (s === undefined) throw new RangeError(`no paragraph ${origin} in ${this.loc.key}`);
    return s;
  }

  /** Where a new slot goes: before or after the slot of `origin`, or at the start or end of the body. */
  place(
    where: { readonly before: number } | { readonly after: number } | "start" | "end",
    slots: readonly Slot[],
  ): void {
    let k: number;
    if (where === "start") k = 0;
    else if (where === "end") k = this.endIndex();
    else if ("before" in where) k = this.slots.indexOf(this.at(where.before));
    else k = this.lastOf(where.after) + 1;
    this.slots.splice(k, 0, ...slots);
  }

  /** After the slot of `origin` and every slot an earlier op already put right after it. */
  private lastOf(origin: number): number {
    let k = this.slots.indexOf(this.at(origin));
    while (this.slots[k + 1] !== undefined && this.slots[k + 1]?.origin === null) k++;
    return k;
  }

  /** The end of the text: before a trailing empty paragraph, which PowerPoint keeps last (inferred). */
  private endIndex(): number {
    let k = this.slots.length;
    if (this.live().every(blank)) return k;
    while (k > 0) {
      const s = this.slots[k - 1];
      if (s === undefined || s.gone !== null || s.origin === null || !blank(s)) break;
      k--;
    }
    return k;
  }

  live(): Slot[] {
    return this.slots.filter((s) => s.gone === null);
  }

  /** A body whose every paragraph is empty: new paragraphs replace it, as typing into an empty placeholder does. */
  isEmpty(): boolean {
    return this.slots.filter((s) => s.origin !== null).every(blank);
  }

  changed(): boolean {
    return this.slots.some((s, k) => s.origin !== k || s.gone !== null || s.raw === null);
  }

  /** Where each paragraph of the draft before went: its new index, or deleted, or moved. */
  fates(): (number | "deleted" | "moved")[] {
    const live = this.live();
    return this.loc.body.paragraphs.map((_, k) => {
      const s = this.slots.find((x) => x.origin === k);
      if (s === undefined || s.gone !== null) return s?.gone ?? "deleted";
      return live.indexOf(s);
    });
  }

  /** New indexes of the paragraphs the batch added or moved in. */
  added(): number[] {
    return this.live().flatMap((s, k) => (s.origin === null ? [k] : []));
  }

  private emptied(): string {
    const first = this.slots[0];
    const end =
      first?.para.end ??
      (() => {
        const r = first?.para.items.find((x) => x.kind === "run");
        return r?.kind === "run" && r.rPr !== null
          ? proofed({ ...r.rPr, qname: `${this.pfx}endParaRPr` })
          : null;
      })();
    const pPr = first?.para.pPr == null ? null : withAttr(first.para.pPr, "lvl", null, PPR_ATTRS);
    return writePara({ ...emptyPara(this.pfx, pPr, end), def: first?.para.def ?? null });
  }

  splice(): XmlSplice | null {
    if (!this.changed()) return null;
    const live = this.live();
    const text =
      live.length === 0
        ? this.emptied()
        : live.map((s) => s.raw ?? writePara(s.para)).join(this.sep);
    return { ...this.region, text };
  }

  /** Mark a slot written by op: its text is now written from its model. */
  write(s: Slot, para: Para, by: OpId): void {
    s.para = para;
    s.raw = null;
    s.by = by;
  }
}
