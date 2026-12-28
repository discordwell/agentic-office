// A file's styles as its styles part has them: what each states, what it is based on, its list, and the defaults they
// stand on.
import { readNumPr, type NumRef } from "../styles/index.ts";
import { attr, child, children, wVal, type Named } from "../wml/index.ts";
import { over, propsOf, styleLook, type Look } from "./looks.ts";
import type { Rethemed } from "./theme.ts";

export type Kind = "paragraph" | "character" | "table";
export const KINDS: ReadonlySet<string> = new Set(["paragraph", "character", "table"]);
export const EMPTY: Look = new Map();

export interface Own {
  readonly el: number;
  readonly kind: string;
  readonly name: string;
  readonly basedOn: string | null;
  readonly look: Look;
  readonly numPr: NumRef | null;
}

/** A file's styles as its styles part has them. */
export class Sheet {
  readonly byId: Map<string, Own> = new Map();
  readonly defaults: Look;
  readonly ofKind: ReadonlyMap<string, string>;

  constructor(n: Named | null, theme: Rethemed) {
    const root = n === null ? [] : children(n, n.t.root);
    const ofKind = new Map<string, string>();
    let defaults: Look = EMPTY;
    for (const el of n === null ? [] : root) {
      if (n === null) break;
      if (n.name[el] === "w:docDefaults")
        defaults = over(
          propsOf(n, child(n, child(n, el, "w:pPrDefault"), "w:pPr"), "p", theme),
          propsOf(n, child(n, child(n, el, "w:rPrDefault"), "w:rPr"), "r", theme),
        );
      const id = n.name[el] === "w:style" ? attr(n, el, "w", "styleId") : undefined;
      if (id === undefined || this.byId.has(id)) continue;
      const val = (name: string): string | null => {
        const c = child(n, el, name);
        return c < 0 ? null : (wVal(n, c) ?? null);
      };
      const kind = attr(n, el, "w", "type") ?? "paragraph";
      const pPr = child(n, el, "w:pPr");
      this.byId.set(id, {
        el,
        kind,
        name: val("w:name") ?? id,
        basedOn: val("w:basedOn"),
        look: styleLook(n, el, theme),
        numPr: pPr < 0 ? null : readNumPr(n, child(n, pPr, "w:numPr")),
      });
      if (["1", "true"].includes(attr(n, el, "w", "default") ?? "") && !ofKind.has(kind)) ofKind.set(kind, id);
    }
    if (!ofKind.has("paragraph"))
      for (const [id, s] of this.byId)
        if (s.kind === "paragraph" && s.name.toLowerCase() === "normal") ofKind.set("paragraph", id);
    // A style based on itself, by way of others too, stands on none.
    for (const [id, s] of this.byId) {
      const seen = new Set([id]);
      let at = s.basedOn;
      while (at !== null && !seen.has(at)) {
        seen.add(at);
        at = this.byId.get(at)?.basedOn ?? null;
      }
      if (at === id) this.byId.set(id, { ...s, basedOn: null });
    }
    this.defaults = defaults;
    this.ofKind = ofKind;
  }

  /** The style of a kind that has a name, which Word knows it by. */
  idOf(kind: string, name: string): string | null {
    return [...this.byId].find(([, s]) => s.kind === kind && s.name.toLowerCase() === name)?.[0] ?? null;
  }

  /** The style and those it is based on, itself first. */
  chain(id: string | null): Own[] {
    const out: Own[] = [];
    for (let at = id; at !== null && out.length < 32;) {
      const s = this.byId.get(at);
      if (s === undefined || out.includes(s)) break;
      out.push(s);
      at = s.basedOn;
    }
    return out;
  }

  stated(id: string | null): Look {
    return over(EMPTY, ...this.chain(id).map((s) => s.look).reverse());
  }

  /**
   * The list its chain numbers a paragraph by, at the level its nearest style names, which may be one under the list's;
   * null for none, or one taken off (numId 0).
   */
  numPr(id: string | null): NumRef | null {
    const chain = this.chain(id).flatMap((s) => s.numPr ?? []);
    const at = chain.findIndex((num) => num.numId !== null);
    const numId = chain[at]?.numId ?? 0;
    return numId === 0 ? null : { numId, ilvl: chain.slice(0, at + 1).find((num) => num.ilvl !== null)?.ilvl ?? null };
  }
}
