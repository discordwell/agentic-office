// A paragraph as the bring reads it: atoms over its own XML, each with the run and the wrappers it sits in, so a
// change brought from another copy is written with that copy's run properties and revision, and the file's own
// paragraph is written again only where a change lands. A character of a text or field code, a run item (a tab, a
// break, a field character, an object, a note reference), a mark (a comment's range ends and reference, a bookmark),
// and the split an inserted paragraph mark makes are atoms; the rejected view is the atoms no insertion holds.
import { attr, children, text, type Named } from "../wml/names.ts";
import { elementRange, TOKEN, tokenText } from "../xml/index.ts";

export type RevKind = "ins" | "del" | "moveFrom" | "moveTo";
export interface Rev {
  readonly kind: RevKind;
  readonly author: string;
  readonly date: string;
  readonly id: string;
}

/** An element an atom sits in, outermost first: a revision, or a container such as a link. */
export interface Wrap {
  readonly name: string;
  /** Its opening as written: the start tag, and for a container its properties and a content control's sdtContent. */
  readonly open: string;
  readonly close: string;
  /** Unique in its document: the side's name and the element's token. */
  readonly key: string;
  readonly rev: Rev | null;
}

/** The run an atom came from: its start tag and its properties as written ("" for none). */
export interface Run {
  readonly key: string;
  readonly open: string;
  readonly rPr: string;
}

export type Atom =
  | {
      readonly k: "char";
      readonly ch: string;
      /** A character of a field code (w:instrText), not of the text. */
      readonly code: boolean;
      /** In a field's result, which Word works out again and may write anew in a copy it saves. */
      readonly result?: true;
      readonly run: Run;
      readonly chain: readonly Wrap[];
    }
  | {
      readonly k: "item";
      /** Its token. */
      readonly at: number;
      /** What it stands for in the rejected view; "" for an item of no width there (a rendered page break). */
      readonly key: string;
      readonly xml: string;
      readonly result?: true;
      /** null for an item outside a run, such as an equation. */
      readonly run: Run | null;
      readonly chain: readonly Wrap[];
    }
  | {
      readonly k: "mark";
      readonly kind: MarkKind;
      /** The w:id it carries, or null. */
      readonly id: string | null;
      readonly xml: string;
      /** A comment reference's run; null for a mark outside a run. */
      readonly run: Run | null;
      readonly chain: readonly Wrap[];
      /** A move range's mark that stands between paragraphs: before or after the paragraph it is read with. */
      readonly outside?: "before" | "after";
    }
  | {
      readonly k: "split";
      /** The paragraph the inserted mark ends: its start tag and properties, the mark's revision among them. */
      readonly p: Para;
      readonly chain: readonly Wrap[];
    };

export type MarkKind = "start" | "end" | "ref" | "move" | "bookmark" | "other";

export interface Para {
  readonly at: number;
  readonly open: string;
  readonly pPr: string;
  /** The paragraph mark's own revision (pPr's rPr): inserted, deleted or moved. */
  readonly mark: Rev | null;
}

const REVS: Readonly<Record<string, RevKind>> = {
  "w:ins": "ins",
  "w:del": "del",
  "w:moveFrom": "moveFrom",
  "w:moveTo": "moveTo",
};
/** Containers inside a paragraph whose content is read as the paragraph's. */
const CONTAINERS = new Set([
  "w:hyperlink",
  "w:fldSimple",
  "w:smartTag",
  "w:customXml",
  "w:dir",
  "w:bdo",
  "w:sdt",
]);
/** A container's own properties, which open it. */
const OWN_PROPS = new Set(["w:smartTagPr", "w:customXmlPr", "w:sdtPr", "w:sdtEndPr", "w:fldData"]);
const MARKS: Readonly<Record<string, MarkKind>> = {
  "w:commentRangeStart": "start",
  "w:commentRangeEnd": "end",
  "w:moveFromRangeStart": "move",
  "w:moveFromRangeEnd": "move",
  "w:moveToRangeStart": "move",
  "w:moveToRangeEnd": "move",
  "w:bookmarkStart": "bookmark",
  "w:bookmarkEnd": "bookmark",
};
const ITEM_KEYS: Readonly<Record<string, string>> = {
  "w:tab": "\t",
  "w:ptab": "\t",
  "w:cr": "\n",
  "w:noBreakHyphen": "\u2011",
  "w:softHyphen": "\u00ad",
  "w:footnoteReference": "⟦note⟧",
  "w:endnoteReference": "⟦note⟧",
  "w:lastRenderedPageBreak": "",
};

export const isInsertion = (w: Wrap): boolean => w.rev?.kind === "ins" || w.rev?.kind === "moveTo";
export const isDeletion = (w: Wrap): boolean => w.rev?.kind === "del" || w.rev?.kind === "moveFrom";
/** In the rejected view: a character or an item of width that no insertion holds. */
export const inRejected = (a: Atom): boolean =>
  (a.k === "char" || (a.k === "item" && a.key !== "")) &&
  !isResult(a) &&
  !a.chain.some(isInsertion);
/** A field's result: the copies do not line up on it, as Word writes it anew; the file's stays as it is. */
export const isResult = (a: Atom): boolean =>
  (a.k === "char" || a.k === "item") &&
  (a.result === true || a.chain.some((w) => w.name === "w:fldSimple"));

const src = (n: Named, i: number): string => {
  const r = elementRange(n.t, i);
  return n.t.source.slice(r.from, r.to);
};

export function revOf(n: Named, el: number): Rev | null {
  const kind = REVS[n.name[el] ?? ""];
  if (kind === undefined) return null;
  return {
    kind,
    author: attr(n, el, "w", "author") ?? "",
    date: attr(n, el, "w", "date") ?? "",
    id: attr(n, el, "w", "id") ?? "",
  };
}

function itemKey(n: Named, c: number): string {
  const name = n.name[c] ?? "";
  const known = ITEM_KEYS[name];
  if (known !== undefined) return known;
  if (name === "w:br")
    return (attr(n, c, "w", "type") ?? "textWrapping") === "textWrapping" ? "\n" : "⟦page⟧";
  if (name === "w:fldChar") return `⟦field ${attr(n, c, "w", "fldCharType") ?? ""}⟧`;
  if (name === "w:sym") return `⟦symbol ${attr(n, c, "w", "char") ?? ""}⟧`;
  return `⟦${name}⟧`;
}

class Reader {
  readonly atoms: Atom[] = [];
  /** The complex fields open at this point, innermost last: in their code, or past their separator in their result. */
  private readonly fields: ("code" | "result")[] = [];
  private readonly n: Named;
  private readonly side: string;

  constructor(n: Named, side: string) {
    this.n = n;
    this.side = side;
  }

  run(r: number, chain: readonly Wrap[]): void {
    const n = this.n;
    if (n.t.kind[r] !== TOKEN.start) return;
    const rPrAt = children(n, r).find((c) => n.name[c] === "w:rPr");
    const run: Run = {
      key: `${this.side}:${r}`,
      open: tokenText(n.t, r),
      rPr: rPrAt === undefined ? "" : src(n, rPrAt),
    };
    for (const c of children(n, r)) {
      const name = n.name[c] ?? "";
      if (name === "w:rPr") continue;
      if (
        name === "w:t" ||
        name === "w:delText" ||
        name === "w:instrText" ||
        name === "w:delInstrText"
      ) {
        const code = name.endsWith("nstrText");
        const result = this.fields.includes("result");
        for (const ch of n.t.kind[c] === TOKEN.start ? text(n, c) : "")
          this.atoms.push({ k: "char", ch, code, run, chain, ...(result ? { result } : {}) });
      } else if (name === "w:fldChar") {
        const type = attr(n, c, "w", "fldCharType");
        if (type === "end") this.fields.pop();
        const result = this.fields
          .slice(0, type === "separate" ? -1 : undefined)
          .includes("result");
        this.atoms.push({
          k: "item",
          key: itemKey(n, c),
          xml: src(n, c),
          at: c,
          run,
          chain,
          ...(result ? { result } : {}),
        });
        if (type === "begin") this.fields.push("code");
        if (type === "separate" && this.fields.length > 0)
          this.fields[this.fields.length - 1] = "result";
      } else if (name === "w:commentReference")
        this.atoms.push({
          k: "mark",
          kind: "ref",
          id: attr(n, c, "w", "id") ?? null,
          xml: src(n, c),
          run,
          chain,
        });
      else {
        const result = this.fields.includes("result");
        this.atoms.push({
          k: "item",
          key: itemKey(n, c),
          xml: src(n, c),
          at: c,
          run,
          chain,
          ...(result ? { result } : {}),
        });
      }
    }
  }

  content(parent: number, chain: readonly Wrap[]): void {
    const n = this.n;
    for (const c of children(n, parent)) {
      const name = n.name[c] ?? "";
      if (name === "w:pPr" || OWN_PROPS.has(name)) continue;
      const mark = MARKS[name];
      if (name === "w:r") this.run(c, chain);
      else if (REVS[name] !== undefined) {
        if (n.t.kind[c] !== TOKEN.start) continue;
        const close = tokenText(n.t, n.t.pair[c] ?? c);
        const wrap: Wrap = {
          name,
          open: tokenText(n.t, c),
          close,
          key: `${this.side}:${c}`,
          rev: revOf(n, c),
        };
        this.content(c, [...chain, wrap]);
      } else if (CONTAINERS.has(name)) this.container(c, chain);
      else if (mark !== undefined)
        this.atoms.push({
          k: "mark",
          kind: mark,
          id: attr(n, c, "w", "id") ?? null,
          xml: src(n, c),
          run: null,
          chain,
        });
      else if (name === "w:proofErr" || name === "w:permStart" || name === "w:permEnd")
        this.atoms.push({ k: "mark", kind: "other", id: null, xml: src(n, c), run: null, chain });
      else this.atoms.push({ k: "item", key: `⟦${name}⟧`, xml: src(n, c), at: c, run: null, chain });
    }
  }

  /** A link, field, smart tag or content control: its content read inside it. */
  private container(c: number, chain: readonly Wrap[]): void {
    const n = this.n;
    const t = n.t;
    const name = n.name[c] ?? "";
    const inner = name === "w:sdt" ? children(n, c).find((k) => n.name[k] === "w:sdtContent") : c;
    const first =
      inner === undefined || t.kind[inner] !== TOKEN.start
        ? undefined
        : children(n, inner).find((k) => !OWN_PROPS.has(n.name[k] ?? ""));
    // A container with nothing in it is one item: the bring writes it as it is.
    const whole = (): void => void this.atoms.push({ k: "item", key: `⟦${name}⟧`, xml: src(n, c), at: c, run: null, chain });
    if (t.kind[c] !== TOKEN.start || inner === undefined || first === undefined) return whole();
    const open = t.source.slice(t.start[c] ?? 0, t.start[first] ?? 0);
    const close = t.source.slice(t.start[t.pair[inner] ?? inner] ?? 0, elementRange(t, c).to);
    const wrap: Wrap = { name, open, close, key: `${this.side}:${c}`, rev: null };
    const had = this.atoms.length;
    this.content(inner, [...chain, wrap]);
    // Runs that hold no words, as an emptied control has one, are nothing by themselves.
    if (this.atoms.length === had) whole();
  }
}

/** A paragraph's start tag, properties and mark revision. */
export function paraOf(n: Named, p: number): Para {
  const pPrAt = children(n, p).find((c) => n.name[c] === "w:pPr");
  const rPrAt =
    pPrAt === undefined ? undefined : children(n, pPrAt).find((c) => n.name[c] === "w:rPr");
  const markAt =
    rPrAt === undefined
      ? undefined
      : children(n, rPrAt).find((c) => REVS[n.name[c] ?? ""] !== undefined);
  return {
    at: p,
    open: tokenText(n.t, p),
    pPr: pPrAt === undefined ? "" : src(n, pPrAt),
    mark: markAt === undefined ? null : revOf(n, markAt),
  };
}

/** A move range's mark between paragraphs, read with the paragraph it stands before or after. */
export const rangeMark = (n: Named, c: number, outside: "before" | "after"): Atom => ({
  k: "mark",
  kind: "move",
  id: attr(n, c, "w", "id") ?? null,
  xml: src(n, c),
  run: null,
  chain: [],
  outside,
});

/** A paragraph's atoms, read from its own XML. `side` keeps one document's runs and wrappers apart from another's. */
export function atomsOf(n: Named, p: number, side: string): Atom[] {
  const r = new Reader(n, side);
  r.content(p, []);
  return r.atoms;
}
