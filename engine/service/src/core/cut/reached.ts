// What the lines of a cut reach of the parts that serve the whole file: the styles they and their tables, runs, notes and
// lists are in, with the styles those rest on or are followed by, the lists, and the fonts. A long file's styles alone can
// be a hundred times the size of a cut.
import type { Numbering } from "../styles/index.ts";
import { attr, child, children, wVal, type Named } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";

/** Part of an XML part: every token of these elements. */
export interface Stretch {
  readonly n: Named;
  readonly elements: readonly number[];
}

export function* tokensOf({ n, elements }: Stretch): Generator<number> {
  for (const el of elements) for (let i = el; i <= (n.t.pair[el] ?? el); i++) if (n.name[i] !== "") yield i;
}

const STYLED: ReadonlySet<string> = new Set(["w:pStyle", "w:rStyle", "w:tblStyle"]);
const FOLLOWED: readonly string[] = ["w:basedOn", "w:link", "w:next"];
const FONT = /^(?:ascii|hAnsi|eastAsia|cs|font|name)$/u;

/** What a cut takes along though nobody asked for it as a line. */
export interface Along {
  /** The paragraph before its first line of the body, and the one after its last: only shown. */
  readonly beside?: boolean;
  /** Styles and lists that no line of it has: styles by their ids or by the names that a person sees. */
  readonly styles?: "all" | readonly string[];
  readonly lists?: readonly number[];
}

export class Reached {
  readonly styles: Set<string> = new Set();
  readonly lists: Set<number> = new Set();
  private readonly byId = new Map<string, number>();
  private readonly nums = new Map<number, number>();
  private readonly abstracts = new Map<string, number>();
  private readonly sheet: Named | null;
  private readonly lists_: Named | null;
  private readonly numbering: Numbering;

  constructor(sheet: Named | null, lists: Named | null, numbering: Numbering) {
    this.sheet = sheet;
    this.lists_ = lists;
    this.numbering = numbering;
    if (sheet !== null)
      for (const c of children(sheet, sheet.t.root)) {
        const id = sheet.name[c] === "w:style" ? attr(sheet, c, "w", "styleId") : undefined;
        if (id === undefined || this.byId.has(id)) continue;
        this.byId.set(id, c);
      }
    if (lists !== null)
      for (const c of children(lists, lists.t.root)) {
        const id = attr(lists, c, "w", lists.name[c] === "w:num" ? "numId" : "abstractNumId") ?? "";
        if (lists.name[c] === "w:num" && !this.nums.has(Number(id))) this.nums.set(Number(id), c);
        if (lists.name[c] === "w:abstractNum" && !this.abstracts.has(id)) this.abstracts.set(id, c);
      }
    // The styles of whatever names none.
    if (sheet !== null) for (const [id, c] of this.byId) if (["1", "true", "on"].includes(attr(sheet, c, "w", "default") ?? "")) this.style(id);
  }

  /** Every style and list that these elements name. */
  from(some: Stretch): void {
    for (const i of tokensOf(some)) {
      const name = some.n.name[i] ?? "";
      if (STYLED.has(name)) this.style(wVal(some.n, i) ?? "");
      else if (name === "w:numId") this.list(Number(wVal(some.n, i) ?? 0));
    }
  }

  style(id: string): void {
    const at = this.byId.get(id);
    if (this.styles.has(id) || at === undefined || this.sheet === null) return;
    this.styles.add(id);
    for (const c of children(this.sheet, at)) if (FOLLOWED.includes(this.sheet.name[c] ?? "")) this.style(wVal(this.sheet, c) ?? "");
    this.from({ n: this.sheet, elements: [at] });
  }

  list(numId: number): void {
    const at = this.nums.get(numId);
    if (this.lists.has(numId) || at === undefined || this.lists_ === null) return;
    this.lists.add(numId);
    const abstract = this.numbering.nums.get(numId)?.abstract ?? "";
    const link = this.numbering.links.get(abstract);
    if (link !== undefined) this.style(link);
    const definition = this.abstracts.get(abstract);
    this.from({ n: this.lists_, elements: definition === undefined ? [at] : [at, definition] });
  }

  /** What is taken along beside what the lines name. Gives the names of styles that the file has not. */
  along({ styles = [], lists = [] }: Along): string[] {
    const n = this.sheet;
    for (const id of lists) this.list(id);
    if (styles === "all") for (const id of this.byId.keys()) this.style(id);
    if (styles === "all" || styles.length === 0) return [];
    const byName = new Map([...this.byId].map(([id, c]) => [(n === null ? "" : (wVal(n, child(n, c, "w:name")) ?? "")).toLowerCase(), id] as const));
    return styles.filter((name) => {
      const ids = new Set([this.byId.has(name) ? name : undefined, byName.get(name.toLowerCase())].flatMap((id) => id ?? []));
      for (const id of ids) this.style(id);
      return ids.size === 0;
    });
  }

  /** The element of a list, or of a definition. */
  numAt(numId: number): number {
    return this.nums.get(numId) ?? -1;
  }
  abstractAt(id: string): number {
    return this.abstracts.get(id) ?? -1;
  }

  /** The styles part with the styles reached alone. */
  sheetText(): string | null {
    const n = this.sheet;
    if (n === null) return null;
    return without(n, (c) => n.name[c] !== "w:style" || this.styles.has(attr(n, c, "w", "styleId") ?? ""));
  }

  /** The numbering part's children to take out: the lists and definitions not reached. */
  listsGone(): (c: number) => boolean {
    const n = this.lists_;
    const abstracts = new Set([...this.lists].map((id) => this.numbering.nums.get(id)?.abstract));
    const pictures = new Set<string>();
    if (n !== null)
      for (const id of abstracts)
        for (const i of tokensOf({ n, elements: id === undefined ? [] : [this.abstractAt(id)].filter((x) => x >= 0) }))
          if (n.name[i] === "w:lvlPicBulletId") pictures.add(wVal(n, i) ?? "");
    return (c) => {
      const name = n?.name[c];
      if (n === null) return false;
      if (name === "w:num") return !this.lists.has(Number(attr(n, c, "w", "numId")));
      if (name === "w:abstractNum") return !abstracts.has(attr(n, c, "w", "abstractNumId") ?? "");
      return name === "w:numPicBullet" && !pictures.has(attr(n, c, "w", "numPicBulletId") ?? "");
    };
  }
}

/** The splices that take children of a part's root out. */
export const goneSplices = (n: Named, gone: (c: number) => boolean): XmlSplice[] =>
  children(n, n.t.root).flatMap((c) => (gone(c) ? [{ ...elementRange(n.t, c), text: "" }] : []));

/** A part's text with those of its root's children alone that `keep` holds for. */
export const without = (n: Named, keep: (c: number) => boolean): string => spliceXml(n.t.source, goneSplices(n, (c) => !keep(c)));

/** The names of fonts that some XML gives its words, and those a theme does. */
export function fontsNamed(texts: readonly string[]): ReadonlySet<string> {
  const out = new Set<string>();
  for (const text of texts)
    for (const [, name = "", value = ""] of text.matchAll(/[\s:](\w+)="([^"]*)"/gu)) if (FONT.test(name) || name === "typeface") out.add(value.toLowerCase());
  return out;
}

