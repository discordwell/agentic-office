// The styles of a file joined to others. A style that looks as the joined file's of that name does is that style. One
// that looks otherwise comes under its name with the file's behind it, "Heading 1 (Costs)", and one the joined file
// lacks under its own; only styles the file uses come. Where the file's document defaults differ, its styles stand on a
// style that holds them; in a table whose own style gives paragraphs a look the defaults would hide (17.7.2: defaults,
// then the table's style, then the paragraph's), the defaults go under the table's style instead.
import { markupAt } from "../constructs/xml.ts";
import { PPR_ORDER } from "../revisions/write/para.ts";
import { shownName } from "../styles/index.ts";
import { child, children, wVal, type Named } from "../wml/index.ts";
import { attributesOf, localName, type XmlSplice } from "../xml/index.ts";
import type { JoinedStyles, Known } from "./joined-styles.ts";
import type { FileLists } from "./lists.ts";
import { alike, over, statedAlike, type Look } from "./looks.ts";
import { EMPTY, Sheet, type Kind, type Own } from "./sheet.ts";
import { first, placed, Source } from "./source.ts";
import { defaultsStyle, lookStyle, plainStyle, STYLE_ORDER } from "./style-xml.ts";
import { goneAt, type Rethemed } from "./theme.ts";

/** A name for a style as Word takes one: no comma or semicolon, which part a style's names. */
const nameOf = (label: string): string => label.replace(/[,;\\{}]/gu, " ").replace(/\s+/gu, " ").trim();

/** A style as the joined file has it, null where it has none to name. */
export interface Mapped {
  readonly id: string | null;
  /** It is the one a paragraph that names none has. */
  readonly byDefault: boolean;
  /** The file's list for the paragraph, which the style does not give: it is named on the paragraph itself. */
  readonly list: { readonly numId: number; readonly ilvl: number } | null;
}

/** Where a paragraph's document defaults stand: under its style, or under the style of the table around it. */
export type Under = "style" | "table";
interface Made {
  readonly own: Own | null;
  readonly known: Known;
  readonly name: string;
  readonly base: string | null;
  readonly renamed: boolean;
}

const DEFAULT_ID: Readonly<Record<Kind, string>> = { paragraph: "Normal", character: "", table: "" };

/** One file's styles as they come to the joined file. */
export class FileStyles {
  private readonly joined: JoinedStyles;
  private readonly sheet: Sheet;
  private readonly source: Source | null;
  private readonly lists: FileLists;
  private readonly label: string;
  /** The file's defaults show as the joined file's do. */
  private readonly sameDefaults: boolean;
  private readonly memo = new Map<string, Known>();
  private readonly made: Made[] = [];
  /** Every style of the joined file that this one brought. */
  private readonly brought = new Set<Known>();
  private readonly roots = new Map<Kind, string>();

  constructor(joined: JoinedStyles, n: Named | null, theme: Rethemed, lists: FileLists, label: string) {
    this.joined = joined;
    this.sheet = new Sheet(n, theme);
    this.source = n === null ? null : new Source(n);
    if (n !== null) this.source?.add(theme.splices(n));
    this.lists = lists;
    this.label = nameOf(label);
    this.sameDefaults = joined.byName || alike(this.sheet.defaults, joined.sheet.defaults);
  }

  /** The names of the file's styles that are others in the joined file, by the old one in lower case. */
  renamed(): ReadonlyMap<string, string> {
    return new Map(this.made.flatMap((m) => (m.own !== null && m.renamed ? [[m.own.name.toLowerCase(), m.name] as const] : [])));
  }

  /** The style a paragraph of style `id` (null: none named) has. `table`: the style of the table around it, undefined for none. */
  para(id: string | null, under: Under, table?: string | null): Mapped {
    const own = this.paragraphStyle(id);
    const held = this.style("paragraph", own, under);
    const to = under === "table" || table === undefined ? held : this.inTable(id, held, table);
    const num = this.sheet.numPr(own);
    const list = num === null || to.lists === this.lists ? null : { numId: num.numId ?? 0, ilvl: this.lists.level(num, own) };
    return { id: to.id, byDefault: to.id === this.defaultId("paragraph"), list };
  }

  /** The indent the style of a paragraph gives over its list's own, which a list named on the paragraph would hide. */
  indentOver(id: string | null, list: { readonly numId: number; readonly ilvl: number }): ReadonlyMap<string, string> {
    const own = id !== null && this.sheet.byId.has(id) ? id : (this.sheet.ofKind.get("paragraph") ?? null);
    const chain = this.sheet.chain(own);
    const at = chain.findIndex((s) => (s.numPr?.numId ?? null) !== null);
    const said = over(EMPTY, ...chain.slice(0, at + 1).map((s) => s.look).reverse());
    const level = this.lists.indent(list);
    const out = new Map<string, string>();
    for (const [k, v] of said)
      if (k.startsWith("p/ind@") && level.get(k) !== v) out.set(k.slice("p/ind@".length), v);
    return out;
  }

  /** The style of a run, or null where the file does not define it. */
  char(id: string): string | null {
    return this.sheet.byId.get(id)?.kind === "character" ? this.style("character", id, "style").id : null;
  }

  /** The style of a table (null: none named); `under` "table": with the file's defaults under it. */
  table(id: string | null, under: Under): { readonly id: string; readonly byDefault: boolean } | null {
    const own = this.tableStyle(id);
    if (own === null && (under === "style" || this.sameDefaults)) return null;
    const to = this.style("table", own, under).id ?? "";
    return { id: to, byDefault: to === this.defaultId("table") };
  }

  /** What the style of a table states in its own file. */
  tableLook(id: string | null): Look {
    return this.sheet.stated(this.tableStyle(id));
  }

  private tableStyle(id: string | null): string | null {
    return id !== null && this.sheet.byId.get(id)?.kind === "table" ? id : (this.sheet.ofKind.get("table") ?? null);
  }

  /**
   * What the style of a table gives a paragraph of style `id` in it that the defaults under the paragraph's style would
   * hide. null: a part of the table, as its first row, gives it too, and no one style for the paragraph could say both.
   */
  private hidden(id: string | null, table: string | null): Look | null {
    const said = this.tableLook(table);
    if (this.sameDefaults || said.size === 0) return EMPTY;
    const style = this.paragraphStyle(id);
    const [was, now] = [this.sheet.stated(style), this.would("paragraph", style)];
    const out = new Map([...said].filter(([k, v]) => /^[pr]\//u.test(k) && !was.has(k) && now.has(k) && now.get(k) !== v));
    // LibreOffice takes a line pitch that comes without its rule for another than the one the style under it gives.
    if (out.has("p/spacing@line")) out.set("p/spacing@lineRule", said.get("p/spacing@lineRule") ?? "auto");
    const parts = [...said].every(([k, v]) => {
      const own_ = /^[^/]+\/([pr]\/.+)$/u.exec(k)?.[1];
      return own_ === undefined || was.has(own_) || !now.has(own_) || (out.get(own_) ?? now.get(own_)) === v;
    });
    return parts ? out : null;
  }

  /** Whether paragraphs of these styles keep their look in a table of style `table` with their defaults under them. */
  fits(paras: Iterable<string | null>, table: string | null): boolean {
    return [...paras].every((id) => this.hidden(id, table) !== null);
  }

  private paragraphStyle(id: string | null): string | null {
    return id !== null && this.sheet.byId.get(id)?.kind === "paragraph" ? id : (this.sheet.ofKind.get("paragraph") ?? null);
  }

  /** The style of a paragraph in a table of style `table`, which states what the table's style gave it. */
  private inTable(id: string | null, to: Known, table: string | null): Known {
    const look = this.hidden(id, table);
    if (look === null || look.size === 0) return to;
    const own = this.paragraphStyle(id);
    const name = `${this.nameOf("paragraph", own).toLowerCase()} in tables`;
    const stated = over(to.stated, look);
    const same = this.joined.known.find((k) => k.name === name && k.numbers === to.numbers && k.lists === to.lists && alike(k.stated, stated));
    if (same !== undefined) return same;
    const named = this.joined.fresh(`${shownName(this.nameOf("paragraph", own))} in tables (${this.label})`);
    const known: Known = { ...to, name, id: named.id, stated, shown: over(this.joined.sheet.defaults, stated), leads: false };
    this.joined.known.push(known);
    this.joined.added.push(lookStyle("paragraph", known.id ?? "", named.name, look, to.id));
    return known;
  }

  private defaultId(kind: Kind): string | null {
    return this.joined.sheet.ofKind.get(kind) ?? null;
  }

  private nameOf(kind: Kind, id: string | null): string {
    return id === null ? DEFAULT_ID[kind] : (this.sheet.byId.get(id)?.name ?? id);
  }

  /** The joined file's style that looks as this one does, if any. */
  private match(kind: Kind, id: string | null, under: Under): Known | undefined {
    const byDefault = this.joined.byName && id === (this.sheet.ofKind.get(kind) ?? null);
    const name = this.nameOf(kind, id).toLowerCase();
    if (byDefault) return this.joined.known.find((k) => k.kind === kind && k.id === this.defaultId(kind));
    const same = this.joined.known.filter((k) => k.kind === kind && k.name === name);
    const own = this.joined.byName ? same.find((k) => k.leads) : undefined;
    if (own !== undefined) return own;
    const num = this.sheet.numPr(id);
    const numbers = num === null ? "" : this.lists.look(num, id);
    const stated = this.sheet.stated(id);
    const shown = over(this.sheet.defaults, stated);
    return same.find(
      (k) =>
        k.numbers === numbers &&
        (kind === "paragraph" && under === "style"
          ? alike(k.shown, shown)
          : statedAlike(k.stated, under === "table" && kind === "table" && !this.sameDefaults ? shown : stated)),
    );
  }

  /** What the style's chain would state in the joined file. */
  private would(kind: Kind, id: string | null): Look {
    const known = this.match(kind, id, "style");
    if (known !== undefined) return known.stated;
    return this.sameDefaults ? this.sheet.stated(id) : over(this.sheet.defaults, this.sheet.stated(id));
  }

  private style(kind: Kind, id: string | null, under: Under): Known {
    // A character's style stands over the paragraph's, and where the defaults are alike there is one place for them.
    const place = kind === "character" || (this.sameDefaults && kind === "table") ? "style" : under;
    const key = `${kind}|${place}|${id ?? ""}`;
    const had = this.memo.get(key) ?? this.match(kind, id, place);
    const to = had ?? this.make(kind, id, place);
    this.memo.set(key, to);
    return to;
  }

  /** The style that holds the file's defaults, for its styles of a kind to stand on; null where they are alike. */
  private root(kind: Kind): string | null {
    if (this.sameDefaults || kind === "character") return null;
    const had = this.roots.get(kind);
    if (had !== undefined) return had;
    const { name, id } = this.joined.fresh(kind === "table" ? `Table defaults (${this.label})` : `Defaults (${this.label})`);
    this.roots.set(kind, id);
    this.joined.added.push(defaultsStyle(kind, id, name, this.sheet.defaults, this.joined.sheet.defaults));
    return id;
  }

  private make(kind: Kind, id: string | null, under: Under): Known {
    const own = id === null ? null : (this.sheet.byId.get(id) ?? null);
    const parent = own?.basedOn != null && this.sheet.byId.get(own.basedOn)?.kind === kind ? own.basedOn : null;
    const base = parent === null ? null : this.style(kind, parent, under);
    const stands = kind === "table" ? under === "table" : under === "style";
    const root = parent === null && stands ? this.root(kind) : null;
    const shown = own === null ? DEFAULT_ID[kind] : shownName(own.name);
    const renamed = this.joined.hasName(shown);
    const inside = kind === "paragraph" && under === "table" && !this.sameDefaults;
    const named = this.joined.fresh(renamed ? `${shown}${inside ? " in tables" : ""} (${this.label})` : (own?.name ?? shown));
    const num = this.sheet.numPr(id);
    const below = base?.stated ?? (root === null ? EMPTY : this.sheet.defaults);
    const stated = over(below, own?.look ?? EMPTY);
    const known: Known = {
      kind,
      name: this.nameOf(kind, id).toLowerCase(),
      id: named.id,
      stated,
      shown: over(this.joined.sheet.defaults, stated),
      numbers: num === null ? "" : this.lists.look(num, id),
      lists: (own?.numPr?.numId ?? null) !== null ? this.lists : (base?.lists ?? null),
      leads: false,
    };
    this.joined.known.push(known);
    this.brought.add(known);
    if (own !== null) this.joined.brought.push(shown);
    this.made.push({ own, known, name: named.name, base: base?.id ?? root, renamed });
    return known;
  }

  /** The id of the file's style `id` where it came as a style of its own, else null. */
  own(id: string): string | null {
    const to = this.at(id);
    return to !== null && this.brought.has(to) ? to.id : null;
  }

  /** The joined file's style for the file's `id`, where something the file holds has it. */
  private at(id: string): Known | null {
    const kind = this.sheet.byId.get(id)?.kind ?? "";
    return this.memo.get(`${kind}|style|${id}`) ?? this.memo.get(`${kind}|table|${id}`) ?? null;
  }

  /** The definitions of the styles that came, their lists used. */
  finish(): void {
    for (const m of this.made)
      this.joined.added.push(m.own === null || this.source === null ? plainStyle(m.known.kind, m.known.id ?? "", m.name, m.base) : this.source.element(m.own.el, this.rewritten(this.source.n, m.own, m)));
    this.made.length = 0;
  }

  private rewritten(n: Named, own: Own, m: Made): XmlSplice[] {
    const out: XmlSplice[] = [];
    const w = markupAt(n, own.el);
    const tag = (local: string, val: string): string => w.tag(local, [["w:val", val]], true);
    for (const a of attributesOf(n.t, own.el)) {
      const local = localName(a.name);
      const from = n.t.source.lastIndexOf(a.name, a.valueStart);
      if (local === "styleId") out.push({ from: a.valueStart, to: a.valueEnd, text: `${m.known.id}${m.renamed ? `" ${a.name.replace("styleId", "customStyle")}="1` : ""}` });
      if (local === "default" || (local === "customStyle" && m.renamed)) out.push({ from: from - 1, to: a.valueEnd + 1, text: "" });
    }
    const name = child(n, own.el, "w:name");
    const based = m.base === null ? "" : tag("basedOn", m.base);
    if (name >= 0) out.push({ ...goneAt(n, name), text: `${tag("name", m.name)}${based}` });
    else out.push(first(n, own.el, `${tag("name", m.name)}${based}`));
    for (const c of children(n, own.el)) {
      const local = n.name[c] ?? "";
      if (["w:aliases", "w:basedOn", "w:rsid", "w:autoRedefine"].includes(local)) out.push(goneAt(n, c));
      if (local !== "w:next" && local !== "w:link") continue;
      const to = this.at(wVal(n, c) ?? "")?.id ?? null;
      out.push(to === null ? goneAt(n, c) : { ...goneAt(n, c), text: tag(local.slice(2), to) });
    }
    const pPr = child(n, own.el, "w:pPr");
    const num = pPr < 0 ? -1 : child(n, child(n, pPr, "w:numPr"), "w:numId");
    if (num >= 0 && own.numPr?.numId != null) out.push({ ...goneAt(n, num), text: tag("numId", String(this.lists.use(own.numPr.numId))) });
    return [...out, ...this.outline(n, own, m, tag)];
  }

  /** Word knows a heading by its built-in name alone: one that comes under another name states its level. */
  private outline(n: Named, own: Own, m: Made, tag: (local: string, val: string) => string): XmlSplice[] {
    const level = /^heading ([1-9])$/iu.exec(own.name)?.[1];
    if (level === undefined || !m.renamed || m.known.stated.has("p/outlineLvl")) return [];
    const item = { name: "w:outlineLvl", xml: tag("outlineLvl", String(Number(level) - 1)) };
    const pPr = child(n, own.el, "w:pPr");
    if (pPr >= 0) return placed(n, pPr, children(n, pPr), [item], PPR_ORDER);
    const w = markupAt(n, own.el).w;
    const kids = children(n, own.el);
    return placed(n, own.el, kids, [{ name: "w:pPr", xml: `<${w.el("pPr")}>${item.xml}</${w.el("pPr")}>` }], STYLE_ORDER);
  }
}
