// The lists of a file joined to others: each list its paragraphs or its styles are numbered by comes with a definition
// of its own, so that it starts where it did and goes on from no other file's.
import { markupAt } from "../constructs/xml.ts";
import { levelsOf, readNumbering, styleLevel, NO_NUMBERING, type NumRef, type Numbering, type StyleSheet } from "../styles/index.ts";
import { attr, child, children, wVal, type Named } from "../wml/index.ts";
import { attributesOf, localName, type XmlSplice } from "../xml/index.ts";
import { hash } from "./ids.ts";
import { plainXml, propsOf, type Look } from "./looks.ts";
import { Source } from "./source.ts";
import { goneAt, type Rethemed } from "./theme.ts";

/** Numbering markup in the order CT_Numbering holds it (17.9.17). */
export interface ListXml {
  readonly pictures: string[];
  readonly abstracts: string[];
  readonly nums: string[];
}

/** The numbers the joined file's lists have so far. */
export class ListIds {
  private readonly top = { "w:num": 0, "w:abstractNum": -1, "w:numPicBullet": -1 };
  private readonly nsids = new Set<string>();

  hold(n: Named | null): void {
    for (const c of n === null ? [] : children(n, n.t.root)) {
      const name = n?.name[c] as keyof ListIds["top"];
      if (n === null || this.top[name] === undefined) continue;
      const id = Number(attr(n, c, "w", ID_OF[name]) ?? 0);
      this.top[name] = Math.max(this.top[name], id);
      const nsid = wVal(n, child(n, c, "w:nsid"));
      if (nsid !== undefined) this.nsids.add(nsid.toUpperCase());
    }
  }

  next(name: keyof ListIds["top"]): string {
    this.top[name] += 1;
    return String(this.top[name]);
  }

  /** Word takes two definitions of one w:nsid for one list, so each file's has its own. */
  nsid(old: string): string {
    for (let k = 0; ; k++) {
      const id = hash(`${old}/${k}`).toString(16).toUpperCase().padStart(8, "0");
      if (this.nsids.has(id)) continue;
      this.nsids.add(id);
      return id;
    }
  }
}

const ID_OF = { "w:num": "numId", "w:abstractNum": "abstractNumId", "w:numPicBullet": "numPicBulletId" } as const;
/** What a definition says of its own identity and not of its look. */
const IDENTITY: ReadonlySet<string> = new Set(["w:nsid", "w:tmpl", "w:pStyle", "w:styleLink", "w:numStyleLink", "w:name", "w:lvlPicBulletId", "w:rsid"]);

export class FileLists {
  private readonly n: Named | null;
  private readonly source: Source | null;
  private readonly theme: Rethemed;
  private readonly sheet: StyleSheet;
  private readonly numbering: Numbering;
  private readonly ids: ListIds | null;
  private readonly at = new Map<string, number>();
  private readonly nums = new Map<number, string>();
  private readonly abstracts = new Map<string, string>();
  private readonly pictures = new Map<string, string>();

  /** `ids` null: the first file's, whose lists stay as they are. */
  constructor(n: Named | null, theme: Rethemed, sheet: StyleSheet, ids: ListIds | null) {
    this.n = n;
    this.theme = theme;
    this.sheet = sheet;
    this.ids = ids;
    this.numbering = n === null ? NO_NUMBERING : readNumbering(n);
    this.source = n === null ? null : new Source(n);
    if (n === null) return;
    this.source?.add(theme.splices(n));
    for (const c of children(n, n.t.root)) {
      const id = ID_OF[(n.name[c] ?? "") as keyof typeof ID_OF];
      const key = `${n.name[c]} ${id === undefined ? "" : (attr(n, c, "w", id) ?? "")}`;
      if (id !== undefined && !this.at.has(key)) this.at.set(key, c);
    }
  }

  /** `splices` made in the markup of its lists: the pictures of its bullets under the ids they have in the joined file. */
  linkPictures(splices: (n: Named) => readonly XmlSplice[]): void {
    if (this.n !== null && this.pictures.size > 0) this.source?.add(splices(this.n));
  }

  /** The definition whose levels list `numId` has. */
  private abstractOf(numId: number): string | null {
    const num = this.numbering.nums.get(numId);
    return num === undefined ? null : levelsOf(this.numbering, this.sheet, num.abstract);
  }

  level(num: NumRef, style: string | null): number {
    return styleLevel(this.numbering, this.sheet, num.numId ?? 0, style) || (num.ilvl ?? 0);
  }

  /** How a list numbers and looks, at the level a style takes of it: alike for two lists a reader cannot tell apart. */
  look(num: NumRef, style: string | null): string {
    const at = this.at.get(`w:abstractNum ${this.abstractOf(num.numId ?? 0) ?? ""}`);
    const own = this.at.get(`w:num ${num.numId ?? ""}`);
    if (this.n === null || at === undefined || own === undefined) return "none";
    const xml = [at, ...children(this.n, own).filter((c) => this.n?.name[c] === "w:lvlOverride")];
    return `${this.level(num, style)}|${xml.map((c) => (this.n === null ? "" : plainXml(this.n, c, this.theme, IDENTITY))).join("")}`.replace(/ w:abstractNumId="\d+"/u, "");
  }

  /** The indent the list's level gives, "p/ind@left" and the others. */
  indent(list: { readonly numId: number; readonly ilvl: number }): Look {
    const n = this.n;
    const at = this.at.get(`w:abstractNum ${this.abstractOf(list.numId) ?? ""}`);
    if (n === null || at === undefined) return new Map();
    const lvl = children(n, at).find((c) => n.name[c] === "w:lvl" && attr(n, c, "w", "ilvl") === String(list.ilvl)) ?? -1;
    return lvl < 0 ? new Map() : propsOf(n, child(n, lvl, "w:pPr"), "p", this.theme);
  }

  /** The number list `numId` has in the joined file; it comes with its definition. */
  use(numId: number): number {
    if (this.ids === null || numId === 0 || !this.numbering.nums.has(numId)) return numId;
    const had = this.nums.get(numId);
    const to = had ?? this.ids.next("w:num");
    this.nums.set(numId, to);
    return Number(to);
  }

  /** The markup of the lists used. `style`: the id a style that came as its own has, null for any other. */
  finish(into: ListXml, style: (id: string) => string | null, pictures: (own: FileLists) => void): void {
    const { n, source, ids } = this;
    if (n === null || source === null || ids === null) return;
    for (const [numId, to] of this.nums) {
      const el = this.at.get(`w:num ${numId}`) ?? -1;
      const abstract = this.abstractOf(numId);
      if (el < 0 || abstract === null) continue;
      const known = this.abstracts.get(abstract);
      const def = known ?? ids.next("w:abstractNum");
      this.abstracts.set(abstract, def);
      if (known === undefined) into.abstracts.push(this.definition(n, source, ids, abstract, def, style));
      into.nums.push(source.element(el, [...value(n, el, "numId", to), ...value(n, child(n, el, "w:abstractNumId"), "val", def), ...gone(n, el, "durableId"), ...this.linked(n, el, style)]));
    }
    pictures(this);
    for (const [id, to] of this.pictures) {
      const el = this.at.get(`w:numPicBullet ${id}`) ?? -1;
      if (el >= 0) into.pictures.push(source.element(el, value(n, el, "numPicBulletId", to)));
    }
  }

  private definition(n: Named, source: Source, ids: ListIds, id: string, to: string, style: (id: string) => string | null): string {
    const el = this.at.get(`w:abstractNum ${id}`) ?? -1;
    const kid = (name: string): number => child(n, el, name);
    const nsid = kid("w:nsid");
    const now = ids.nsid(`${to} ${wVal(n, nsid) ?? ""}`);
    const m = markupAt(n, el);
    const own = m.tag("nsid", [["w:val", now]], true);
    const start = n.t.start[el + 1] ?? 0;
    return source.element(el, [
      ...value(n, el, "abstractNumId", to),
      nsid >= 0 ? { ...goneAt(n, nsid), text: own } : { from: start, to: start, text: own },
      ...["w:styleLink", "w:numStyleLink", "w:name"].flatMap((x) => (kid(x) < 0 ? [] : [goneAt(n, kid(x))])),
      ...this.linked(n, el, style),
    ]);
  }

  /** Each level's link to its style and to its picture bullet, inside a definition or an override. */
  private linked(n: Named, el: number, style: (id: string) => string | null): XmlSplice[] {
    const out: XmlSplice[] = [];
    for (let i = el; i < (n.t.pair[el] ?? el); i++) {
      if (n.name[i] === "w:pStyle") {
        const to = style(wVal(n, i) ?? "");
        out.push(...(to === null ? [goneAt(n, i)] : value(n, i, "val", to)));
      }
      if (n.name[i] !== "w:lvlPicBulletId") continue;
      const id = wVal(n, i) ?? "";
      const to = this.pictures.get(id) ?? this.ids?.next("w:numPicBullet") ?? id;
      this.pictures.set(id, to);
      out.push(...value(n, i, "val", to));
    }
    return out;
  }
}

function value(n: Named, el: number, local: string, text: string): XmlSplice[] {
  const a = el < 0 ? undefined : attributesOf(n.t, el).find((x) => localName(x.name) === local);
  return a === undefined ? [] : [{ from: a.valueStart, to: a.valueEnd, text }];
}

function gone(n: Named, el: number, local: string): XmlSplice[] {
  const a = attributesOf(n.t, el).find((x) => localName(x.name) === local);
  return a === undefined ? [] : [{ from: n.t.source.lastIndexOf(a.name, a.valueStart) - 1, to: a.valueEnd + 1, text: "" }];
}
