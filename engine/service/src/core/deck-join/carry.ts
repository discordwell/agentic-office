// What is taken from one deck into another: a piece of markup with every picture, chart and address it names, or a
// whole part with all it stands on. A picture the deck has already is used as it is; a layout or master of both is
// the deck's own, and one it lacks comes along.
import type { PartName } from "@agentic-office/types";
import { DRAWN } from "../deck-diagrams/index.ts";
import { PartPlan } from "../deck-write/parts.ts";
import { parseContentTypes, type ContentTypes } from "../opc/content-types.ts";
import { nextPartName } from "../opc/edits.ts";
import { CONTENT_TYPES_PART, packagePart, packageParts, partBytes, partXml, relationshipsOf, type Relationship } from "../opc/index.ts";
import { resolvePrefix } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { bytesKey, relKind, type DeckSide } from "../deck-compare/side.ts";

/** The parts of `from` that `to` has one of already: its slides, layouts and masters, by the pairs of the comparison. */
export type Known = ReadonlyMap<PartName, PartName>;

const REL_ID = /\br:(?:id|embed|link|pict|dm|lo|qs|cs|href)="([^"]*)"/gu;

export class Carrier {
  readonly from: DeckSide;
  readonly to: DeckSide;
  readonly plan: PartPlan;
  readonly #known: Known;
  readonly #carried = new Map<PartName, PartName>();
  readonly #related = new Map<string, string>();
  /** The layouts and masters that came along, by their names in `to`: the deck has yet to list them. */
  readonly grounds: { readonly kind: "slideLayout" | "slideMaster" | "notesMaster"; readonly from: PartName; readonly name: PartName }[] = [];
  readonly #taken = new Set<string>();
  readonly #types: ContentTypes | null;
  #byBytes: ReadonlyMap<string, PartName> | null = null;

  constructor(from: DeckSide, to: DeckSide, plan: PartPlan, known: Known) {
    this.from = from;
    this.to = to;
    this.plan = plan;
    this.#known = known;
    const read = partXml(to.doc, CONTENT_TYPES_PART);
    const parsed = read?.ok === true ? parseContentTypes(read.xml.tokens) : null;
    this.#types = parsed?.ok === true ? parsed.types : null;
  }

  /** A part's type to be listed by its name; null where its extension's covers it. */
  typeOf(part: PartName): string | null {
    const type = packagePart(this.from.doc, part)?.contentType ?? null;
    const extension = part.slice(part.lastIndexOf(".") + 1).toLowerCase();
    return this.#types?.defaults.get(extension) === type ? null : type;
  }

  /** A free name for a part like this one. */
  nameFor(part: PartName): PartName {
    const [slash, dot] = [part.lastIndexOf("/"), part.lastIndexOf(".")];
    const stem = part.slice(slash + 1, dot < slash ? undefined : dot).replace(/\d+$/u, "");
    const name = nextPartName(this.to.doc, part.slice(0, slash + 1), stem, dot < slash ? "bin" : part.slice(dot + 1), this.#taken);
    this.#taken.add(name);
    return name;
  }

  /** What `to` calls this part of `from`; null for a slide it has not. */
  part(part: PartName, kind: string): PartName | null {
    const had = this.#known.get(part) ?? this.#carried.get(part);
    if (had !== undefined) return had;
    // A part the file names and does not hold comes along no more than it is there.
    if (kind === "slide" || packagePart(this.from.doc, part) === undefined) return null;
    if (packagePart(this.from.doc, part)?.xml == null) {
      this.#byBytes ??= new Map(packageParts(this.to.doc).flatMap((p) => (p.xml === null ? [[bytesKey(this.to.doc, p.name), p.name] as const] : [])));
      const same = this.#byBytes.get(bytesKey(this.from.doc, part));
      if (same !== undefined && !same.endsWith(".rels")) {
        this.#carried.set(part, same);
        return same;
      }
    }
    const name = this.nameFor(part);
    this.#carried.set(part, name);
    if (kind === "slideLayout" || kind === "slideMaster" || kind === "notesMaster") this.grounds.push({ kind, from: part, name });
    this.copy(part, name);
    return name;
  }

  /** A slide or another part that is `to`'s from now on under this name, so that what leads to it does so there. */
  set(part: PartName, name: PartName): void {
    this.#carried.set(part, name);
  }

  /** A whole part under a name of its own, with its relationships, each id kept. `text`: other than it is in `from`. */
  copy(part: PartName, name: PartName, text?: string, leave: (r: Relationship) => boolean = () => false): void {
    const read = packagePart(this.from.doc, part)?.xml;
    const lost: string[] = [];
    for (const r of relationshipsOf(this.from.doc, part)) {
      if (leave(r)) continue;
      const to = r.part === null ? null : this.part(r.part, relKind(r.type));
      if (r.part !== null && to === null) lost.push(r.id);
      else this.plan.retarget(name, r, to ?? { url: r.target });
    }
    if (read != null) this.plan.add(name, without(text ?? read.text, lost), this.typeOf(part));
    else {
      const b = partBytes(this.from.doc, part);
      if (b?.ok !== true) throw new Error(`${part} has no bytes to carry`);
      this.plan.copy(name, new Uint8Array(b.bytes), this.typeOf(part));
    }
  }

  /** The id under which `at`, a part of `to`, leads to what `r` leads to in `from`; null where that is no part of `to`. */
  leadingTo(at: PartName, r: Relationship): string | null {
    const to = r.part === null ? null : this.part(r.part, relKind(r.type));
    if (r.part !== null && to === null) return null;
    const key = `${at}|${r.type}|${to ?? r.target}`;
    const had = this.#related.get(key) ?? relationshipsOf(this.to.doc, at).find((x) => relKind(x.type) === relKind(r.type) && (to === null ? x.part === null && x.target === r.target : x.part === to))?.id;
    const id = had ?? this.plan.relate(at, r.type, to === null ? { url: r.target } : { part: to });
    this.#related.set(key, id);
    return id;
  }

  /** As `leadingTo`, of a diagram's data on the slide `part`: they name the drawing that viewers show by its id among the slide's own. */
  #diagram(at: PartName, part: PartName, r: Relationship): string | null {
    const text = r.part === null || this.#known.has(r.part) || this.#carried.has(r.part) ? undefined : packagePart(this.from.doc, r.part)?.xml?.text;
    const id = text === undefined ? undefined : DRAWN.exec(text)?.[2];
    const drawing = id === undefined ? undefined : relationshipsOf(this.from.doc, part).find((x) => x.id === id);
    const own = drawing === undefined ? null : this.leadingTo(at, drawing);
    if (r.part !== null && text !== undefined && own !== null) {
      const name = this.nameFor(r.part);
      this.set(r.part, name);
      this.copy(r.part, name, text.replace(DRAWN, (_, before: string) => `${before}${own}"`));
    }
    return this.leadingTo(at, r);
  }

  /** Markup of `part` as it can stand in `at`: what it names by a relationship is there, and every prefix it uses. */
  markup(xml: string, part: PartName, at: PartName): string {
    const ids = new Set([...xml.matchAll(REL_ID)].map((m) => m[1] ?? ""));
    if (ids.size > 0) {
      const rels = relationshipsOf(this.from.doc, part);
      const to = new Map<string, string>();
      const lost: string[] = [];
      for (const id of ids) {
        const r = rels.find((x) => x.id === id);
        const own = r === undefined ? null : relKind(r.type) === "diagramData" ? this.#diagram(at, part, r) : this.leadingTo(at, r);
        if (own !== null) to.set(id, own);
        else if (id !== "") lost.push(id);
      }
      xml = without(xml, lost).replace(REL_ID, (all, id: string) => (to.has(id) ? all.replace(`"${id}"`, `"${to.get(id)}"`) : all));
    }
    const [source, target] = [packagePart(this.from.doc, part)?.xml?.tokens, packagePart(this.to.doc, at)?.xml?.tokens];
    return source === undefined || target === undefined ? xml : declared(xml, source, target);
  }
}

/** Markup without the links that lead to a relationship which does not come along. */
export const without = (xml: string, ids: readonly string[]): string =>
  ids.reduce((x, id) => x.replace(new RegExp(`<a:hlink(?:Click|Hover|MouseOver)\\b[^>]*r:id="${id}"[^>]*(?:/>|>.*?</a:hlink(?:Click|Hover|MouseOver)>)`, "gu"), ""), xml);

/** The markup with every prefix declared on its first element that it uses and the part it goes into does not have. */
function declared(xml: string, source: XmlTokens, target: XmlTokens): string {
  const used = new Set([...xml.matchAll(/<\/?([\w.-]+):|\s([\w.-]+):[\w.-]+=|\bRequires="([^"]*)"/gu)].flatMap((m) => [m[1], m[2], ...(m[3] ?? "").split(/\s+/u)]));
  const missing = [...used].flatMap((p) => {
    if (p === undefined || p === "" || p === "xmlns" || p === "xml") return [];
    // One that the source binds further in, as round an equation, has it from there.
    const uri = resolvePrefix(source, source.root, p) ?? new RegExp(`\\sxmlns:${p}="([^"]*)"`, "u").exec(source.source)?.[1];
    if (uri === undefined || resolvePrefix(target, target.root, p) === uri || new RegExp(`^<[^>]*\\sxmlns:${p}=`, "u").test(xml)) return [];
    return [` xmlns:${p}="${escapeAttribute(uri, '"')}"`];
  });
  return missing.length === 0 ? xml : xml.replace(/^(\s*<[\w:.-]+)/u, `$1${missing.join("")}`);
}
