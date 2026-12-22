// A deck's part under the prefixes Office gives its namespaces. XML lets a program bind any prefix to a namespace, and
// programs do: ns0 and ns1, none at all, or one declared anew on each element. Markup put into such a part under the
// usual prefixes names nothing there, so the part is no XML any more, or it names something else and nobody is told.
// The part is therefore read as the same XML with its prefixes rewritten, each one declared on the root. A part no edit
// writes keeps the bytes it came with.
import { attributesOf, localName, prefixOf, tagName, tokenText, type XmlAttribute } from "./access.ts";
import { decodeAttribute, escapeAttribute } from "./escape.ts";
import { TOKEN, type XmlTokens } from "./tokenize.ts";

const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const XSI = "http://www.w3.org/2001/XMLSchema-instance";

const OFFICE: ReadonlyMap<string, string> = new Map([
  [P, "p"],
  [A, "a"],
  [R, "r"],
  [CHART, "c"],
  [MC, "mc"],
  ["http://schemas.openxmlformats.org/drawingml/2006/diagram", "dgm"],
  ["http://schemas.microsoft.com/office/powerpoint/2010/main", "p14"],
  ["http://schemas.microsoft.com/office/drawing/2010/main", "a14"],
  ["http://schemas.openxmlformats.org/package/2006/metadata/core-properties", "cp"],
  ["http://purl.org/dc/elements/1.1/", "dc"],
  ["http://purl.org/dc/terms/", "dcterms"],
  [XSI, "xsi"],
]);
/** Namespaces whose parts name them with no prefix. */
const BARE: ReadonlySet<string> = new Set([
  "http://schemas.openxmlformats.org/package/2006/relationships",
  "http://schemas.openxmlformats.org/package/2006/content-types",
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
]);
const TAKEN: ReadonlySet<string> = new Set(OFFICE.values());
/** What the root of a part of the first namespace declares whether or not the part uses it yet, as Office's do. */
const ALWAYS: ReadonlyMap<string, readonly string[]> = new Map([
  [P, [A, R, P]],
  [CHART, [CHART, A, R]],
]);
/** Attributes of the compatibility namespace whose words are prefixes. */
const PREFIX_LISTS: ReadonlySet<string> = new Set([
  "Ignorable",
  "MustUnderstand",
  "PreserveAttributes",
  "PreserveElements",
  "ProcessContent",
]);

const DECLARED = /\sxmlns(?::([^\s=]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')/gu;
const ROOT = /<(?![?!])([^\s/>]+)[^>]*>/u;

interface Declared {
  readonly prefix: string;
  readonly uri: string;
}
const declaredIn = (text: string): Declared[] =>
  [...text.matchAll(DECLARED)].map((m) => ({ prefix: m[1] ?? "", uri: decodeAttribute(m[2] ?? m[3] ?? "") }));

/** Whether each name in the part is the one Office gives it, and the root declares what an edit may need. */
export function hasOfficeNames(source: string): boolean {
  const root = ROOT.exec(source);
  const onRoot = declaredIn(root?.[0] ?? "");
  const own = onRoot.find((d) => d.prefix === prefixOf(root?.[1] ?? ""))?.uri ?? "";
  if (!(ALWAYS.get(own) ?? []).every((uri) => onRoot.some((d) => d.uri === uri && d.prefix === OFFICE.get(uri)))) return false;
  return declaredIn(source).every(({ prefix, uri }) => {
    if (BARE.has(uri) && uri === own) return prefix === "";
    const office = OFFICE.get(uri);
    return office === undefined ? !TAKEN.has(prefix) : office === prefix;
  });
}

/** The namespace each prefix has at an element. */
type Scope = ReadonlyMap<string, string>;

const isDeclaration = (name: string): boolean => name === "xmlns" || name.startsWith("xmlns:");
const declares = (name: string): string => (name === "xmlns" ? "" : name.slice("xmlns:".length));

class Renaming {
  private readonly t: XmlTokens;
  private readonly scopes = new Map<number, Scope>();
  private readonly prefixes = new Set<string>();
  private readonly uris = new Set<string>();
  private readonly own: string;

  constructor(t: XmlTokens) {
    this.t = t;
    for (let i = 0; i < t.count; i++) if (t.kind[i] === TOKEN.start || t.kind[i] === TOKEN.empty) this.enter(i);
    this.own = this.scopeAt(t.root).get(prefixOf(tagName(t, t.root))) ?? "";
  }

  private scopeAt(i: number): Scope {
    return this.scopes.get(i) ?? new Map();
  }

  private enter(i: number): void {
    const own = attributesOf(this.t, i)
      .filter((a) => isDeclaration(a.name))
      .map((a) => [declares(a.name), decodeAttribute(a.raw)] as const);
    const around = this.scopeAt(this.t.parent[i] ?? -1);
    this.scopes.set(i, own.length === 0 ? around : new Map([...around, ...own]));
    for (const [prefix, uri] of own) {
      this.prefixes.add(prefix);
      this.uris.add(uri);
    }
  }

  /** Office's prefix for a namespace, or undefined for one that keeps the prefix it has. */
  private office(uri: string): string | undefined {
    return BARE.has(uri) && uri === this.own ? "" : OFFICE.get(uri);
  }

  /** A prefix of the part's own that Office gives to another namespace, changed to one nothing has. */
  private spare(prefix: string): string {
    if (!TAKEN.has(prefix)) return prefix;
    let n = 0;
    while (this.prefixes.has(`${prefix}_${n}`)) n++;
    return `${prefix}_${n}`;
  }

  /** The new prefix for `old`; one that nothing declares, which only a value can name, stays. */
  private prefix(old: string, scope: Scope): string {
    const uri = scope.get(old);
    return uri === undefined ? old : (this.office(uri) ?? this.spare(old));
  }

  private named(qname: string, scope: Scope): string {
    const prefix = this.prefix(prefixOf(qname), scope);
    return prefix === "" ? localName(qname) : `${prefix}:${localName(qname)}`;
  }

  /** A value whose words are prefixes (`p14`, `p14:*`) or a qualified name (`dcterms:W3CDTF`), under the new names. */
  private value(a: XmlAttribute, scope: Scope): string {
    const [uri, local] = [scope.get(prefixOf(a.name)), localName(a.name)];
    if (uri === XSI && local === "type") return a.raw.includes(":") ? this.named(a.raw, scope) : a.raw;
    if (!(uri === MC && PREFIX_LISTS.has(local)) && a.name !== "Requires") return a.raw;
    return a.raw
      .split(/\s+/u)
      .filter((w) => w !== "")
      .map((w) => (w.includes(":") ? `${this.prefix(prefixOf(w), scope)}:${localName(w)}` : this.prefix(w, scope)))
      .join(" ");
  }

  private attributeText(a: XmlAttribute, scope: Scope): string {
    if (isDeclaration(a.name)) {
      if (this.office(decodeAttribute(a.raw)) !== undefined) return "";
      const prefix = this.spare(declares(a.name));
      return ` xmlns${prefix === "" ? "" : `:${prefix}`}=${this.quoted(a, a.raw)}`;
    }
    const name = a.name.includes(":") && !a.name.startsWith("xml:") ? this.named(a.name, scope) : a.name;
    return ` ${name}=${this.quoted(a, this.value(a, scope))}`;
  }

  private quoted(a: XmlAttribute, value: string): string {
    const quote = this.t.source.charAt(a.valueStart - 1);
    return `${quote}${value}${quote}`;
  }

  /** The namespaces the root declares: Office's of those the part names, and those an edit may need. */
  private onRoot(): string {
    return [...new Set([...(ALWAYS.get(this.own) ?? []), ...this.uris])]
      .flatMap((uri) => {
        const prefix = this.office(uri);
        if (prefix === undefined) return [];
        return [` xmlns${prefix === "" ? "" : `:${prefix}`}="${escapeAttribute(uri, '"')}"`];
      })
      .join("");
  }

  private tag(i: number): string {
    const { t } = this;
    const scope = this.scopeAt(t.kind[i] === TOKEN.end ? (t.pair[i] ?? i) : i);
    const name = this.named(tagName(t, i), scope);
    if (t.kind[i] === TOKEN.end) return `</${name}>`;
    const attributes = attributesOf(t, i).map((a) => this.attributeText(a, scope));
    return `<${name}${i === t.root ? this.onRoot() : ""}${attributes.join("")}${t.kind[i] === TOKEN.empty ? "/>" : ">"}`;
  }

  text(): string {
    const out: string[] = [];
    for (let i = 0; i < this.t.count; i++) {
      const kind = this.t.kind[i];
      const isTag = kind === TOKEN.start || kind === TOKEN.empty || kind === TOKEN.end;
      out.push(isTag ? this.tag(i) : tokenText(this.t, i));
    }
    return out.join("");
  }
}

/** The part's text with Office's prefix for each namespace Office names, all of them declared on the root. */
export const underOfficeNames = (t: XmlTokens): string => new Renaming(t).text();
