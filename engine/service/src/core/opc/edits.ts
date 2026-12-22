// The one part writer: a part a package lacks gets a free name, the relationship that reaches it and its content
// type; a relationship part gains relationships with ids it does not use yet. Comments, notes, custom XML parts and
// link targets all write through these four functions.
import type { PartName } from "@agentic-office/types";
import {
  escapeAttribute,
  prefixOf,
  spliceXml,
  tagName,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { OpenDocument } from "@agentic-office/contracts";
import { CONTENT_TYPES_PART } from "./content-types.ts";
import { packagePart, packageParts, relationshipsOf } from "./package.ts";
import { relationshipsPartOf } from "./part-name.ts";

export interface PartText {
  readonly part: PartName;
  readonly text: string;
}
/** A relationship to add: to a part of the package, or to an external address (a hyperlink's URL). */
export type NewRelationship = (
  | { readonly type: string; readonly part: PartName }
  | { readonly type: string; readonly url: string }
) & {
  /** An id chosen beforehand (nextRelationshipIds), so markup written first can name it. */
  readonly id?: string;
};
/** A part the package gains: the relationship type that reaches it, and its content type override (null: the
 * package's Default for its extension covers it). */
export interface FreshPart {
  readonly name: PartName;
  readonly rel: string;
  readonly type: string | null;
  /** The relationship's id, chosen beforehand (RelationshipIds). */
  readonly id?: string;
}
/**
 * What one source part gains, or the package when `source` is null: relationships to fresh parts, then `also`, to
 * parts it has or to addresses.
 */
export interface Registry {
  readonly source: PartName | null;
  readonly fresh: readonly FreshPart[];
  readonly also?: readonly NewRelationship[];
}

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const q = (value: string): string => `"${escapeAttribute(value, '"')}"`;

/**
 * An empty element to stand in the root, of the root's namespace, under the prefix the part itself gives it: a library
 * may write <ns0:Relationships>, where a bare <Relationship> would be of no namespace and no reader would find it.
 * `t` is null for a part made new, whose root this module writes with no prefix.
 */
export function rootChild(t: XmlTokens | null, local: string, attributes: string): string {
  const prefix = t === null ? "" : prefixOf(tagName(t, t.root));
  return `<${prefix === "" ? "" : `${prefix}:`}${local} ${attributes}/>`;
}

/** New children placed last in the part's root. */
export function appendToRoot(t: XmlTokens, xml: string): XmlSplice {
  const root = t.root;
  if (t.kind[root] !== TOKEN.empty) {
    const end = t.start[t.pair[root] ?? root] ?? t.source.length;
    return { from: end, to: end, text: xml };
  }
  const tag = tokenText(t, root);
  const name = tag.slice(1).split(/[\s/>]/u)[0] ?? "";
  const from = t.start[root] ?? 0;
  return { from, to: from + tag.length, text: `${tag.slice(0, -2).trimEnd()}>${xml}</${name}>` };
}

/**
 * A part name in `dir` the package does not use and `taken` does not hold: `file.xml`, then `file2.xml`, or with
 * `numbered` `file1.xml`, then `file2.xml`, as Word names custom XML items.
 */
export function freeName(
  doc: OpenDocument,
  dir: string,
  file: string,
  numbered = false,
  taken: ReadonlySet<string> = new Set(),
): PartName {
  for (let k = 1; ; k++) {
    const name = `${dir}${file}${k === 1 && !numbered ? "" : String(k)}.xml`;
    if (packagePart(doc, name) === undefined && !taken.has(name.toLowerCase()))
      return name as PartName;
  }
}

/**
 * `${dir}${stem}N.${ext}` with N one above the largest number that a part of the package or a name in `used` gives
 * this stem in `dir`. `used` holds the names earlier ops of the proposal took, so a replay after doc.revert names
 * the same parts; freeName, which takes the first gap, cannot promise that.
 */
export function nextPartName(
  doc: OpenDocument,
  dir: string,
  stem: string,
  ext: string,
  used: Iterable<string> = [],
): PartName {
  const prefix = `${dir}${stem}`.toLowerCase();
  const suffix = `.${ext}`.toLowerCase();
  let top = 0;
  for (const name of [...packageParts(doc).map((p) => p.name), ...used]) {
    const n = name.toLowerCase();
    if (!n.startsWith(prefix) || !n.endsWith(suffix)) continue;
    const digits = n.slice(prefix.length, n.length - suffix.length);
    if (/^\d+$/u.test(digits)) top = Math.max(top, Number(digits));
  }
  return `${dir}${stem}${top + 1}.${ext}` as PartName;
}

/** A target from one part to another, relative to the source's folder. */
export function relativeTarget(source: PartName, target: PartName): string {
  const from = source.split("/").slice(1, -1);
  const to = target.split("/").slice(1);
  let k = 0;
  while (k < from.length && k < to.length - 1 && from[k] === to[k]) k++;
  return [...from.slice(k).map(() => ".."), ...to.slice(k)].join("/");
}

/**
 * The source's relationships part (the package's when null) with these relationships added, each with an id it does
 * not use yet, in order.
 */
export function relationshipsEdit(
  doc: OpenDocument,
  source: PartName | null,
  added: readonly NewRelationship[],
): { readonly edit: PartText; readonly ids: readonly string[] } {
  const relsName = relationshipsPartOf(source);
  const tokens = packagePart(doc, relsName)?.xml?.tokens ?? null;
  const used = new Set(relationshipsOf(doc, source).map((r) => r.id));
  const ids: string[] = [];
  for (const a of added) if (a.id !== undefined) used.add(a.id);
  const rels = added
    .map((a) => {
      let k = used.size + 1;
      while (a.id === undefined && used.has(`rId${k}`)) k++;
      const id = a.id ?? `rId${k}`;
      used.add(id);
      ids.push(id);
      const target =
        "url" in a
          ? `Target=${q(a.url)} TargetMode="External"`
          : `Target=${q(source === null ? a.part.slice(1) : relativeTarget(source, a.part))}`;
      return rootChild(tokens, "Relationship", `Id="${id}" Type="${a.type}" ${target}`);
    })
    .join("");
  const text =
    tokens === null
      ? `${XML_DECLARATION}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`
      : spliceXml(tokens.source, [appendToRoot(tokens, rels)]);
  return { edit: { part: relsName, text }, ids };
}

/** Hands out relationship ids a source does not use, in order, for markup written before its relationships. */
export class RelationshipIds {
  private readonly used = new Map<PartName, Set<string>>();
  private readonly doc: OpenDocument;

  constructor(doc: OpenDocument) {
    this.doc = doc;
  }

  next(source: PartName): string {
    let used = this.used.get(source);
    if (used === undefined) {
      used = new Set(relationshipsOf(this.doc, source).map((r) => r.id));
      this.used.set(source, used);
    }
    let k = used.size + 1;
    while (used.has(`rId${k}`)) k++;
    used.add(`rId${k}`);
    return `rId${k}`;
  }
}

/**
 * The relationships and content type overrides the groups need, each relationships part and the content types part
 * edited once. `ids`: by source, the ids of its `also` relationships, in order.
 */
export function registryEdits(
  doc: OpenDocument,
  groups: readonly Registry[],
): {
  readonly edits: PartText[];
  readonly ids: ReadonlyMap<PartName | null, readonly string[]>;
} {
  const bySource = new Map<PartName | null, { fresh: FreshPart[]; also: NewRelationship[] }>();
  for (const g of groups) {
    const had = bySource.get(g.source) ?? { fresh: [], also: [] };
    had.fresh.push(...g.fresh);
    had.also.push(...(g.also ?? []));
    bySource.set(g.source, had);
  }
  const edits: PartText[] = [];
  const ids = new Map<PartName | null, readonly string[]>();
  for (const [source, { fresh, also }] of bySource) {
    const relate: NewRelationship[] = [
      ...fresh.map((f) => ({
        type: f.rel,
        part: f.name,
        ...(f.id === undefined ? {} : { id: f.id }),
      })),
      ...also,
    ];
    if (relate.length === 0) continue;
    const rels = relationshipsEdit(doc, source, relate);
    edits.push(rels.edit);
    ids.set(source, rels.ids.slice(fresh.length));
  }
  const types = packagePart(doc, CONTENT_TYPES_PART)?.xml?.tokens ?? null;
  const overrides = [...bySource.values()]
    .flatMap((g) => g.fresh)
    .flatMap((f) =>
      f.type === null ? [] : [rootChild(types, "Override", `PartName=${q(f.name)} ContentType="${f.type}"`)],
    )
    .join("");
  if (types !== null && overrides !== "")
    edits.push({
      part: CONTENT_TYPES_PART,
      text: spliceXml(types.source, [appendToRoot(types, overrides)]),
    });
  return { edits, ids };
}
