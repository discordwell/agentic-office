// A copy's comment as the file's comments part holds it: the copy's own element with a new w:id, a new w14:paraId on
// its paragraphs, the last one always, as threads and done flags name a comment by it and some writers give none; the
// prefixes the file's part does not bind declared on it; and its links under relationships of the file. A picture
// or an embedded object is a part of the copy, which the bring does not carry: it is left out, and said.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  mainDocumentPart,
  relationshipsOf,
  type NewRelationship,
  type Relationship,
  type RelationshipIds,
} from "../opc/index.ts";
import type { HexIds } from "../comments/ids.ts";
import { COMMENTS, NS } from "../comments/names.ts";
import { attr, children, namedPart, related, type CommentInfo, type Named } from "../wml/index.ts";
import {
  attributesOf,
  decodeAttribute,
  elementRange,
  escapeAttribute,
  spliceXml,
  tagName,
  type XmlAttribute,
  type XmlSplice,
} from "../xml/index.ts";

export interface CopiedComment {
  /** Its w:comment element, or null when the copy's holds no paragraph: it is then written from its words. */
  readonly xml: string | null;
  /** The w14:paraId of its last paragraph. */
  readonly paraId: string;
  /** The relationships its links name, for the file's comments part. */
  readonly links: readonly NewRelationship[];
  /** A picture or object it held is left out. */
  readonly pictureless: boolean;
}

/** What copying needs of the file: its comments part, if any, and the ids free in it. */
export interface CopyInto {
  readonly part: Named | null;
  readonly name: PartName;
  readonly para: HexIds;
  readonly rels: RelationshipIds;
}

/** The comments part of a document, named, and its name; null for a document with none. */
export function commentsPart(doc: OpenDocument): { n: Named; name: PartName } | null {
  const name = related(relationshipsOf(doc, mainDocumentPart(doc)), "comments");
  const n = namedPart(doc, name);
  return name === null || n === null ? null : { n, name };
}

const PICTURES = new Set(["w:drawing", "w:pict", "w:object"]);
const prefixIn = (name: string): string => (name.includes(":") ? (name.split(":")[0] ?? "") : "");

/** The namespaces a part's root binds, by prefix; for a part not yet made, those a new comments part binds. */
function bound(n: Named | null): Map<string, string> {
  if (n === null) return new Map(Object.entries(NS));
  return new Map(
    attributesOf(n.t, n.t.root).flatMap((a) =>
      a.name.startsWith("xmlns:") ? [[a.name.slice(6), decodeAttribute(a.raw)] as const] : [],
    ),
  );
}

/** One copied element's edits, by the copy's part's own offsets, and what they made. */
class Copying {
  readonly edits: XmlSplice[] = [];
  readonly links: NewRelationship[] = [];
  pictureless = false;
  paraId = "";
  private readonly used = new Set<string>();
  private readonly own = new Set<string>();
  private readonly n: Named;
  private readonly into: CopyInto;
  private readonly rels: ReadonlyMap<string, Relationship>;
  private readonly theirs: ReadonlyMap<string, string>;
  private readonly ours: ReadonlyMap<string, string>;
  /** The prefixes of the copy's part that a reader may pass over. */
  private readonly ignorable: ReadonlySet<string>;

  constructor(n: Named, rels: readonly Relationship[], into: CopyInto) {
    this.n = n;
    this.into = into;
    this.rels = new Map(rels.map((r) => [r.id, r]));
    this.theirs = bound(n);
    this.ours = bound(into.part);
    this.ignorable = new Set((attr(n, n.t.root, "mc", "Ignorable") ?? "").split(/\s+/u));
  }

  private uri(p: string): string | undefined {
    return this.theirs.get(p) ?? NS[p as keyof typeof NS];
  }

  private lacks(p: string): boolean {
    return p !== "" && p !== "xml" && !this.own.has(p) && this.ours.get(p) !== this.uri(p);
  }

  private set(a: XmlAttribute, value: string): void {
    this.edits.push({ from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, '"') });
  }

  private drop(a: XmlAttribute): void {
    const name = this.n.t.source.lastIndexOf(a.name, a.valueStart);
    this.edits.push({ from: name - 1, to: a.valueEnd + 1, text: "" });
  }

  private attribute(a: XmlAttribute, seed: string, isLast: boolean): void {
    const p = prefixIn(a.name);
    if (a.name === "w14:paraId" || a.name === "w14:textId") {
      const fresh = this.into.para.next(`${seed}:${a.name}:${a.raw}`);
      if (isLast && a.name === "w14:paraId") this.paraId = fresh;
      this.set(a, fresh);
    } else if (a.name === "r:id") {
      const r = this.rels.get(decodeAttribute(a.raw));
      // A link to a part of the copy has no target in the file: its words stay, without it.
      if (r === undefined || !r.external) return this.drop(a);
      const id = this.into.rels.next(this.into.name);
      this.links.push({ type: r.type, url: r.target, id });
      this.set(a, id);
    } else if (this.ignorable.has(p) && p !== "w14" && this.lacks(p)) return this.drop(a);
    if (p !== "") this.used.add(p);
  }

  /** The element `el`, its last paragraph `last` given an id where it has none. */
  element(el: number, last: number, seed: string): void {
    const { n } = this;
    const end = n.t.pair[el] ?? el;
    for (let i = el; i <= end; i++) {
      const name = n.name[i] ?? "";
      if (name === "") continue;
      if (PICTURES.has(name)) {
        this.pictureless = true;
        this.edits.push({ ...elementRange(n.t, i), text: "" });
        i = Math.max(i, n.t.pair[i] ?? i);
        continue;
      }
      this.used.add(prefixIn(tagName(n.t, i)));
      for (const a of attributesOf(n.t, i))
        if (a.name.startsWith("xmlns:")) this.own.add(a.name.slice(6));
        else if (i !== el || a.name !== "w:id") this.attribute(a, seed, i === last);
      if (i !== last || this.paraId !== "") continue;
      this.paraId = this.into.para.next(`${seed}:last`);
      this.used.add("w14");
      const at = n.t.nameEnd[i] ?? 0;
      this.edits.push({ from: at, to: at, text: ` w14:paraId="${this.paraId}"` });
    }
  }

  /** The declarations of the prefixes it uses that the file's part does not bind so. */
  declared(): string {
    return [...this.used]
      .filter((p) => this.lacks(p))
      .flatMap((p) => {
        const uri = this.uri(p);
        return uri === undefined ? [] : [` xmlns:${p}="${escapeAttribute(uri, '"')}"`];
      })
      .join("");
  }
}

/** The copy's comment `from` under the file's new id. */
export function copiedComment(
  doc: OpenDocument,
  from: CommentInfo,
  id: string,
  into: CopyInto,
): CopiedComment {
  const seed = `${from.id}:${id}`;
  const part = commentsPart(doc);
  const n = part?.n;
  const el = (n === undefined ? [] : children(n, n.t.root)).find(
    (c) => n?.name[c] === "w:comment" && attr(n, c, "w", "id") === from.id,
  );
  const last =
    n === undefined || el === undefined
      ? undefined
      : children(n, el).findLast((c) => n.name[c] === "w:p");
  if (part === null || n === undefined || el === undefined || last === undefined)
    return { xml: null, paraId: into.para.next(seed), links: [], pictureless: false };
  const copy = new Copying(n, relationshipsOf(doc, part.name), into);
  copy.element(el, last, seed);
  const { from: start, to } = elementRange(n.t, el);
  const at = n.t.nameEnd[el] ?? start;
  const own = attributesOf(n.t, el).find((a) => a.name === "w:id");
  const splices: XmlSplice[] = [
    { from: at, to: at, text: copy.declared() },
    ...(own === undefined ? [] : [{ from: own.valueStart, to: own.valueEnd, text: id }]),
    ...copy.edits,
  ];
  return {
    xml: spliceXml(
      n.t.source.slice(start, to),
      splices.map((s) => ({ ...s, from: s.from - start, to: s.to - start })),
    ),
    paraId: copy.paraId,
    links: copy.links,
    pictureless: copy.pictureless,
  };
}

/** The name the file's comments part has, or takes when the bring makes it. */
export const commentsPartName = (doc: OpenDocument): PartName => {
  const main = mainDocumentPart(doc);
  return (
    commentsPart(doc)?.name ??
    (`${main.slice(0, main.lastIndexOf("/") + 1)}${COMMENTS.file}.xml` as PartName)
  );
};
