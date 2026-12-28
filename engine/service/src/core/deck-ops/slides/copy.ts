// The parts a duplicated slide copies: the slide part with its shape ids, its notes slide, each chart with its
// embedded workbook, style, colours and drawing, SmartArt's data, layout, style, colour and drawing parts, OLE
// embeddings, legacy drawings and tags, each under a new name with its own relationships; the layout, images and
// media shared, as they never change in place; comments, legacy and modern, not copied. Every relationship keeps its
// id, so markup that names one, a SmartArt drawing's relId among them, still resolves. A part keeps its content type:
// an Override is copied with it.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { PartPlan } from "../../deck-write/parts.ts";
import { parseContentTypes, type ContentTypes } from "../../opc/content-types.ts";
import { nextPartName, relativeTarget } from "../../opc/edits.ts";
import {
  CONTENT_TYPES_PART,
  partBytes,
  partKey,
  partXml,
  relationshipsOf,
  relationshipsPartOf,
  transitionalType,
} from "../../opc/index.ts";
import { lastSegment } from "../../sml/kept-kinds.ts";
import {
  attribute,
  attributesOf,
  childElements,
  elementRange,
  localName,
  tagName,
} from "../../xml/access.ts";
import { escapeAttribute } from "../../xml/escape.ts";
import { spliceXml, type XmlSplice } from "../../xml/patch.ts";

/** Relationship types, by their last segment, whose targets a copy owns. */
const COPIED: ReadonlySet<string> = new Set([
  "notesSlide",
  "chart",
  "chartEx",
  "package",
  "oleObject",
  "diagramData",
  "diagramLayout",
  "diagramQuickStyle",
  "diagramColors",
  "diagramDrawing",
  "chartStyle",
  "chartColorStyle",
  "chartUserShapes",
  "themeOverride",
  "vmlDrawing",
  "tags",
  "ctrlProp",
  "control",
  "activeXControlBinary",
]);
const DROPPED: ReadonlySet<string> = new Set(["comments"]);

export interface Copier {
  readonly doc: OpenDocument;
  readonly plan: PartPlan;
  readonly types: ContentTypes | null;
  /** Part names taken: the package's are counted by nextPartName; these are the proposal's and this copy's. */
  readonly taken: Set<string>;
  /** Each source part's copy, by part key. */
  readonly copies: Map<string, PartName>;
  /** Comment relationships the copy left out. */
  dropped: number;
}

export function copier(doc: OpenDocument, plan: PartPlan, used: Iterable<string>): Copier {
  const read = partXml(doc, CONTENT_TYPES_PART);
  const parsed = read?.ok === true ? parseContentTypes(read.xml.tokens) : null;
  return {
    doc,
    plan,
    types: parsed?.ok === true ? parsed.types : null,
    taken: new Set(used),
    copies: new Map(),
    dropped: 0,
  };
}

/** A name in the source's folder for its copy: its stem with a number above every one in use. */
export function copyName(c: Copier, src: PartName): PartName {
  const slash = src.lastIndexOf("/");
  const file = src.slice(slash + 1);
  const dot = file.lastIndexOf(".");
  const stem = (dot < 0 ? file : file.slice(0, dot)).replace(/\d+$/u, "");
  const name = nextPartName(
    c.doc,
    src.slice(0, slash + 1),
    stem,
    dot < 0 ? "bin" : file.slice(dot + 1),
    c.taken,
  );
  c.taken.add(name);
  return name;
}

const overrideOf = (c: Copier, part: PartName): string | null =>
  c.types?.named.get(partKey(part)) ?? null;

/** The copy's relationships: the source's, each id kept, an owned target copied, comments left out. */
function copyRels(
  c: Copier,
  src: PartName,
  name: PartName,
  retarget: ReadonlyMap<string, PartName>,
): void {
  const read = partXml(c.doc, relationshipsPartOf(src));
  if (read === undefined || !read.ok) return;
  const t = read.xml.tokens;
  const rels = relationshipsOf(c.doc, src);
  const splices: XmlSplice[] = [];
  for (const i of childElements(t, t.root)) {
    if (localName(tagName(t, i)) !== "Relationship") continue;
    const rel = rels.find((r) => r.id === attribute(t, i, "Id"));
    if (rel === undefined) continue;
    const kind = lastSegment(transitionalType(rel.type));
    if (DROPPED.has(kind)) {
      splices.push({ ...elementRange(t, i), text: "" });
      c.dropped++;
      continue;
    }
    if (rel.part === null || rel.external) continue;
    const to = retarget.get(partKey(rel.part)) ?? (COPIED.has(kind) && partBytes(c.doc, rel.part)?.ok === true ? copyPart(c, rel.part) : null);
    const target = attributesOf(t, i).find((a) => a.name === "Target");
    if (to !== null && target !== undefined)
      splices.push({
        from: target.valueStart,
        to: target.valueEnd,
        text: escapeAttribute(relativeTarget(name, to), '"'),
      });
  }
  c.plan.add(relationshipsPartOf(name), spliceXml(t.source, splices), null);
}

/** A part copied under a new name with the parts its relationships own; `retarget` points named parts elsewhere. */
export function copyPart(
  c: Copier,
  src: PartName,
  opts: {
    readonly retarget?: ReadonlyMap<string, PartName>;
    /** The copy's text, where it differs from the source's bytes. */
    readonly text?: string;
    /** The copy's name, chosen already. */
    readonly name?: PartName;
  } = {},
): PartName {
  const hit = c.copies.get(partKey(src));
  if (hit !== undefined) return hit;
  const name = opts.name ?? copyName(c, src);
  const retarget = opts.retarget ?? new Map<string, PartName>();
  const text = opts.text;
  c.copies.set(partKey(src), name);
  if (text !== undefined) c.plan.add(name, text, overrideOf(c, src));
  else {
    const b = partBytes(c.doc, src);
    if (b === undefined || !b.ok) throw new RangeError(`${src} has no bytes to copy`);
    c.plan.copy(name, b.bytes, overrideOf(c, src));
  }
  copyRels(c, src, name, retarget);
  return name;
}
