// The parts a copied worksheet has of its own: its drawing with the charts and diagrams on it, its notes and
// comments, its tables. Each gets a part name the package does not use, reached by a relationship with the id the
// first one's markup names; a picture stays one part both sheets reach, and a link's address is the same. A printer's
// own settings stay with the first sheet.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  CONTENT_TYPES_PART,
  nextPartName,
  packagePart,
  partKey,
  relationshipsOf,
  type NewRelationship,
  type PartRegistry,
  type Relationship,
} from "../../opc/index.ts";
import { attrAt, childrenNamed } from "../../refs/sheet-xml.ts";

const OWN = new Set([
  "drawing",
  "vmlDrawing",
  "comments",
  "threadedComment",
  "table",
  "chart",
  "chartEx",
  "chartUserShapes",
  "chartStyle",
  "chartColorStyle",
  "themeOverride",
  "diagramData",
  "diagramLayout",
  "diagramQuickStyle",
  "diagramColors",
  "diagramDrawing",
]);
const SHARED = new Set(["image", "hyperlink"]);
/** Left with the first sheet: the settings one printer's driver keeps. */
const LEFT = new Set(["printerSettings"]);

/** What a sheet holds that a copy would not work with, by its relationship. */
const REFUSED: Readonly<Record<string, string>> = {
  pivotTable: "a PivotTable",
  slicer: "a slicer",
  timeline: "a timeline",
  queryTable: "a table a query fills",
  control: "form controls",
  ctrlProp: "form controls",
  oleObject: "an embedded object",
  package: "an embedded file",
};

const kindOf = (r: Relationship): string => r.type.slice(r.type.lastIndexOf("/") + 1);

export interface CopiedPart {
  readonly from: PartName;
  readonly to: PartName;
}
export interface SheetParts {
  /** The sheet's own part first. */
  readonly parts: readonly CopiedPart[];
  readonly registry: readonly PartRegistry[];
}

/** "/xl/charts/", "chart" and "xml" of "/xl/charts/chart12.xml". */
function namePieces(part: PartName): readonly [string, string, string] {
  const m = /^(.*\/)([^/]*?)\d*\.([^./]+)$/u.exec(part);
  return [m?.[1] ?? "/xl/", m?.[2] || "part", m?.[3] ?? "xml"];
}

/** What the sheet holds that no copy is made of, in words; null when all of it can be copied. */
export function uncopied(doc: OpenDocument, sheet: PartName): string | null {
  const seen = new Set([partKey(sheet)]);
  const queue = [sheet];
  for (let q = 0; q < queue.length; q++)
    for (const r of relationshipsOf(doc, queue[q] ?? sheet)) {
      const kind = kindOf(r);
      if (r.external || LEFT.has(kind) || SHARED.has(kind)) continue;
      if (!OWN.has(kind)) return REFUSED[kind] ?? `a part ao makes no copy of (${kind})`;
      if (r.part === null || seen.has(partKey(r.part))) continue;
      seen.add(partKey(r.part));
      queue.push(r.part);
    }
  return null;
}

/** The sheet's parts with the names their copies take, `to` the new sheet's, and what reaches each copy. */
export function partsOfCopy(doc: OpenDocument, sheet: PartName, to: PartName): SheetParts {
  const copies = new Map<string, PartName>([[partKey(sheet), to]]);
  const parts: CopiedPart[] = [{ from: sheet, to }];
  const registry: PartRegistry[] = [];
  const used: string[] = [];
  for (let q = 0; q < parts.length; q++) {
    const source = parts[q];
    if (source === undefined) break;
    const fresh: { name: PartName; rel: string; type: string | null; id: string }[] = [];
    const also: NewRelationship[] = [];
    for (const r of relationshipsOf(doc, source.from)) {
      if (LEFT.has(kindOf(r))) continue;
      if (r.external || r.part === null) also.push({ type: r.type, url: r.target, id: r.id });
      else if (SHARED.has(kindOf(r))) also.push({ type: r.type, part: r.part, id: r.id });
      else if (copies.has(partKey(r.part)))
        also.push({ type: r.type, part: copies.get(partKey(r.part)) ?? r.part, id: r.id });
      else {
        const [dir, stem, ext] = namePieces(r.part);
        const name = nextPartName(doc, dir, stem, ext, used);
        used.push(name);
        copies.set(partKey(r.part), name);
        parts.push({ from: r.part, to: name });
        fresh.push({ name, rel: r.type, type: typeByName(doc, r.part), id: r.id });
      }
    }
    if (fresh.length + also.length > 0) registry.push({ source: source.to, fresh, also });
  }
  return { parts, registry };
}

/** The type said for the part by its name, which its copy needs said too; null where its extension's default holds. */
function typeByName(doc: OpenDocument, part: PartName): string | null {
  const t = packagePart(doc, CONTENT_TYPES_PART)?.xml?.tokens;
  const el =
    t === undefined
      ? undefined
      : childrenNamed(t, t.root, "Override").find(
          (k) => attrAt(t, k, "PartName")?.value.toLowerCase() === part.toLowerCase(),
        );
  return t === undefined || el === undefined ? null : (attrAt(t, el, "ContentType")?.value ?? null);
}
