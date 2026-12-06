// Kept objects: what the core carries as bytes and never writes, each listed so a person who asks "is anything hidden
// in this file" hears of it: document scripts, optional content, 3D and rich media, private application data, the XFA
// template, and page keys ISO 32000-2 does not define.
import type { KeptObject } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { arrayOf, dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import type { AnnotRef } from "./notes.ts";
import type { PageNode } from "./pages.ts";
import { arrayAt, at, catalogOf, nameAt, nameTree, resolve, textAt } from "./values.ts";

// ISO 32000-2 Table 31, the page object's keys.
const PAGE_KEYS = new Set([
  "Type",
  "Parent",
  "LastModified",
  "Resources",
  "MediaBox",
  "CropBox",
  "BleedBox",
  "TrimBox",
  "ArtBox",
  "BoxColorInfo",
  "Contents",
  "Rotate",
  "Group",
  "Thumb",
  "B",
  "Dur",
  "Trans",
  "Annots",
  "AA",
  "Metadata",
  "PieceInfo",
  "StructParents",
  "ID",
  "PZ",
  "SeparationInfo",
  "Tabs",
  "TemplateInstantiated",
  "PresSteps",
  "UserUnit",
  "VP",
  "AF",
  "OutputIntents",
  "DPart",
]);

/** The XFA packets of the AcroForm's /XFA array, by name: "template", "datasets". */
export function xfaPackets(doc: ObjectDoc): Map<string, ObjRef> {
  const xfa = at(doc, at(doc, catalogOf(doc), "AcroForm"), "XFA");
  const out = new Map<string, ObjRef>();
  const items = arrayOf(xfa) ?? [];
  for (let i = 0; i + 1 < items.length; i += 2) {
    const name = resolve(doc, items[i]);
    const ref = refOf(items[i + 1]);
    if (name?.t === "str" && ref !== null) out.set(new TextDecoder("latin1").decode(name.v), ref);
  }
  return out;
}

const kept = (kind: KeptObject["kind"], ref: ObjRef | null, description: string): KeptObject[] =>
  ref === null ? [] : [{ kind, ref, description }];

function documentScripts(doc: ObjectDoc, catalog: PdfValue | null): KeptObject[] {
  const named = nameTree(doc, at(doc, at(doc, catalog, "Names"), "JavaScript"));
  const open = dictOf(catalog)?.get("OpenAction");
  return [
    ...named.flatMap((e) => kept("javascript", refOf(e.value), `document script "${e.key}"`)),
    ...(nameAt(doc, open ?? null, "S") === "JavaScript"
      ? kept("javascript", refOf(open), "the open action's script")
      : []),
  ];
}

export function readKept(
  doc: ObjectDoc,
  pages: readonly PageNode[],
  annots: readonly AnnotRef[],
): KeptObject[] {
  const catalog = catalogOf(doc);
  const ocgs = arrayAt(doc, at(doc, catalog, "OCProperties"), "OCGs");
  const pieceRef = refOf(dictOf(catalog)?.get("PieceInfo"));
  const out: KeptObject[] = [
    ...documentScripts(doc, catalog),
    ...ocgs.flatMap((g) =>
      kept("optional_content", refOf(g), `layer "${textAt(doc, g, "Name") ?? ""}"`),
    ),
    ...annots.flatMap((a) =>
      a.subtype === "3D"
        ? kept("three_d", a.ref, `a 3D annotation on page ${a.page + 1}`)
        : a.subtype === "RichMedia" || a.subtype === "Screen" || a.subtype === "Movie"
          ? kept("rich_media", a.ref, `a ${a.subtype} annotation on page ${a.page + 1}`)
          : [],
    ),
    ...(pieceRef === null
      ? []
      : kept("piece_info", pieceRef, "the document's application data (/PieceInfo)")),
    ...kept("xfa_template", xfaPackets(doc).get("template") ?? null, "the XFA form template"),
  ];
  pages.forEach((p, i) => {
    if (p.dict.has("PieceInfo"))
      out.push(...kept("piece_info", p.ref, `page ${i + 1}'s application data (/PieceInfo)`));
    const unknown = [...p.dict.keys()].filter((k) => !PAGE_KEYS.has(k));
    if (unknown.length > 0)
      out.push(
        ...kept(
          "unknown_page_key",
          p.ref,
          `page ${i + 1} holds ${unknown.map((k) => `/${k}`).join(", ")}`,
        ),
      );
  });
  return out;
}
