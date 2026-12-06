// The kept-unit scanner: every part the reader does not model is a KeptDeckPart, copied as its raw bytes, with its
// kind from the relationships that reach it, the slides whose relationships reach it, and a description. A slide
// reaches what its relationships lead to, its notes slide's among them, without passing through a layout, a master,
// a theme or another slide.
import type { KeptDeckKind, KeptDeckPart, OpenDocument } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import {
  packageParts,
  partBytes,
  partKey,
  partXml,
  relationshipsOf,
  transitionalType,
} from "../opc/index.ts";
import { lastSegment } from "../sml/kept-kinds.ts";
import { chartSummary } from "./chart.ts";
import { pixelSize } from "./image-size.ts";

const BY_TYPE: ReadonlyMap<string, KeptDeckKind> = new Map([
  ["chart", "chart"],
  ["chartEx", "chart"],
  ["chartStyle", "chart_style"],
  ["chartColorStyle", "chart_style"],
  ["diagramData", "smartart"],
  ["diagramLayout", "smartart"],
  ["diagramQuickStyle", "smartart"],
  ["diagramColors", "smartart"],
  ["diagramDrawing", "smartart"],
  ["video", "media"],
  ["audio", "media"],
  ["media", "media"],
  ["image", "image"],
  ["hdphoto", "image"],
  ["oleObject", "ole"],
  ["control", "ole"],
  ["activeXControlBinary", "ole"],
  ["comments", "comments"],
  ["commentAuthors", "comment_authors"],
  ["authors", "comment_authors"],
  ["tags", "tags"],
  ["vbaProject", "vba"],
  ["vbaProjectSignature", "vba"],
  ["vbaProjectSignatureAgile", "vba"],
  ["vbaProjectSignatureV3", "vba"],
  ["font", "embedded_font"],
  ["customXml", "custom_xml"],
  ["customXmlProps", "custom_xml"],
  ["handoutMaster", "handout_master"],
  ["notesMaster", "notes_master"],
  ["presProps", "pres_props"],
  ["viewProps", "view_props"],
  ["tableStyles", "table_styles"],
  ["thumbnail", "thumbnail"],
  ["core-properties", "doc_props"],
  ["extended-properties", "doc_props"],
  ["custom-properties", "doc_props"],
]);
/** Parts a slide's reach does not pass through, and that are no kept unit of a slide. */
const STRUCTURE: ReadonlySet<string> = new Set([
  "slide",
  "slideLayout",
  "slideMaster",
  "notesMaster",
  "handoutMaster",
  "theme",
  "themeOverride",
  "officeDocument",
]);
const INK = "application/inkml+xml";

interface Incoming {
  readonly source: string;
  readonly type: string;
}

function incomingOf(doc: OpenDocument): Map<string, Incoming[]> {
  const out = new Map<string, Incoming[]>();
  const sources = ["", ...packageParts(doc).map((p) => p.name)];
  for (const s of sources)
    for (const r of relationshipsOf(doc, s === "" ? null : (s as PartName))) {
      if (r.part === null) continue;
      const k = partKey(r.part);
      out.set(k, [
        ...(out.get(k) ?? []),
        { source: s === "" ? "" : partKey(s), type: lastSegment(transitionalType(r.type)) },
      ]);
    }
  return out;
}

function kindOf(
  incoming: readonly Incoming[],
  contentType: string | null,
  kinds: ReadonlyMap<string, string>,
): KeptDeckKind {
  if (contentType?.toLowerCase() === INK) return "ink";
  for (const i of incoming) {
    if (i.type === "package") return kinds.get(i.source) === "chart" ? "chart_workbook" : "ole";
    const k = BY_TYPE.get(i.type);
    if (k !== undefined) return k;
  }
  return "other";
}

/** The part keys each slide reaches. */
function reaches(
  doc: OpenDocument,
  slides: readonly { key: SlideKey; part: PartName }[],
): Map<string, SlideKey[]> {
  const out = new Map<string, SlideKey[]>();
  for (const s of slides) {
    const seen = new Set<string>([partKey(s.part)]);
    const queue: PartName[] = [s.part];
    for (let next = queue.shift(); next !== undefined; next = queue.shift())
      for (const r of relationshipsOf(doc, next)) {
        const type = lastSegment(transitionalType(r.type));
        if (r.part === null || STRUCTURE.has(type) || seen.has(partKey(r.part))) continue;
        seen.add(partKey(r.part));
        queue.push(r.part);
        out.set(partKey(r.part), [...(out.get(partKey(r.part)) ?? []), s.key]);
      }
  }
  return out;
}

function describe(
  doc: OpenDocument,
  part: PartName,
  kind: KeptDeckKind,
  contentType: string | null,
  fonts: ReadonlyMap<string, string>,
): string {
  if (kind === "chart") {
    const x = partXml(doc, part);
    return x?.ok === true ? chartSummary(x.xml.tokens) : "chart";
  }
  if (kind === "image") {
    const b = partBytes(doc, part);
    const px = b?.ok === true ? pixelSize(b.bytes) : null;
    return [contentType ?? "image", ...(px === null ? [] : [`${px.w} × ${px.h} px`])].join(", ");
  }
  if (kind === "embedded_font") return fonts.get(partKey(part)) ?? "embedded font";
  if (kind === "vba") return "macros, kept as bytes and never run";
  return contentType ?? "";
}

export interface KeptInput {
  readonly doc: OpenDocument;
  /** Part keys the model holds: no kept unit. */
  readonly modeled: ReadonlySet<string>;
  readonly slides: readonly { readonly key: SlideKey; readonly part: PartName }[];
  /** An embedded font part's key to its typeface. */
  readonly fonts: ReadonlyMap<string, string>;
}

export function keptParts(input: KeptInput): KeptDeckPart[] {
  const { doc } = input;
  const incoming = incomingOf(doc);
  const reach = reaches(doc, input.slides);
  const parts = packageParts(doc).filter(
    (p) =>
      !input.modeled.has(partKey(p.name)) &&
      !/\.rels$/iu.test(p.name) &&
      partKey(p.name) !== partKey("/[Content_Types].xml"),
  );
  const kinds = new Map<string, string>();
  for (const p of parts)
    kinds.set(
      partKey(p.name),
      kindOf(incoming.get(partKey(p.name)) ?? [], p.contentType, new Map()),
    );
  return parts.map((p) => {
    const kind = kindOf(incoming.get(partKey(p.name)) ?? [], p.contentType, kinds);
    return {
      part: p.name,
      kind,
      slides: [...new Set(reach.get(partKey(p.name)) ?? [])],
      description: describe(doc, p.name, kind, p.contentType, input.fonts),
    };
  });
}
