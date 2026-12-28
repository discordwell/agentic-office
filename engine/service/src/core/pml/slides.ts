// One slide: its layout and master, hidden state, colour-map override, pieces with their boxes through the
// placeholder chain, notes body, transition bytes, timing, creation id and slide-level extensions.
import type { PackageRefusal } from "@agentic-office/contracts";
import type { PartName, SlideKey } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { relOfType, tokensOf } from "../sml/book-parts.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { colorMapOverride, type ReadContext } from "./masters.ts";
import { inheritedBox, matchPlaceholder } from "./match.ts";
import type { LayoutModel, MasterModel, SlideModel, TextBody } from "./model.ts";
import { readPieces } from "./pieces.ts";
import { readTiming } from "./timing.ts";
import { attr, bool, descendants, int, isEl, kid, kids, MC, P, P14, spanOf } from "./xml.ts";

type Read<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: PackageRefusal };

/**
 * Slide-level extensions that name no shape: p14:creationId, p15's guides, p14's laser traces and show events, and the
 * part of the slide's modern comments, which core/deck-refs reads.
 */
const KNOWN_EXT: ReadonlySet<string> = new Set([
  "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}",
  "{DCECCB84-F9BA-43D5-87BE-67443E8EF086}",
  "{E180D4A7-C9FB-4DFB-919C-405C955672EB}",
  "{3A86A75C-4F4B-4683-9AE1-C65F6400EC91}",
  "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}",
]);

const missing = (detail: string): { ok: false; refusal: PackageRefusal } => ({
  ok: false,
  refusal: { reason: "missing_part", detail },
});

function transitionOf(t: XmlTokens, part: PartName): SlideModel["transition"] {
  for (const c of childElements(t, t.root)) {
    const tr = isEl(t, c, "transition", P)
      ? c
      : isEl(t, c, "AlternateContent", MC)
        ? descendants(t, c, "transition", P)[0]
        : undefined;
    if (tr === undefined) continue;
    const kind = childElements(t, tr).find(
      (k) => localName(tagName(t, k)) !== "sndAc" && localName(tagName(t, k)) !== "extLst",
    );
    return {
      kind: kind === undefined ? "cut" : localName(tagName(t, kind)),
      src: spanOf(t, part, c),
    };
  }
  return null;
}

function extOf(t: XmlTokens, part: PartName): Pick<SlideModel, "creationId" | "ext"> {
  const list = kid(t, t.root, "extLst", P);
  const ext = (list === undefined ? [] : kids(t, list, "ext", P)).map((e) => {
    const uri = attr(t, e, "uri") ?? "";
    return { uri, known: KNOWN_EXT.has(uri.toUpperCase()), src: spanOf(t, part, e) };
  });
  const id = list === undefined ? undefined : descendants(t, list, "creationId", P14)[0];
  return { creationId: id === undefined ? null : int(attr(t, id, "val")), ext };
}

function notesOf(ctx: ReadContext, part: PartName): Read<SlideModel["notes"]> {
  const rel = relOfType(relationshipsOf(ctx.doc, part), "notesSlide");
  if (rel?.part == null) return { ok: true, value: null };
  const t = tokensOf(ctx.doc, rel.part, ctx.meter);
  if (!t.ok) return t;
  if (t.value === null) return { ok: true, value: { part: rel.part, body: null } };
  const x = t.value;
  const cSld = kid(x, x.root, "cSld", P);
  const tree = cSld === undefined ? undefined : kid(x, cSld, "spTree", P);
  const rels = relationshipsOf(ctx.doc, rel.part);
  const pieces =
    tree === undefined
      ? []
      : readPieces(
          {
            t: x,
            part: rel.part,
            target: (id) => rels.find((r) => r.id === id),
            inherited: () => null,
            pixels: ctx.pixels,
            even: ctx.even,
            keep: ctx.keep(rel.part),
          },
          tree,
        );
  const body: TextBody | null = pieces.find((p) => p.placeholder?.type === "body")?.text ?? null;
  return { ok: true, value: { part: rel.part, body } };
}

/** The master that lists this layout. */
function placeOf(
  masters: readonly MasterModel[],
  layout: PartName,
): { master: MasterModel; layout: LayoutModel } | null {
  for (const m of masters) {
    const l = m.layouts.find((x) => x.part === layout);
    if (l !== undefined) return { master: m, layout: l };
  }
  return null;
}

export function readSlide(
  ctx: ReadContext,
  key: SlideKey,
  rel: string,
  part: PartName,
  masters: readonly MasterModel[],
): Read<SlideModel> {
  const t = tokensOf(ctx.doc, part, ctx.meter);
  if (!t.ok) return t;
  if (t.value === null) return missing(`the slide ${part} is not in the package`);
  const x = t.value;
  const rels = relationshipsOf(ctx.doc, part);
  const layoutPart = relOfType(rels, "slideLayout")?.part ?? null;
  const at = layoutPart === null ? null : placeOf(masters, layoutPart);
  const layout = at?.layout ?? null;
  const master = at?.master ?? masters[0] ?? null;
  const cSld = kid(x, x.root, "cSld", P);
  const tree = cSld === undefined ? undefined : kid(x, cSld, "spTree", P);
  const pieces =
    tree === undefined
      ? []
      : readPieces(
          {
            t: x,
            part,
            target: (id) => rels.find((r) => r.id === id),
            inherited: (ph) => inheritedBox(matchPlaceholder(layout, master, ph)),
            pixels: ctx.pixels,
            even: ctx.even,
            keep: ctx.keep(part),
          },
          tree,
        );
  const notes = notesOf(ctx, part);
  if (!notes.ok) return notes;
  const timing = kid(x, x.root, "timing", P);
  return {
    ok: true,
    value: {
      key,
      rel,
      part,
      layout: layout?.part ?? layoutPart ?? ("" as PartName),
      master: master?.part ?? ("" as PartName),
      hidden: !bool(attr(x, x.root, "show"), true),
      clrMapOvr: colorMapOverride(x, x.root),
      showMasterShapes: bool(attr(x, x.root, "showMasterSp"), true),
      pieces,
      notes: notes.value,
      transition: transitionOf(x, part),
      timing: timing === undefined ? null : readTiming(x, part, timing),
      ...extOf(x, part),
    },
  };
}
