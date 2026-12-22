// Slide masters and their layouts: each master's theme, colour map, text styles, placeholders and shapes, and each
// layout's name, type, colour-map override, placeholders and shapes. Placeholder names are given per layout and
// per master (names.ts), from the boxes the layout states or takes from its master.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName, ThemeSlot } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { relOfType, tokensOf } from "../sml/book-parts.ts";
import { readDeckTheme, type ThemeFonts } from "../styles/theme.ts";
import { nameElements } from "../wml/names.ts";
import type { WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { masterMatch } from "./match.ts";
import type {
  ColorMap,
  HeaderFooter,
  LayoutModel,
  MasterModel,
  PieceModel,
  PlaceholderModel,
  ThemeModel,
} from "./model.ts";
import { placeholderNames } from "./names.ts";
import { readPieces, type PieceReader } from "./pieces.ts";
import { listStyle } from "./text.ts";
import { A, attr, bool, kid, kids, P, relId } from "./xml.ts";

export interface ReadContext {
  readonly doc: OpenDocument;
  readonly meter: WorkMeter;
  readonly pixels: PieceReader["pixels"];
  readonly even: PieceReader["even"];
  readonly keep: (source: PartName) => PieceReader["keep"];
}
type Read<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly refusal: PackageRefusal };

const MAP_KEYS = [
  "bg1",
  "tx1",
  "bg2",
  "tx2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
] as const;
export const IDENTITY_MAP: ColorMap = {
  bg1: "lt1",
  tx1: "dk1",
  bg2: "lt2",
  tx2: "dk2",
  accent1: "accent1",
  accent2: "accent2",
  accent3: "accent3",
  accent4: "accent4",
  accent5: "accent5",
  accent6: "accent6",
  hlink: "hlink",
  folHlink: "folHlink",
};
const SLOTS: ReadonlySet<string> = new Set([
  "dk1",
  "lt1",
  "dk2",
  "lt2",
  "accent1",
  "accent2",
  "accent3",
  "accent4",
  "accent5",
  "accent6",
  "hlink",
  "folHlink",
]);

/** p:clrMap, or a:overrideClrMapping: each attribute names the theme slot its key draws. */
export function readColorMap(t: XmlTokens, el: number | undefined): ColorMap | null {
  if (el === undefined) return null;
  const out: Record<string, ThemeSlot> = { ...IDENTITY_MAP };
  for (const k of MAP_KEYS) {
    const v = attr(t, el, k);
    if (v !== undefined && SLOTS.has(v)) out[k] = v as ThemeSlot;
  }
  return out as ColorMap;
}

/** p:clrMapOvr: a:overrideClrMapping's map, or null for a:masterClrMapping and for none. */
export function colorMapOverride(t: XmlTokens, root: number): ColorMap | null {
  const ovr = kid(t, root, "clrMapOvr", P);
  return ovr === undefined ? null : readColorMap(t, kid(t, ovr, "overrideClrMapping", A));
}

const NO_FONTS: ThemeFonts = { latin: null, ea: null, cs: null, scripts: new Map() };
const DEFAULT_COLORS: Readonly<Record<ThemeSlot, string>> = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "000000",
  lt2: "FFFFFF",
  accent1: "000000",
  accent2: "000000",
  accent3: "000000",
  accent4: "000000",
  accent5: "000000",
  accent6: "000000",
  hlink: "0000FF",
  folHlink: "800080",
};

/** The theme of a master; its part is null where the file does not hold it. */
export function readThemeModel(ctx: ReadContext, part: PartName | null): Read<ThemeModel> {
  const t = tokensOf(ctx.doc, part, ctx.meter);
  if (!t.ok) return t;
  const read = t.value === null ? null : readDeckTheme(nameElements(t.value));
  const colors: Record<ThemeSlot, string> = { ...DEFAULT_COLORS };
  for (const [slot, hex] of read?.colors ?? [])
    if (SLOTS.has(slot)) colors[slot as ThemeSlot] = hex;
  return {
    ok: true,
    value: {
      part: t.value === null ? null : part,
      name: read?.name ?? "",
      colors,
      fonts: read?.fonts ?? { major: NO_FONTS, minor: NO_FONTS },
    },
  };
}

function spTree(t: XmlTokens): number | undefined {
  const cSld = kid(t, t.root, "cSld", P);
  return cSld === undefined ? undefined : kid(t, cSld, "spTree", P);
}

function reader(
  ctx: ReadContext,
  t: XmlTokens,
  part: PartName,
  inherited: PieceReader["inherited"],
): PieceReader {
  const rels = relationshipsOf(ctx.doc, part);
  return {
    t,
    part,
    target: (id) => rels.find((r) => r.id === id),
    inherited,
    pixels: ctx.pixels,
    even: ctx.even,
    keep: ctx.keep(part),
  };
}

const promptOf = (p: PieceModel): string =>
  (p.text?.paragraphs ?? []).flatMap((x) => x.runs.map((r) => (r.kind === "text" ? r.text : ""))).join(" ").trim();

/** The placeholders of one layout or master, named together, and its other pieces. */
export function placeholdersOf(
  pieces: readonly PieceModel[],
  masterBox: (p: PieceModel) => PlaceholderModel["box"],
): { placeholders: PlaceholderModel[]; shapes: PieceModel[] } {
  const ph = pieces.filter((p) => p.placeholder !== null);
  const names = placeholderNames(
    ph.map((p) => ({
      type: p.placeholder?.type ?? "obj",
      idx: p.placeholder?.idx ?? 0,
      box: p.boxFrom === "slide" ? p.box : masterBox(p),
      prompt: promptOf(p),
    })),
  );
  const placeholders = ph.map((p, k): PlaceholderModel => ({
    type: p.placeholder?.type ?? "obj",
    idx: p.placeholder?.idx ?? 0,
    name: names[k] ?? ("" as PlaceholderModel["name"]),
    box: p.boxFrom === "slide" ? p.box : null,
    fill: p.fill === "inherited" ? (p.style?.fill ?? p.fill) : p.fill,
    lstStyle: p.text?.lstStyle ?? null,
    bodyPr: p.text?.bodyPr ?? null,
    text: p.text,
    src: p.src,
  }));
  return { placeholders, shapes: pieces.filter((p) => p.placeholder === null) };
}

function readLayout(
  ctx: ReadContext,
  part: PartName,
  master: { placeholders: readonly PlaceholderModel[] },
): Read<LayoutModel> {
  const t = tokensOf(ctx.doc, part, ctx.meter);
  if (!t.ok) return t;
  if (t.value === null)
    return {
      ok: false,
      refusal: { reason: "missing_part", detail: `the layout ${part} is not in the package` },
    };
  const x = t.value;
  const tree = spTree(x);
  const inherited: PieceReader["inherited"] = (ph) => {
    const box = masterMatch(master, ph.type)?.box ?? null;
    return box === null ? null : { box, from: "master" };
  };
  const pieces = tree === undefined ? [] : readPieces(reader(ctx, x, part, inherited), tree);
  const cSld = kid(x, x.root, "cSld", P);
  return {
    ok: true,
    value: {
      part,
      name: cSld === undefined ? "" : (attr(x, cSld, "name") ?? ""),
      type: attr(x, x.root, "type") ?? null,
      clrMapOvr: colorMapOverride(x, x.root),
      ...placeholdersOf(pieces, (p) =>
        p.placeholder === null ? null : (masterMatch(master, p.placeholder.type)?.box ?? null),
      ),
      showMasterShapes: bool(attr(x, x.root, "showMasterSp"), true),
    },
  };
}

/** A master with its layouts; its label is settled by readDeck once every master is read. */
export function readMaster(ctx: ReadContext, part: PartName): Read<Omit<MasterModel, "label">> {
  const t = tokensOf(ctx.doc, part, ctx.meter);
  if (!t.ok) return t;
  if (t.value === null)
    return {
      ok: false,
      refusal: { reason: "missing_part", detail: `the master ${part} is not in the package` },
    };
  const x = t.value;
  const rels = relationshipsOf(ctx.doc, part);
  const theme = readThemeModel(ctx, relOfType(rels, "theme")?.part ?? null);
  if (!theme.ok) return theme;
  const tree = spTree(x);
  const pieces =
    tree === undefined
      ? []
      : readPieces(
          reader(ctx, x, part, () => null),
          tree,
        );
  const own = placeholdersOf(pieces, () => null);
  const styles = kid(x, x.root, "txStyles", P);
  const style = (name: string) =>
    listStyle(x, styles === undefined ? undefined : kid(x, styles, name, P));
  const list = kid(x, x.root, "sldLayoutIdLst", P);
  const layouts: LayoutModel[] = [];
  for (const e of list === undefined ? [] : kids(x, list, "sldLayoutId", P)) {
    const id = relId(x, e);
    const target = id === undefined ? undefined : rels.find((r) => r.id === id)?.part;
    if (target == null) continue;
    const layout = readLayout(ctx, target, own);
    if (!layout.ok) return layout;
    layouts.push(layout.value);
  }
  return {
    ok: true,
    value: {
      part,
      theme: theme.value,
      clrMap: readColorMap(x, kid(x, x.root, "clrMap", P)) ?? IDENTITY_MAP,
      txStyles: {
        title: style("titleStyle"),
        body: style("bodyStyle"),
        other: style("otherStyle"),
      },
      placeholders: own.placeholders,
      layouts,
      shapes: own.shapes,
      hf: headerFooter(x),
    },
  };
}

function headerFooter(x: XmlTokens): HeaderFooter | null {
  const hf = kid(x, x.root, "hf", P);
  if (hf === undefined) return null;
  const on = (name: string): boolean => bool(attr(x, hf, name), true);
  return { sldNum: on("sldNum"), hdr: on("hdr"), ftr: on("ftr"), dt: on("dt") };
}
