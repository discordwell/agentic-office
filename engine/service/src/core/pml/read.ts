// readDeck: the model of an opened presentation package. It reads the presentation part, every master with its theme
// and layouts, every slide in p:sldIdLst order with its notes and timing, the table styles, the notes master and
// docProps/app.xml; scans every kept part; and lists the hidden facts. A part the model needs that is not well
// formed refuses the read.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  mainDocumentPart,
  packageKind,
  packagePart,
  packageParts,
  partBytes,
  partKey,
  partXml,
  readOnce,
  relationshipsOf,
  transitionalType,
} from "../opc/index.ts";
import { relOfType, tokensOf } from "../sml/book-parts.ts";
import { lastSegment } from "../sml/kept-kinds.ts";
import { elementRange, textContent } from "../xml/access.ts";
import { workMeter, type WorkMeter } from "../xml/meter.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { chartSummary, isUnfilled } from "./chart.ts";
import { hiddenFacts } from "./hidden.ts";
import { pixelSize } from "./image-size.ts";
import { keptParts } from "./kept.ts";
import {
  IDENTITY_MAP,
  placeholdersOf,
  readColorMap,
  readMaster,
  readThemeModel,
  type ReadContext,
} from "./masters.ts";
import type { DeckModel, ListStyle, MasterModel, PieceModel, SlideModel } from "./model.ts";
import { masterMatch } from "./match.ts";
import { readPieces, type PieceReader } from "./pieces.ts";
import { readPresentation, type PresentationRead } from "./presentation.ts";
import { readSlide } from "./slides.ts";
import { readTableStyles } from "./table.ts";
import { listStyle } from "./text.ts";
import { EXT_PROPS, kid, P } from "./xml.ts";
import { evenAxis, type Even } from "./image-even.ts";

export type DeckRead =
  | { readonly ok: true; readonly model: DeckModel }
  | { readonly ok: false; readonly refusal: PackageRefusal };

const refuse = (reason: PackageRefusal["reason"], detail: string): DeckRead => ({
  ok: false,
  refusal: { reason, detail },
});

const SUMMARIES: Readonly<Record<string, string>> = {
  smartart: "SmartArt diagram",
  ole: "embedded object",
  media: "media",
  ink: "ink",
};

/** Parts whose content the model holds; every other part is a kept unit. */
const MODELED: ReadonlySet<string> = new Set([
  "slide",
  "slideLayout",
  "slideMaster",
  "notesSlide",
  "theme",
  "officeDocument",
]);

/** What a slide is read from beside its own parts is its masters, whole; it takes nothing of a slide it links to. */
const PAST_SLIDE: ReadonlySet<string> = new Set(["slide", "slideLayout", "slideMaster", "notesMaster"]);
const PAST_MASTER: ReadonlySet<string> = new Set(["slide"]);

function context(doc: OpenDocument, meter: WorkMeter): ReadContext {
  const pixels = new Map<string, { w: number; h: number } | null>();
  const even = new Map<string, Even | null>();
  return {
    doc,
    meter,
    even: (media) => {
      const k = partKey(media);
      if (!even.has(k)) {
        const b = partBytes(doc, media);
        even.set(k, b?.ok === true ? evenAxis(b.bytes) : null);
      }
      return even.get(k) ?? null;
    },
    pixels: (media) => {
      const k = partKey(media);
      if (!pixels.has(k)) {
        const b = partBytes(doc, media);
        pixels.set(k, b?.ok === true ? pixelSize(b.bytes) : null);
      }
      return pixels.get(k) ?? null;
    },
    keep: () => (kind, parts) => {
      if (parts.length === 0) return null;
      const reached = new Set(parts.map(partKey));
      const all = [...parts];
      for (const p of parts)
        for (const r of relationshipsOf(doc, p))
          if (r.part !== null && !reached.has(partKey(r.part))) {
            reached.add(partKey(r.part));
            all.push(r.part);
          }
      const x = kind === "chart" ? partXml(doc, parts[0] as PartName) : undefined;
      if (x?.ok !== true) return { parts: all, summary: SUMMARIES[kind] ?? kind, unfilled: false };
      return { parts: all, summary: chartSummary(x.xml.tokens), unfilled: isUnfilled(x.xml.tokens) };
    },
  };
}

function labels(masters: readonly Omit<MasterModel, "label">[]): string[] {
  const names = masters.map((m) => m.theme.name.trim());
  return names.map((n, i) =>
    n === "" || names.filter((x) => x === n).length > 1 ? `master ${i + 1}` : n,
  );
}

/** Each master with its label: the same object for the same master and label, so its slides are not read again. */
const LABELED = new WeakMap<Omit<MasterModel, "label">, MasterModel>();
function labeled(m: Omit<MasterModel, "label">, label: string): MasterModel {
  const had = LABELED.get(m);
  if (had?.label === label) return had;
  const made: MasterModel = { ...m, label };
  LABELED.set(m, made);
  return made;
}

function savedByOf(doc: OpenDocument, meter: WorkMeter): DeckModel["savedBy"] {
  const t = tokensOf(
    doc,
    relOfType(relationshipsOf(doc, null), "extended-properties")?.part,
    meter,
  );
  if (!t.ok || t.value === null) return { app: null, version: null };
  const x = t.value;
  const text = (name: string): string | null => {
    const e = kid(x, x.root, name, EXT_PROPS);
    return e === undefined ? null : textContent(x, e);
  };
  return { app: text("Application"), version: text("AppVersion") };
}

function notesMasterOf(ctx: ReadContext, part: PartName | null): DeckModel["notesMaster"] {
  const t = tokensOf(ctx.doc, part, ctx.meter);
  if (part === null || !t.ok || t.value === null) return null;
  const x = t.value;
  const rels = relationshipsOf(ctx.doc, part);
  const theme = readThemeModel(ctx, relOfType(rels, "theme")?.part ?? null);
  if (!theme.ok) return null;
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
            inherited: () => null,
            pixels: ctx.pixels,
            even: ctx.even,
            keep: ctx.keep(part),
          },
          tree,
        );
  return {
    part,
    body: listStyle(x, kid(x, x.root, "notesStyle", P)),
    theme: theme.value,
    clrMap: readColorMap(x, kid(x, x.root, "clrMap", P)) ?? IDENTITY_MAP,
    placeholders: placeholdersOf(pieces, () => null).placeholders,
  };
}

/** What `read` makes of a part and all it leads to, the same object for as long as those stay as they were. */
function apart<T>(doc: OpenDocument, part: PartName | null, read: () => T): T {
  if (part === null) return read();
  const r = readOnce(doc, part, NONE_PAST, [], () => ({ ok: true, value: read() }));
  return r.ok ? r.value : read();
}
const NONE_PAST: ReadonlySet<string> = new Set();
const NO_TABLE_STYLES = readTableStyles(null);

/** p:defaultTextStyle as it was last read beside each first master: a write of the slide list leaves it as it was. */
const DEFAULT_STYLES = new WeakMap<MasterModel, { readonly text: string; readonly style: ListStyle | null }>();
function defaultStyleOf(t: XmlTokens, pres: PresentationRead, master: MasterModel | undefined): ListStyle | null {
  const el = kid(t, t.root, "defaultTextStyle", P);
  if (el === undefined || master === undefined) return pres.defaultTextStyle;
  const { from, to } = elementRange(t, el);
  const text = t.source.slice(from, to);
  const had = DEFAULT_STYLES.get(master);
  if (had?.text === text) return had.style;
  DEFAULT_STYLES.set(master, { text, style: pres.defaultTextStyle });
  return pres.defaultTextStyle;
}

function relPart(doc: OpenDocument, main: PartName, id: string | null): PartName | null {
  return id === null ? null : (relationshipsOf(doc, main).find((r) => r.id === id)?.part ?? null);
}

/** The notes master p:notesMasterIdLst names, else the one the presentation relates to, as python-pptx leaves it. */
const notesMasterPart = (
  doc: OpenDocument,
  main: PartName,
  listed: string | null,
): PartName | null =>
  relPart(doc, main, listed) ?? relOfType(relationshipsOf(doc, main), "notesMaster")?.part ?? null;

function readSlides(
  ctx: ReadContext,
  main: PartName,
  pres: PresentationRead,
  masters: readonly MasterModel[],
): SlideModel[] | PackageRefusal {
  const slides: SlideModel[] = [];
  for (const s of pres.slides) {
    const part = relPart(ctx.doc, main, s.rel);
    if (part === null)
      return {
        reason: "missing_part",
        detail: `slide ${s.key} names relationship ${s.rel}, which reaches no part`,
      };
    const r = readOnce(ctx.doc, part, PAST_SLIDE, [s.key, s.rel, ...masters], () =>
      readSlide(ctx, s.key, s.rel, part, masters),
    );
    if (!r.ok) return r.refusal;
    slides.push(r.value);
  }
  return slides;
}

const READ = new WeakMap<OpenDocument, DeckRead>();

/** The deck a package holds, read once unless its work is counted (`meter`). */
export function readDeck(doc: OpenDocument, meter?: WorkMeter): DeckRead {
  const had = meter === undefined ? READ.get(doc) : undefined;
  if (had !== undefined) return had;
  const read = readAnew(doc, meter ?? workMeter());
  if (meter === undefined) READ.set(doc, read);
  return read;
}

function readAnew(doc: OpenDocument, meter: WorkMeter): DeckRead {
  if (packageKind(doc) !== "presentation")
    return refuse("unsupported_main_part", "the package is not a deck");
  const main = mainDocumentPart(doc);
  const t = tokensOf(doc, main, meter);
  if (!t.ok) return t;
  if (t.value === null) return refuse("missing_part", `the presentation part ${main} has no XML`);
  const pres = readPresentation(t.value);
  if (typeof pres === "string") return refuse("xml_malformed", `${main}: ${pres}`);
  const ctx = context(doc, meter);
  const read: Omit<MasterModel, "label">[] = [];
  for (const id of pres.masters) {
    const part = relPart(doc, main, id);
    if (part === null) continue;
    const m = readOnce(doc, part, PAST_MASTER, [], () => readMaster(ctx, part));
    if (!m.ok) return m;
    read.push(m.value);
  }
  const names = labels(read);
  const masters = read.map((m, i) => labeled(m, names[i] ?? ""));
  const slides = readSlides(ctx, main, pres, masters);
  if (!Array.isArray(slides)) return { ok: false, refusal: slides };
  const rels = relationshipsOf(doc, main);
  const stylesPart = relOfType(rels, "tableStyles")?.part ?? null;
  const tableStyles = apart(doc, stylesPart, () => {
    const styles = tokensOf(doc, stylesPart, meter);
    return styles.ok && styles.value !== null ? readTableStyles(styles.value) : NO_TABLE_STYLES;
  });
  const notesMaster = notesMasterPart(doc, main, pres.notesMaster);
  const fonts = new Map(
    pres.embeddedFonts.flatMap((f) =>
      f.rels.flatMap((id) => {
        const p = relPart(doc, main, id);
        return p === null ? [] : [[partKey(p), f.typeface] as const];
      }),
    ),
  );
  const modeledTypes = new Set<string>();
  for (const s of [null, ...packageParts(doc).map((p) => p.name)])
    for (const r of relationshipsOf(doc, s))
      if (r.part !== null && MODELED.has(lastSegment(transitionalType(r.type))))
        modeledTypes.add(partKey(r.part));
  const kept = keptParts({
    doc,
    modeled: modeledTypes,
    slides: slides.map((s) => ({ key: s.key, part: s.part })),
    fonts,
  });
  const byRel = new Map(slides.map((s) => [s.rel, s.key] as const));
  const deck: DeckModel = {
    part: main,
    size: pres.size,
    masters,
    slides,
    sections: pres.sections,
    customShows: pres.customShows.map((c) => ({
      name: c.name,
      id: c.id,
      entries: c.rels.map((rel) => ({ rel, slide: byRel.get(rel) ?? null })),
    })),
    notesMaster: apart(doc, notesMaster, () => notesMasterOf(ctx, notesMaster)),
    defaultTextStyle: defaultStyleOf(t.value, pres, masters[0]),
    tableStyles,
    embeddedFonts: pres.embeddedFonts.map((f) => ({
      typeface: f.typeface,
      parts: f.rels.flatMap((id) => {
        const p = relPart(doc, main, id);
        return p === null ? [] : [p];
      }),
    })),
    savedBy: savedByOf(doc, meter),
    kept,
    hidden: [],
    macros: kept.some((k) => k.kind === "vba"),
  };
  return { ok: true, model: { ...deck, hidden: hiddenFacts(deck, doc, kept) } };
}

const SHEET_PIECES = new WeakMap<object, readonly PieceModel[]>();

/** Every piece a layout or a master holds, its placeholders among them, from back to front. `master`: a layout's, whose places it takes. */
export function piecesOfSheet(doc: OpenDocument, part: PartName, master?: MasterModel): readonly PieceModel[] {
  const own = packagePart(doc, part);
  const had = own === undefined ? undefined : SHEET_PIECES.get(own);
  if (had !== undefined) return had;
  const ctx = context(doc, workMeter());
  const t = tokensOf(doc, part, ctx.meter);
  const x = t.ok ? t.value : null;
  const cSld = x === null ? undefined : kid(x, x.root, "cSld", P);
  const tree = x === null || cSld === undefined ? undefined : kid(x, cSld, "spTree", P);
  if (own === undefined || x === null || tree === undefined) return [];
  const rels = relationshipsOf(doc, part);
  const target = (id: string): (typeof rels)[number] | undefined => rels.find((r) => r.id === id);
  const inherited: PieceReader["inherited"] = (ph) => {
    const box = master === undefined ? null : (masterMatch(master, ph.type)?.box ?? null);
    return box === null ? null : { box, from: "master" };
  };
  const made = readPieces({ t: x, part, target, inherited, pixels: ctx.pixels, even: ctx.even, keep: ctx.keep(part) }, tree);
  SHEET_PIECES.set(own, made);
  return made;
}
