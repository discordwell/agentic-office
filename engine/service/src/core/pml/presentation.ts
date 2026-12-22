// ppt/presentation.xml (pml.xsd CT_Presentation): the slide size, the slide, master and notes-master lists by
// relationship id, the default text style, embedded fonts, custom shows, and PowerPoint 2010's section list.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Emu, PartName, SlideKey } from "@agentic-office/types";
import { partXml } from "../opc/index.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { ListStyle } from "./model.ts";
import { listStyle } from "./text.ts";
import { attr, descendants, int, isEl, kid, kids, P, P14, relId } from "./xml.ts";

export interface PresentationRead {
  readonly size: { readonly cx: Emu; readonly cy: Emu; readonly type: string | null };
  readonly slides: readonly { readonly key: SlideKey; readonly rel: string }[];
  readonly masters: readonly string[];
  readonly notesMaster: string | null;
  readonly handoutMaster: string | null;
  readonly defaultTextStyle: ListStyle | null;
  readonly embeddedFonts: readonly {
    readonly typeface: string;
    readonly rels: readonly string[];
  }[];
  readonly customShows: readonly {
    readonly name: string;
    readonly id: number;
    readonly rels: readonly string[];
  }[];
  readonly sections: readonly {
    readonly name: string;
    readonly id: string;
    readonly slides: readonly SlideKey[];
  }[];
}

function relIds(t: XmlTokens, list: number | undefined, item: string): string[] {
  if (list === undefined) return [];
  return kids(t, list, item, P).flatMap((e) => {
    const id = relId(t, e);
    return id === undefined ? [] : [id];
  });
}

function fonts(t: XmlTokens, root: number): PresentationRead["embeddedFonts"] {
  const list = kid(t, root, "embeddedFontLst", P);
  return (list === undefined ? [] : kids(t, list, "embeddedFont", P)).map((e) => {
    const font = kid(t, e, "font", P);
    const rels = childElements(t, e).flatMap((c) => {
      const id = localName(tagName(t, c)) === "font" ? undefined : relId(t, c);
      return id === undefined ? [] : [id];
    });
    return { typeface: font === undefined ? "" : (attr(t, font, "typeface") ?? ""), rels };
  });
}

function shows(t: XmlTokens, root: number): PresentationRead["customShows"] {
  const list = kid(t, root, "custShowLst", P);
  return (list === undefined ? [] : kids(t, list, "custShow", P)).map((s) => ({
    name: attr(t, s, "name") ?? "",
    id: int(attr(t, s, "id")) ?? 0,
    rels: relIds(t, kid(t, s, "sldLst", P), "sld"),
  }));
}

function sections(t: XmlTokens, root: number): PresentationRead["sections"] {
  const list = descendants(t, root, "sectionLst", P14)[0];
  return (list === undefined ? [] : kids(t, list, "section", P14)).map((s) => {
    const ids = kid(t, s, "sldIdLst", P14);
    return {
      name: attr(t, s, "name") ?? "",
      id: attr(t, s, "id") ?? "",
      slides: (ids === undefined ? [] : kids(t, ids, "sldId", P14)).flatMap((e) => {
        const id = int(attr(t, e, "id"));
        return id === null ? [] : [id as SlideKey];
      }),
    };
  });
}

/** One p:sldId of the slide list. */
export interface SlideEntry {
  readonly el: number;
  /** Its id as written; null where it has none. */
  readonly id: number | null;
  /** What the slide is known by: its id, or where that is none or an earlier slide's, one that no slide has. */
  readonly key: SlideKey;
}

/**
 * The slide list's entries in order. A script that copies a slide may leave the copy with the id of the first, which
 * tells the two apart nowhere, so the copy is known by an id of its own; what changes the list writes that one there.
 */
export function slideEntries(t: XmlTokens): SlideEntry[] {
  const list = kid(t, t.root, "sldIdLst", P);
  const all = (list === undefined ? [] : kids(t, list, "sldId", P)).map((el) => ({ el, id: int(attr(t, el, "id")) }));
  const listed = sections(t, t.root).flatMap((s) => s.slides);
  const used = new Set<number>([...listed, ...all.flatMap((e) => e.id ?? [])]);
  const seen = new Set<number>();
  return all.map(({ el, id }) => {
    const own = id !== null && id >= 0 && !seen.has(id);
    const key = own ? id : unusedSlideId(used);
    seen.add(key);
    used.add(key);
    return { el, id, key: key as SlideKey };
  });
}

/** The slides' ids as the presentation part states them, one that two slides share twice. */
export function statedSlideIds(doc: OpenDocument, main: PartName): number[] {
  const x = partXml(doc, main);
  return x?.ok === true ? slideEntries(x.xml.tokens).flatMap((e) => e.id ?? []) : [];
}

const FIRST = 256;
const LIMIT = 2 ** 31;

/** A slide id not in use: one above the largest, at least 256 and under 2^31, else the lowest free one. */
export function unusedSlideId(used: ReadonlySet<number>): SlideKey {
  const top = [...used].reduce((a, b) => Math.max(a, b), FIRST - 1);
  if (top + 1 < LIMIT) return (top + 1) as SlideKey;
  for (let id = FIRST; id < LIMIT; id++) if (!used.has(id)) return id as SlideKey;
  throw new RangeError("every slide id is in use");
}

export function readPresentation(t: XmlTokens): PresentationRead | string {
  const root = t.root;
  if (!isEl(t, root, "presentation", P)) return "the main part is not a p:presentation";
  const sz = kid(t, root, "sldSz", P);
  const slides = slideEntries(t).flatMap(({ el, key }) => {
    const rel = relId(t, el);
    return rel === undefined ? [] : [{ key, rel }];
  });
  return {
    size: {
      cx: (int(sz === undefined ? undefined : attr(t, sz, "cx")) ?? 9_144_000) as Emu,
      cy: (int(sz === undefined ? undefined : attr(t, sz, "cy")) ?? 6_858_000) as Emu,
      type: sz === undefined ? null : (attr(t, sz, "type") ?? null),
    },
    slides,
    masters: relIds(t, kid(t, root, "sldMasterIdLst", P), "sldMasterId"),
    notesMaster: relIds(t, kid(t, root, "notesMasterIdLst", P), "notesMasterId")[0] ?? null,
    handoutMaster: relIds(t, kid(t, root, "handoutMasterIdLst", P), "handoutMasterId")[0] ?? null,
    defaultTextStyle: listStyle(t, kid(t, root, "defaultTextStyle", P)),
    embeddedFonts: fonts(t, root),
    customShows: shows(t, root),
    sections: sections(t, root),
  };
}
