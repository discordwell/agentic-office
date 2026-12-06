// The bench's PresentationML reader, written from ECMA-376 Part 1, sections 19 to 21. A deck is read, or refused
// with a typed reason (model.ts), never half read: a part the census needs that does not parse refuses the deck.
// Every part is reached through relationships from the package root; slides come in p:sldIdLst order, never
// part-name order.
import { elements } from "../../reference/xml.ts";
import { clrMapOf, readMaster, readTheme, related } from "./masters.ts";
import type { ChartRead, DeckRead, DeckReadResult, MasterRead, Rel, SlideRead } from "./model.ts";
import { asDeckError, DeckReadError, openDeck, type DeckPackage } from "./package.ts";
import { readChartPart } from "./chart.ts";
import { readParts } from "./parts.ts";
import { readShapes } from "./pieces.ts";
import { readTableStyles } from "./table.ts";
import { listStyle } from "./text.ts";
import { readTiming } from "./timing.ts";
import {
  at,
  canon,
  int,
  kid,
  kids,
  NS,
  rid,
  SECTIONS_URI,
  shape,
  STRICT_P,
  textOf,
  type XElement,
} from "./xml.ts";

const P = NS.p;

function root(pkg: DeckPackage, part: string): XElement {
  const parsed = pkg.xml(part);
  if (parsed === undefined) throw new DeckReadError("missing_part", `no part ${part}`);
  return parsed.doc.root;
}

/** The ids listed under one p:*IdLst, each with the relationship its r:id names. */
function listed(
  el: XElement | undefined,
  local: string,
  rels: readonly Rel[],
): { id: number; rel: Rel | undefined }[] {
  return (el === undefined ? [] : kids(el, P, local)).map((e) => ({
    id: int(at(e, "id")) ?? 0,
    rel: rels.find((r) => r.id === rid(e)),
  }));
}

function transition(slide: XElement): string | null {
  const direct = kid(slide, P, "transition");
  if (direct !== undefined) return canon(shape(direct));
  for (const alt of kids(slide, NS.mc, "AlternateContent")) {
    const choice = kid(alt, NS.mc, "Choice");
    const t = kid(choice, P, "transition") ?? kid(kid(alt, NS.mc, "Fallback"), P, "transition");
    if (t !== undefined) return canon(shape(t));
  }
  return null;
}

function readSlide(
  pkg: DeckPackage,
  id: number,
  part: string,
  masterOf: ReadonlyMap<string, string>,
): SlideRead {
  const el = root(pkg, part);
  const rels = pkg.rels(part);
  const layout = related(rels, "slideLayout")?.part ?? null;
  const notesPart = related(rels, "notesSlide")?.part ?? null;
  const notesRoot = notesPart === null ? undefined : pkg.xml(notesPart)?.doc.root;
  return {
    id,
    part,
    layout,
    master: layout === null ? null : (masterOf.get(layout) ?? null),
    hidden: at(el, "show") === "0" || at(el, "show") === "false",
    clrMapOvr: clrMapOf(kid(el, P, "clrMapOvr")),
    pieces: readShapes(el),
    notes:
      notesPart === null || notesRoot === undefined
        ? null
        : { part: notesPart, pieces: readShapes(notesRoot) },
    timing: readTiming(el),
    transition: transition(el),
    rels,
  };
}

function sections(pres: XElement): DeckRead["sections"] {
  const ext = kids(kid(pres, P, "extLst") ?? pres, P, "ext").find(
    (e) => at(e, "uri") === SECTIONS_URI,
  );
  const list = kid(ext, NS.p14, "sectionLst");
  return (list === undefined ? [] : kids(list, NS.p14, "section")).map((s) => ({
    name: at(s, "name") ?? "",
    slides: kids(kid(s, NS.p14, "sldIdLst") ?? s, NS.p14, "sldId").map(
      (x) => int(at(x, "id")) ?? 0,
    ),
  }));
}

function customShows(
  pres: XElement,
  rels: readonly Rel[],
  slideIdOf: ReadonlyMap<string, number>,
): DeckRead["customShows"] {
  const list = kid(pres, P, "custShowLst");
  return (list === undefined ? [] : kids(list, P, "custShow")).map((s) => ({
    name: at(s, "name") ?? "",
    slides: kids(kid(s, P, "sldLst") ?? s, P, "sld").map((x) => {
      const part = rels.find((r) => r.id === rid(x))?.part;
      return part === undefined || part === null ? null : (slideIdOf.get(part) ?? null);
    }),
  }));
}

function readApp(pkg: DeckPackage, part: string | null): DeckRead["app"] {
  const el = part === null ? undefined : pkg.xml(part)?.doc.root;
  if (el === undefined) return null;
  const facts: Record<string, string> = {};
  for (const c of elements(el))
    facts[c.local] =
      c.local === "TitlesOfParts" || c.local === "HeadingPairs" ? canon(shape(c)) : textOf(c);
  const vector = kid(kid(el, NS.ext, "TitlesOfParts"), NS.vt, "vector");
  return { facts, titles: vector === undefined ? [] : elements(vector).map((v) => textOf(v)) };
}

function readNotesMaster(
  pkg: DeckPackage,
  pres: XElement,
  rels: readonly Rel[],
): DeckRead["notesMaster"] {
  const first = listed(kid(pres, P, "notesMasterIdLst"), "notesMasterId", rels)[0];
  const part = first?.rel?.part ?? null;
  const el = part === null ? undefined : pkg.xml(part)?.doc.root;
  if (part === null || el === undefined) return null;
  return {
    part,
    pieces: readShapes(el),
    style: listStyle(kid(el, P, "notesStyle")),
    clrMap: clrMapOf(kid(el, P, "clrMap")) ?? {},
    theme: readTheme(pkg, related(pkg.rels(part), "theme")?.part ?? null),
  };
}

function mainPart(pkg: DeckPackage): { part: string; el: XElement } {
  const part = related(pkg.rels(""), "officeDocument")?.part ?? null;
  if (part === null || pkg.bytes(part) === undefined)
    throw new DeckReadError("no_presentation", "no officeDocument part");
  const el = root(pkg, part);
  if (el.uri === STRICT_P) throw new DeckReadError("strict", `${part} is Strict PresentationML`);
  if (el.uri !== P || el.local !== "presentation")
    throw new DeckReadError("no_presentation", `${part}'s root is ${el.local}`);
  return { part, el };
}

function deck(pkg: DeckPackage): DeckRead {
  const { part: main, el: pres } = mainPart(pkg);
  const rels = pkg.rels(main);
  const masters: MasterRead[] = listed(kid(pres, P, "sldMasterIdLst"), "sldMasterId", rels).flatMap(
    ({ rel }) =>
      rel?.part === null || rel === undefined || pkg.bytes(rel.part) === undefined
        ? []
        : [readMaster(pkg, rel.part)],
  );
  const masterOf = new Map(masters.flatMap((m) => m.layouts.map((l) => [l.part, m.part] as const)));
  const slides = listed(kid(pres, P, "sldIdLst"), "sldId", rels).map(({ id, rel }) => {
    if (rel?.part === null || rel === undefined || pkg.bytes(rel.part) === undefined)
      throw new DeckReadError("missing_part", `slide ${id} has no part`);
    return readSlide(pkg, id, rel.part, masterOf);
  });
  const sz = kid(pres, P, "sldSz");
  const styles = related(rels, "tableStyles")?.part ?? null;
  return {
    size: { cx: int(at(sz, "cx")) ?? 0, cy: int(at(sz, "cy")) ?? 0, type: at(sz, "type") ?? null },
    slides,
    masters,
    sections: sections(pres),
    customShows: customShows(pres, rels, new Map(slides.map((s) => [s.part, s.id]))),
    defaultTextStyle: listStyle(kid(pres, P, "defaultTextStyle")),
    notesMaster: readNotesMaster(pkg, pres, rels),
    tableStyles: readTableStyles(styles === null ? undefined : pkg.xml(styles)?.doc.root),
    parts: readParts(pkg),
    charts: chartsOf(pkg, slides),
    app: readApp(pkg, related(pkg.rels(""), "extended-properties")?.part ?? null),
    main,
  };
}

/** Every chart part the slides relate to, read; one that does not parse is left out, as a kept part it stays. */
function chartsOf(pkg: DeckPackage, slides: readonly SlideRead[]): Map<string, ChartRead> {
  const out = new Map<string, ChartRead>();
  for (const s of slides)
    for (const r of s.rels) {
      if (r.type !== "chart" || r.part === null || out.has(r.part)) continue;
      try {
        const x = pkg.xml(r.part);
        if (x !== undefined) out.set(r.part, readChartPart(x.doc.root));
      } catch {
        continue;
      }
    }
  return out;
}

/** Reads a deck, or refuses it with the reason. Never throws for the file's sake. */
export async function readDeck(data: Uint8Array): Promise<DeckReadResult> {
  try {
    const { pkg, trailing } = await openDeck(data);
    return { kind: "read", deck: deck(pkg), trailing };
  } catch (error) {
    const e = asDeckError(error);
    if (e instanceof DeckReadError) return { kind: "refused", reason: e.reason, detail: e.message };
    throw e;
  }
}
