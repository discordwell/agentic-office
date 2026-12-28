// What the slides stand on, compared: the masters and layouts with their pieces, words and text styles, the theme's
// colours and fonts, and what the deck says of itself: the size of its slides, its sections, its title and author.
import type { PartName } from "@agentic-office/types";
import type { LayoutModel, MasterModel } from "../pml/model.ts";
import { piecesOfSheet, type SlideModel } from "../pml/index.ts";
import { coreProps } from "../pml/core-props.ts";
import { A, attr, descendants, kid, P } from "../pml/xml.ts";
import { childElements, localName, tagName } from "../xml/access.ts";
import { canon } from "./canon.ts";
import type { Ctx, PropDiff, Properties, SideCtx } from "./ctx.ts";
import { piecesIn } from "./pair-pieces.ts";
import { compareSheets, type SheetDiff } from "./pieces.ts";
import { sameBytes, type DeckSide } from "./side.ts";
import type { Seen } from "./seen.ts";

export type Ground = "master" | "layout" | "theme";
export interface GroundDiff {
  readonly kind: Ground;
  /** The layout's name, or the master's theme's. */
  readonly name: string;
  readonly part: PartName;
  readonly partB: PartName;
  readonly props: readonly PropDiff[];
  readonly sheet: SheetDiff | null;
}
export interface GroundPairs {
  readonly masters: ReadonlyMap<PartName, PartName>;
  readonly layouts: ReadonlyMap<PartName, PartName>;
}

const layoutsOf = (side: SideCtx): { readonly layout: LayoutModel; readonly master: MasterModel }[] =>
  side.s.deck.masters.flatMap((master) => master.layouts.map((layout) => ({ layout, master })));

/** A sheet in one spelling, without the ids its lists count others by. */
const saidOf = (side: SideCtx, part: PartName): string => canon(side.spelling(part), side.tokens(part).root);

/** The program a file names as its writer, whatever its version and system. */
const writerOf = ({ s }: SideCtx): string => {
  const app = s.deck.savedBy.app ?? "";
  return /PowerPoint/iu.test(app) ? "PowerPoint" : (/^[A-Za-z ]+/u.exec(app)?.[0].trim() ?? "");
};

/**
 * Whether one deck was written anew by another program: under half of its masters and layouts read as in the other, and
 * under half of the shapes on its slides go by their ids and names there, or the two files name other programs as their
 * writers. A person who gives a deck another design leaves the shapes what they are, and a program that keeps what it does
 * not know keeps all.
 */
export function isRewritten(a: SideCtx, b: SideCtx): boolean {
  // Slides that were read once for both decks are the same ones.
  const there = new Set(b.s.deck.slides);
  if (a.s.deck.slides.filter((s) => there.has(s)).length * 2 > Math.max(a.s.deck.slides.length, there.size) && writerOf(a) === writerOf(b)) return false;
  const shapes = (side: SideCtx): string[] => side.s.deck.slides.flatMap((s) => piecesIn(s.pieces).map((p) => `${p.piece.fileId} ${p.piece.name}`));
  const [ours, those] = [shapes(a), new Set(shapes(b))];
  const isKnown = ours.length > 0 && those.size > 0 && ours.filter((x) => those.has(x)).length * 2 >= Math.min(ours.length, those.size);
  if (isKnown && writerOf(a) === writerOf(b)) return false;
  const parts = (side: SideCtx): PartName[] => [...side.s.deck.masters.map((m) => m.part), ...layoutsOf(side).map((l) => l.layout.part)];
  const [xs, ys] = [parts(a), parts(b)];
  if (xs.length === 0 || ys.length === 0) return false;
  const enough = Math.min(xs.length, ys.length) / 2;
  if (xs.filter((x) => ys.some((y) => sameBytes(a.s, x, b.s, y))).length >= enough) return false;
  const said = new Set(ys.map((y) => saidOf(b, y)));
  return xs.filter((x) => said.has(saidOf(a, x))).length < enough;
}

/** Which master and layout of one deck is which of the other: the same part by its bytes, by its name, or as many. */
export function pairGrounds(ctx: Ctx): GroundPairs {
  const pair = <T extends { readonly part: PartName }>(xs: readonly T[], ys: readonly T[], same: readonly ((x: T, y: T) => boolean)[]): Map<PartName, PartName> => {
    const out = new Map<PartName, PartName>();
    const rest = new Set(ys);
    for (const is of same)
      for (const x of xs) {
        const y = out.has(x.part) ? undefined : [...rest].find((q) => is(x, q));
        if (y === undefined) continue;
        out.set(x.part, y.part);
        rest.delete(y);
      }
    return out;
  };
  const masters = pair(ctx.a.s.deck.masters, ctx.b.s.deck.masters, [
    (x, y) => x.part === y.part && sameBytes(ctx.a.s, x.part, ctx.b.s, y.part),
    (x, y) => sameBytes(ctx.a.s, x.part, ctx.b.s, y.part) && x.theme.name === y.theme.name,
    (x, y) => x.part === y.part && x.layouts.some((l) => y.layouts.some((k) => k.name === l.name)),
    (x, y) => x.theme.name === y.theme.name && x.layouts.length === y.layouts.length,
  ]);
  type Of = { readonly part: PartName; readonly layout: LayoutModel; readonly master: PartName };
  const all = (side: SideCtx): Of[] => layoutsOf(side).map(({ layout, master }) => ({ part: layout.part, layout, master: master.part }));
  const under = (x: Of, y: Of): boolean => masters.get(x.master) === y.master;
  const layouts = pair(all(ctx.a), all(ctx.b), [
    (x, y) => under(x, y) && x.part === y.part && x.layout.name === y.layout.name,
    (x, y) => under(x, y) && x.layout.name === y.layout.name && x.layout.type === y.layout.type,
    (x, y) => under(x, y) && x.part === y.part,
  ]);
  return { masters, layouts };
}

/** What each slide's layout is called in both decks: its pair, or of a deck written anew its name. */
export function layoutNames(ctx: Ctx, pairs: GroundPairs): readonly [(s: SlideModel) => string, (s: SlideModel) => string] {
  const named = (side: SideCtx): Map<PartName, string> => new Map(layoutsOf(side).map(({ layout }) => [layout.part, layout.name] as const));
  const [xs, ys] = [named(ctx.a), named(ctx.b)];
  if (ctx.rewritten) return [(s) => xs.get(s.layout) ?? "", (s) => ys.get(s.layout) ?? ""];
  const back = new Map([...pairs.layouts].map(([x, y]) => [y, x] as const));
  return [(s) => `${xs.get(s.layout) ?? ""}\u0000${s.layout}`, (s) => `${ys.get(s.layout) ?? ""}\u0000${back.get(s.layout) ?? `new ${s.layout}`}`];
}

/** What a master or a layout states beside its pieces: its text styles, its background, its colours' map. */
function sheetProperties(side: SideCtx, part: PartName): Properties {
  const s = side.spelling(part);
  const { t } = s;
  const stated = new Map<string, string>();
  const cSld = kid(t, t.root, "cSld", P);
  const [name, bg] = cSld === undefined ? [undefined, undefined] : [attr(t, cSld, "name"), kid(t, cSld, "bg", P)];
  if (name !== undefined) stated.set("name", name);
  if (bg !== undefined) stated.set("background", canon(s, bg));
  const show = attr(t, t.root, "showMasterSp");
  if (show === "0" || show === "false") stated.set("masterPieces", "hidden");
  for (const c of childElements(t, t.root)) {
    const kind = localName(tagName(t, c));
    if (["cSld", "sldLayoutIdLst", "extLst", "transition", "timing"].includes(kind)) continue;
    if (kind !== "txStyles") stated.set(kind, canon(s, c));
    else for (const style of childElements(t, c)) stated.set(localName(tagName(t, style)), canon(s, style));
  }
  return { stated, seen: new Map() };
}

function themeProperties(side: SideCtx, part: PartName | null, master: MasterModel): Properties {
  const { colors, fonts } = master.theme;
  const face = (f: typeof fonts.major): string => [f.latin, f.ea, f.cs].map((x) => x ?? "").join(" ").trim();
  const stated = new Map<string, string>([...Object.entries(colors), ["headingFont", face(fonts.major)], ["bodyFont", face(fonts.minor)], ["name", master.theme.name]]);
  const t = part === null ? null : side.tokens(part);
  const format = t === null ? undefined : descendants(t, t.root, "fmtScheme", A)[0];
  if (part !== null && format !== undefined) stated.set("formats", canon(side.spelling(part), format));
  return { stated, seen: new Map(Object.entries(colors).map(([k, rgb]): [string, Seen] => [k, { rgb, cover: 1 }])) };
}

const isDiff = (d: GroundDiff): boolean => d.props.length > 0 || (d.sheet !== null && d.sheet.pieces.length + d.sheet.gone.length + d.sheet.added.length > 0);

/** The masters, layouts and themes that differ. Of a deck written anew none is compared: it writes them its own way. */
export function compareGrounds(ctx: Ctx, pairs: GroundPairs): GroundDiff[] {
  if (ctx.rewritten) return [];
  const sheet = (kind: Ground, name: string, part: PartName, partB: PartName): GroundDiff[] => {
    if (sameBytes(ctx.a.s, part, ctx.b.s, partB)) return [];
    const at = (side: SideCtx, p: PartName) => ({ side, part: p, slide: null, pieces: piecesOfSheet(side.s.doc, p, side.s.deck.masters.find((x) => x.layouts.some((l) => l.part === p))) });
    const props = ctx.differing(kind, sheetProperties(ctx.a, part), sheetProperties(ctx.b, partB));
    return [{ kind, name, part, partB, props, sheet: compareSheets(ctx, at(ctx.a, part), at(ctx.b, partB)) }];
  };
  const masters = ctx.a.s.deck.masters.flatMap((x): GroundDiff[] => {
    const y = ctx.b.s.deck.masters.find((m) => m.part === pairs.masters.get(x.part));
    if (y === undefined) return [];
    const [p, q] = [x.theme.part, y.theme.part];
    const theme = p !== null && q !== null && !sameBytes(ctx.a.s, p, ctx.b.s, q) ? ctx.differing("theme", themeProperties(ctx.a, p, x), themeProperties(ctx.b, q, y)) : [];
    return [
      ...(p === null || q === null || theme.length === 0 ? [] : [{ kind: "theme" as const, name: x.label, part: p, partB: q, props: theme, sheet: null }]),
      ...sheet("master", x.label, x.part, y.part),
    ];
  });
  const layouts = layoutsOf(ctx.a).flatMap(({ layout }): GroundDiff[] => {
    const to = pairs.layouts.get(layout.part);
    return to === undefined ? [] : sheet("layout", layout.name, layout.part, to);
  });
  return [...masters, ...layouts].filter(isDiff);
}

/** What a deck says of itself under one of the keys of its properties, in words. */
export const deckSaid = (s: DeckSide, key: string): string | null =>
  key === "deck sections" ? s.deck.sections.map((x) => x.name).join(", ") || null : key === "deck size" ? `${(s.deck.size.cx / 914_400).toFixed(2)} × ${(s.deck.size.cy / 914_400).toFixed(2)} in` : (Object.entries(coreProps(s.doc) ?? {}).find(([k]) => `deck ${k}` === key)?.[1] ?? null);

/**
 * The size of the slides, the sections with the slides in them, and what the file says of itself. `apart`: the slides
 * that came, went or moved, by their places: which section they stand in is part of that.
 */
export function deckProperties(side: SideCtx, apart: ReadonlySet<number>): Properties {
  const { deck, doc } = side.s;
  const name = (key: SlideModel["key"]): string[] => {
    const at = deck.slides.findIndex((s) => s.key === key);
    return at < 0 || apart.has(at) ? [] : [side.slideName.get(deck.slides[at]?.part ?? ("" as PartName)) ?? ""];
  };
  const stated = new Map<string, string>([["size", `${deck.size.cx} ${deck.size.cy}`]]);
  // A section comes and goes with the slides in it, when none that both decks have is in it.
  const sections = deck.sections.map((s) => ({ name: s.name, slides: s.slides.flatMap(name) })).filter((s) => s.slides.length > 0);
  if (sections.length > 0) stated.set("sections", sections.map((s) => `${s.name}: ${s.slides.join(" ")}`).join("\n"));
  const props = coreProps(doc);
  for (const [k, v] of Object.entries(props ?? {})) if (v !== null) stated.set(k, v);
  return { stated, seen: new Map() };
}
