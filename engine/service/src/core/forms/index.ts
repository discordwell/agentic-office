// The forms a deck's slides draw by hand, made into layouts of a new deck in its look (starters/deck-like.ts): each a
// layout under its slide's master, and that master's theme in the colours and faces the slides show. Where most slides
// draw their own look, the layouts none of them shows go, since a slide on one would not look like the deck.
import type { PartName, ThemeSlot } from "@agentic-office/types";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { dropUnnamed } from "../deck-write/unnamed-rels.ts";
import { switched } from "../deck-ops/slides/footer-places.ts";
import { nextPartName, relationshipsOf } from "../opc/index.ts";
import { layoutOf, type ColorMap, type DeckModel, type MasterModel, type SlideModel } from "../pml/index.ts";
import { A, attr, descendants, kid, kids, P, relId } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import type { XmlSplice } from "../xml/patch.ts";
import { loneColours, type LoneColour } from "../pieces/lone-colours.ts";
import { namedApart } from "./apart.ts";
import { facesOf, paletteOf, type Colours, type Palette } from "./colours.ts";
import { formsOf, type Form } from "./forms.ts";
import { plainPart, writeLayout } from "./layout.ts";
import { listStyle } from "./look.ts";
import { readSlides, type Read } from "./read.ts";
import type { Seen } from "./seen.ts";
import { likeSource } from "./source.ts";

export type { Form } from "./forms.ts";
export type { Read } from "./read.ts";
export type { Seen } from "./seen.ts";
export type { Units } from "./units.ts";
export { readLike, type CardSlide, type LikeDeck } from "./source.ts";

export interface FormsMade {
  readonly forms: readonly Form[];
  /** Those made into layouts, by their names. */
  readonly made: ReadonlySet<string>;
  /** The masters whose switches of the footer and number are set by their forms. */
  readonly footed: ReadonlySet<PartName>;
  /** The words most of its slides have at their foot; "" for none. */
  readonly foot: string;
  /** The small pictures that stand on its first or last slide alone, a logo perhaps, which no form has. */
  readonly small: readonly Seen[];
  /** The colours that stood alone on a slide a form is made of, each with that form's name; the form has another there. */
  readonly lone: readonly (LoneColour & { readonly form: string })[];
  /** The old deck cut to what no layout holds, for the new one's cards, tables and charts (source.ts); null for none. */
  readonly source: Uint8Array | null;
}

const wordsOf = (r: Read): Seen[] => [r.subtitle, ...r.texts, ...(r.units?.units.flat() ?? [])].filter((s): s is Seen => s !== null && s.look !== null);

/** The list style of the text the deck's slides say most in. */
function usualList(plan: PartPlan, deck: DeckModel, reads: readonly Read[]): string {
  const texts = reads.flatMap((r) => [...r.texts, ...(r.units?.units.flat() ?? [])]).filter((s) => s.look !== null && (s.look?.sizePt ?? 0) >= 12);
  const most = texts.sort((a, b) => (b.look?.words.length ?? 0) - (a.look?.words.length ?? 0))[0];
  return most === undefined ? "<a:lstStyle/>" : listStyle(deck, plan.tokens(most.slide.part), most, "a:", 3);
}

function footOf(reads: readonly Read[]): string {
  const said = new Map<string, number>();
  for (const r of reads) {
    const words = r.foot.ftr?.look?.words ?? "";
    if (words !== "") said.set(words, (said.get(words) ?? 0) + 1);
  }
  return [...said].sort((a, b) => b[1] - a[1])[0]?.[0] ?? "";
}

const smallOf = (reads: readonly Read[]): Seen[] =>
  [...new Set([reads[0], reads.at(-1)])].flatMap((r) => (r?.left ?? []).filter((s) => s.piece.picture !== null));

/** The markup of the charts on the slides. */
const chartsOf = (plan: PartPlan, reads: readonly Read[]): string[] =>
  reads.flatMap((r) => r.charts).flatMap((s) => {
    const part = s.piece.kept?.parts[0];
    return part === undefined ? [] : [plan.tokens(part).source];
  });

/** The theme's own markup with these colours and faces in it. */
function themed(plan: PartPlan, m: MasterModel, colours: Colours, faces: { readonly major?: string; readonly minor?: string }): void {
  const part = m.theme.part;
  if (part === null) return;
  const t = plan.tokens(part);
  const scheme = descendants(t, t.root, "clrScheme", A)[0];
  for (const [slot, rgb] of Object.entries(colours) as [ThemeSlot, string][]) {
    const el = scheme === undefined ? undefined : kid(t, scheme, slot, A);
    if (el === undefined) continue;
    const { from, to } = elementRange(t, el);
    const [open = "", close = ""] = [/^<[^>]*>/u.exec(t.source.slice(from, to))?.[0], /<\/[^>]*>$/u.exec(t.source.slice(from, to))?.[0]];
    const p = open.slice(1).includes(":") ? `${open.slice(1, open.indexOf(":"))}:` : "";
    plan.splice(part, { from, to, text: `${open}<${p}srgbClr val="${rgb}"/>${close}` });
  }
  for (const which of ["major", "minor"] as const) {
    const face = faces[which];
    const font = descendants(t, t.root, `${which}Font`, A)[0];
    const latin = font === undefined ? undefined : kid(t, font, "latin", A);
    if (face === undefined || latin === undefined) continue;
    const { from, to } = elementRange(t, latin);
    const text = t.source.slice(from, to).replace(/\stypeface="[^"]*"/u, ` typeface="${escapeAttribute(face)}"`).replace(/\spanose="[^"]*"/u, "");
    plan.splice(part, { from, to, text });
  }
}

/** A dark deck's colour map: its text is the theme's light colour and its ground the dark one, as in a dark template. */
const DARK: ColorMap = { bg1: "dk1", tx1: "lt1", bg2: "dk2", tx2: "lt2", accent1: "accent1", accent2: "accent2", accent3: "accent3", accent4: "accent4", accent5: "accent5", accent6: "accent6", hlink: "hlink", folHlink: "folHlink" };

function darkened(plan: PartPlan, m: MasterModel): void {
  const t = plan.tokens(m.part);
  const el = kid(t, t.root, "clrMap", P);
  if (el === undefined) return;
  const attrs = Object.entries(DARK).map(([k, v]) => ` ${k}="${v}"`).join("");
  plan.splice(m.part, { ...elementRange(t, el), text: `<p:clrMap${attrs}/>` });
}

/** Markup with each colour and face the theme now names said by its name, so a change of the theme changes it. */
export function byTheme(m: MasterModel, map: ColorMap, colours: Colours, faces: { readonly major?: string; readonly minor?: string }): (xml: string) => string {
  const names = new Map<string, string>();
  for (const [slot, rgb] of Object.entries(colours) as [ThemeSlot, string][]) {
    const name = /^(?:dk|lt)/u.test(slot) ? Object.entries(map).find(([, to]) => to === slot)?.[0] : slot;
    if (name !== undefined && !names.has(rgb)) names.set(rgb, name);
  }
  const major = faces.major ?? m.theme.fonts.major.latin;
  const minor = faces.minor ?? m.theme.fonts.minor.latin;
  const said = new Map<string, string>([[major ?? "", "+mj-lt"], [minor ?? "", "+mn-lt"]]);
  return (xml) =>
    xml
      .replace(/<a:srgbClr val="([0-9A-Fa-f]{6})"(?:\/>|>([\s\S]*?)<\/a:srgbClr>)/gu, (whole, rgb: string, mods: string | undefined) => {
        const name = names.get(rgb.toUpperCase());
        return name === undefined ? whole : mods === undefined ? `<a:schemeClr val="${name}"/>` : `<a:schemeClr val="${name}">${mods}</a:schemeClr>`;
      })
      .replace(/(<a:latin\b[^>]*?\stypeface=")([^"]*)"/gu, (whole, head: string, face: string) => {
        const name = face === "" ? undefined : said.get(face);
        return name === undefined ? whole : `${head}${name}"`;
      });
}

/** Markup with a deck's own colour in place of each that stands alone in it. */
function inOwn(lone: readonly LoneColour[]): (xml: string) => string {
  const instead = new Map(lone.map((c) => [c.rgb, c.instead]));
  return lone.length === 0
    ? (xml) => xml
    : (xml) => xml.replace(/(<a:srgbClr val=")([0-9A-Fa-f]{6})"/gu, (_, head: string, rgb: string) => `${head}${instead.get(rgb.toUpperCase()) ?? rgb}"`);
}

/** The largest id a master or a layout has in the deck; theirs are of one count. */
function topId(plan: PartPlan, deck: DeckModel): number {
  const texts = [deck.part, ...deck.masters.map((m) => m.part)].map((p) => plan.tokens(p).source);
  const ids = texts.flatMap((s) => [...s.matchAll(/<p:sld(?:Master|Layout)Id\b[^>]*?\sid="(\d+)"/gu)].map((x) => Number(x[1])));
  return Math.max(2_147_483_648, ...ids);
}

interface Listed {
  readonly part: PartName;
  readonly name: string;
}

/** The master's list of layouts: the ones made after those that stay, in the order of the forms. */
function list(plan: PartPlan, m: MasterModel, made: readonly Listed[], stay: (part: PartName) => boolean, id: () => number): void {
  const t = plan.tokens(m.part);
  const el = kid(t, t.root, "sldLayoutIdLst", P);
  if (el === undefined || made.length === 0) return;
  const rels = relationshipsOf(plan.doc, m.part);
  const gone = kids(t, el, "sldLayoutId", P).filter((e) => {
    const part = rels.find((r) => r.id === relId(t, e))?.part ?? null;
    return part !== null && !stay(part);
  });
  const splices: XmlSplice[] = gone.map((e) => ({ ...elementRange(t, e), text: "" }));
  const { to } = elementRange(t, el);
  const at = to - "</p:sldLayoutIdLst>".length;
  const entries = made.map((l) => `<p:sldLayoutId id="${id()}" r:id="${plan.relate(m.part, relType("slideLayout"), { part: l.part })}"/>`);
  for (const s of splices) plan.splice(m.part, s);
  plan.splice(m.part, { from: at, to: at, text: entries.join("") });
  dropUnnamed(plan, m.part, splices);
}

/** The switches of the master that turn on what most forms show at the foot. */
function feet(plan: PartPlan, m: MasterModel, forms: readonly Form[]): void {
  const inner = forms.filter((f) => !/^(?:Title slide|Divider|Closing|Statement)/u.test(f.name));
  const most = (type: "ftr" | "sldNum"): boolean => inner.filter((f) => f.read.foot[type] !== undefined).length * 2 > inner.length;
  for (const s of switched(plan.tokens(m.part), null, { ftr: most("ftr"), sldNum: most("sldNum") })) plan.splice(m.part, s);
}

/** A name that none of these layouts has, with a number where one does. */
function apartFrom(name: string, own: readonly (string | null)[]): string {
  const has = new Set(own.map((n) => (n ?? "").toLowerCase()));
  let [now, n] = [name, 2];
  while (has.has(now.toLowerCase())) now = `${name} ${n++}`;
  return now;
}

/** Makes the deck's forms layouts of the package `plan` is of, and says which. `all`: its own layouts stay, whether a slide shows them or not. */
export function makeForms(plan: PartPlan, deck: DeckModel, all = false): FormsMade {
  const source = (s: SlideModel): string => plan.tokens(s.part).source;
  const reads = readSlides(deck, source);
  const forms = formsOf(deck, reads, (r) => source(r.slide));
  const lone = loneColours(deck);
  const owned = inOwn(lone);
  const made = new Set<string>();
  const footed = new Set<PartName>();
  const said = new Map<PartName, (xml: string) => string>();
  const usual = usualList(plan, deck, reads);
  const taken = new Set<string>();
  let top = topId(plan, deck);
  const gone = new Set<PartName>();
  for (const m of deck.masters) {
    const mine = forms.filter((f) => f.read.slide.master === m.part);
    const drawn = mine.filter((f) => f.own === null);
    if (drawn.length === 0 || !plainPart(plan.tokens(m.part))) continue;
    const its = reads.filter((r) => r.slide.master === m.part);
    const byHand = drawn.reduce((n, f) => n + f.slides.length, 0) * 2 >= its.length;
    const { colours, dark }: Palette = byHand ? paletteOf(deck, m, source, chartsOf(plan, its), new Set(lone.map((c) => c.rgb))) : { colours: {}, dark: false };
    const map = dark ? DARK : m.clrMap;
    const faces = byHand ? facesOf(deck, m, its.flatMap((r) => r.title ?? []), its.flatMap(wordsOf)) : {};
    const inMap = (own: ColorMap): ((xml: string) => string) => {
      const named = byTheme(m, own, colours, faces);
      return (xml) => named(owned(xml));
    };
    said.set(m.part, inMap(map));
    const layouts: Listed[] = [];
    for (const form of drawn) {
      const f = all ? { ...form, name: apartFrom(form.name, m.layouts.map((l) => l.name)) } : form;
      const part = nextPartName(plan.doc, "/ppt/slideLayouts/", "slideLayout", "xml", taken);
      const inTheme = inMap(f.read.slide.clrMapOvr ?? layoutOf(deck, f.read.slide)?.clrMapOvr ?? map);
      if (!writeLayout({ plan, deck, usual, inTheme }, f, part)) continue;
      taken.add(part);
      layouts.push({ part, name: f.name });
      made.add(f.name);
    }
    if (layouts.length === 0) continue;
    const kept = new Set(mine.flatMap((f) => f.own?.part ?? []));
    if (byHand && !all) for (const l of m.layouts) if (!kept.has(l.part)) gone.add(l.part);
    list(plan, m, layouts, (part) => !gone.has(part), () => (top += 1));
    themed(plan, m, colours, faces);
    if (dark) darkened(plan, m);
    if (!byHand || m.hf !== null) continue;
    feet(plan, m, mine);
    footed.add(m.part);
  }
  namedApart(plan, deck.masters.flatMap((m) => m.layouts.filter((l) => !gone.has(l.part))), made);
  const cut = made.size === 0 && !reads.some((r) => r.units !== null) ? null : likeSource(plan.doc, deck, reads, (r) => forms.find((f) => f.slides.includes(r.index))?.name ?? "", (r) => said.get(r.slide.master) ?? ((xml) => xml));
  const alone = lone.flatMap((c) => forms.filter((f) => f.read.index === c.slide && made.has(f.name)).map((f) => ({ ...c, form: f.name })));
  return { forms, made, footed, foot: footOf(reads), small: smallOf(reads), lone: alone, source: cut };
}
