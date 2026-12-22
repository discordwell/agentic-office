// The deck header: size; one theme per master in use with its heading and body faces as they are drawn here and its
// colour slots; the layouts in use with their placeholders; sections; the classes, each with where its look comes from
// and how far it reaches; the place habits; what is kept as is; hidden facts; the flags; the layouts' footer words; and
// the title slides, with what a slide added later gets of the deck's footer and slide number.
import type {
  DeckHeader,
  FontMetricsSource,
  FontShown,
  HiddenFactView,
  PlaceholderName,
} from "@agentic-office/contracts";
import type { ThemeSlot } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import type {
  DeckModel,
  MasterModel,
  PieceModel,
  PlaceholderModel,
  SlideModel,
  ThemeModel,
} from "../pml/index.ts";
import type { ClassInfo, ClassSet } from "./classes.ts";
import { USES as STARTER_USES } from "../starters/pptx-layouts.ts";
import { lookOf } from "../starters/look.ts";
import { isStarter } from "../starters/pptx-themes.ts";
import { footersOn, isTitleLayout } from "./footers-on.ts";
import { faceShown } from "./geometry.ts";
import { plainText } from "./text.ts";
import { hasText } from "./members.ts";
import type { PlaceSet } from "./places.ts";
import type { ShapeClass } from "./shapes.ts";
import type { DeckViewContext } from "./state.ts";

const SLOTS: readonly ThemeSlot[] = [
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
];
const UNFILLED: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum", "hdr", "sldImg"]);
/** A slide's own date, footer and number: a new slide takes each its layout places. */
const FOOTERS: ReadonlySet<string> = new Set(["dt", "ftr", "sldNum"]);
const ROLE_ORDER = [
  "title",
  "cover.title",
  "subtitle",
  "body",
  "text",
  "table.header",
  "table.body",
];

export function inchesText(cx: number, cy: number): string {
  const w = (cx / 914_400).toFixed(2);
  const h = (cy / 914_400).toFixed(2);
  const ratio =
    Math.abs(cx / cy - 16 / 9) < 0.01
      ? " (16:9)"
      : Math.abs(cx / cy - 4 / 3) < 0.01
        ? " (4:3)"
        : "";
  return `${w} × ${h} in${ratio}`;
}

function fontShown(name: string, fonts: FontMetricsSource): FontShown {
  const a = fonts.face(name, false, false, null);
  return faceShown({ name, drawnWith: a.drawnWith, status: a.status });
}

/** "slide 5", "slides 3 and 5", "slides 2, 4 and 6". */
export function slidesWords(numbers: readonly number[]): string {
  if (numbers.length === 1) return `slide ${numbers[0] ?? ""}`;
  const head = numbers.slice(0, -1).join(", ");
  return `slides ${head} and ${numbers.at(-1) ?? ""}`;
}

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;

function sourceOf(c: ClassInfo): string {
  const habits = Object.values(c.source).filter((s) => s === "habit").length;
  if (habits > 0) return `a habit of ${plural(c.slides, "slide")}`;
  return c.layout === null ? "declared by the master" : `declared by "${c.layout.name}"`;
}

/** The classes the header prints: those with a look, notes left out, titles first. */
function shownClasses(set: ClassSet, shapes: readonly ShapeClass[]): DeckHeader["classes"] {
  const list = set.classes
    .filter((c) => c.role !== "notes" && Object.keys(c.look).length > 0)
    .sort(
      (a, b) =>
        ROLE_ORDER.indexOf(a.role) - ROLE_ORDER.indexOf(b.role) ||
        a.level - b.level ||
        set.masters.indexOf(a.masterModel) - set.masters.indexOf(b.masterModel) ||
        (a.layout === null ? 0 : 1) - (b.layout === null ? 0 : 1),
    );
  const rows = list.map((c) => ({
    id: c.id,
    label: c.label,
    source: sourceOf(c),
    slides: c.slides,
    layout: c.layout !== null,
  }));
  return [
    ...rows.map((r, i) => {
      const together = rows[i - 1]?.source === r.source || rows[i + 1]?.source === r.source;
      const reach = r.layout
        ? ""
        : together
          ? r.slides === 1
            ? "on 1"
            : `on ${r.slides} slides`
          : plural(r.slides, "slide");
      return { id: r.id, label: r.label, source: r.source, reach };
    }),
    ...shapes.map((s) => ({
      id: s.id,
      label: s.label,
      source: `a shape on ${slidesWords(s.slides.map((i) => i + 1))}`,
      reach: "",
    })),
  ];
}

/** What LibreOffice writes in a footer placeholder that holds no words: its own prompts. */
const PROMPTS: ReadonlySet<string> = new Set(["<footer>", "Footer"]);

/** The words the layouts' footer placeholders hold, else the masters', which a slide made from them shows. */
function layoutFooter(masters: readonly MasterModel[]): { footer?: string } {
  for (const x of [...masters.flatMap((m) => m.layouts), ...masters]) {
    const ph = x.placeholders.find((p) => p.type === "ftr");
    const words = (ph?.text?.paragraphs ?? []).map(plainText).join(" ").trim();
    if (words !== "" && !PROMPTS.has(words)) return { footer: words };
  }
  return {};
}

function footOf(deck: DeckModel, masters: readonly MasterModel[]): Pick<DeckHeader, "foot"> {
  const title = new Set(masters.flatMap((m) => m.layouts.filter(isTitleLayout).map((l) => l.part)));
  const titles = deck.slides.flatMap((s, i) => (title.has(s.layout) ? [i + 1] : []));
  const on = masters.map((m) => footersOn(deck, m));
  const next = [
    ...(on.some((h) => h?.ftr === true) ? (["footer"] as const) : []),
    ...(on.some((h) => h?.sldNum === true) ? (["slide number"] as const) : []),
  ];
  return titles.length + next.length === 0 ? {} : { foot: { titles, next } };
}

function layoutsOf(deck: DeckModel, masters: readonly MasterModel[], all: boolean) {
  const used = new Map<string, number>();
  for (const s of deck.slides) used.set(s.layout, (used.get(s.layout) ?? 0) + 1);
  const layouts = masters.flatMap((m) =>
    m.layouts.map((l) => ({ ...l, starter: isStarter(m), hf: isTitleLayout(l) ? null : footersOn(deck, m) })),
  );
  const names = (ps: readonly PlaceholderModel[]): PlaceholderName[] =>
    ps.filter((p) => !UNFILLED.has(p.type)).map((p) => p.name);
  const list = layouts
    .filter((l) => all || used.has(l.part))
    .map((l) => {
      const use = l.starter ? STARTER_USES[l.name] : undefined;
      const footers = l.placeholders.filter((p) => FOOTERS.has(p.type)).map((p) => p.name);
      // With no slide of the layout to copy, a new slide gets the footer and number its master turns on.
      const comes = l.placeholders
        .filter((p) => (p.type === "ftr" && l.hf?.ftr) || (p.type === "sldNum" && l.hf?.sldNum))
        .map((p) => p.name);
      return {
        name: l.name,
        placeholders: names(l.placeholders),
        slides: used.get(l.part) ?? 0,
        ...(use === undefined ? {} : { use }),
        ...(footers.length === 0 ? {} : { footers }),
        ...(comes.length === 0 ? {} : { comes }),
      };
    });
  return { layouts: list, otherLayouts: all ? 0 : layouts.length - list.length };
}

function sectionsOf(deck: DeckModel): DeckHeader["sections"] {
  const number = new Map(deck.slides.map((s, i) => [s.key, i + 1] as const));
  return deck.sections.flatMap((sec) => {
    const ns = sec.slides.flatMap((k) => {
      const n = number.get(k);
      return n === undefined ? [] : [n];
    });
    return [
      ns.length === 0
        ? { name: sec.name, from: null, to: null }
        : { name: sec.name, from: Math.min(...ns), to: Math.max(...ns) },
    ];
  });
}

const KEPT_KINDS: readonly (readonly [string, string, string])[] = [
  ["chart", "chart", "charts"],
  ["smartart", "SmartArt diagram", "SmartArt diagrams"],
  ["media", "video or sound", "videos or sounds"],
  ["ole", "embedded object", "embedded objects"],
  ["ink", "ink drawing", "ink drawings"],
];

function keptOf(deck: DeckModel, read: (p: PieceModel) => boolean): string[] {
  const where = (pred: (s: SlideModel) => boolean): number[] =>
    deck.slides.flatMap((s, i) => (pred(s) ? [i + 1] : []));
  const count = (s: SlideModel, kind: string): number => {
    const walk = (ps: SlideModel["pieces"]): number =>
      ps.reduce(
        (n, p) =>
          n + (p.kind === kind && (kind !== "chart" || !read(p)) ? 1 : 0) + walk(p.children),
        0,
      );
    return walk(s.pieces);
  };
  const out: string[] = [];
  for (const [kind, one, many] of KEPT_KINDS) {
    const n = deck.slides.reduce((t, s) => t + count(s, kind), 0);
    if (n > 0)
      out.push(`${n} ${n === 1 ? one : many} (${slidesWords(where((s) => count(s, kind) > 0))})`);
  }
  const builds = where((s) => (s.timing?.builds ?? []).some((b) => b.build === "p"));
  if (builds.length > 0)
    out.push(
      builds.length === 1
        ? `a build on ${slidesWords(builds)} that shows bullets one at a time`
        : `builds on ${slidesWords(builds)} that show bullets one at a time`,
    );
  const moving = where(
    (s) => (s.timing?.effects.length ?? 0) > 0 && !builds.includes(deck.slides.indexOf(s) + 1),
  );
  if (moving.length > 0) out.push(`animations on ${slidesWords(moving)}`);
  const kinds = new Set(
    deck.slides.flatMap((s) => (s.transition === null ? [] : [s.transition.kind])),
  );
  const moved = where((s) => s.transition !== null);
  if (moved.length > 0)
    out.push(
      moved.length === 1 && kinds.size === 1
        ? `a ${[...kinds][0] ?? ""} transition on ${slidesWords(moved)}`
        : `transitions on ${slidesWords(moved)}`,
    );
  if (deck.macros) out.push("macros, kept as bytes and never run");
  if (deck.embeddedFonts.length > 0) out.push(plural(deck.embeddedFonts.length, "embedded font"));
  return out;
}

function hiddenOf(deck: DeckModel, bound: BoundDeck): HiddenFactView[] {
  const number = new Map(deck.slides.map((s, i) => [s.key, i + 1] as const));
  return deck.hidden.map((h): HiddenFactView => {
    if (h.kind === "macros") return { kind: h.kind, slide: null, anchor: null, detail: h.part };
    if (h.kind === "external_link")
      return { kind: h.kind, slide: null, anchor: null, detail: h.target };
    const slide = number.get(h.slide) ?? null;
    if (h.kind === "hidden_slide")
      return { kind: h.kind, slide, anchor: bound.anchorOf(h.slide, "slide", []), detail: null };
    const anchor = bound.anchorOf(h.slide, h.piece.length > 1 ? "member" : "piece", h.piece);
    return { kind: h.kind, slide, anchor, detail: h.kind === "invisible_text" ? h.why : null };
  });
}

export interface HeaderInput {
  readonly deck: DeckModel;
  readonly bound: BoundDeck;
  readonly classes: ClassSet | null;
  readonly shapes: readonly ShapeClass[];
  readonly places: PlaceSet | null;
  readonly flagged: DeckHeader["flagged"];
  readonly allLayouts: boolean;
  /** Whether the tools read and change a chart; one they do not is kept as is. */
  readonly read: (p: PieceModel) => boolean;
  readonly properties: DeckHeader["properties"];
}

/** The theme's faces for East Asian letters, where it names one. */
function eastAsianOf({ fonts }: ThemeModel): Pick<DeckHeader["themes"][number], "eastAsia"> {
  const [heading, body] = [fonts.major.ea, fonts.minor.ea];
  if (heading === null && body === null) return {};
  return { eastAsia: { ...(heading === null ? {} : { heading }), ...(body === null ? {} : { body }) } };
}

export function deckHeader(h: HeaderInput, ctx: DeckViewContext): DeckHeader {
  const { deck } = h;
  // A deck with no slide yet can take one of any master.
  const masters = deck.masters.filter(
    (m) => deck.slides.length === 0 || deck.slides.some((s) => s.master === m.part),
  );
  const themes = masters.map((m) => ({
    master: m.label,
    name: m.theme.name,
    heading: fontShown(m.theme.fonts.major.latin ?? "", ctx.fonts),
    body: fontShown(m.theme.fonts.minor.latin ?? "", ctx.fonts),
    ...eastAsianOf(m.theme),
    colors: SLOTS.map((slot) => ({ slot, rgb: m.theme.colors[slot] })),
    slides: deck.slides.filter((s) => s.master === m.part).length,
  }));
  const look = deck.masters.length === 1 && deck.masters[0] !== undefined ? lookOf(deck.masters[0]) : null;
  return {
    doc: ctx.doc,
    file: ctx.file,
    draft: ctx.draft,
    size: inchesText(deck.size.cx, deck.size.cy),
    themes,
    ...layoutsOf(deck, masters, h.allLayouts),
    sections: sectionsOf(deck),
    classes: h.classes === null ? [] : shownClasses(h.classes, h.shapes),
    places:
      h.places === null
        ? []
        : h.places.places
            .filter((p) => p.source === "habit")
            .map((p) => ({
              master: p.master,
              layout: p.layout,
              placeholder: p.placeholder,
              box: p.box,
              source: p.source,
              slides: p.slides,
            })),
    flagged: h.flagged,
    kept: keptOf(deck, h.read),
    hidden: hiddenOf(deck, h.bound),
    notes: deck.slides.filter((s) => s.notes?.body?.paragraphs.some(hasText) === true).length,
    changedSinceBase: ctx.changedSinceBase,
    attachments: ctx.attachments,
    properties: h.properties,
    ...(look === null ? {} : { look }),
    ...layoutFooter(masters),
    ...footOf(deck, masters),
  };
}
