// The header every deck result prints first: the deck line, the data notice, the changes a person made since the
// base, each theme with how its faces are drawn and its colour slots, the layouts in use, sections, the classes
// and place habits in P-A, what is kept as is, hidden facts, the flags, and one line per slide. A count of ⚑ is
// the one the arm prints: with classes off, departures are not shown and not counted.
import type { CallRenderer } from "@agentic-office/tools";
import { widthsVary, type FontShown } from "../deck/fit.ts";
import type {
  DeckHeader,
  DeckProjection,
  DeckViewSwitches,
  SlideLine,
} from "../deck/projection.ts";
import { changedSinceLines } from "../view/lines.ts";
import { countFlags, slideCount } from "./flags.ts";
import { boxText, DATA_NOTICE, plural, slidesWords } from "./words.ts";

function drawn(f: FontShown): string {
  if (f.status === "substitute")
    return "drawn here with a substitute whose widths differ, so its fits are approximate";
  if (f.status === "same_widths")
    return widthsVary(f.drawnWith)
      ? `drawn here with a Caladea whose widths may differ; its fits are measured with ${f.name}'s own`
      : `drawn with ${f.drawnWith}: same widths and heights`;
  if (f.status === "embedded") return "embedded in the deck";
  return "drawn with the face itself";
}

export function deckLine(h: DeckHeader): string {
  return `DECK "${h.doc}" · draft ${h.draft} · ${plural(slideCount(h), "slide")} · ${h.size} · your edits are kept at once; the user can undo the turn`;
}

function themeLines(h: DeckHeader): string[] {
  const several = h.themes.length > 1;
  return h.themes.flatMap((t) => [
    `theme "${t.name}"${several ? ` (master "${t.master}", ${plural(t.slides, "slide")})` : ""}: heading font ${t.heading.name} (${drawn(t.heading)}) · body font ${t.body.name} (${drawn(t.body)})`,
    `colours: ${t.colors.map((c) => `${c.slot} ${c.rgb}`).join(" · ")}`,
  ]);
}

/** One line of layouts; a starter's layouts one to a line, each with what it is for. */
function layoutsLines(h: DeckHeader, r: CallRenderer): string[] {
  const items = h.layouts.map((l) => {
    const names = l.placeholders.length === 0 ? "" : ` (${l.placeholders.join(", ")})`;
    return `"${l.name}"${names} ×${l.slides}${l.use === undefined ? "" : `: ${l.use}`}`;
  });
  const more =
    h.otherLayouts === 0
      ? []
      : [`${h.otherLayouts} more: ${r.call("deck.read", { layouts: true })}`];
  const all = h.otherLayouts === 0 && h.layouts.some((l) => l.slides === 0);
  const head = all ? "layouts" : "layouts used";
  if (h.layouts.some((l) => l.use !== undefined))
    return [`${head}:`, ...[...items, ...more].map((x) => `  ${x}`)];
  return [`${head}: ${[...items, ...more].join(" · ")}`];
}

function sectionsLine(h: DeckHeader): string[] {
  if (h.sections.length === 0) return [];
  const one = (s: DeckHeader["sections"][number]): string =>
    `"${s.name}" ${s.from === null ? "⚑ no slides" : s.from === s.to ? `slide ${s.from}` : `slides ${s.from} to ${s.to}`}`;
  return [`sections: ${h.sections.map(one).join(" · ")}`];
}

/** Classes with one source share a line: id: label, ·, the source, then each reach. Lines after the first indent. */
function classLines(h: DeckHeader): string[] {
  const runs: DeckHeader["classes"][number][][] = [];
  for (const c of h.classes) {
    const last = runs.at(-1);
    if (last !== undefined && last[0]?.source === c.source) last.push(c);
    else runs.push([c]);
  }
  return runs.map((run, i) => {
    const looks = run.map((c) => `${c.id}: ${c.label}`).join(" · ");
    const reaches = run.filter((c) => c.reach !== "");
    const reach =
      reaches.length === 0
        ? ""
        : run.length === 1
          ? ` · ${reaches[0]?.reach ?? ""}`
          : ` · ${reaches.map((c) => `${c.id} ${c.reach}`).join(", ")}`;
    return `${i === 0 ? "classes: " : "         "}${looks} · ${run[0]?.source ?? ""}${reach}`;
  });
}

function placeLines(h: DeckHeader): string[] {
  if (h.places.length === 0) return [];
  const items = h.places.map(
    (p) => `${p.placeholder} of "${p.layout}" at ${boxText(p.box)} on ${plural(p.slides, "slide")}`,
  );
  return [`place habits: ${items.join(" · ")}`];
}

const HIDDEN = {
  hidden_slide: "is hidden",
  hidden_piece: "has a hidden piece",
  off_slide_text: "has text wholly off the slide",
  invisible_text: "has text a viewer cannot see",
} as const;

function hiddenLine(p: DeckProjection): string[] {
  const items = p.header.hidden.map((f) => {
    if (f.kind === "macros") return `macros in ${f.detail ?? "the deck"}, never run`;
    if (f.kind === "external_link") return `a link to ${f.detail ?? "an outside file"}`;
    const what =
      f.kind === "invisible_text"
        ? `has text ${f.detail === "under_4pt" ? "under 4 pt" : "in its own fill colour"}`
        : HIDDEN[f.kind];
    return `slide ${f.slide ?? "?"} ${what}${f.kind === "hidden_piece" && f.anchor !== null ? ` {${f.anchor}}` : ""}`;
  });
  if (p.header.notes > 0) items.push(`notes on ${plural(p.header.notes, "slide")}`);
  return items.length === 0 ? [] : [`hidden: ${items.join(" · ")}`];
}

function flaggedLine(p: DeckProjection, arm: DeckViewSwitches, r: CallRenderer): string {
  const counts = countFlags(p, arm);
  if (counts.total === 0) return "flagged: none";
  return `flagged: ${counts.total} ⚑ on ${slidesWords(counts.slides)} · ${r.call("deck.read", { flagged: true })} lists them`;
}

export function slideLineText(l: SlideLine, flags: number): string {
  const title = l.title === null ? "untitled" : `"${l.title}"`;
  return `  {${l.anchor}} ${l.number} ${l.layout} · ${title}${flags === 0 ? "" : ` · ${flags} ⚑`}`;
}

/** Every header line, through the slide lines. */
/** 'file: title "Annual report" · author "J. Lee" · language en-CA', the core properties the file sets. */
function fileLine(h: DeckHeader): string[] {
  const p = h.properties;
  if (p === null) return [];
  const parts = [
    p.title === null ? null : `title "${p.title}"`,
    p.author === null ? null : `author "${p.author}"`,
    p.language === null ? null : `language ${p.language}`,
  ].filter((x) => x !== null);
  return [`file: ${parts.join(" · ")}`];
}

export function headerLines(p: DeckProjection, arm: DeckViewSwitches, r: CallRenderer): string[] {
  const h = p.header;
  const classes = arm.view === "p_a" && arm.classes;
  const counts = countFlags(p, arm);
  return [
    deckLine(h),
    DATA_NOTICE,
    ...changedSinceLines(h.changedSinceBase),
    ...themeLines(h),
    ...layoutsLines(h, r),
    ...sectionsLine(h),
    ...(classes ? [...classLines(h), ...placeLines(h)] : []),
    ...(h.kept.length === 0 ? [] : [`kept as is: ${h.kept.join(" · ")}`]),
    ...hiddenLine(p),
    flaggedLine(p, arm, r),
    ...(h.attachments.length === 0 ? [] : [`attachments: ${h.attachments.join(", ")}`]),
    ...fileLine(h),
    ...(p.lines.length === 0 ? [] : ["slides:"]),
    ...p.lines.map((l) => slideLineText(l, counts.bySlide.get(l.number) ?? l.flags)),
  ];
}
