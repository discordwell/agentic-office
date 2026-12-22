// What a deck receipt says of a bullet move, a slide copy, a slide added and a match beyond its facts: where the
// bullets went with their sub-points and the class they took; what the copy is, what changed on it, its new anchors,
// what came with it and the departures it carried; what an added slide holds; and each departure a match fixed, what it
// left, and the slide's fit. Read off the drafts before and after as a read shows them.
import type {
  DeckDeparture,
  FitFact,
  ParagraphView,
  PieceView,
} from "@agentic-office/contracts";
import { flagText } from "@agentic-office/contracts/deck-view";
import type { AnchorId, DeckOp } from "@agentic-office/types";
import type { Shown } from "./views.ts";

type Move = Extract<DeckOp, { op: "move_bullets" }>;
type Duplicate = Extract<DeckOp, { op: "duplicate_slide" }>;
type Add = Extract<DeckOp, { op: "add_slide" }>;
type Words = readonly {
  readonly anchor: AnchorId;
  readonly before: string;
  readonly after: string;
}[];

const IN = 914_400;
const inch = (e: number): string => (e / IN).toFixed(2);
const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;
const and = (xs: readonly string[]): string =>
  xs.length <= 1 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1)}`;

/** The paragraphs a move takes: a box's every one, or a bullet with its sub-points unless it goes alone. */
export function movedOf(op: Move, before: Shown): AnchorId[] {
  const out: AnchorId[] = [];
  for (const item of op.items) {
    const u = before.unit(item.anchor);
    const paras = u?.piece?.units.flatMap((x) => x.paragraphs) ?? [];
    if (u?.piece?.anchor === item.anchor || u?.paragraph === null) {
      for (const p of paras) if (p.anchor !== null && p.text !== "") out.push(p.anchor);
      continue;
    }
    const at = paras.findIndex((p) => p.anchor === item.anchor);
    const lead = paras[at];
    if (lead === undefined) continue;
    out.push(item.anchor);
    if (op.alone === true) continue;
    for (const p of paras.slice(at + 1)) {
      if (p.level <= lead.level) break;
      if (p.anchor !== null) out.push(p.anchor);
    }
  }
  return [...new Set(out)];
}

export function moveLines(
  op: Move,
  moved: readonly AnchorId[],
  before: Shown,
  after: Shown,
  klass: (a: AnchorId) => string | null,
): string[] {
  const first = moved[0];
  const src = first === undefined ? null : before.unit(first);
  const dst = after.unit(op.to);
  if (src === null || dst === null) return [];
  const shown = moved.map((a) => after.unit(a)?.paragraph ?? null);
  const top = Math.min(...shown.map((p) => p?.level ?? 1));
  const groups: { head: string; subs: string[] }[] = [];
  moved.forEach((a, i) => {
    const p = shown[i];
    if (p === null || p === undefined) return;
    const words = `{${a}} ${p.bullet === null ? "" : `${p.bullet} `}${p.text}`;
    const last = groups.at(-1);
    if (p.level > top && last !== undefined) last.subs.push(groups.length === 1 ? words : `{${a}}`);
    else groups.push({ head: groups.length === 0 ? words : `{${a}}`, subs: [] });
  });
  const parts = groups.map((g) =>
    g.subs.length === 0 ? g.head : `${g.head} (with ${g.subs.join(", ")})`,
  );
  const box = (u: NonNullable<typeof src>): string =>
    `slide ${u.slide.number} {${u.piece?.anchor ?? u.slide.anchor}}`;
  const where = op.where === "into" ? "at its end" : `${op.where} {${op.to}}`;
  const classes = [...new Set(moved.map(klass).filter((k): k is string => k !== null))];
  return [
    `moved from ${box(src)} to ${box(dst)}, ${where}: ${parts.join(", ")}`,
    ...(classes.length === 0 ? [] : [`  they take class ${and(classes)} of the box they joined`]),
  ];
}

function departureWords(d: DeckDeparture, label: string): string {
  if (d.kind === "look_differs") {
    const words = d.diffs.map((x) =>
      x.prop === "sizePt" ? `${x.value} pt` : x.prop === "face" ? `font ${x.value}` : x.value,
    );
    return `${label} ${words.join(" ")}`;
  }
  if (d.kind === "place_differs") {
    const dy = d.box.y - d.place.y;
    const dx = d.box.x - d.place.x;
    const [by, more, less] =
      Math.abs(dy) >= Math.abs(dx) ? [dy, "below", "above"] : [dx, "right of", "left of"];
    return `the ${label} ${inch(Math.abs(by))} in ${by > 0 ? more : less} its place`;
  }
  return `${label} ${d.kind.replaceAll("_", " ")}`;
}

const labelOf = (p: PieceView): string =>
  p.placeholder === "content" && p.table !== null ? "table" : (p.placeholder ?? p.label);

/** "table, title and text boxes": the placeholders' roles, then the other pieces' kinds, each plural when several. */
function kindsOf(pieces: readonly PieceView[]): string {
  const kind = (p: PieceView): string =>
    p.placeholder === null ? p.label.replace(/ ".*"$/u, "") : labelOf(p);
  const roles = [...new Set(pieces.filter((p) => p.placeholder !== null).map(kind))].sort();
  const others = [...new Set(pieces.filter((p) => p.placeholder === null).map(kind))];
  const named = (k: string): string => {
    const n = pieces.filter((p) => kind(p) === k).length;
    return n === 1 ? k : k.endsWith("x") ? `${k}es` : `${k}s`;
  };
  return and([...roles, ...others].map(named));
}

/** Every ⚑ a slide shows: departures as on its source, then the rest. */
function carried(after: Shown, slide: number): { departs: string[]; others: string[] } {
  const departs: string[] = [];
  const others: string[] = [];
  for (const [anchor, flags] of after.flags(slide)) {
    const p = after.unit(anchor)?.piece;
    for (const f of flags) {
      if (f.flag === "departs")
        departs.push(
          departureWords(f.departure, p === null || p === undefined ? "piece" : labelOf(p)),
        );
      else if (f.flag === "off_slide" && f.wholly)
        others.push(`⚑ {${anchor}} wholly off the slide`);
    }
  }
  return { departs, others };
}

export function duplicateLines(
  op: Duplicate,
  copy: AnchorId,
  words: Words,
  renumbered: readonly string[],
  before: Shown,
  after: Shown,
  withIt: readonly string[],
): string[] {
  const src = before.unit(op.slide)?.slide;
  const made = after.unit(copy)?.slide;
  if (src === undefined || made === undefined) return [];
  const title =
    src.pieces.find((p) => p.placeholder === "title")?.units[0]?.paragraphs[0]?.text ?? "untitled";
  const changed = op.replace.map((r) => {
    const hits = words.filter((w) => w.before.includes(r.expect));
    const cells = hits.filter((w) =>
      made.pieces.some((p) => p.table?.flat().some((c) => c.anchor === w.anchor)),
    );
    const where =
      cells.length === hits.length ? plural(hits.length, "cell") : plural(hits.length, "paragraph");
    return `"${r.expect}" → "${r.replace}" in ${where} (${hits.map((w) => `{${w.anchor}}`).join(", ")})`;
  });
  const pieces = made.pieces.map(
    (p) => `{${p.anchor}}${p.placeholder === null ? "" : ` ${labelOf(p)}`}`,
  );
  const kinds = kindsOf(made.pieces);
  const flags = carried(after, made.number);
  return [
    [
      `slide ${made.number} {${copy}} added: a copy of slide ${src.number} {${op.slide}} "${title}"`,
      ...renumbered,
    ].join(" · "),
    `  on the copy: ${[...changed, `its ${kinds} have new anchors: ${pieces.join(", ")}`].join(" · ")}`,
    `  copied with it: ${withIt.length === 0 ? "nothing more; it has no notes slide and no chart to copy" : and(withIt)}`,
    ...(flags.departs.length + flags.others.length === 0
      ? []
      : [
          [
            `slide ${made.number} {${copy}}: ${flags.departs.length === 0 ? "" : `⚑ departures as on slide ${src.number}: ${flags.departs.join(", ")}`}`,
            ...flags.others,
          ]
            .filter((x) => x !== "")
            .join(" · "),
        ]),
  ];
}

/** A slide added from a layout: where it went, the slides it renumbered, and each placeholder with what it holds. */
export function addLines(
  op: Add,
  slide: AnchorId,
  renumbered: readonly string[],
  after: Shown,
): string[] {
  const made = after.unit(slide)?.slide;
  if (made === undefined) return [];
  const line = (q: ParagraphView): string =>
    `${q.anchor === null ? "" : `{${q.anchor}} `}${q.bullet === null ? "" : `${q.bullet} `}${q.text}`;
  const pieces = made.pieces.map((p) => {
    // A fill table's cells are not the piece's units: its rows print on the table's own receipt line.
    if (p.table !== null)
      return `  {${p.anchor}} ${labelOf(p)}: ${p.table.length} rows × ${p.table[0]?.length ?? 0} columns`;
    const paras = p.units.flatMap((u) => u.paragraphs).filter((q) => q.text !== "");
    if (p.chart !== null) return `  {${p.anchor}} ${labelOf(p)}: ${p.label}`;
    return paras.length === 0
      ? `  {${p.anchor}} ${labelOf(p)}: ⚑ empty placeholder; a viewer sees nothing there`
      : `  {${p.anchor}} ${labelOf(p)}: ${paras.map(line).join(", ")}`;
  });
  const notes = made.notes.paragraphs.filter((q) => q.text !== "");
  // Notes copied from another slide are flagged here, where the turn can still fix them.
  const twins = notes.flatMap((q) => q.flags.filter((f) => f.flag === "same_notes"));
  const said = twins.map((f) => ` · ${flagText(f, new Map(), [])}`).join("");
  return [
    [`slide ${made.number} {${slide}} added from layout "${op.layout}"`, ...renumbered].join(" · "),
    ...pieces,
    `  notes {${made.notes.anchor}}: ${notes.length === 0 ? "none" : notes.map(line).join(", ")}${said}`,
  ];
}

/** "{a} title: font Arial → heading font, 40 → 36 pt (2 run properties removed;...)". */
function fixedText(d: DeckDeparture, before: Shown): string {
  const p = before.unit(d.at)?.piece ?? null;
  const label = p === null ? "piece" : labelOf(p);
  if (d.kind === "look_differs") {
    const moved = d.diffs.map((x) =>
      x.prop === "sizePt"
        ? `${x.value} → ${x.classValue} pt`
        : `${x.prop === "face" ? "font " : ""}${x.value} → ${x.classValue}`,
    );
    const style = d.klass.includes("@")
      ? "its layout's"
      : `the master's ${d.klass.startsWith("title") ? "title" : "body"}`;
    return `{${d.at}} ${label}: ${moved.join(", ")} (${plural(d.diffs.length, "run property", "run properties")} removed; ${style} style applies again)`;
  }
  if (d.kind === "place_differs") {
    const axis = Math.abs(d.box.y - d.place.y) >= Math.abs(d.box.x - d.place.x) ? "y" : "x";
    const frame =
      p !== null && (p.table !== null || p.kept !== null || p.label.startsWith("picture"));
    const how = frame
      ? "its frame moved there and kept its size"
      : "its own box is gone, so its layout's place applies";
    return `{${d.at}} ${label}: ${axis} ${inch(d.box[axis])} → its place, ${axis} ${inch(d.place[axis])} (${how})`;
  }
  return `{${d.at}} ${label}: ${d.kind.replaceAll("_", " ")} fixed`;
}

export function matchLines(
  fixed: readonly DeckDeparture[],
  slides: readonly number[],
  fit: readonly FitFact[],
  before: Shown,
  after: Shown,
): string[] {
  const left = slides.flatMap((n) =>
    [...after.flags(n)].flatMap(([a, flags]) =>
      flags.some((f) => f.flag === "off_slide" && f.wholly)
        ? [`{${a}} wholly off the slide (a place, not a look; move or delete it if the user wants)`]
        : [],
    ),
  );
  const fits = slides.map((n) => {
    const here = fit.filter((f) => f.slide === n);
    const title = here.find((f) => after.unit(f.anchor)?.piece?.placeholder === "title");
    const said =
      title === undefined
        ? []
        : [
            `the title ${title.status === "fits" ? "fits" : title.status.replace("_", " ")}${title.metrics === "approximate" ? ", approximate" : ""}`,
          ];
    const overlap = here.some((f) => f.overlaps.some((o) => o.added))
      ? "a new overlap"
      : "no new overlap";
    return `slide ${n}: ${[...said, overlap].join(" · ")}`;
  });
  return [
    ...(fixed.length === 0
      ? []
      : [
          `fixed ${plural(fixed.length, "departure")}: ${fixed.map((d) => fixedText(d, before)).join(" · ")}`,
        ]),
    ...(left.length === 0 ? [] : [`left as is: ${left.join(" · ")}`]),
    ...fits,
  ];
}
