// A deck write result as the model reads it: the outcome first and last; each change with its slide, its place and its
// words before and after in the line notation; the look and fit of a one-paragraph piece, and each changed box's
// bullets, fit and facts; slides added, moved and renumbered; departures added and fixed; what went with the change;
// what is proven unchanged; the ledger. Under a tight budget proven-unchanged surfaces go first, then notes, then
// before text, and never the outcome, an anchor, a slide number, a departure, an overflow or the ledger line.
import type { CallRenderer, ToolName } from "@agentic-office/tools";
import type { DeckApplied } from "../deck/receipt.ts";
import type { FitFact } from "../deck/fit.ts";
import type { Refused } from "../receipt.ts";
import { plural, turnLine } from "../view/lines.ts";
import { departureText, fixedText } from "./deck-departure.ts";
import { drop, fit, keep, type Line } from "./text.ts";
import { noteText } from "./notes.ts";
import { renderRefusal } from "./write.ts";

const IN = 914_400;
const inches = (e: number): string => (e / IN).toFixed(2);
const BOX = (b: { x: number; y: number; w: number; h: number }): string =>
  `x ${inches(b.x)} y ${inches(b.y)} w ${inches(b.w)} h ${inches(b.h)}`;

/** "fits, approximate (Georgia is drawn here with a substitute)", "⚑ overflows by 0.38 in (needs 5.14 in)". */
export function fitWords(f: FitFact): string {
  const sub = f.faces.filter((x) => x.status === "substitute").map((x) => x.name);
  const approx =
    f.metrics === "approximate"
      ? `, approximate${sub.length === 0 ? "" : ` (${sub.join(" and ")} ${sub.length === 1 ? "is" : "are"} drawn here with a substitute)`}`
      : "";
  switch (f.status) {
    case "fits":
      return `fits${approx}`;
    case "may_overflow":
      return `may overflow${approx}`;
    case "overflows":
      return `⚑ overflows by ${inches((f.needs ?? f.has) - f.has)} in (needs ${inches(f.needs ?? f.has)} in)`;
    case "not_computed":
      return `fit not computed (${f.why ?? "no box"})`;
  }
}

const free = (f: FitFact): string =>
  f.needs === null ? "" : `${inches(Math.max(0, f.has - f.needs))} in free`;

/** A box's fit after the write, with what it was before when that differs. */
function boxFit(f: FitFact, wasOver: number | null): string {
  const was =
    wasOver !== null && f.status !== "overflows"
      ? ` (was ${inches(wasOver)} in over)`
      : f.before !== null && f.before !== f.status && f.status === "overflows"
        ? ` (was ${f.before.replace("_", " ")})`
        : "";
  if (f.status !== "fits") return `${fitWords(f)}${was}`;
  const lead = f.before === "overflows" ? "now " : "";
  return `${lead}${fitWords(f)}, ${free(f)}${was}`;
}

const FACT_SAID: Readonly<Record<string, string>> = {
  "builds one bullet at a time": "its build still shows one bullet at a time",
};

/** "2 words inserted", "10 words removed", "6 words removed, 3 inserted". */
function landedText(l: { inserted: number; deleted: number }): string {
  if (l.deleted === 0) return `${plural(l.inserted, "word")} inserted`;
  if (l.inserted === 0) return `${plural(l.deleted, "word")} removed`;
  return `${plural(l.deleted, "word")} removed, ${l.inserted} inserted`;
}

/** The kinds of op whose own sentences the core gives in `said`, so the generic lines leave them out. */
const has = (r: DeckApplied, kind: DeckApplied["asked"][number]["kind"]): boolean =>
  r.asked.some((a) => a.kind === kind);

function countText(r: DeckApplied, tool: ToolName): string {
  if (tool === "doc.revert") return `${r.asked[0]?.label ?? "the turn's ops"} reverted`;
  if (has(r, "move_bullets"))
    return `${plural(
      r.asked.filter((a) => a.kind === "move_bullets").reduce((n, a) => n + a.anchors.length, 0),
      "bullet",
    )} moved`;
  if (r.slides.length > 0) {
    const kinds = [...new Set(r.slides.map((s) => s.change))];
    return kinds
      .map((k) => `${plural(r.slides.filter((s) => s.change === k).length, "slide")} ${k}`)
      .join(", ");
  }
  if (tool === "doc.edit") return plural(r.words.length, "change");
  // A delete counts each unit it removed, as doc.edit counts each edit.
  if (r.asked.every((a) => a.kind === "delete_units"))
    return plural(
      r.asked.reduce((n, a) => n + a.anchors.length, 0),
      "change",
    );
  if (tool === "deck.style" && r.asked.some((a) => a.kind === "match"))
    return `match on ${r.asked.map((a) => (a.label.startsWith('"') ? `slide ${a.slide}` : a.label)).join(", ")}`;
  return plural(r.asked.length, "change");
}

/** Each op's words; a later op on the same slide and box names only its own place. */
function wordLines(r: DeckApplied): Line[] {
  let last: { slide: number; holder: string } | null = null;
  const out: Line[] = [];
  for (const w of r.words) {
    const a = r.asked.find((x) => x.op === w.op);
    if (a?.kind === "duplicate_slide") continue;
    const label = a?.label ?? "";
    const holder = label.includes(", ") ? label.slice(0, label.lastIndexOf(", ")) : label;
    const same =
      last !== null &&
      a !== undefined &&
      last.slide === a.slide &&
      last.holder === holder &&
      holder !== label;
    const where = same ? label.slice(holder.length + 2) : `slide ${a?.slide ?? "?"}, ${label}`;
    last = a === undefined ? null : { slide: a.slide, holder };
    out.push(
      keep(
        `op ${w.op} · {${w.anchor}} ${where}: "${w.before}" → "${w.after}" · ${landedText(w.landed)}`,
      ),
    );
    if (!label.includes(", ")) out.push(...lookLine(r, w.anchor, a?.klass ?? null));
  }
  return out;
}

/** A one-paragraph piece's look and fit after its words changed: its class kept, or the departures it gained. */
function lookLine(r: DeckApplied, anchor: string, klass: string | null): Line[] {
  const f = r.fit.find((x) => x.anchor === anchor);
  if (f === undefined) return [];
  const added = r.departures.added.filter((d) => d.at === anchor);
  const look =
    added.length > 0
      ? `look: ⚑ ${added.map(departureText).join("; ")}`
      : `look: ${klass === null ? "kept" : `class ${klass} kept`}`;
  const lines = f.lines === null ? "" : `: ${plural(f.lines, "line")}, ${free(f)}`;
  return [keep(`  ${look} · ${fitWords(f)}${lines}`)];
}

/** The flags a write gave a box: an overlap or a place off the slide it did not have before. */
function newFlags(f: FitFact): string[] {
  return [
    ...f.overlaps
      .filter((o) => o.added)
      .map((o) => `⚑ now ${o.covers ? "covers" : "overlaps"} {${o.other}}`),
    ...(f.offSlide?.added === true ? [`⚑ now ${inches(f.offSlide.by)} in off the slide`] : []),
  ];
}

/** A box's paragraphs after the write, as a read prints them; the first lines a tight budget drops. */
const paragraphLines = (b: DeckApplied["boxes"][number]): Line[] =>
  b.paragraphs.map((p) =>
    drop(
      `  ${p.anchor === null ? "" : `{${p.anchor}} `}${"  ".repeat(Math.max(0, p.level - 1))}${p.bullet === null ? "" : `${p.bullet} `}${p.text}`,
      2,
    ),
  );

/**
 * Each changed box: its bullets or its fit, its new flags and facts, then its paragraphs after the write, so the write
 * is checked without a read; named by its slide when bullets left one for another. A box with no bullets is said only
 * when an op named it and no word or piece line already shows its fit.
 */
function boxLines(r: DeckApplied): Line[] {
  if (has(r, "match")) return [];
  const bySlide = has(r, "move_bullets");
  const name = (b: DeckApplied["boxes"][number]): string =>
    bySlide ? `slide ${b.slide} {${b.anchor}}` : `box {${b.anchor}}`;
  const full = r.boxes.flatMap((b) => {
    const f = r.fit.find((x) => x.anchor === b.anchor);
    if (f === undefined || b.facts.includes("empty placeholder")) return [];
    const shown = [...r.words, ...r.pieces].some((w) => w.anchor === b.anchor);
    const named = r.asked.some((a) => a.anchors.includes(b.anchor));
    if (b.summary === "" && (shown || !named)) return [];
    const facts = b.facts.flatMap((x) => (FACT_SAID[x] === undefined ? [] : [FACT_SAID[x]]));
    const head = b.summary === "" ? [] : [b.summary];
    return [
      keep(
        [
          `${name(b)}: ${[...head, boxFit(f, b.wasOver)].join(" · ")}`,
          ...newFlags(f),
          ...facts,
        ].join(" · "),
      ),
      ...paragraphLines(b),
    ];
  });
  const emptied = r.boxes
    .filter((b) => b.facts.includes("empty placeholder"))
    .map((b) =>
      keep(
        `${name(b)}: ⚑ now an empty placeholder; a viewer sees nothing there, and the editor shows its prompt text`,
      ),
    );
  return [...full, ...emptied];
}

function pieceLines(r: DeckApplied): Line[] {
  if (has(r, "match")) return [];
  return r.pieces.map((p) => {
    const box =
      p.before !== null && p.after !== null
        ? `${BOX(p.before)} → ${BOX(p.after)}`
        : p.after !== null
          ? BOX(p.after)
          : "";
    const f = r.fit.find((x) => x.anchor === p.anchor);
    return keep(
      [`{${p.anchor}} ${p.what}`, box, ...(f === undefined ? [] : [fitWords(f), ...newFlags(f)])]
        .filter((x) => x !== "")
        .join(" · "),
    );
  });
}

/** Slides moved, hidden, deleted or relaid; an added slide's own sentence, in `said`, names it and what it renumbered. */
function slideLines(r: DeckApplied): Line[] {
  if (has(r, "duplicate_slide")) return [];
  const told = has(r, "add_slide");
  const rows = r.slides
    .filter((s) => !(told && s.change === "added"))
    .map((s) => {
      const n = s.number;
      const at = n.after ?? n.before;
      const moved = s.change === "moved" && n.before !== null ? ` (was ${n.before})` : "";
      // A deleted slide names the revert that brings it back, so a slide deleted by mistake is not rebuilt by hand.
      const back =
        s.change === "deleted" ? ` · doc.revert op ${s.op} brings it back this turn` : "";
      return keep(`slide ${at ?? "?"} {${s.anchor}} ${s.change}${moved}${back}`);
    });
  // A table's own lines, in `said`, give each new cell; the piece lines give each new shape and picture.
  const tabled = has(r, "add_table") || has(r, "edit_table");
  const shaped = has(r, "add_shapes") || has(r, "add_picture") || has(r, "add_drawing");
  const made = told
    ? []
    : r.made.filter(
        (m) =>
          m.kind !== "slide" &&
          !(tabled && (m.kind === "cell" || m.kind === "piece")) &&
          !(shaped && (m.kind === "piece" || m.kind === "member")),
      );
  const named =
    made.length === 0
      ? []
      : [
          keep(
            `  new anchors: ${made.map((m) => `{${m.anchor}} ${m.kind.replace("_", " ")}${m.label === "" ? "" : ` "${m.label}"`}`).join(", ")}`,
          ),
        ];
  const renumbered = (told ? [] : r.order).map((o) =>
    keep(
      `slide ${o.before ?? "?"}${o.title === null ? "" : ` "${o.title}"`} is now ${o.after ?? "gone"}`,
    ),
  );
  return [...rows, ...named, ...renumbered];
}

function departureLines(r: DeckApplied): Line[] {
  if (has(r, "match") || has(r, "duplicate_slide")) return [];
  const fixed = r.departures.fixed;
  const left = r.departures.left;
  const added = r.departures.added.filter((d) => !r.words.some((w) => w.anchor === d.at));
  return [
    ...(fixed.length === 0
      ? []
      : [
          keep(
            `fixed ${plural(fixed.length, "departure")}: ${fixed.map((d) => `{${d.at}} ${fixedText(d)}`).join(" · ")}`,
          ),
        ]),
    ...(left.length === 0
      ? []
      : [keep(`left as is: ${left.map((d) => `{${d.at}} ${departureText(d)}`).join(" · ")}`)]),
    ...(added.length === 0
      ? []
      : [
          keep(
            `⚑ departures added: ${added.map((d) => `{${d.at}} ${departureText(d)}`).join(" · ")}`,
          ),
        ]),
  ];
}

/** "the other 4 slides, the layouts, the master, the theme, and 18 other parts of the file" */
function unchangedLine(r: DeckApplied): Line[] {
  const same = r.surfaces.filter((s) => s.state === "proven_unchanged");
  const slides = same.filter((s) => "slide" in s.surface).length;
  const changedSlides =
    r.slides.length > 0 ||
    r.surfaces.some((s) => "slide" in s.surface && s.state !== "proven_unchanged");
  const named = (n: "layouts" | "masters" | "theme"): number =>
    same.filter((s) => "named" in s.surface && s.surface.named === n).length;
  const parts = same.filter((s) => "part" in s.surface).length;
  const items = [
    ...(slides === 0 ? [] : [`${changedSlides ? "the other " : "all "}${plural(slides, "slide")}`]),
    ...(named("layouts") > 0 ? ["the layouts"] : []),
    ...(named("masters") === 1 ? ["the master"] : named("masters") > 1 ? ["the masters"] : []),
    ...(named("theme") === 1 ? ["the theme"] : named("theme") > 1 ? ["the themes"] : []),
    ...(parts === 0 ? [] : [`${parts} other ${parts === 1 ? "part" : "parts"} of the file`]),
  ];
  if (items.length === 0) return [];
  const text =
    items.length === 1 ? items[0] : `${items.slice(0, -1).join(", ")}, and ${items.at(-1)}`;
  return [drop(`proven unchanged: ${text}`, 1)];
}

function deckNoteText(n: DeckApplied["notes"][number]): string {
  if (n.note !== "deck_repaired") return noteText(n);
  return `note: ${n.field} was read as ${n.to} (${n.rule.replaceAll("_", " ")}): "${n.from}"`;
}

/** The text tools, whose receipts prove the rest unchanged; the others name every slide and box they touch. */
const TEXT_TOOLS: ReadonlySet<string> = new Set([
  "doc.edit",
  "doc.insert",
  "doc.delete",
  "doc.format",
]);

/** The core's sentences, with each piece a class write moved or a revert restyled under its line, dropped first. */
function saidLines(r: DeckApplied): Line[] {
  const last = r.said.findLastIndex(
    (s) => s.startsWith("deck-wide: ") || s.startsWith("look back "),
  );
  const members = r.members.map((m) =>
    drop(`  {${m.anchor}} slide ${m.slide}, ${m.label}: ${m.look}`, 1),
  );
  return r.said.flatMap((s, i) => (i === last ? [keep(s), ...members] : [keep(s)]));
}

function appliedLines(r: DeckApplied, tool: ToolName): Line[] {
  const first = r.replayed
    ? `APPLIED ${tool} · replayed: this exact call was already applied as op ${r.asked[0]?.op ?? "?"}. Nothing new was written · draft ${r.draft.after}`
    : `APPLIED ${tool} · ${countText(r, tool)} · draft ${r.draft.before} → ${r.draft.after} · kept at once`;
  return [
    keep(first),
    ...wordLines(r),
    ...saidLines(r),
    ...boxLines(r),
    ...pieceLines(r),
    ...slideLines(r),
    ...departureLines(r),
    ...(r.removedWith.length === 0 ? [] : [keep(`removed with it: ${r.removedWith.join("; ")}`)]),
    ...(r.reach === null
      ? []
      : [keep(`reach: ${plural(r.reach.slides, "slide")}, ${plural(r.reach.pieces, "piece")}`)]),
    ...[...new Set(r.notes.map(deckNoteText))].map((n) => drop(n, 2)),
    ...(TEXT_TOOLS.has(tool) ? unchangedLine(r) : []),
    keep(turnLine(r.turn)),
    keep(`END applied · draft ${r.draft.after} · use base ${r.draft.after} for your next write`),
  ];
}

export function renderDeckWriteResult(
  result: DeckApplied | Refused,
  tool: ToolName,
  budgetChars: number,
  render: CallRenderer,
): string {
  return result.outcome === "applied"
    ? fit(appliedLines(result, tool), budgetChars)
    : renderRefusal(result, tool, budgetChars, render);
}
