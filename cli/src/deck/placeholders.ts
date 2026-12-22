// A placeholder of a slide's layout that the slide does not hold, made by a save: a text box whose line's word after
// its anchor names it (`{a3c8be} title · …`), or a line `title: words`, as a new slide's line names one. Either goes to
// deck.slides as one placeholder op: the placeholder with no box or look of its own, so it takes the layout's place
// and look, and the words; a text box goes in the same op, its place in the reading order the new placeholder's. A
// line's bold or italic on every word is the box's own look, which goes with its box. A layout with no placeholder of
// that name, or a slide that holds it already, names the line with why and what to write: a second footer line with
// other words than every footer shows, where deck.md's `footer:` sets them, as a new slide's is told (comes.ts). A line
// `slide number` or `footer` adds the slide's own, a title slide's too: the number a field, the footer the line's words
// or the deck's.
import { dropOf, markedText, parseInline } from "@agentic-office/contracts/marks";
import { allPieces, plainOf, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { blockLines } from "./blocks.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { COMES, FIELD, FOOT, footMade, NUMBER_WORDS, otherFooter, standsWhy, type FootCtx } from "./comes.ts";
import { TEXT_SIZE } from "./text-size.ts";
import { isMeasured } from "./facts.ts";
import { aNamed, copyRoute } from "./kinds.ts";
import { behindAt, withFacts, type Grounded } from "./new-piece.ts";
import { boxText } from "./refits.ts";
import { untaken } from "./untaken.ts";
import { fillOf, type FillPara } from "./new-slide.ts";

/** The slide, its title the base's, and the words deck.md's `footer:` gives every footer, as this save leaves it. */
export interface PlaceCtx extends FootCtx, Grounded {
  readonly layouts: Readonly<Record<string, readonly string[]>>;
}

const TEXT_BOX = "text box";
const nameOf = (p: PieceNode): string => p.label.split(" · ")[0] ?? "";

/**
 * The guide's routes to a piece of a kind the deck holds, each after "; ": a new line with its own box among the
 * members of a group that holds one copies the member line above it, and a slide's file that holds one, copied, makes
 * a slide in the deck's own shapes. Empty for a kind no slide holds.
 */
function deckRoutes(name: string, held: readonly string[], slide: SlideDoc): string {
  const group = allPieces(slide.pieces).find((g) => g.members.some((m) => nameOf(m) === name));
  return [
    ...(group === undefined
      ? []
      : [`among group {${group.anchor ?? ""}}'s members, this line written under a ${name} member copies that member at its box`]),
    ...(held.length === 0 ? [] : [copyRoute(name, held)]),
  ]
    .map((r) => `; ${r}`)
    .join("");
}

const joins = (name: string): boolean => /\bconnector\b/u.test(name);

/** The problem of a new line that `shapeWhy` refuses, `held` the slides' files with each kind: with a box, and of a name the deck has nowhere, it is of no form at all. */
export const notTaken = (at: At, p: PieceNode, held: ReadonlyMap<string, readonly string[]>, why: string): Problem =>
  p.box !== null && !held.has(nameOf(p)) && !joins(nameOf(p)) ? untaken(at, [nameOf(p)], null, why) : { at, why };

/**
 * Why a new line whose word before its box names no placeholder of any layout (`rounded rectangle · …`, `connector ·
 * …`) adds nothing, with the routes the guide gives to the deck's own shapes where a slide holds one, and the form
 * that adds words in a box of their own: a save adds no shape of another kind, and a connector by its ends alone. Null for
 * a line that names a placeholder, which the slide may lack or hold.
 */
export function shapeWhy(
  layouts: Readonly<Record<string, readonly string[]>>,
  p: PieceNode,
  held: readonly string[],
  slide: SlideDoc,
): string | null {
  const name = nameOf(p);
  if (COMES.has(name) || Object.values(layouts).some((ps) => ps.includes(name))) return null;
  const forms = "a new piece is a text box, a shape by its name, as rectangle or diamond, a table, a chart, a picture or pieces";
  const routes = deckRoutes(name, held, slide);
  if (joins(name))
    return `${q(name)} is no form of a connector: write \`arrow from {…} to {…}\`, with the anchors of the two pieces it joins (\`line from\` for one with no head), or for one that joins nothing \`line\` or \`arrow\` and its box, \`line · x 1.00 y 2.00 w 5.00 h 0.00\``;
  const b = p.box;
  const at = (v: number): string => v.toFixed(2);
  const box =
    b === null ? "x … y … w … h …" : `x ${at(b.x)} y ${at(b.y)} w ${at(b.w)} h ${at(b.h)}`;
  // One size only: a range, as a shape of words in two sizes reads, is no size a new text box's line takes.
  const size = p.facts.filter((f) => TEXT_SIZE.test(f)).map((f) => ` · ${f}`);
  const words = p.text === null || p.text === "" ? "words" : p.text;
  const line = `text box · ${box}${size.join("")}: ${words}`;
  return `a save adds no ${name} by a new line and no layout has ${aNamed(name)} placeholder (${forms})${routes}; for words in a box of their own write \`${line}\``;
}

/** Why a slide that holds its own `name`, `anchor`, takes no new one. */
export const holdsWhy = (name: string, anchor: string): string =>
  `this slide holds its ${name} already, {${anchor}}: write the words on that line, and delete this one`;

/** Why the slide cannot take a new placeholder `name` with `words`, with what to write instead; null when it can. */
function refusal(c: PlaceCtx, base: SlideDoc, name: string, words: string): string | null {
  const layout = base.head?.layout ?? "";
  const held = base.pieces.find((p) => nameOf(p) === name);
  if (held !== undefined && name === "footer" && words !== "" && words !== c.footer)
    return otherFooter(c.footer);
  if (held !== undefined) return holdsWhy(name, held.anchor ?? "");
  if ((c.layouts[layout] ?? []).includes(name)) return null;
  if (name === "slide number") return FIELD.test(words) ? null : NUMBER_WORDS;
  if (name === "footer")
    return words !== "" || c.footer !== ""
      ? null
      : "no footer of the deck holds words: write this slide's after `footer:`, or every slide's on deck.md's `footer:` line";
  if (COMES.has(name)) return standsWhy(name);
  const others = Object.entries(c.layouts).flatMap(([l, ps]) =>
    ps.includes(name) ? [`"${l}"`] : [],
  );
  return others.length === 0
    ? `no layout in theme.md has a ${name} placeholder`
    : `the slide's layout "${layout}" has no ${name} placeholder; ${others.join(", ")} ${others.length === 1 ? "has" : "have"} one: change the layout on the head line, then write this line`;
}

/**
 * What to write where a text box's line names a shape in its place, `rounded rectangle · …`: the whole line of a new
 * one, which this box, its line gone, leaves its place to. Null for a word that names no shape, or a placeholder.
 */
function shapeLine(c: PlaceCtx, p: PieceNode): string | null {
  const name = nameOf(p);
  if (presetNamed(name) === null || Object.values(c.layouts).some((ps) => ps.includes(name))) return null;
  const facts = p.facts.filter((f) => !isMeasured(f)).map((f) => ` · ${f}`);
  const line = `${name}${p.box === null ? "" : ` · ${boxText(p.box)}`}${facts.join("")}`;
  const under = p.paras.length === 0 ? "" : ", its words on the lines under it with no anchors either";
  return `{${p.anchor ?? ""}} is a text box, and a save does not make it ${aNamed(name)}: write a new one's line in its place, with no anchor, \`${line}${p.text === null || p.text === "" ? "" : `: ${p.text}`}\`${under}`;
}

/** The anchored top-level piece after line `p` that stays, which the new placeholder is read before. */
function nextOf(now: SlideDoc, p: PieceNode, going: ReadonlySet<string>): string | null {
  const after = now.pieces.slice(now.pieces.indexOf(p) + 1);
  return after.find((x) => x.anchor !== null && !going.has(x.anchor))?.anchor ?? null;
}

/** A line's words without a bold or italic that every one of its words carries. */
function bare(text: string): string {
  const { tokens } = parseInline(text);
  return markedText(tokens, dropOf(tokens, ["b", "i"]));
}

const textOf = (x: FillPara): string => (typeof x === "string" ? x : x.text);

/** The line of a new table, chart or pieces on a slide that stands: `table`, `chart column`, `pieces · row`. */
const formOf = (p: PieceNode): string =>
  p.rows.length > 0 && !/^(?:pieces|chart|drawing)\b/u.test(p.text ?? "") ? "table" : (p.text ?? "");

/** A line's words as a placeholder op's fill; null, with the problem named, for a table, chart or pieces. */
function wordsOf(c: PlaceCtx, p: PieceNode, own: boolean, problems: Problem[]): FillPara[] | null {
  const f = fillOf(p, c.file, problems);
  const fill = f !== null && "fill" in f ? f.fill : null;
  const list = typeof fill === "string" ? [fill] : Array.isArray(fill) ? fill : null;
  if (list === null) {
    const [name, form] = [nameOf(p), formOf(p)];
    problems.push({
      at: { file: c.file, line: p.line, lines: blockLines([p]) },
      why:
        form === ""
          ? `a ${name} this slide lacks takes words only: write its words, save, then the rest on its line`
          : `a ${name} this slide lacks takes words only: on a slide that stands, write \`${form}\` with no \`${name}:\` and the lines under it as they are, a piece of its own`,
    });
    return null;
  }
  const out = list.filter((x) => textOf(x) !== "");
  if (!own) return out;
  return out.map((x) => (typeof x === "string" ? bare(x) : { ...x, text: bare(x.text) }));
}

function op(
  c: PlaceCtx,
  now: SlideDoc,
  p: PieceNode,
  words: readonly FillPara[],
  going: ReadonlySet<string>,
): Readonly<Record<string, unknown>> {
  const before = nextOf(now, p, going);
  return {
    placeholder: c.slide,
    expect: c.title ?? "untitled",
    fill: { [nameOf(p)]: words },
    ...(before === null ? {} : { before }),
    ...(p.anchor === null ? {} : { replaces: p.anchor }),
  };
}

/** ` (x 0.70 y 0.35 w 8.00 h 1.00)`, a piece's box as its line wrote it. */
const placeOf = (p: PieceNode | undefined): string => {
  const b = p?.box;
  if (b == null) return "";
  return ` (x ${b.x.toFixed(2)} y ${b.y.toFixed(2)} w ${b.w.toFixed(2)} h ${b.h.toFixed(2)})`;
};

/** The text boxes whose line's word changed, each the placeholder it names or a problem; their anchors are done. */
export function boxesMade(
  c: PlaceCtx,
  base: SlideDoc,
  now: SlideDoc,
  problems: Problem[],
): { readonly changes: Change[]; readonly done: ReadonlySet<string> } {
  const was = new Map(base.pieces.map((b) => [b.anchor ?? "", b] as const));
  const turned = now.pieces.filter((p) => {
    const b = was.get(p.anchor ?? "");
    return b !== undefined && nameOf(b) === TEXT_BOX && nameOf(p) !== TEXT_BOX;
  });
  const done = new Set(turned.map((p) => p.anchor ?? ""));
  const relaid = (now.head?.layout ?? base.head?.layout) !== base.head?.layout;
  const changes = turned.flatMap((p) => {
    const at = { file: c.file, line: p.line };
    const name = nameOf(p);
    const why = relaid
      ? "the slide's layout changes in this save: change the head line or this word, not both in one save"
      : (shapeLine(c, p) ?? refusal(c, base, name, p.text ?? ""));
    const words = why === null ? wordsOf(c, p, true, problems) : null;
    if (why !== null) problems.push({ at, why });
    if (words === null || words.length === 0) return [];
    return [
      change(
        at,
        `{${p.anchor ?? ""}} text box → ${name}: ${q(textOf(words[0] ?? ""))} is now the layout's ${name}, in its place and look; the box's own place${placeOf(was.get(p.anchor ?? ""))} and look went`,
        "deck.slides",
        op(c, now, p, words, done),
        [c.slide, p.anchor ?? ""],
        c.slide,
      ),
    ];
  });
  return { changes, done };
}

/**
 * A new line `title: words` on a slide that keeps its layout and lacks that placeholder: the placeholder made with
 * the words, as a new slide's line makes it, read before the next line's piece that stays; else why it cannot be.
 */
export function placeholderMade(
  c: PlaceCtx,
  base: SlideDoc,
  now: SlideDoc,
  p: PieceNode,
  going: ReadonlySet<string>,
  problems: Problem[],
): Change[] | string {
  const why = refusal(c, base, p.label, p.text ?? "");
  if (why !== null) return why;
  if (FOOT.has(p.label)) return withFacts(footMade(c, p), p, behindAt(c, p.label), problems);
  const words = wordsOf(c, p, false, problems);
  if (words === null || words.length === 0) return [];
  const add = change(
    { file: c.file, line: p.line, lines: blockLines([p]) },
    `${p.label}: ${q(textOf(words[0] ?? ""))}, a new ${p.label} of the layout, in its place and look`,
    "deck.slides",
    op(c, now, p, words, going),
    [c.slide],
    c.slide,
  );
  return withFacts(add, p, behindAt(c, p.label), problems);
}

/**
 * A slide's file with each line of its number, date or footer written with no anchor, where the same save deletes the
 * slide's own of that name, given that one's anchor: the line is that placeholder's, which a save cannot add to a slide
 * that stands. Under a new layout, only where that layout places one (`footers`, by layout, null where the base does
 * not say), as it keeps the old one.
 */
export function comesBack(
  text: string,
  now: SlideDoc,
  was: SlideDoc,
  footers: Readonly<Record<string, readonly string[]>> | null,
): string {
  const to = now.head?.layout ?? was.head?.layout ?? "";
  const relaid = to !== (was.head?.layout ?? "");
  const onLines = new Set(allPieces(now.pieces).map((p) => p.anchor));
  const lines = text.split("\n");
  for (const p of now.pieces) {
    if (p.anchor !== null || p.kind !== "placeholder" || !COMES.has(p.label)) continue;
    const own = was.pieces.find(
      (b) => b.anchor !== null && !onLines.has(b.anchor) && nameOf(b) === p.label,
    );
    if (own?.anchor == null || (relaid && !(footers?.[to] ?? []).includes(p.label))) continue;
    onLines.add(own.anchor);
    lines[p.line - 1] = `{${own.anchor}} ${lines[p.line - 1] ?? ""}`;
  }
  return lines.join("\n");
}

/**
 * The agent's slide as a read-back compares it: the text box a placeholder op replaced read as a new line of that
 * placeholder with the words the op wrote.
 */
export function asWritten(c: Change, doc: SlideDoc): SlideDoc {
  const box = c.op.replaces;
  const fill = Object.entries((c.op.fill ?? {}) as Record<string, readonly FillPara[]>)[0];
  if (typeof box !== "string" || fill === undefined) return doc;
  const [label, words] = fill;
  const text = textOf(words[0] ?? "");
  return {
    ...doc,
    pieces: doc.pieces.map((p) =>
      p.anchor === box ? { ...p, anchor: null, kind: "placeholder", label, text, paras: [] } : p,
    ),
  };
}
