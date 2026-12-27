// How a printed label is found. The finder takes the first source that gives text: the tag tree, then printed text
// by place (place.ts, chosen by placeOf), then the tooltip, then the line of the blank a box continues, then the
// partial name in words. A widget's own words are read in own-words.ts. Words that name nothing alone (an item
// letter, "709", "7%") are read with the lead, caption or line that does. The matcher is in label-text.ts.
import type { FieldKind, FieldLabel } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import {
  checkClause,
  INSTRUCTION,
  intoBox,
  itemOnly,
  LONG_WORDS,
  nameWords,
  shapeLabel,
  tooltipSays,
  wordsOf,
} from "./label-text.ts";
import { joined, ownWords } from "./own-words.ts";
import type { Piece } from "./page-text.ts";
import { aboveLeft, below, captionOf, continued, questionOf } from "./place-captions.ts";
import { bareOption, ITEM, OPTION } from "./place-lines.ts";
import {
  height,
  onBand,
  overlapsX,
  type Found,
  type PagePlaces,
  type PlaceWidget,
} from "./place.ts";
import { cellOf, gridOf } from "./table.ts";

const PART = /^Part [IVX\d]+\b/u;
/** A part's heading under the box ("Part III Certification") heads what follows it: it is no caption. */
const heads = (places: PagePlaces, f: Found | null): boolean => {
  const p = f?.pieces[0];
  return (
    p !== undefined &&
    places.pieces.some((q) => onBand(q.rect, p.rect) && q.rect.x0 <= p.rect.x0 && PART.test(q.text))
  );
};

export interface LabelInput {
  readonly kind: FieldKind;
  /** A text field whose value wraps over several lines. */
  readonly multiline: boolean;
  readonly partial: string;
  readonly tooltip: string | null;
  readonly tag: string | null;
  /** The widget its label is read for, and its page's places; null when no widget sits on a page. */
  readonly widget: PlaceWidget | null;
  readonly places: PagePlaces | null;
  /** Text printed inside the widget's box. */
  readonly inside: readonly Piece[];
}
export interface LabelFound {
  readonly label: FieldLabel;
  readonly pieces: readonly Piece[];
}

const share = (f: Found): number => f.distance / f.limit;
// Own words that reach within this many ems of the box, or a line above within this many, are touching it.
export const OWN_TOUCH_EM = 1.5;
export const ABOVE_TOUCH_EM = 0.6;
/** Own words set this many times the size of the caption above are a margin's heading. */
export const LARGE = 1.3;

/** An item and the caption or line that names it: "3 Your home phone number", "3 Date(s) of payment(s): b". */
function withItem(item: Found, f: Found): Found {
  const named = f.source === "below" ? { ...f, text: `${item.text} ${f.text}` } : joined(f, item);
  return { ...f, text: named.text, pieces: [...item.pieces, ...f.pieces] };
}

/**
 * The place a label is read from, in this order. A widget of a table takes its grid label: one with no words of its
 * own, a box whose own words are an option alone, or a text or choice field whose own words open a row of two boxes
 * or more; a radio group's buttons in a column are no table, and a box's own words name it. Otherwise its own words,
 * unless only the line above touches the box: a label set in the top of a ruled box beats a paragraph that ends beside
 * it, though not a list's line. Then the line above; a signature's caption below when it is nearer than that line;
 * then a caption below, the ruled box, the line right above its band, and a caption hung right under the box that a
 * box below reads from above. Own words that name nothing by themselves, such as an item letter, are read with the
 * place that names the field.
 */
export function placeOf(
  kind: FieldKind,
  places: PagePlaces,
  w: PlaceWidget,
): { readonly found: Found; readonly others: readonly Found[]; readonly doubt: boolean } | null {
  const words = ownWords(kind, places, w);
  const item = words !== null && itemOnly(words.text) ? words : null;
  const own = item === null ? words : null;
  const grid = tableLabel(kind, places, w, own, item);
  if (grid !== null) return { found: grid, others: [], doubt: false };
  const under = below(places, w.rect);
  const near = { own, above: places.aboveOf(w), below: heads(places, under) ? null : under };
  // Where nothing else names the box, the caption hung right under it does, though a box below reads it from above.
  const hung = below(places, w.rect, true);
  const chosen =
    chooseNear(kind, places, w, near) ??
    cellOf(places, w) ??
    aboveLeft(places, w) ??
    (hangsUnder(hung) ? hung : null);
  if (chosen === null) return item === null ? null : { found: item, others: [], doubt: false };
  const others = [near.own, near.above, near.below].filter(
    (f): f is Found => f !== null && f !== chosen,
  );
  // A line above over a caption hung under the box, though the box below reads it, reads the same either way.
  const doubt = chosen.source === "above" && hangsUnder(hung) && !alike(hung?.text ?? "", chosen.text);
  return { found: labelAt(places, w, chosen, item), others, doubt };
}

/** The grid label of a widget that the grid rule reads, as placeOf says which. */
function tableLabel(
  kind: FieldKind,
  places: PagePlaces,
  w: PlaceWidget,
  own: Found | null,
  item: Found | null,
): Found | null {
  if (kind === "radio") return null;
  const option = kind === "checkbox" && own !== null && OPTION.test(own.text.trim()) ? own : null;
  if (option !== null) return gridOf(places, w, null, item, option);
  const table = kind === "text" || kind === "combo" || kind === "list" || own === null;
  return table ? gridOf(places, w, own, item) : null;
}

/**
 * The label a chosen place gives, with the item that names nothing alone in front. A part named by its own caption
 * keeps its whole box's words first: "(1) Employee name: Middle"; an option word captioned over its box, its question.
 */
function labelAt(places: PagePlaces, w: PlaceWidget, chosen: Found, item: Found | null): Found {
  const whole = chosen.source === "below" && places.left(w) === null ? places.groupLeft(w) : null;
  const first = chosen.pieces[0];
  const asked =
    chosen.source === "above" && OPTION.test(chosen.text.trim()) && first !== undefined
      ? questionOf(places, first, (places.group(w)[0] ?? w).rect)
      : null;
  const lead = whole ?? asked;
  const said = chosen.source === "above" ? { ...chosen, text: intoBox(chosen.text) } : chosen;
  const part = lead === null ? said : joined(lead, said);
  return item === null ? part : withItem(item, part);
}

interface Near {
  readonly own: Found | null;
  readonly above: Found | null;
  readonly below: Found | null;
}
const touches = (f: Found | null, em: number): boolean => f !== null && f.distance <= em * f.size;
const hangsUnder = (below: Found | null): boolean =>
  below !== null && below.distance <= ABOVE_TOUCH_EM * below.size + 1;
const wordsAfter = (places: PagePlaces, w: PlaceWidget): boolean =>
  !itemOnly(places.right(w)?.text ?? "");

/** Own words that reach within this many ems of the box start a label of their own after a sentence above ends. */
const OWN_REACH_EM = 3;
/**
 * Own words that open with a capital and reach the box, under a line above that ends its sentence: a label on the
 * box's own line ("Tick if the bales are kept dry"), not the end of the paragraph above it.
 */
const ownLine = (own: Found, above: Found | null): boolean =>
  above !== null &&
  touches(own, OWN_REACH_EM) &&
  /[.!?]["')]?$/u.test(above.text.trim()) &&
  /^\p{Lu}/u.test(own.text.trim());

/** The order among a widget's own words, the line above and the caption below, with the captions first. */
function chooseNear(kind: FieldKind, places: PagePlaces, w: PlaceWidget, near: Near): Found | null {
  const { own, above, below } = near;
  // An option read with the question over it ("Sex: H") holds that line already.
  if (kind === "checkbox" && own !== null && above?.pieces.every((p) => own.pieces.includes(p)) === true) return own;
  const caption = captionFirst(kind, places, w, near);
  if (caption !== null) return caption;
  // A list's line ("a Gross distribution...") names its box though its item's line touches the box from above.
  const listed = own !== null && own.pieces.length === 1 && ITEM.test(own.text);
  if (
    own !== null &&
    (listed || ownLine(own, above) || !(touches(above, ABOVE_TOUCH_EM) && !touches(own, OWN_TOUCH_EM)))
  )
    return own;
  // A caption set right under its line beats the caption of the line above it.
  const under = below !== null && touches(below, ABOVE_TOUCH_EM) && !touches(above, ABOVE_TOUCH_EM);
  // A signature's caption below, or any caption below once the line above stands past half its reach, when nearer.
  const nearer =
    below !== null &&
    above !== null &&
    share(below) < share(above) &&
    (kind === "signature" || share(above) > 0.5);
  return above !== null && !under && !nearer ? above : below;
}

/**
 * A caption that hangs right under the box names it over a line above that is another line's or widget's caption
 * ("Signature" over "Print Name", "Suite or room number" over "ZIP code"), over a word or two that stand off from it
 * ("Sign Here"), and over the words around a blank in a sentence ("I authorize [ERO firm name] to enter"). A margin's
 * large words ("Sign Here") do not name a box whose own caption touches it from above.
 */
function captionFirst(
  kind: FieldKind,
  places: PagePlaces,
  w: PlaceWidget,
  near: Near,
): Found | null {
  const { own, above, below } = near;
  const hung = hangsUnder(below);
  if (hung && aboveIsCaption(places, near)) return below;
  const short = own !== null && own.text.split(" ").length <= 2;
  if (hung && short && !touches(own, OWN_TOUCH_EM) && !touches(above, ABOVE_TOUCH_EM)) return below;
  if (hung && kind === "text" && own !== null && wordsAfter(places, w)) return below;
  const large = own !== null && above !== null && own.size >= LARGE * above.size;
  return large && touches(above, ABOVE_TOUCH_EM) ? above : null;
}

/**
 * Whether the line above is another's caption: hung under a rule, or under a box, which the line then touches less
 * near than the caption below touches its own box; a label set in the top of a cell sits nearer its box.
 */
function aboveIsCaption(places: PagePlaces, near: Near): boolean {
  const { above, below } = near;
  const top = above?.pieces.at(-1);
  const cap = top === undefined ? null : captionOf(places, top);
  if (cap === null) return false;
  const ruled = !places.widgets.some((o) => o.rect === cap);
  return ruled || (below !== null && above !== null && below.distance < above.distance);
}

/** Whether two texts share most of their words: the Dice coefficient of their word sets is half or more. */
function alike(a: string, b: string): boolean {
  const x = new Set(wordsOf(a));
  const y = new Set(wordsOf(b));
  let both = 0;
  for (const w of x) if (y.has(w)) both++;
  return 2 * both >= x.size + y.size - 2 * both;
}

/** A date's format printed by its box ("MM / DD / YYYY"): a hint, no name. */
const FORMAT = /^[\s(]*(?:MM|DD|YY|YYYY)(?:\s*[/-]\s*(?:MM|DD|YY|YYYY))+[\s)]*$/iu;
/** A lone glyph outside ASCII ("Sig Â"): a line drawn glyph by glyph that the text reads wrong. */
const STRAY = /(?:^|\s)[^\p{ASCII}](?=\s|:|$)/u;

/** Running text the cut could not make a label of: still long, cut mid-sentence, or cut to a step ("Enter the"). */
function runningText(t: string): boolean {
  const shaped = shapeLabel(t).replace(ITEM, "");
  if (shaped.split(" ").length > LONG_WORDS) return true;
  if (t.split(/\s+/u).length <= LONG_WORDS) return false;
  return INSTRUCTION.test(shaped) || !/[.?!)]$/u.test(shaped);
}

/** What a label opens with past its item or a grid's counted row; a capital before a small word ("I am") is no item. */
const opening = (t: string): string => {
  const rest = t.replace(/^row \d+ · /u, "");
  return /^\p{Lu} \p{Ll}/u.test(rest) ? rest : rest.replace(ITEM, "").replace(/^\p{Ll}\.\s/u, "");
};

/**
 * Sure: it names something by itself, not an option word alone ("No") or a date's format; it does not open
 * mid-sentence, as a wrapped label's later line does ("married filing jointly)") or a line reference after an item
 * ("8b through 10"); it is no running text and holds no stray glyph; a caption below is not bold, as a heading under
 * the box is ("Certification"). Then a tooltip that agrees on its item and words makes it sure, one that names
 * another item or row makes it unsure, whatever its place. Else a grid's label, which the finder joins from a row and
 * a column, is not sure; any other is when the winner is within half its reach and not `doubt`, and no other
 * candidate that reads differently stands within 10% of its distance, or within half its own reach.
 */
function sureOf(
  found: Found,
  others: readonly Found[],
  doubt: boolean,
  tooltip: ReturnType<typeof tooltipSays>,
): boolean {
  const t = found.text;
  const grid = found.source === "grid";
  if (itemOnly(t) || bareOption(t) || FORMAT.test(t)) return false;
  if (/^[\p{Ll},;)]/u.test(opening(t)) || runningText(t)) return false;
  if (STRAY.test(grid ? t.replaceAll(" · ", " ") : t)) return false;
  if (found.source === "below" && found.pieces.some((p) => p.bold)) return false;
  if (tooltip !== null) return tooltip === "agrees";
  if (grid || doubt || found.distance > found.limit / 2) return false;
  return !others.some(
    (o) =>
      !alike(o.text, found.text) &&
      (share(o) <= 0.5 ||
        Math.abs(share(o) - share(found)) <= 0.1 * Math.max(share(o), share(found), 0.05)),
  );
}

function alsoTooltip(tooltip: string | null, label: string): string | null {
  if (tooltip === null) return null;
  const have = new Set(wordsOf(label));
  if (wordsOf(tooltip).every((w) => have.has(w))) return null;
  const t = tooltip.replace(/\s+/gu, " ").trim();
  return t.length <= 80 ? t : `${t.slice(0, 79).trimEnd()}…`;
}

const tooltipLabel = (tooltip: string | null, partial: string): string | null => {
  if (tooltip === null) return null;
  const letters = tooltip.match(/\p{L}/gu)?.length ?? 0;
  const bare = partial.replace(/\[\d+\]$/u, "");
  return letters >= 2 && tooltip.trim() !== bare ? shapeLabel(tooltip) : null;
};

/**
 * Words that start near a box's left edge, or set in from it but opening with their number ("8. Any debts..."): a
 * question set one line over a box's top edge is indented by its number.
 */
const fromEdge = (first: Piece, box: Rect, text: string): boolean =>
  first.rect.x0 - box.x0 <= 3 * first.size || /^\(?\d{1,3}[a-z]?[.)]\s/u.test(`${text} `);

/**
 * The words printed in the top of a box some lines tall, from near its left edge: the box's own question, set inside
 * it as a court form sets each answer box over its question's last line (and the caption below the next one's). A
 * first line that goes on from a sentence takes the lines above it that it goes on from. A box of one line keeps
 * such words as its hint ("mm/dd/yyyy").
 */
function captionInBox(input: LabelInput): Found | null {
  const { widget: w, places, inside } = input;
  if (input.kind !== "text" || !input.multiline || w === null || places === null) return null;
  // A line the box's top edge cuts is in the box too: an answer drawn from the top would sit on it.
  const cut = places.pieces.filter(
    (p) =>
      !places.taken.has(p) &&
      p.rect.top < w.rect.top &&
      p.rect.bottom > w.rect.top + 0.2 * p.size &&
      overlapsX(p.rect, w.rect),
  );
  const rows = [...cut, ...inside].sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);
  const first = rows[0];
  if (first === undefined || height(w.rect) < 2.5 * first.size) return null;
  if (first.rect.top - w.rect.top > 1.5 * first.size) return null;
  const top: Piece[] = [];
  for (const p of rows) {
    const last = top.at(-1);
    if (last !== undefined && p.line !== last.line && p.rect.top - last.rect.bottom > 0.8 * p.size)
      break;
    top.push(p);
  }
  const text = top.map((p) => p.text).join(" ");
  if (!fromEdge(first, w.rect, text)) return null;
  const before = /^[\p{Ll},;)]/u.test(text) ? places.above(first.rect) : null;
  const pieces = [...(before?.pieces ?? []), ...top];
  // A word or two set in the box ("Explain:") is its hint: the question is the label the place rules find.
  if (before === null && !ITEM.test(text) && wordsOf(text).length < 3) return null;
  return {
    source: "above",
    text: pieces.map((p) => p.text).join(" "),
    pieces,
    distance: 0,
    limit: ABOVE_TOUCH_EM * first.size,
    size: first.size,
  };
}

export function findLabel(input: LabelInput): LabelFound {
  const caption = captionInBox(input);
  const rest = input.inside.filter((p) => !(caption?.pieces.includes(p) ?? false));
  const hint = rest.length === 0 ? null : rest.map((p) => p.text).join(" ");
  const done = (
    text: string,
    source: FieldLabel["source"],
    sure: boolean,
    pieces: readonly Piece[],
  ): LabelFound => ({
    label: {
      text,
      source,
      sure,
      alsoTooltip: source === "tooltip" ? null : alsoTooltip(input.tooltip, text),
      hint,
    },
    pieces,
  });
  if (input.tag !== null && (input.tag.match(/\p{L}/gu)?.length ?? 0) >= 2)
    return done(shapeLabel(input.tag), "tag", true, []);
  if (caption !== null) {
    const text = shapeLabel(caption.text);
    const sure = tooltipSays(text, input.tooltip) !== "differs" && !runningText(caption.text);
    return done(text, caption.source, sure, caption.pieces);
  }
  const { places, widget } = input;
  const place = places === null || widget === null ? null : placeOf(input.kind, places, widget);
  if (place !== null) {
    const { found, others, doubt } = place;
    const asks = input.kind === "checkbox" && found.source === "left";
    const text = shapeLabel(asks ? checkClause(found.text) : found.text);
    const tooltip = tooltipSays(text, input.tooltip);
    return done(text, found.source, sureOf(found, others, doubt, tooltip), found.pieces);
  }
  const tip = tooltipLabel(input.tooltip, input.partial);
  if (tip !== null) return done(tip, "tooltip", true, []);
  const blank = places === null || widget === null ? null : continued(places, widget);
  if (blank !== null) return done(shapeLabel(blank.text), blank.source, false, blank.pieces);
  return done(nameWords(input.partial), "name", false, []);
}
