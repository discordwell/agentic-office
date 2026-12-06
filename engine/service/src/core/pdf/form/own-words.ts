// A widget's own words on its band (printed text by place), for labels.ts and the claim of form-places.ts. A button's
// own words follow it on its band; when its band holds a row of buttons after a lead ("12d Type:"), the lead comes
// first, as a person reads the row. An option word alone ("No") takes its question, and words that name nothing alone
// (an item letter, "709", "7%") the lead or line that does.
import type { FieldKind } from "@agentic-office/contracts";
import { CHECK, itemOnly, optionOpening, shapeLabel, wordsOf } from "./label-text.ts";
import { hungBelow, questionOf } from "./place-captions.ts";
import { bareOption, ITEM, itemBefore, LINE_NO, OPTION, SAME_EDGE } from "./place-lines.ts";
import { found, NUMBER_EM, type Found, type PagePlaces, type PlaceWidget } from "./place.ts";

export const LEAD_WORDS = 20;
const CHECK_ONLY = /^check here\.?$/iu;
/** An option's letter set right before its box: "(a) [ ] Yes". */
const LETTER = /^\([a-z]\)$/u;
/** A short caption names a part of an item whose line stands within this many ems over it. */
export const UNDER_ITEM_EM = 2.5;

/** The words before a row of buttons, when they are short and name something. */
function leadOf(places: PagePlaces, w: PlaceWidget): Found | null {
  const lead = places.lead(w);
  return lead !== null && !itemOnly(lead.text) && wordsOf(lead.text).length <= LEAD_WORDS
    ? lead
    : null;
}

/**
 * A lead before the words it leads, as a person reads them: "Type of return filed: 709". A lead that ends in a colon
 * is its last sentence ("Tax (see instructions). Check if any from Form(s):"), any other its first.
 */
export function joined(lead: Found, own: Found): Found {
  const shaped = shapeLabel(lead.text);
  // An item number ("7.") is no sentence: it stays with the words after it.
  const sentences = shaped.split(/(?<=\S\s\S*[.!?])\s+(?=[A-Z(])/u);
  const pick = shaped.endsWith(":") ? sentences.at(-1) : sentences[0];
  // "Taxpayer's PIN: check one box only" names its row before the colon; the rest tells how to fill it.
  const named = /^(.+?):\s+\p{Ll}/u.exec(pick ?? shaped)?.[1];
  const head = (named ?? pick ?? shaped).replace(/[.:]$/u, "");
  return { ...own, text: `${head}: ${own.text}`, pieces: [...lead.pieces, ...own.pieces] };
}

/**
 * A row of buttons whose words stand before them: its first button has words before it and its last none after it,
 * as in "Address [ ] Telephone No. [ ] Fax No. [ ]".
 */
function wordsBefore(places: PagePlaces, w: PlaceWidget): boolean {
  const row = [w, ...places.band(w).filter((o) => o.button)].sort((a, b) => a.rect.x0 - b.rect.x0);
  const first = row[0];
  const last = row.at(-1);
  if (row.length < 2 || first === undefined || last === undefined) return false;
  return places.right(last) === null && places.left(first) !== null;
}

/** A line that asks for the check, or a list's line, running up to the box names it over words farther after it. */
const asks = (left: Found | null, right: Found | null): boolean =>
  left !== null &&
  right !== null &&
  2 * left.distance < right.distance &&
  (CHECK.test(left.text) || ITEM.test(left.text));

/**
 * Words after a button with the number set right before its box: "Check here." its line number ("1b Check here."),
 * an option its letter ("(a) Yes").
 */
function numbered(left: Found | null, said: Found): Found {
  const number = left?.pieces.at(-1);
  if (left === null || number === undefined) return said;
  const line = LINE_NO.test(number.text) && CHECK_ONLY.test(said.text);
  const letter =
    LETTER.test(number.text) &&
    OPTION.test(said.text.trim()) &&
    left.distance <= NUMBER_EM * number.size;
  return line || letter
    ? { ...said, text: `${number.text} ${said.text}`, pieces: [number, ...said.pieces] }
    : said;
}

/**
 * A button's own words, after it, else before it; with its row's lead in front. Own words that name nothing by
 * themselves, such as a form number, take the line above the row when the row has no lead on its band. A long run
 * that opens with an option ("Yes. Complete line 6f. If more than one,...") is that option.
 */
function buttonPlace(places: PagePlaces, w: PlaceWidget): Found | null {
  const before = wordsBefore(places, w);
  const right = places.right(w);
  const left = places.left(w);
  const words = before || asks(left, right) ? left : (right ?? left);
  if (words === null) return null;
  const opening = words === right ? optionOpening(words.text) : null;
  const said = opening === null ? words : { ...words, text: opening };
  const own = words === right ? numbered(left, said) : said;
  return withLead(places, w, own, before && !itemOnly(own.text));
}

/** The words before the first button on a band: the question a row of options answers ("7. Type of return"). */
function bandLead(places: PagePlaces, w: PlaceWidget): Found | null {
  const row = [w, ...places.band(w).filter((o) => o.button)].sort((a, b) => a.rect.x0 - b.rect.x0);
  const first = row[0];
  const words = first === undefined || first === w ? null : places.left(first);
  return words !== null && !bareOption(words.text) && !itemOnly(words.text) ? words : null;
}

/**
 * Own words on a row of buttons with the row's lead in front, unless `bare` (words set before each button name it
 * alone) or the lead holds them. An option word alone ("No", "Other") takes the words before its band's first button,
 * else its question over it; words that name nothing by themselves take the line above the row when the row has no
 * lead on its band.
 */
function withLead(places: PagePlaces, w: PlaceWidget, own: Found, bare: boolean): Found {
  let lead = bare ? null : leadOf(places, w);
  if (lead !== null && lead.pieces.some((p) => own.pieces.includes(p))) lead = null;
  const first = own.pieces[0];
  if (lead === null && bareOption(own.text)) lead = bandLead(places, w);
  if (lead === null && first !== undefined && OPTION.test(own.text.trim()))
    lead = questionOf(places, first, (places.rowStart(w) ?? w).rect);
  if (lead === null && itemOnly(own.text)) {
    const start = places.rowStart(w);
    lead = start === null ? null : places.aboveOf(start);
  }
  return lead === null ? own : joined(lead, own);
}

/**
 * A widget's own words on its band: a checkbox's after it, a radio group's lead, any other field's before it, read
 * with its row's lead when it stands on a row of buttons and names nothing by itself ("3 [ ] [Form ____]"); else, for
 * the box of a button's option with no words between them, that option's words.
 */
export function ownWords(kind: FieldKind, places: PagePlaces, w: PlaceWidget): Found | null {
  if (kind === "checkbox") return buttonPlace(places, w);
  if (kind === "radio") return leadOf(places, w) ?? places.left(w);
  // A part with its own caption hung under it is a box of its own ("First name", "Middle name").
  const words = places.left(w) ?? (hungBelow(places, w) ? null : places.groupLeft(w));
  if (words !== null && itemOnly(words.text) && places.rowStart(w) !== null)
    return withLead(places, w, words, false);
  if (words !== null) return partOf(places, w, words);
  const prev = places.previous(w);
  if (prev?.button !== true || places.right(prev) !== null) return null;
  return buttonPlace(places, prev);
}

/**
 * Own words that name a part of something before them: "Date" after a box on its band is that box's date ("17a.
 * Applicant's Signature: Date"); a short caption under an item's line is a part of that item.
 */
function partOf(places: PagePlaces, w: PlaceWidget, words: Found): Found {
  const prev = places.previous(w);
  const theirs = prev === null || prev.button ? null : places.left(prev);
  if (OPTION.test(words.text.trim()) && theirs !== null && !itemOnly(theirs.text))
    return joined(theirs, words);
  const item = underItem(places, words);
  return item === null ? words : joined(item, words);
}

/**
 * A caption of a word or two and a colon, under an item's line at its left edge with only such captions between,
 * names a part of that item: "6d Identification document(s) submitted" over "Issued by:" over "Number:".
 */
function underItem(places: PagePlaces, words: Found): Found | null {
  const p = words.pieces[0];
  if (words.pieces.length !== 1 || p === undefined || !/^\S+(?: \S+)?:$/u.test(p.text)) return null;
  let at = p;
  for (let k = 0; k < 3; k++) {
    const a = at;
    const up = places.pieces
      .filter(
        (q) =>
          Math.abs(q.rect.x0 - a.rect.x0) <= SAME_EDGE &&
          q.rect.bottom <= a.rect.top + 1 &&
          a.rect.top - q.rect.bottom <= UNDER_ITEM_EM * a.size,
      )
      .sort((x, y) => y.rect.bottom - x.rect.bottom)[0];
    if (up === undefined) return null;
    const item = itemBefore(places, up);
    if (item !== null) return found("left", [item, up], up, words.distance, words.limit);
    if (!up.text.endsWith(":")) return null;
    at = up;
  }
  return null;
}
