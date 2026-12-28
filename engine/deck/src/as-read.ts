// The agent's files as a pass of a save reads them: each chart's lines under it (chart-parted.ts), each slide's file
// with HTML's signs as what they show (signs.ts) and no spaces at its lines' ends (typed-signs.ts), bold typed beside
// words as their marks (line-looks.ts), its tables' rows as the folder writes them (bar-rows.ts), a paragraph after a ¶
// it typed on its own line (typed-paras.ts), with no spaces beside a ↵ it typed (typed-breaks.ts), its new lines by the
// folder's names (people-lines.ts), its layout's name as the deck has it (layout-name.ts), with the links a save writes
// (links.ts), its head line's anchor (heads.ts), the number, date and footer of a slide typed anew (typed-anew.ts), a
// standing piece's line that names another kind as a new piece's (kind-changed.ts), an anchor mistyped or made up
// (made-up.ts), its blocks' lines under them (flush.ts), a key typed twice in a composed piece (keys-twice.ts), its
// pieces' facts on their lines (typed-facts.ts), the pieces a line moves together at their new boxes (shifts.ts), a
// joined connector's box as the folder showed it (arrows-led.ts), each anchor on one line (repeats.ts), another slide's
// number, date and footer as the slide's own (foot-lines.ts), words put into a slide's first notes as typed there
// (first-notes.ts), a piece's or a paragraph's line typed again under its anchor (typed-again.ts), the line of a piece
// whose own lines were left under the title's back over them (line-lost.ts), a table typed again whole under its rows'
// anchors (rows-again.ts), a copied slide in the section it stands in (copied-sections.ts) and a section deck.md's list
// names anew on its slides' heads (sections-listed.ts); a new slide's lines read as another place than they name are
// said (new-places.ts), as are a chart's line that a later one takes the place of (set-once.ts) and a fact no block
// takes (block-facts.ts). A save's later pass, which writes the copied slides' other lines (copies.ts) and what the
// lines of the pieces it copied still ask (copy-lines.ts), reads those lines' files alone: a line of another file an
// earlier pass did not write was answered there, so it stays as it is in the folder, and is neither sent again nor said
// twice.
import { arrowsLed } from "./arrows-led.ts";
import { barRows } from "./bar-rows.ts";
import { blockFacts } from "./block-facts.ts";
import type { Noted } from "./change.ts";
import { chartsWhole } from "./chart-parted.ts";
import { copiedSections } from "./copied-sections.ts";
import { firstNotes } from "./first-notes.ts";
import { flushed } from "./flush.ts";
import { footLines } from "./foot-lines.ts";
import type { DeckBase } from "./folder.ts";
import { headed } from "./heads.ts";
import { keysTwice } from "./keys-twice.ts";
import { kindsChanged } from "./kind-changed.ts";
import { layoutsGiven, layoutsRead } from "./layout-name.ts";
import { linesLost } from "./line-lost.ts";
import { looksRead } from "./line-looks.ts";
import { linksRead } from "./links.ts";
import { anchorsMeant } from "./made-up.ts";
import { chartsRead, placesRead } from "./new-places.ts";
import { onceEach, type CopiedCells, type CopiedPieces } from "./repeats.ts";
import { peopleLines } from "./people-lines.ts";
import { rowsAgain } from "./rows-again.ts";
import { sectionsListed } from "./sections-listed.ts";
import { setOnce } from "./set-once.ts";
import { shiftsRead } from "./shifts.ts";
import { signsOff } from "./signs.ts";
import { typedAgain } from "./typed-again.ts";
import { placesKept, typedAnew } from "./typed-anew.ts";
import { closedBreaks } from "./typed-breaks.ts";
import { parasTyped } from "./typed-paras.ts";
import { signsRead } from "./typed-signs.ts";
import { factsOnLines } from "./typed-facts.ts";

export interface AsRead {
  readonly mine: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  /** Why a file is refused whole, by the file. */
  readonly refused: ReadonlyMap<string, string>;
  /** The files that stay in the folder as they are typed. */
  readonly whole: ReadonlyMap<string, string>;
  /** The cells a new row's or column's were copied from with their anchors, whose look they take. */
  readonly copied: CopiedCells;
  /** The pieces a new piece's lines were copied from with their anchors. */
  readonly pieces: CopiedPieces;
}

/**
 * `only`: the files a later pass writes; null in a first. `cut`: the pieces whose own lines the save's first did not
 * find. `there`: whether a line that names a file of this name finds one.
 */
export function asRead(
  base: DeckBase,
  given: ReadonlyMap<string, string>,
  only: ReadonlySet<string> | null,
  cut: ReadonlySet<string> = new Set(),
  there: (name: string) => boolean = () => false,
): AsRead {
  const charts = chartsWhole(base, given);
  const typed = charts.files;
  const html = signsOff(base, typed);
  const signs = signsRead(base, html.files);
  const looks = looksRead(base, signs.files);
  const rows = barRows(base, looks.files);
  const people = peopleLines(base, closedBreaks(base, parasTyped(base, rows.files)), there);
  const layouts = layoutsGiven(base, layoutsRead(base.layouts, people.files));
  const links = linksRead(base, layouts.files);
  const heads = headed(base, links.files);
  const anew = typedAnew(base, heads.files, heads.refused);
  const whole = new Set(anew.refused.keys());
  const kinds = kindsChanged(base, anew.files, whole);
  const meant = anchorsMeant(base, kinds.files);
  const lines = flushed(base, meant.files);
  const others = [...typed].filter(([f]) => only !== null && f.startsWith("slides/") && !only.has(f));
  const keys = keysTwice(base, lines.files);
  const facts = factsOnLines(base, keys.files);
  const led = arrowsLed(base, shiftsRead(base, facts.files));
  const read = onceEach(base, led.files, whole, cut);
  const feet = footLines(base, read.files, whole);
  const noteLines = firstNotes(base, feet.files, whole);
  const relaid = placesKept(base, noteLines, whole);
  const typedOver = typedAgain(base, relaid, whole);
  const lost = linesLost(base, typedOver.files, whole);
  const again = rowsAgain(base, lost.files, whole);
  const placed = copiedSections(base, again.files, whole);
  const mine = new Map(sectionsListed(base.files["deck.md"] ?? "", placed.files));
  if (only !== null) {
    for (const [f] of others) mine.delete(f);
    // A file of `only` that is not there is its slide's deletion, which waited for this pass (cut-later.ts).
    for (const s of base.slides) if (!mine.has(s.file) && !only.has(s.file)) mine.set(s.file, base.files[s.file] ?? "");
  }
  const refused = new Map([...anew.refused].filter(([f]) => mine.has(f) && !others.some(([o]) => o === f)));
  return {
    mine,
    noted: [
      ...charts.noted,
      ...html.noted,
      ...signs.noted,
      ...looks.noted,
      ...rows.noted,
      ...people.noted,
      ...layouts.noted,
      ...links.noted,
      ...heads.noted,
      ...anew.noted,
      ...kinds.noted,
      ...meant.noted,
      ...lines.noted,
      ...keys.noted,
      ...facts.noted,
      ...led.noted,
      ...placesRead(base, facts.files),
      ...chartsRead(base, facts.files),
      ...setOnce(base, facts.files),
      ...blockFacts(base, facts.files),
      ...read.noted,
      ...feet.noted,
      ...typedOver.noted,
      ...lost.noted,
      ...again.noted,
      ...placed.noted,
    ].filter(
      (n) => only === null || only.has(n.at.file),
    ),
    refused,
    whole: new Map([
      ...[...refused.keys()].map((f) => [f, typed.get(f) ?? ""] as const),
      ...others.filter(([f, text]) => text !== base.files[f]),
    ]),
    copied: read.copied,
    pieces: read.pieces,
  };
}
