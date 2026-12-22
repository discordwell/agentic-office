// What master.md and a save's receipt say of a small picture on the masters that stands where words do: a ⚑ where it
// runs past the slide's edge or a title's or a body's words run into it, a plain note where it only stands in a place whose words do not reach it now,
// each with the place that is free for it.
import { q } from "./change.ts";
import type { OwnPiece } from "./master-facts.ts";
import type { Offered } from "./master-room.ts";
import type { Words } from "./master-seen.ts";
import { boxSaid, slidesSaid } from "./say-inches.ts";

/** More of either than this is counted, not listed. */
const LISTED = 4;
const list = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

const freeSaid = (o: Offered): string =>
  `${o.ofPlaces ? "clear on every slide" : "clear of what the slides hold now"} at \`${boxSaid(o.box)}\` (${o.corner})`;

const offer = (o: Offered | null): string =>
  o === null ? "no corner of the slides is clear for it at half its size" : `it is ${freeSaid(o)}`;

/** `the words of {a1b2c3} on slide 4`, or of how many pieces on which slides. */
function whose(ws: readonly Words[]): string {
  const slides = slidesSaid([...new Set(ws.map((w) => w.slide))].sort((a, b) => a - b));
  const anchors = ws.flatMap((w) => (w.anchor === null ? [] : [`{${w.anchor}}`]));
  const of = anchors.length > LISTED || anchors.length === 0 ? `${ws.length} pieces` : list(anchors);
  return `the words of ${of} on ${slides} run into it`;
}

/** `the title's place of the layout "Title Only"`, a place's name once with the layouts it is so on. */
function places(p: OwnPiece): string {
  const names = [...new Set(p.seen.stands.map((s) => s.place))];
  const layouts = [...new Set(p.seen.stands.map((s) => s.layout))];
  const of =
    layouts.length > LISTED
      ? `${layouts.length} layouts the slides use`
      : `the layout${layouts.length === 1 ? "" : "s"} ${layouts.map((l) => q(l)).join(", ")}`;
  return `the ${list(names)} place${names.length === 1 ? "" : "s"} of ${of}`;
}

/** Its ⚑: past an edge of the slide, else a title's or a body's words that run into it; null for neither. */
export function metFlag(p: OwnPiece): string | null {
  const { past, words, free } = p.seen;
  if (past !== null)
    return `it runs ${past.by.toFixed(2)} in past the slide's ${past.side} edge: ${offer(free)}`;
  const placed = words.filter((w) => w.placed);
  if (placed.length === 0) return null;
  const smaller = free === null ? "a smaller picture or fewer words there" : "or use fewer words there";
  return `${whose(placed)}: ${free === null ? `${smaller}, as ${offer(free)}` : `${offer(free)}, ${smaller}`}`;
}

/** What else it meets: words the slides' own files name, or a place whose words do not reach it now. */
export function metNote(p: OwnPiece): string | null {
  const { words, stands, free } = p.seen;
  if (metFlag(p) !== null) return null;
  const said = [
    ...(words.length === 0 ? [] : [whose(words)]),
    ...(stands.length === 0 ? [] : [`it stands in ${places(p)}, where longer words would run into it`]),
  ];
  return said.length === 0 ? null : `${said.join("; ")}; ${offer(free)}`;
}
