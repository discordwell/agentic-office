// What the line of a new slide's add says after its title and its place: the number its first line names where its file's
// name puts it elsewhere, the anchors read as none, the number, date and
// footer that come with its layout, the words of its own date and footer, and the empty places it is made without.
import { q } from "./change.ts";
import { nameAt } from "./line-says.ts";

/** A line whose anchor the deck does not have, read as new: its anchor, and whether its box gave way to its layout's. */
export interface Unanchored {
  readonly anchor: string;
  readonly placed: boolean;
}

/** A new slide's `slide N`, its file, and where it lands: at `place` of `count`. */
export interface Numbered {
  readonly file: string;
  readonly asked: number | null;
  readonly place: number;
  readonly count: number;
}

/**
 * The add's words for a `slide N` that is not where the slide lands, with the file name that puts it there; "" for the
 * number of its place, or of the slide its file's name puts it after, as a copied first line holds.
 */
export function numberSaid({ file, asked, place, count }: Numbered): string {
  const after = Number(/^(?:.*\/)?(\d+)/u.exec(file)?.[1] ?? Number.NaN);
  if (asked === null || asked === place || asked === after) return "";
  const there =
    asked >= 1 && asked <= count
      ? `rename its file \`${nameAt(asked, place)}\` to put it at ${asked}`
      : `the deck has ${count} slides`;
  return `; it is slide ${place}, as its file's name says, and not the ${asked} of its first line: ${there}`;
}

/** The add's words for the lines whose anchors the deck does not have, read as new pieces without them; "" for none. */
export function foreignSaid(lines: readonly Unanchored[]): string {
  if (lines.length === 0) return "";
  const list = lines.map((x) => `{${x.anchor}}`);
  const named =
    list.length === 1 ? list[0] : `${list.slice(0, -1).join(", ")} and ${list.at(-1) ?? ""}`;
  const [is, read, them] =
    list.length === 1
      ? ["is no anchor", "its line is", "it"]
      : ["are no anchors", "their lines are", "them"];
  const placed = lines.some((x) => x.placed) ? ", a placeholder in its layout's place" : "";
  return `; ${named} ${is} of this deck: ${read} read as new pieces without ${them}${placed}`;
}

/** The add's words for the number, date and footer lines that ask what the slide gets with its layout; "" for none. */
export function comesSaid(lines: readonly string[]): string {
  const names = [...new Set(lines)];
  if (names.length === 0) return "";
  const one = names.length === 1;
  const list = one ? names[0] : `${names.slice(0, -1).join(", ")} and ${names.at(-1) ?? ""}`;
  return `; its ${list} ${one ? "comes" : "come"} with the layout, ${one ? "its line" : "their lines"} now the slide's own`;
}

/** The add's words for the date and footer whose words its lines give; "" for none. */
export const wordsSaid = (fill: Readonly<Record<string, unknown>>): string =>
  ["date", "footer"]
    .flatMap((n) => (typeof fill[n] === "string" ? [`; its ${n} ${q(fill[n])}`] : []))
    .join("");

/** The words of a change for the places it leaves out: "; its empty subtitle is left out"; "" for none. */
export function leftOutSaid(names: readonly string[]): string {
  if (names.length === 0) return "";
  const list = names.length === 1 ? names[0] : `${names.slice(0, -1).join(", ")} and ${names.at(-1) ?? ""}`;
  return `; its empty ${list} ${names.length === 1 ? "is" : "are"} left out`;
}
