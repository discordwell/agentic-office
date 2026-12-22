// The kinds of piece the deck's slides hold, by the name their lines start with (`rounded rectangle`), and the guide's
// route to one of the deck's own: a save adds no such shape by a new line, while a slide's file copied to a new name
// makes a slide with every shape it holds, its fill and outline kept, whose words the copy's lines then change.
import { allPieces, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { COMES } from "./comes.ts";

/** The name a piece's line starts with: its kind, or a placeholder's name. */
export const nameOf = (p: { readonly label: string }): string => p.label.split(" · ")[0] ?? "";

/** A piece's name with its article: "a rectangle", "an oval". */
export const aNamed = (name: string): string => `${/^[aeio]/iu.test(name) ? "an" : "a"} ${name}`;

/** `table 4 × 3`, as a table's line names it in the folder; a new one's line says `table` alone. */
export const SIZED_TABLE: RegExp = /(?:^| · )table \d+ × \d+$/u;

/**
 * Whether a save copies a piece whole, to another slide too (deck.place `copy.on`): a shape, text box, picture, table or
 * line, or a group of these. A chart, an object, a placeholder's words and a slide's number, date and footer are
 * their slide's own; `places`: the placeholders the layouts name.
 */
export function copiesWhole(p: PieceNode, places: ReadonlySet<string>): boolean {
  const name = nameOf(p);
  if (COMES.has(name) || p.chart !== null) return false;
  if (p.facts.some((f) => /^(?:kept as is|read only)\b/u.test(f))) return false;
  if (places.has(name) && p.rows.length === 0 && !/ · picture\b/u.test(p.label)) return false;
  return p.members.every((m) => copiesWhole(m, places));
}

/** The slides' files that hold a piece of each kind, by its name, members of groups among them. */
export function kindsHeld(docs: readonly (readonly [string, SlideDoc])[]): Map<string, string[]> {
  const out = new Map<string, string[]>();
  for (const [file, doc] of docs)
    for (const name of new Set(allPieces(doc.pieces).map(nameOf)))
      out.set(name, [...(out.get(name) ?? []), file]);
  return out;
}

/** The copy route to the deck's own `name`, naming up to three of the files that hold one. */
export const copyRoute = (name: string, held: readonly string[]): string =>
  `a slide with the deck's own ${name} is a copy of a slide's file that holds one (${held.slice(0, 3).join(", ")}): copy it to a new name and change its words`;
