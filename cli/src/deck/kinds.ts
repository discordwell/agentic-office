// The kinds of piece the deck's slides hold, by the name their lines start with (`rounded rectangle`), and the guide's
// route to one of the deck's own: a save adds no such shape by a new line, while a slide's file copied to a new name
// makes a slide with every shape it holds, its fill and outline kept, whose words the copy's lines then change.
import { allPieces, type SlideDoc } from "@agentic-office/service/ao/deck";

/** The name a piece's line starts with: its kind, or a placeholder's name. */
export const nameOf = (p: { readonly label: string }): string => p.label.split(" · ")[0] ?? "";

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
