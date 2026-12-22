// Why a line of a new slide's file is not the slide's: it names a placeholder its layout does not have, or a piece of
// another slide, or one the deck has nowhere.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";
import type { Placing } from "./comes.ts";
import { copiesWhole, copyRoute } from "./kinds.ts";

export type Layouts = Readonly<Record<string, readonly string[]>>;

/**
 * Why a placeholder's line is not the new slide's: its layout has no such placeholder. What a slide of the layout
 * holds, and the layouts that have the placeholder.
 */
export function noPlace(name: string, layout: string, layouts: Layouts, held: readonly string[] = []): string {
  const places = layouts[layout] ?? [];
  const holds = places.length === 0 ? "" : `its ${places.join(", ")} and `;
  const others = Object.keys(layouts).filter((l) => layouts[l]?.includes(name) === true);
  const or =
    others.length === 0
      ? ""
      : `, or give the head a layout that has it: ${others.map((l) => `"${l}"`).join(", ")}`;
  const none = `the layout "${layout}" has no ${q(name)} placeholder`;
  // A shape the deck draws and no layout places: the copy of a slide that holds one gives the deck's own.
  if (others.length === 0 && held.length > 0)
    return `${none}, and a save adds no ${name} by a new line: ${copyRoute(name, held)}. For words in a box of their own, write a new \`text box\` line with no anchor`;
  return `${none}: a slide of it holds ${holds}the new pieces you add. Write the words as a new \`text box\`, \`table\`, \`chart\` or \`picture\` line with no anchor${or}`;
}

/** Whether `name` is a placeholder of a layout of the deck. */
export const isPlace = (name: string, layouts: Layouts): boolean =>
  Object.values(layouts).some((places) => places.includes(name));

/** Why a piece line of a new slide is not read as new. */
export function notNew(p: PieceNode, foreign: boolean, layout: string, base: Placing): string {
  const { layouts } = base;
  const name = p.label.split(" · ")[0] ?? "";
  const anchor = `{${p.anchor ?? ""}}`;
  if (isPlace(name, layouts))
    return `${anchor} is ${foreign ? "no anchor of this deck" : "a piece of another slide"}, and ${noPlace(name, layout, layouts)}`;
  // Its own lines gone from there, or it would be copied (whole-copy.ts).
  if (!foreign && copiesWhole(p, new Set(Object.values(layouts).flat())))
    return `${anchor} is a piece of another slide, and a save moves none to a slide it adds: its own lines are back there, so save again as it stands, and these lines, with their anchors or without, are written as a copy of it here`;
  return foreign
    ? `${anchor} is no anchor of this deck, and ${q(name)} is no piece a new slide takes: write it as a placeholder's line, \`title: words\`, or a new \`table\`, \`chart\`, \`picture\` or \`text box\` line, with no anchor`
    : `${anchor} is a piece of another slide: a new slide takes its placeholders' words and new pieces, not a copy of a chart or of another slide's placeholder`;
}
