// A piece's line written on another slide's file than its own. No op carries a piece into a slide that exists (a
// slide's duplicate copies the whole slide), so a save moves no piece from one slide to another: the line is not
// written, it is named with its piece's slide and what to write for a new piece in its place, and it holds the
// anchors on it, so the deletion of its own slide, whose file may be gone, waits for it (diff-deck.ts) and the slide
// stays with the piece.
import { allPieces, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Problem } from "./change.ts";
import { blockLines } from "./blocks.ts";
import { COMES } from "./comes.ts";
import type { SlideBase } from "./folder.ts";
import { boxText } from "./refits.ts";
import { anchorsUnder } from "./waits.ts";

/** Each base piece's slide, by its anchor, and whether the folder deletes that slide's file. */
export type Homes = ReadonlyMap<string, { readonly slide: SlideBase; readonly gone: boolean }>;

export function homesOf(
  slides: readonly { readonly slide: SlideBase; readonly doc: SlideDoc }[],
  deleted: ReadonlySet<string>,
): Homes {
  return new Map(
    slides.flatMap(({ slide, doc }) =>
      allPieces(doc.pieces).flatMap((p) =>
        p.anchor === null ? [] : [[p.anchor, { slide, gone: deleted.has(slide.anchor) }] as const],
      ),
    ),
  );
}

/** Its kind as its line names it, without its own name: `picture "Picture 4"` a picture. */
const nameOf = (p: PieceNode): string => (p.label.split(" · ")[0] ?? "").replace(/ ".*"$/u, "");

/** The piece's kind with its article: `a table`, `an oval`. */
const kindOf = (p: PieceNode): string => {
  const kind =
    p.rows.length > 0 ? "table" : p.chart !== null ? "chart" : p.members.length > 0 ? "group" : nameOf(p);
  return `${/^[aeiou]/u.test(kind) ? "an" : "a"} ${kind}`;
};

/** What to do with the lines of a piece another slide holds: a new piece like it here, or none. */
function anew(p: PieceNode): string {
  const name = nameOf(p);
  if (COMES.has(name)) return `Delete these lines: a slide's ${name} comes with its layout`;
  const box = p.box === null ? "x … y … w … h …" : boxText(p.box);
  const how =
    p.rows.length > 0
      ? `write \`${["table", box, ...p.facts].join(" · ")}\` in place of its line and delete the anchors on its rows`
      : name === "text box"
        ? `delete \`{${p.anchor ?? ""}} \` and the anchors under it, and the save adds it here as a new text box`
        : name === "picture"
          ? `write a new picture's line, \`picture · ${box}: <image file beside the deck>\`, with its \`alt:\` under it`
          : p.chart !== null
            ? `write \`chart column · ${box}\` (or bar, line, pie) in place of its line, with its \`categories:\` and \`series\` lines under it`
            : p.members.length > 0
              ? "write a new `pieces` block with its words, or a new text box"
              : `write its words on a line this slide has, or as a new text box, \`text box · ${box}: words\``;
  return `For ${kindOf(p)} like it on this slide, ${how}; else delete these lines`;
}

/** `now` without the pieces another slide holds in the base, each named among `problems` with what to write. */
export function elsewhere(
  file: string,
  slide: string,
  now: SlideDoc,
  homes: Homes,
  problems: Problem[],
): SlideDoc {
  const kept = (ps: readonly PieceNode[]): PieceNode[] =>
    ps.flatMap((p) => {
      const home = p.anchor === null ? undefined : homes.get(p.anchor);
      if (home === undefined || home.slide.anchor === slide)
        return [p.members.length === 0 ? p : { ...p, members: kept(p.members) }];
      const n = home.slide.number;
      const gone = home.gone ? `, and slide ${n} stays while they stand here` : "";
      problems.push({
        at: { file, line: p.line, lines: blockLines([p]) },
        why: `{${p.anchor ?? ""}} is ${kindOf(p)} of slide ${n} {${home.slide.anchor}}: a save moves no piece from one slide to another, so these lines are not written here${gone}. ${anew(p)}`,
        holds: anchorsUnder([p]),
      });
      return [];
    });
  return { ...now, pieces: kept(now.pieces) };
}
