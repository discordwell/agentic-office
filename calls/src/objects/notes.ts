// What a call says of its typed edits beside their changes: a size other than the one asked, and what Word keeps no
// revision of.
import type { AnchorId } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Told } from "../notes.ts";
import type { Asked } from "./asked.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";

/** `by`: the block each edit made. `lineNow`: the line of the file given back that a block is on. */
export function objectNotes(
  asked: readonly Asked[],
  by: ReadonlyMap<AnchorId, number>,
  before: Layout,
  after: Layout,
  lineNow: (anchor: AnchorId) => Laid | undefined,
  tracked: boolean,
): Told[] {
  const now = (a: Asked): PictureAt | undefined => {
    const made = [...by].findLast(([, edit]) => edit === a.edit)?.[0];
    const line = made === undefined ? undefined : lineNow(made);
    const on = line === undefined ? [] : (picturesOn(after).get(line) ?? []);
    if (a.k === "new_picture") return on[0];
    // A row's pictures are those of its cells' paragraphs, each of which counts its own.
    const own = [...on].filter((p) => p.nth === a.of.nth);
    return own[(picturesOn(before).get(a.of.line) ?? []).filter((p) => p.nth === a.of.nth).indexOf(a.of)];
  };
  return asked.flatMap((a): Told[] => {
    const p = now(a);
    if (p === undefined) return [];
    const { width, height } = p.picture;
    const line = p.line.line;
    const less = a.width !== undefined && width < a.width - 0.5;
    const fitted = `The picture is ${width} × ${height} pt and not ${a.width} pt wide: the text there has no more room.`;
    const drawn = a.k === "picture" && tracked && (a.bytes !== null || a.width !== undefined || a.height !== undefined);
    return [
      ...(less ? [{ code: "picture_fitted", line, said: fitted, edit: a.edit }] : []),
      ...(drawn ? [{ code: "not_tracked", line, said: "Word tracks no change of a picture's size or file, so `reject` leaves this one as it is now." }] : []),
      ...(a.k === "picture" && tracked && a.alt !== undefined
        ? [{ code: "not_tracked", line, said: `Word tracks no change of an alt text, so \`reject\` leaves this as it is now: "${p.picture.alt}".` }]
        : []),
    ];
  });
}
