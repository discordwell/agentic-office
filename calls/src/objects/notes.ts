// What a call says of its typed edits beside their changes: a size other than the one asked, and what Word keeps no
// revision of.
import type { AnchorId } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Told } from "../notes.ts";
import type { Asked } from "./asked.ts";
import { outgrown } from "./pages.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";

/** `by`: the block each edit made. `was`: a line's own in the file given. `lineNow`: the line of the file given back that a block is on. */
export function objectNotes(
  asked: readonly Asked[],
  by: ReadonlyMap<AnchorId, number>,
  before: Layout,
  after: Layout,
  lineNow: (anchor: AnchorId) => Laid | undefined,
  was: ReadonlyMap<Laid, Laid>,
  tracked: boolean,
): Told[] {
  const now = (a: Asked): PictureAt | undefined => {
    const made = [...by].findLast(([, edit]) => edit === a.edit)?.[0];
    const line = made === undefined ? undefined : lineNow(made);
    const on = line === undefined ? [] : (picturesOn(after).get(line) ?? []);
    if (a.k !== "picture") return on[0];
    // A row's pictures are those of its cells' paragraphs, each of which counts its own.
    const own = [...on].filter((p) => p.nth === a.of.nth);
    return own[(picturesOn(before).get(a.of.line) ?? []).filter((p) => p.nth === a.of.nth).indexOf(a.of)];
  };
  const pictures = asked.flatMap((a): Told[] => {
    if (a.k !== "picture" && a.k !== "new_picture") return [];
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
  return [...pictures, ...pageNotes(asked, before, after, was, tracked), ...listNotes(asked, by, lineNow, tracked)];
}

/** What a new list of contents does not know, and what a rejection of it leaves. */
function listNotes(asked: readonly Asked[], by: ReadonlyMap<AnchorId, number>, lineNow: (anchor: AnchorId) => Laid | undefined, tracked: boolean): Told[] {
  return asked.flatMap((a): Told[] => {
    if (a.k !== "contents") return [];
    const line = [...by].flatMap(([anchor, edit]) => (edit === a.edit ? (lineNow(anchor)?.line ?? []) : []))[0] ?? null;
    const what = "captions" in a.of ? "captions" : "headings";
    return [
      {
        code: "pages_unknown",
        line,
        said: "The list shows no page numbers yet, since only a program that draws the pages knows them. Word asks on opening whether to update the fields and then fills them in; F9 in the list does so at any time.",
      },
      ...(tracked
        ? [{ code: "not_tracked", line, said: `Word tracks no bookmark: \`reject\` takes the list out and leaves those on the ${what} it links to, which nobody sees.` }]
        : []),
    ];
  });
}

function pageNotes(asked: readonly Asked[], before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>, tracked: boolean): Told[] {
  const wide = asked.some((a) => a.k === "page" || a.k === "section") ? outgrown(before, after, was) : [];
  const heads = tracked && asked.some((a) => a.k === "head");
  return [
    ...wide.map(({ line, what, width, text }) => ({
      code: "too_wide",
      line: line.line,
      said: `The ${what} is ${width} pt wide, and the text of its page ${text} pt now: it stands out into the margin or off the page.`,
    })),
    ...(heads
      ? [{ code: "not_tracked", line: null, said: "Word tracks no change of which headers and footers a section has: `reject` takes the words out of a new one and leaves it, empty." }]
      : []),
  ];
}
