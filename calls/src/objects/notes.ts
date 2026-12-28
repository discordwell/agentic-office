// What a call says of its typed edits beside their changes: a size other than the one asked, and what Word keeps no
// revision of.
import type { AnchorId } from "@agentic-office/types";
import { sectionsOf } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Told } from "../notes.ts";
import type { Asked } from "./asked.ts";
import { chartNotes } from "./chart-notes.ts";
import { outgrown } from "./pages.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";

type Pictured = Extract<Asked, { k: "picture" | "new_picture" | "chart" }>;

/** `by`: the block each edit made. `was`: a line's own in the file given. `lineNow`: the line of the file given back that a block is on. */
export function objectNotes(
  asked: readonly Asked[],
  by: ReadonlyMap<AnchorId, readonly number[]>,
  before: Layout,
  after: Layout,
  lineNow: (anchor: AnchorId) => Laid | undefined,
  was: ReadonlyMap<Laid, Laid>,
  tracked: boolean,
): Told[] {
  const now = (a: Pictured): PictureAt | undefined => {
    const made = a.k !== "new_picture" ? a.of.anchor : [...by].find(([, edits]) => edits.includes(a.edit))?.[0];
    const line = made === undefined ? undefined : lineNow(made);
    const on = line === undefined ? [] : (picturesOn(after).get(line) ?? []);
    // A row's pictures are those of its cells' paragraphs, each of which counts its own.
    return a.k !== "new_picture" ? on[(picturesOn(before).get(a.of.line) ?? []).findIndex((p) => p.picture.id === a.of.picture.id)] : on[0];
  };
  const pictures = asked.flatMap((a): Told[] => {
    if (a.k !== "picture" && a.k !== "new_picture" && a.k !== "chart") return [];
    const p = now(a);
    if (p === undefined) return [];
    if (a.k === "chart") return chartNotes(a, before, after, p, tracked);
    const { width, height } = p.picture;
    const line = p.line.line;
    const high = a.k === "picture" ? a.height : undefined;
    const less = (a.width !== undefined && width < a.width - 0.5) || (high !== undefined && height < high - 0.5);
    const asks = [a.width === undefined ? [] : [`${a.width} pt wide`], high === undefined ? [] : [`${high} pt high`]].flat().join(" and ");
    const fitted = `The picture is ${width} × ${height} pt and not ${asks}: the text there has no more room.`;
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
function listNotes(asked: readonly Asked[], by: ReadonlyMap<AnchorId, readonly number[]>, lineNow: (anchor: AnchorId) => Laid | undefined, tracked: boolean): Told[] {
  return asked.flatMap((a): Told[] => {
    if (a.k !== "contents") return [];
    const line = [...by].flatMap(([anchor, edits]) => (edits.includes(a.edit) ? (lineNow(anchor)?.line ?? []) : []))[0] ?? null;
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
  const styles = tracked && asked.some((a) => a.k === "look" || a.k === "new_style");
  const heads = tracked && asked.some((a) => a.k === "head");
  const numbers = tracked && asked.some((a) => (a.k === "page" || a.k === "section") && a.page.numbersFrom !== undefined);
  const said = new Map(after.lines.map((l) => [l.line as string, l.text.replace(/^\[[^\]]*\] ?/u, "")]));
  /** The first or even pages that are apart and show nothing, where an edit gives the other pages of their section some. */
  const blank = (["header", "footer"] as const).flatMap((head) =>
    (["first", "even"] as const).flatMap((pages) => {
      const at = sectionsOf(after).flatMap(({ heads: shown }, k) => {
        const asks = asked.some((a) => a.k === "head" && a.which === head && a.pages === "all" && (a.section === undefined || a.section === k + 1));
        return asks && shown.some((h) => h.head === head && h.pages === pages && h.lines.every((l) => said.get(l) === "")) ? [k + 1] : [];
      });
      const name = pages === "first" ? "first page" : "even pages";
      return at.length === 0 ? [] : [`The ${name} of section ${at.join(", ")} ${pages === "first" ? "is" : "are"} apart and ${pages === "first" ? "shows" : "show"} no ${head}: { head: "${head}", pages: "${pages}", text } gives one.`];
    }),
  );
  return [
    ...wide.map(({ line, what, width, text }) => ({
      code: "too_wide",
      line: line.line,
      said: `The ${what} is ${width} pt wide, and the text of its page ${text} pt now: it stands out into the margin or off the page.`,
    })),
    ...(styles ? [{ code: "not_tracked", line: null, said: "Word tracks no change of a style, so `reject` leaves its look as it is now." }] : []),
    ...blank.map((why) => ({ code: "page_blank", line: null, said: why })),
    ...(numbers ? [{ code: "not_tracked", line: null, said: "Word tracks no change of the number a section's pages start from, so `reject` leaves it as it is now." }] : []),
    ...(heads
      ? [{ code: "not_tracked", line: null, said: "Word tracks no change of which headers and footers a section has: `reject` takes the words out of a new one and leaves it, empty." }]
      : []),
  ];
}
