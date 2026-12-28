// What a call says of its typed edits beside their changes: a size other than the one asked, and what Word keeps no
// revision of.
import type { AnchorId } from "@agentic-office/types";
import type { Laid, Layout } from "../layout.ts";
import type { Told } from "../notes.ts";
import type { Asked } from "./asked.ts";
import { chartsOn, formulasSaid, labelsLeft, noWorkbook } from "./charts.ts";
import { outgrown } from "./pages.ts";
import { picturesOn, type PictureAt } from "./pictures.ts";
import type { Wrote } from "./write.ts";

/** `by`: the block each edit made. `was`: a line's own in the file given. `lineNow`: the line of the file given back that a block is on. */
export function objectNotes(
  asked: readonly Asked[],
  by: Wrote["by"],
  before: Layout,
  after: Layout,
  lineNow: (anchor: AnchorId) => Laid | undefined,
  was: ReadonlyMap<Laid, Laid>,
  tracked: boolean,
): Told[] {
  const now = (a: Asked): PictureAt | undefined => {
    const made = by.findLast(([, edit]) => edit === a.edit)?.[0];
    const line = made === undefined ? undefined : lineNow(made);
    const on = line === undefined ? [] : (picturesOn(after).get(line) ?? []);
    if (a.k !== "picture" && a.k !== "chart") return on[0];
    // A row's pictures are those of its cells' paragraphs, each of which counts its own.
    const own = [...on].filter((p) => p.nth === a.of.nth);
    return own[(picturesOn(before).get(a.of.line) ?? []).filter((p) => p.nth === a.of.nth).findIndex((p) => p.picture.id === a.of.picture.id)];
  };
  const pictures = asked.flatMap((a): Told[] => {
    if (a.k !== "picture" && a.k !== "new_picture" && a.k !== "chart") return [];
    const p = now(a);
    if (p === undefined) return [];
    const { width, height } = p.picture;
    const line = p.line.line;
    if (a.k === "chart") {
      const chart = chartsOn(after).get(p.line)?.find((c) => c.picture.id === p.picture.id);
      const figures = chart !== undefined && (a.categories !== undefined || a.series !== undefined);
      const left = figures ? noWorkbook(after, chart) : null;
      const labels = figures ? labelsLeft(a.of, chart) : null;
      return [
        ...(left === null ? [] : [{ code: "chart_no_workbook", line, said: left }]),
        ...(labels === null ? [] : [{ code: "chart_labels_left", line, said: labels }]),
        ...(figures ? formulasSaid(before, a.of, after, chart).map((x) => ({ ...x, line })) : []),
        ...(tracked ? [{ code: "not_tracked", line, said: "Word tracks no change of a chart, so `reject` leaves this one as it is now." }] : []),
      ];
    }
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
  return [...pictures, ...pageNotes(asked, before, after, was, tracked)];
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
