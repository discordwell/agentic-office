// Which header and footer lines put their last tabbed words at a right tab stop that is not at the right edge of the
// text of a section that shows them, as one stop set for a portrait page falls short on a landscape section's, and the
// stops that fit that section. A stop a little off the edge is as its author set it.
import type { PageKind } from "@agentic-office/contracts";
import { readStops, stopsOver, styleStops, type Stop } from "../styles/index.ts";
import { child, sectionProps, setupOf, type Story, type WDoc, type WPara } from "../wml/index.ts";
import { tabsIn } from "./format-paragraph.ts";

/** A stop off the text's edge by no more than this, a quarter inch in twentieths of a point, is set so. */
const ON_PURPOSE = 360;

/** A header or footer line whose right stop is off the edge of a section's text; lengths in points. */
export interface OffStop {
  readonly which: "header" | "footer";
  readonly pages: PageKind;
  readonly section: number;
  /** Whether the section shows the section before's. */
  readonly linked: boolean;
  /** Another section shows the line and its stop fits that one. */
  readonly fitsElsewhere: boolean;
  /** The line's place among the story's paragraphs, from 0, and how many the story has. */
  readonly line: number;
  readonly lines: number;
  readonly stop: number;
  /** How wide the section's text is. */
  readonly text: number;
  /** The stops to write: a centre one at the text's middle where it was at the old one's, the right one at its edge. */
  readonly fit: readonly { readonly pos: number; readonly align: "left" | "center" | "right" | "decimal" }[];
}

const ALIGN: Readonly<Record<string, OffStop["fit"][number]["align"]>> = {
  center: "center",
  right: "right",
  end: "right",
  decimal: "decimal",
};
const points = (twips: number): number => Math.round(twips / 2) / 10;

/** The stops the line's tabs stand at, one each; none where a tab has none. */
export function stopsReached(wdoc: WDoc, story: Story, p: WPara): readonly Stop[] {
  const tabs = tabsIn(p.pieces);
  const pPr = child(story.named, p.at, "w:pPr");
  const own = stopsOver(styleStops(wdoc.sheet, p.styleId), readStops(story.named, pPr));
  const used = own.filter((s) => s.val !== "bar").slice(0, tabs);
  return used.length === tabs ? used : [];
}

/** The stops the line's tabs stand at; null where it has no tab, or the last is no right stop. */
function stopsUsed(wdoc: WDoc, story: Story, p: WPara): readonly Stop[] | null {
  const used = stopsReached(wdoc, story, p);
  return ALIGN[used.at(-1)?.val ?? ""] === "right" ? used : null;
}

/** `used` made to fit a text `text` twips wide. */
function fitted(used: readonly Stop[], text: number): OffStop["fit"] {
  const edge = used.at(-1)?.pos ?? text;
  return used.map((s, k) => {
    const align = ALIGN[s.val] ?? "left";
    const middle = align === "center" && Math.abs(s.pos - edge / 2) <= ON_PURPOSE;
    const pos = k === used.length - 1 ? text : middle ? text / 2 : s.pos;
    return { pos: points(pos), align };
  });
}

/** The header and footer lines whose right stop is off the edge of a section's text, each on the first section so. */
export function offStops(wdoc: WDoc): OffStop[] {
  const main = wdoc.stories.find((s) => s.scope === "body")?.named;
  if (main === undefined) return [];
  const texts = sectionProps(main).map((s) => {
    const { width, margins } = setupOf(main, s);
    return width - margins.left - margins.right;
  });
  return wdoc.stories.flatMap((story) => {
    const paras = story.blocks.flatMap((b) => (b.k === "p" ? [b] : []));
    return paras.flatMap((p, line): OffStop[] => {
      const used = story.shows === undefined ? null : stopsUsed(wdoc, story, p);
      const stop = used?.at(-1)?.pos;
      if (used === null || stop === undefined) return [];
      const off = (section: number): boolean =>
        Math.abs((texts[section - 1] ?? stop) - stop) > ON_PURPOSE;
      const shows = story.shows ?? [];
      return shows.flatMap((at) => {
        const text = texts[at.section - 1] ?? 0;
        // A section after one like it that shows the same line takes what that one is given.
        const same = at.linked && texts[at.section - 2] === text && shows.some((x) => x.section === at.section - 1);
        if (!off(at.section) || same) return [];
        return [
          {
            which: story.scope.startsWith("hdr") ? "header" : "footer",
            pages: at.pages,
            section: at.section,
            linked: at.linked,
            fitsElsewhere: shows.some((x) => !off(x.section)),
            line,
            lines: story.blocks.length,
            stop: points(stop),
            text: points(text),
            fit: fitted(used, text),
          },
        ];
      });
    });
  });
}
