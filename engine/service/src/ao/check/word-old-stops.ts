// Tab stops at the edge or the middle of a Word file's text that a change of its paper or its margins left where the
// text ended before: a footer's page number then ends short of the margin, or past it.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, readStops, sectionProps, setupOf, stopsReached, styleChain, viewOf, type Named, type Story, type WDoc, type WPara } from "../../core/index.ts";
import { wordsAt } from "./word-tokens.ts";

/** Places this near each other, in twentieths of a point, are one: programs round a width given in centimetres. */
const ONE = 20;
const isAt = (a: number, b: number): boolean => Math.abs(a - b) <= ONE;

export interface OldStop {
  readonly on: "header" | "footer" | "text";
  /** The first words of its line. */
  readonly said: string;
  readonly align: "right" | "center";
  /** Where it stands and where it stood right, in twentieths of a point, and how wide the text is now. */
  readonly pos: number;
  readonly to: number;
  readonly text: number;
  /** The name of the style that holds it; null for one of the line's own. */
  readonly style: string | null;
}

const ON: Readonly<Record<string, OldStop["on"]>> = { hdr: "header", ftr: "footer", body: "text" };
const onOf = (story: Story): OldStop["on"] | undefined => ON[/^[a-z]+/u.exec(story.scope)?.[0] ?? ""];
const ALIGN: Readonly<Record<string, OldStop["align"]>> = { right: "right", end: "right", center: "center" };

interface Section {
  readonly at: number;
  readonly text: number;
}
/** The sections by how wide their text is; none where one has columns, whose lines have a width of their own. */
function sectionsOf({ stories }: WDoc): readonly Section[] {
  const n = stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return [];
  const all = sectionProps(n).map((at) => {
    const [{ width, margins, columns }, mar] = [setupOf(n, at), child(n, at, "w:pgMar")];
    return { at, columns, text: width - margins.left - margins.right - (mar < 0 ? 0 : Number(attr(n, mar, "w", "gutter") ?? 0)) };
  });
  return all.some((s) => s.columns > 1) ? [] : all;
}

/** The one width that sections have; null where they differ. */
const oneOf = (widths: readonly (number | undefined)[]): number | null => {
  const [first] = widths;
  return first !== undefined && widths.every((w) => w !== undefined && isAt(w, first)) ? first : null;
};

/** The lines of a story that hold a tab, each with the numbers of the sections that show it. */
function linesOf(story: Story, sections: readonly Section[]): { readonly p: WPara; readonly shown: readonly number[] }[] {
  const shown = story.shows?.map((s) => s.section - 1);
  return story.blocks.flatMap((b) => (b.k === "p" ? [{ p: b, shown: shown ?? [sections.findIndex((s) => s.at > b.at)] }] : []));
}

/** The style that holds the stop at `pos` that a line stands at; null for the line itself. */
function holderOf({ sheet }: WDoc, n: Named, p: WPara, pos: number): string | null {
  if (readStops(n, child(n, p.at, "w:pPr")).some((s) => s.pos === pos)) return null;
  const style = styleChain(sheet, p.styleId ?? sheet.defaultParagraph).findLast((s) => s.stops.some((x) => x.pos === pos));
  return style?.name ?? p.styleId;
}

/** The stops of `now` that stand at the edge or the middle of the text as wide as it was in `was`, where it is no longer so wide. */
export function oldStops(was: OpenDocument, now: OpenDocument): OldStop[] {
  const [before, after] = [viewOf(was).wdoc, viewOf(now).wdoc];
  const [olds, news] = [sectionsOf(before), sectionsOf(after)];
  const usual = oneOf(olds.map((s) => s.text));
  const widthWas = (k: number): number | undefined => (olds.length === news.length ? olds[k]?.text : (usual ?? undefined));
  if (news.every((s, k) => isAt(widthWas(k) ?? s.text, s.text))) return [];
  const had = before.stories.flatMap((story) => linesOf(story, olds).flatMap(({ p }) => stopsReached(before, story, p).map((s) => ({ on: onOf(story), ...s }))));
  return after.stories.flatMap((story) => {
    const on = onOf(story);
    if (on === undefined) return [];
    return linesOf(story, news).flatMap(({ p, shown }): OldStop[] => {
      const [from, text] = [oneOf(shown.map(widthWas)), oneOf(shown.map((k) => news[k]?.text))];
      if (from === null || text === null || isAt(from, text)) return [];
      return stopsReached(after, story, p).flatMap((s): OldStop[] => {
        const align = ALIGN[s.val];
        const share = align === "center" ? 0.5 : 1;
        if (align === undefined || !isAt(s.pos, from * share) || !had.some((h) => h.on === on && h.val === s.val && isAt(h.pos, s.pos))) return [];
        const style = holderOf(after, story.named, p, s.pos);
        // A style's stop is right still for a section that is as wide as it was.
        if (style !== null && news.some((x) => isAt(x.text, from))) return [];
        return [{ on, said: wordsAt(story.named, p.at), align, pos: s.pos, to: Math.round(text * share), text, style }];
      });
    });
  });
}
