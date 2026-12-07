// The entries a table of contents should show: each heading its switches collect, in reading order, as its list label,
// its words and its page number, a tab between each. A page a layout gave is written; else the one the old entry of
// the same words showed; else the entry before's. The table is current when its entries read so now.
import type { OpenDocument } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { ViewBlock, ViewText } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import { paragraphStyleName } from "../styles/index.ts";
import type { WPara } from "../wml/index.ts";
import { tocFields, type TocField, type TocSwitches } from "./fields.ts";

export interface Entry {
  readonly level: number;
  /** In match notation: ⇥ a tab. */
  readonly text: string;
}

/** A heading's words as an entry shows them: no object, a tab or a break a space. */
export const words = (text: string): string =>
  text
    .replace(/⟦[^⟧]*⟧/gu, "")
    .replace(/[⇥↵\t\n]/gu, " ")
    .replace(/\s+/gu, " ")
    .trim();

function levelOf(sw: TocSwitches, b: ViewText): number | null {
  const styled = sw.styles.get(b.style.toLowerCase());
  if (styled !== undefined) return styled;
  const h = b.headingLevel;
  return sw.levels !== null && h !== null && h >= sw.levels[0] && h <= sw.levels[1] ? h : null;
}

/** The entries `f` should show, from the body's blocks; `anchorAt` names block i, `pages` a heading's page by it. */
export function wantedEntries(
  f: TocField,
  blocks: readonly ViewBlock[],
  anchorAt: (i: number) => AnchorId | undefined,
  pages: ReadonlyMap<AnchorId, number> | null,
): Entry[] {
  const own = new Set(f.paras.map((p) => p.at));
  const old = new Map(f.entries.map((e) => [words(e.words), e.page] as const));
  const out: Entry[] = [];
  let page = f.entries.find((e) => e.page !== "")?.page ?? "1";
  blocks.forEach((b, i) => {
    if (b.body.k !== "text" || b.source.k !== "p" || own.has(b.source.para.at)) return;
    const level = levelOf(f.switches, b.body);
    const text = words(b.body.text);
    if (level === null || text === "") return;
    const label = b.body.list?.label?.trim() ?? "";
    const key = label === "" ? text : `${label}⇥${text}`;
    const anchor = anchorAt(i);
    const given = anchor === undefined ? undefined : pages?.get(anchor);
    page = given === undefined ? (old.get(words(key)) ?? page) : String(given);
    const plain = f.switches.noPages;
    const bare = plain !== null && level >= plain[0] && level <= plain[1];
    out.push({ level, text: bare ? key : `${key}⇥${page}` });
  });
  return out;
}

/** Whether the field shows these entries now, their words compared space for space. */
export function showsNow(f: TocField, entries: readonly Entry[]): boolean {
  const now = f.entries.map((e) => words(e.page === "" ? e.words : `${e.words}⇥${e.page}`));
  return now.length === entries.length && entries.every((e, k) => words(e.text) === now[k]);
}

/**
 * The body's tables of contents a save can update: whether each shows its headings' entries now, its page numbers
 * as it shows them; none when the body holds none.
 */
export function contentsCurrent(doc: OpenDocument): boolean[] {
  const view = viewOf(doc);
  const story = view.wdoc.stories.find((s) => s.scope === "body");
  const blocks = view.stories.find((s) => s.scope === "body")?.blocks ?? [];
  if (story === undefined) return [];
  const name = (p: WPara): string => paragraphStyleName(view.wdoc.sheet, p.styleId);
  return tocFields(story.named, story.blocks, name)
    .filter((f) => f.unsupported === null)
    .map((f) =>
      showsNow(
        f,
        wantedEntries(f, blocks, () => undefined, null),
      ),
    );
}
