// The blank pages of a page list, each as a page of a source the page writer takes: of the paper and way up its line
// says, and in what it does not say as the page beside it, the one before it in the list or else the one after.
import type { AskedPage, FileId, HandoutPaper, ListedPage } from "@agentic-office/types";
import { blankSource, type PagesSource } from "../../core/pdf/pages/index.ts";
import { displaySize, type PageNode } from "../../core/pdf/read/index.ts";

/** Each paper upright, in points. */
const PAPERS: Readonly<Record<HandoutPaper, readonly [number, number]>> = {
  A4: [595.276, 841.89],
  Letter: [612, 792],
};

/** The page a listed one is taken from. */
export type NodeOf = (l: ListedPage) => Pick<PageNode, "boxes" | "rotate"> | undefined;

/** The size a taken page is shown in, turned as the list turns it. */
function shownSize(l: ListedPage, nodeOf: NodeOf): readonly [number, number] | null {
  const node = nodeOf(l);
  if (node === undefined) return null;
  const { w, h } = displaySize(node);
  return l.turn % 180 === 0 ? [w, h] : [h, w];
}

function sizeAt(pages: readonly AskedPage[], i: number, nodeOf: NodeOf): readonly [number, number] {
  const l = pages[i];
  if (l !== undefined && "blank" in l && l.blank.size !== undefined) return l.blank.size;
  const [paper, landscape] = l !== undefined && "blank" in l ? [l.blank.paper, l.blank.landscape] : [null, null];
  const beside = [...pages.slice(0, i).reverse(), ...pages.slice(i + 1)].flatMap((p) => ("blank" in p ? [] : [shownSize(p, nodeOf)]));
  const near = beside.find((s) => s !== null) ?? PAPERS.A4;
  const [w, h] = paper === null ? near : PAPERS[paper];
  const wide = landscape ?? near[0] > near[1];
  return wide === w > h ? [w, h] : [h, w];
}

/** The list with a source's page in each blank one's place, and those sources put into `attached`. */
export async function blanksMade(
  pages: readonly AskedPage[],
  attached: Map<FileId, PagesSource>,
  nodeOf: NodeOf,
): Promise<ListedPage[]> {
  const out: ListedPage[] = [];
  for (const [i, l] of pages.entries()) {
    if (!("blank" in l)) {
      out.push(l);
      continue;
    }
    const [w, h] = sizeAt(pages, i, nodeOf);
    const file = `blank ${w} ${h}` as FileId;
    if (!attached.has(file)) attached.set(file, await blankSource(w, h));
    out.push({ file, page: 1, turn: 0 });
  }
  return out;
}
