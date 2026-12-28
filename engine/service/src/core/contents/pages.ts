// The number a drawn page shows, as Word numbers pages: a page counts on from the page before, unless the section at
// its top is new there and its w:pgNumType restarts the count; a heading's page is written in the number format of the
// section that holds it. Chapter numbers before the page number (w:chapStyle) are not written.
import type { AnchorId } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { formatNumber } from "../styles/index.ts";
import { attr, child, intAttr, type Named } from "../wml/names.ts";
import { sectionProps } from "../wml/page-setup.ts";

interface Numbering {
  readonly start: number | null;
  readonly fmt: string;
  readonly chapter: boolean;
  /** It starts on a page of its own. */
  readonly apart: boolean;
}

function numberingOf(n: Named, sect: number | undefined): Numbering {
  const el = sect === undefined ? -1 : child(n, sect, "w:pgNumType");
  const type = sect === undefined ? undefined : attr(n, child(n, sect, "w:type"), "w", "val");
  const apart = type !== "continuous" && type !== "nextColumn";
  if (el < 0) return { start: null, fmt: "decimal", chapter: false, apart };
  return {
    start: intAttr(n, el, "w", "start"),
    fmt: attr(n, el, "w", "fmt") ?? "decimal",
    chapter: attr(n, el, "w", "chapStyle") !== undefined,
    apart,
  };
}

/** The token a view block starts at. */
function tokenOf(b: ViewBlock): number {
  const s = b.source;
  if (s.k === "tbl") return s.table.at;
  if (s.k === "row") return s.cell?.at ?? s.row.at;
  if (s.k === "sdt") return s.sdt.at;
  return s.para.at;
}

/**
 * Each body block's page as its number reads: `drawn` gives the page a layout drew a block's anchor on, counted from
 * 1, null where it is not known, and a block it leaves out lies on the page of the block before. Null in a section whose
 * numbering this does not write; else undefined where the number is not known: before the first page drawn, every block
 * where `drawn` is empty, and from a section that starts the count anew on a page not known.
 */
export function pageLabels(
  n: Named,
  blocks: readonly ViewBlock[],
  anchors: readonly (AnchorId | undefined)[],
  drawn: ReadonlyMap<AnchorId, number | null>,
): (string | null | undefined)[] {
  const sects = sectionProps(n);
  const numbering =
    sects.length === 0 ? [numberingOf(n, undefined)] : sects.map((s) => numberingOf(n, s));
  let section = 0;
  let page: number | null | undefined;
  const at = blocks.map((b, i) => {
    // A section ends with the paragraph that holds its properties, which come before that paragraph's runs.
    while (section < sects.length - 1 && (sects[section] ?? 0) < tokenOf(b)) section++;
    const anchor = anchors[i];
    const own = anchor === undefined ? undefined : drawn.get(anchor);
    if (own !== undefined) page = own;
    return { section, page };
  });
  const top = new Map<number, number>();
  let last = 0;
  for (const x of at)
    if (x.page !== undefined && x.page !== null) {
      if (!top.has(x.page)) top.set(x.page, x.section);
      last = Math.max(last, x.page);
    }
  const count: number[] = [];
  let before = -1;
  for (let p = 1; p <= last; p++) {
    const s = top.get(p) ?? before;
    const restart = s === before ? null : (numbering[s]?.start ?? null);
    count[p] = restart ?? (p === 1 ? 1 : (count[p - 1] ?? 0) + 1);
    before = s;
  }
  let counted = true;
  return at.map((x, i) => {
    const nb = numbering[x.section];
    const above = at[i - 1];
    if (above !== undefined && above.section !== x.section && nb !== undefined && nb.start !== null) counted = x.page !== null && (nb.apart || above.page !== null);
    if (nb === undefined || nb.chapter || formatNumber(nb.fmt, 1, null) === null) return null;
    return x.page === undefined || x.page === null || !counted ? undefined : formatNumber(nb.fmt, count[x.page] ?? 0, null);
  });
}
