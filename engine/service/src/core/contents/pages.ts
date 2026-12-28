// The number a drawn page shows, as Word numbers pages: a page counts on from the page before, unless the section at
// its top is new there and its w:pgNumType restarts the count; a heading's page is written in the number format of the
// section that holds it. Chapter numbers before the page number (w:chapStyle) are not written.
import type { AnchorId } from "@agentic-office/types";
import type { ViewBlock } from "../projection/model.ts";
import { formatNumber } from "../styles/index.ts";
import { attr, child, intAttr, placesOf, type Named } from "../wml/names.ts";
import { sectionProps } from "../wml/page-setup.ts";

interface Numbering {
  readonly start: number | null;
  readonly fmt: string;
  readonly chapter: boolean;
  /** It starts on a page of its own, `side` an odd or an even one, before which Word leaves a page blank if need be. */
  readonly apart: boolean;
  readonly side: "odd" | "even" | null;
}

function numberingOf(n: Named, sect: number | undefined): Numbering {
  const el = sect === undefined ? -1 : child(n, sect, "w:pgNumType");
  const type = sect === undefined ? undefined : attr(n, child(n, sect, "w:type"), "w", "val");
  const apart = type !== "continuous" && type !== "nextColumn";
  const side = type === "oddPage" ? "odd" : type === "evenPage" ? "even" : null;
  if (el < 0) return { start: null, fmt: "decimal", chapter: false, apart, side };
  return {
    start: intAttr(n, el, "w", "start"),
    fmt: attr(n, el, "w", "fmt") ?? "decimal",
    chapter: attr(n, el, "w", "chapStyle") !== undefined,
    apart,
    side,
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

/** The number of the first page of a section, `next` being the one after the page before; a page left blank before it counts. */
function starts(nb: Numbering | undefined, next: number): number {
  const side = nb?.side ?? null;
  return nb?.start ?? (side === null || (next % 2 === 1) === (side === "odd") ? next : next + 1);
}

/** A page's number as section `nb` writes it; null where that is not done here. */
const written = (nb: Numbering | undefined, count: number): string | null => (nb === undefined || nb.chapter ? null : formatNumber(nb.fmt, count, null));

/**
 * The number of the page that each paragraph of the body stands on, by its token, as far as `page` proves it: the page of
 * some paragraphs, counted from 1 in a drawn file, null for one not known. A count is known from the page on which it
 * starts: the first one, and that of each section with a start of its own, or one on an odd or even page. A section that
 * starts a count in the middle of a page proves none after it: programs differ on what the next page then has.
 */
export function provenNumbers(n: Named, page: (paragraph: number) => number | null): (paragraph: number) => string | null {
  const sects = sectionProps(n);
  const numbering = sects.length === 0 ? [numberingOf(n, undefined)] : sects.map((s) => numberingOf(n, s));
  /** A section ends with the paragraph that holds its properties; what stands after the last is of it. */
  const sectionOf = (at: number): number => {
    const next = sects.findIndex((s) => s > at);
    return next < 0 ? numbering.length - 1 : next;
  };
  const firsts = new Map<number, number>();
  for (const at of placesOf(n, "w:p")) if (!firsts.has(sectionOf(at))) firsts.set(sectionOf(at), at);
  type Count = { readonly page: number; readonly number: number } | null;
  const counts: Count[] = [];
  let count: Count = { page: 1, number: numbering[0]?.start ?? 1 };
  numbering.forEach((nb, s) => {
    if (s > 0 && (nb.start !== null || (nb.apart && nb.side !== null))) {
      const first = firsts.get(s);
      const on = first === undefined ? null : page(first);
      if (!nb.apart || on === null) count = null;
      else if (nb.start !== null) count = { page: on, number: nb.start };
      else count = count === null ? null : { page: on, number: starts(nb, count.number + on - count.page) };
    }
    counts.push(count);
  });
  return (at) => {
    const s = sectionOf(at);
    const [from, on] = [counts[s] ?? null, page(at)];
    return from === null || on === null ? null : written(numbering[s], from.number + on - from.page);
  };
}

/**
 * Each body block's page as its number reads: `drawn` gives the page a layout drew a block's anchor on, counted from
 * 1, and a block it leaves out lies on the page of the block before. Null in a section whose numbering this does not
 * write; else undefined before the first page drawn, every block where `drawn` is empty.
 */
export function pageLabels(
  n: Named,
  blocks: readonly ViewBlock[],
  anchors: readonly (AnchorId | undefined)[],
  drawn: ReadonlyMap<AnchorId, number>,
): (string | null | undefined)[] {
  const sects = sectionProps(n);
  const numbering =
    sects.length === 0 ? [numberingOf(n, undefined)] : sects.map((s) => numberingOf(n, s));
  let section = 0;
  let page: number | undefined;
  const at = blocks.map((b, i) => {
    // A section ends with the paragraph that holds its properties, which come before that paragraph's runs.
    while (section < sects.length - 1 && (sects[section] ?? 0) < tokenOf(b)) section++;
    const anchor = anchors[i];
    page = (anchor === undefined ? undefined : drawn.get(anchor)) ?? page;
    return { section, page };
  });
  const top = new Map<number, number>();
  let last = 0;
  for (const x of at)
    if (x.page !== undefined) {
      if (!top.has(x.page)) top.set(x.page, x.section);
      last = Math.max(last, x.page);
    }
  const count: number[] = [];
  let before = -1;
  for (let p = 1; p <= last; p++) {
    const s = p === 1 ? 0 : (top.get(p) ?? before);
    const next = (count[p - 1] ?? 0) + 1;
    count[p] = s === before ? next : starts(numbering[s], next);
    before = s;
  }
  return at.map((x) => {
    const nb = numbering[x.section];
    if (written(nb, 1) === null) return null;
    return x.page === undefined ? undefined : written(nb, count[x.page] ?? 0);
  });
}
