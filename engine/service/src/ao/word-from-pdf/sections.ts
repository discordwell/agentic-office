// The PDF's pages as the sections of the Word file: a run of pages of one size and direction with its own page set-up,
// parted where its running heads change for good (head-slots.ts). A section break, which starts the next section on a
// new page, ends each but the last where the blocks pass from one section's pages to the next's. Where text in columns
// starts or ends (lanes.ts) one more section break parts them in place, the page set-up and the running heads the same.
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { headRuns, NO_HEADS, type HeadRun } from "./head-slots.ts";
import { endsOf } from "./lanes.ts";
import { setupOf } from "./looks.ts";
import type { Unit } from "./read.ts";
import type { Strand } from "./strands.ts";
import type { InColumns, PageSetup, WordBlock } from "./types.ts";

/** A section's page set-up, the PDF pages it holds, how wide they are, and what its header and footer show. */
export interface Section extends HeadRun {
  readonly setup: PageSetup;
  readonly width: number;
  /** The columns its text is set in, a stretch after another, each a section of the Word file; null for none. */
  readonly flows: readonly (InColumns | null)[];
}

/** The units in runs of pages of one size, in reading order. */
function runsOf(model: PdfModel, units: readonly Unit[]): Unit[][] {
  const size = (u: Unit): string | undefined => model.pages[u.page - 1]?.size;
  const runs: Unit[][] = [];
  for (const u of units) {
    const run = runs.at(-1);
    const head = run?.[0];
    if (run !== undefined && head !== undefined && size(head) === size(u)) run.push(u);
    else runs.push([u]);
  }
  return runs;
}

/** The pages a section may start: those whose first block starts a page in the PDF, or is a heading. */
function freshPages(units: readonly Unit[], blocks: readonly WordBlock[]): Set<number> {
  const first = new Map<number, Unit>();
  for (const u of units) if (!first.has(u.page)) first.set(u.page, u);
  const heads = [...first].flatMap(([page, u]) => (u.k === "heading" ? [page] : []));
  return new Set([...heads, ...blocks.flatMap((b) => (b.newPage === true ? [b.page] : []))]);
}

/** Whether text in two of these goes on from one to the other in one section. */
const alike = (a: InColumns | null, b: InColumns | null): boolean =>
  a?.count === b?.count && Math.abs((a?.gap ?? 0) - (b?.gap ?? 0)) <= 6;

/** The pages that end in columns of one height, short of the page's foot: Word levels only columns a section ends in place under. */
function levelPages(units: readonly Unit[], model: PdfModel, sections: readonly Section[]): Set<number> {
  const last = new Map(units.map((u) => [u.page, u] as const));
  return new Set(
    [...last].flatMap(([n, u]) => {
      const page = model.pages[n - 1];
      const section = sections.find((s) => s.pages.includes(n));
      if (u.lane === null || page === undefined || section === undefined) return [];
      const foot = displaySize(page).h - section.setup.margins.bottom;
      const [first = 0, second = 0] = endsOf(units, u.lane.of);
      return second > 0 && foot - first > 3 * (u.lines[0]?.spans[0]?.size ?? 10) ? [n] : [];
    }),
  );
}

/** A section's page set-up with the columns of one of its stretches. */
export const setupIn = (s: Section, columns: InColumns | null): PageSetup => ({ ...s.setup, ...(columns === null ? {} : { columns: columns.count }) });

/**
 * The blocks with a section break where one section's pages end, or one number of columns does, and the columns of each
 * section's stretches. Columns that end level are ended in place: under them starts what comes next, or an empty line.
 */
function broken(
  blocks: readonly WordBlock[],
  sections: readonly Section[],
  level: ReadonlySet<number>,
): { readonly blocks: WordBlock[]; readonly flows: (InColumns | null)[][] } {
  const sectionOf = new Map(sections.flatMap((s, k) => s.pages.map((p) => [p, k] as const)));
  const flows: (InColumns | null)[][] = sections.map(() => []);
  const out: WordBlock[] = [];
  blocks.forEach((b, k) => {
    const prev = blocks[k - 1];
    const at = sectionOf.get(b.page) ?? 0;
    const columns = b.columns ?? null;
    if (prev === undefined) flows[at]?.push(columns);
    const was = prev === undefined ? at : (sectionOf.get(prev.page) ?? 0);
    const [ended, open] = [sections[was], flows[was]?.at(-1) ?? null];
    const levelled = open !== null && prev !== undefined && level.has(prev.page) && b.page !== prev.page;
    if (prev === undefined || ended === undefined || (was === at && alike(open, columns) && !(levelled && b.newPage === true))) {
      out.push(b);
      return;
    }
    const goesOn = was === at && (levelled || b.newPage !== true);
    flows[at]?.push(columns);
    // A break that starts the page: a page break before as well would leave one empty.
    out.push({ k: "section", page: prev.page, setup: setupIn(ended, open), goesOn }, goesOn ? b : { ...b, newPage: false });
  });
  const [last, end] = [blocks.at(-1), sections.at(-1)];
  const open = flows.at(-1)?.at(-1) ?? null;
  if (last !== undefined && end !== undefined && open !== null && level.has(last.page)) {
    out.push({ k: "section", page: last.page, setup: setupIn(end, open), goesOn: true }, { k: "empty", page: last.page });
    flows.at(-1)?.push(null);
  }
  return { blocks: out, flows };
}

/** The blocks with their section breaks, and each section in order, the last the end line's. */
export function sectioned(
  model: PdfModel,
  units: readonly Unit[],
  blocks: readonly WordBlock[],
  strands: readonly Strand[],
  mirrored: boolean,
): { readonly blocks: readonly WordBlock[]; readonly sections: readonly [Section, ...Section[]] } {
  const fresh = freshPages(units, blocks);
  const held = new Set(blocks.map((b) => b.page));
  const all = runsOf(model, units).flatMap((us): Section[] => {
    const setup: PageSetup = { ...setupOf(model, us), ...(mirrored ? { mirrored } : {}) };
    const page = model.pages[(us[0]?.page ?? 1) - 1];
    const width = page === undefined ? 612 : displaySize(page).w;
    const runs = headRuns([...new Set(us.map((u) => u.page))], fresh, strands);
    return runs.map(({ pages, slots }) => ({ pages, slots, setup, width, flows: [null] }));
  });
  // Pages no block starts on, those a table goes on over, end no section of their own.
  const sections = all.filter((s) => s.pages.some((p) => held.has(p)));
  const done = broken(blocks, sections, levelPages(units, model, sections));
  const [head, ...rest] = sections.map((s, k): Section => ({ ...s, flows: done.flows[k] ?? [null] }));
  const none: Section = { pages: [], slots: NO_HEADS, setup: { ...setupOf(model, units) }, width: 612, flows: [null] };
  return { blocks: done.blocks, sections: [head ?? none, ...rest] };
}
