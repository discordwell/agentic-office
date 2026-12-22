// The PDF's pages as the sections of the Word file: a run of pages of one size and direction with its own page set-up,
// parted where its running heads change for good (head-slots.ts). A section break, which starts the next section on a
// new page, ends each but the last where the blocks pass from one section's pages to the next's.
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import { headRuns, NO_HEADS, type HeadRun } from "./head-slots.ts";
import { setupOf } from "./looks.ts";
import type { Unit } from "./read.ts";
import type { Strand } from "./strands.ts";
import type { PageSetup, WordBlock } from "./types.ts";

/** A section's page set-up, the PDF pages it holds, how wide they are, and what its header and footer show. */
export interface Section extends HeadRun {
  readonly setup: PageSetup;
  readonly width: number;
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

/** The blocks with a section break where one section's pages end, and each section in order, the last the end line's. */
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
    return runs.map(({ pages, slots }) => ({ pages, slots, setup, width }));
  });
  // Pages no block starts on, those a table goes on over, end no section of their own.
  const sections = all.filter((s) => s.pages.some((p) => held.has(p)));
  const sectionOf = new Map(sections.flatMap((s, k) => s.pages.map((p) => [p, k] as const)));
  const out: WordBlock[] = [];
  blocks.forEach((b, k) => {
    const prev = blocks[k - 1];
    const ended = prev === undefined ? undefined : sections[sectionOf.get(prev.page) ?? 0];
    if (prev === undefined || ended === undefined || sectionOf.get(b.page) === sectionOf.get(prev.page)) {
      out.push(b);
      return;
    }
    // The section break starts the page: a page break before as well would leave one empty.
    out.push({ k: "section", page: prev.page, setup: ended.setup }, { ...b, newPage: false });
  });
  const [head, ...rest] = sections;
  return { blocks: out, sections: [head ?? { pages: [], slots: NO_HEADS, setup: { ...setupOf(model, units) }, width: 612 }, ...rest] };
}
