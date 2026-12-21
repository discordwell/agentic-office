// The PDF's runs of pages of one size and direction, each a section of the Word file with its own page set-up: a
// section break, which starts the next section on a new page, ends each run but the last where the blocks pass from
// one run's pages to the next's.
import type { PdfModel } from "../../core/pdf/read/index.ts";
import { setupOf } from "./looks.ts";
import type { Unit } from "./read.ts";
import type { PageSetup, WordBlock } from "./types.ts";

/** A section's page set-up and the PDF pages it holds. */
export interface Section {
  readonly pages: readonly number[];
  readonly setup: PageSetup;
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

/** The blocks with a section break where the pages change size, and each section in order, the last the end line's. */
export function sectioned(
  model: PdfModel,
  units: readonly Unit[],
  blocks: readonly WordBlock[],
  mirrored: boolean,
): { readonly blocks: readonly WordBlock[]; readonly sections: readonly [Section, ...Section[]] } {
  const runs = runsOf(model, units);
  const setup = (us: readonly Unit[]): PageSetup => ({ ...setupOf(model, us), ...(mirrored ? { mirrored } : {}) });
  const sections = runs.map((r): Section => ({ pages: [...new Set(r.map((u) => u.page))], setup: setup(r) }));
  const runOf = new Map(runs.flatMap((r, k) => r.map((u) => [u.page, k] as const)));
  const out: WordBlock[] = [];
  blocks.forEach((b, k) => {
    const prev = blocks[k - 1];
    const ended = prev === undefined ? undefined : sections[runOf.get(prev.page) ?? 0];
    if (prev === undefined || ended === undefined || runOf.get(b.page) === runOf.get(prev.page)) {
      out.push(b);
      return;
    }
    // The section break starts the page: a page break before as well would leave one empty.
    out.push({ k: "section", page: prev.page, setup: ended.setup }, { ...b, newPage: false });
  });
  const [head, ...rest] = sections;
  return { blocks: out, sections: [head ?? { pages: [], setup: setup(units) }, ...rest] };
}
