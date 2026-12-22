// Pages read before they are asked. A reader of a whole file works on a page as long as PDFium's worker reads one: asked
// page by page, each waits while the other works, half the time of a long file. Told which pages come next, the worker
// goes on through them while the reader works on those it has.
import { setImmediate as turn } from "node:timers/promises";
import type { PageAnswer } from "./pdfium-jobs.ts";

export interface PagesAhead {
  /** Reads these pages in this order, before they are asked. */
  read(pages: readonly number[]): void;
  /** What was read ahead of a page, waited for where it still is; null for a page not read ahead, or not in time. */
  of(page: number): Promise<PageAnswer | null>;
  /** Reads no further and lets go of what was read. */
  stop(): void;
}

interface Waited {
  readonly answer: Promise<PageAnswer | null>;
  readonly settle: (read: PageAnswer | null) => void;
}

function waited(): Waited {
  const { promise, resolve } = Promise.withResolvers<PageAnswer | null>();
  return { answer: promise, settle: resolve };
}

/** `ask`: the first of these pages and as many more as it reads in one call. A page it fails at is asked by itself. */
export function pagesAhead(ask: (pages: readonly number[]) => Promise<readonly PageAnswer[]>): PagesAhead {
  const known = new Map<number, Waited>();
  let stopped = false;
  const through = async (pages: readonly number[]): Promise<void> => {
    for (let left = pages; left.length > 0; ) {
      const got = stopped ? [] : await ask(left).catch(() => []);
      for (const [k, page] of left.entries())
        if (k < got.length || got.length === 0) known.get(page)?.settle(got[k] ?? null);
      left = got.length === 0 ? [] : left.slice(got.length);
    }
  };
  return {
    read(pages) {
      const next = pages.filter((p) => !known.has(p));
      for (const page of next) known.set(page, waited());
      void through(next);
    },
    async of(page) {
      const asked = known.get(page);
      if (asked === undefined) return null;
      // The reader's own work holds this thread: the worker's answers come in, and its next pages go out, only here.
      await turn();
      return asked.answer;
    },
    stop() {
      stopped = true;
      for (const { settle } of known.values()) settle(null);
      known.clear();
    },
  };
}
