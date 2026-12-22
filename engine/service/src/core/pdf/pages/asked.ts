// Which pages of a file are asked for, as people write them: `3`, `1-2, 5`, `1 to 2 and 5`, `4-` or `4-end`.

/** A run of pages by number; `to` null: to the file's last. */
export interface PageSpan {
  readonly from: number;
  readonly to: number | null;
}

const PART = /^(\d+)(?:\s*(?:[-–—]|to|through)\s*(?:(\d+)|(?:the\s+)?(?:end|last))?)?$/iu;

/** The runs the words after `page` or `pages` name, in their order; null when they are none. */
export function spansOf(words: string): readonly PageSpan[] | null {
  const parts = words.split(/\s*,\s*(?:and\s+)?|\s+and\s+|\s*&\s*/iu).map((p) => p.trim());
  const spans = parts.map((p) => {
    const m = PART.exec(p);
    if (m === null) return null;
    const from = Number(m[1]);
    const to = /^\d+$/u.test(p) ? from : m[2] === undefined ? null : Number(m[2]);
    return { from, to };
  });
  return spans.every((s) => s !== null) ? spans : null;
}

/** The pages of a file of `count` pages, in the order asked, or why it has not all of them. */
export function pagesIn(spans: readonly PageSpan[], count: number, name: string): number[] | string {
  const out: number[] = [];
  for (const { from, to } of spans) {
    if (from < 1 || (to !== null && to < from)) return "a span runs from its first page to its last, as `pages 2-5`";
    const last = to ?? Math.max(from, count);
    if (last > count) {
      const asked = from === last ? `page ${from} is` : `pages ${from}-${last} are`;
      return `${name} has ${count} ${count === 1 ? "page" : "pages"}, so ${asked} not in it`;
    }
    for (let page = from; page <= last; page++) out.push(page);
  }
  return out;
}
