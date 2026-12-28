// No word goes without a word: what one side has typed and neither took out stands in the file made, or a clash tells it.
// Values are counted over the whole workbook, whatever cells they are in, so nothing that the join does is taken on trust.
import { FORMULA, rowLines, type Line } from "../book-pairs/signs.ts";
import type { WorkbookModel } from "../sml/index.ts";

/** How many more cells hold each typed value in `b` than in `a`. A row that is the same in both is passed over. */
function moreIn(a: WorkbookModel, b: WorkbookModel): ReadonlyMap<string, number> {
  const out = new Map<string, number>();
  const put = (line: Line, by: number): void => {
    for (const sign of line.signs) if (sign !== FORMULA) out.set(sign, (out.get(sign) ?? 0) + by);
  };
  const others = new Map(a.sheets.map((s) => [s.key, rowLines(s)]));
  for (const s of b.sheets) {
    const [was, is] = [others.get(s.key) ?? [], rowLines(s)];
    others.delete(s.key);
    let k = 0;
    for (const line of is) {
      for (let old = was[k]; old !== undefined && old.n < line.n; old = was[++k]) put(old, -1);
      const old = was[k];
      if (old?.n === line.n) k++;
      if (old === line) continue;
      if (old?.n === line.n) put(old, -1);
      put(line, 1);
    }
    for (const old of was.slice(k)) put(old, -1);
  }
  for (const lines of others.values()) for (const line of lines) put(line, -1);
  return out;
}

export interface Lost {
  /** The values that a side has, that neither took out, and that the file made has nowhere: "tGig 1", "n24". */
  readonly words: readonly string[];
  /** Whether a text of `now` stands in no cell any more, so that the table of texts has one that nobody reads. */
  readonly texts: boolean;
}

export function lostIn({ base, theirs, now, made }: Readonly<Record<"base" | "theirs" | "now" | "made", WorkbookModel>>): Lost {
  const [did, meanwhile, done] = [moreIn(base, theirs), moreIn(base, now), moreIn(now, made)];
  const gone = new Set<string>();
  for (const [sign, n] of done) if (n < 0) gone.add(sign);
  for (const [sign, n] of did) if (n > 0 && (done.get(sign) ?? 0) <= 0) gone.add(sign);
  if (gone.size > 0) for (const s of made.sheets) for (const line of rowLines(s)) for (const sign of line.signs) gone.delete(sign);
  return {
    words: [...gone].filter((sign) => (did.get(sign) ?? 0) >= 0 && (meanwhile.get(sign) ?? 0) >= 0),
    texts: [...gone].some((sign) => sign.startsWith("t") && (done.get(sign) ?? 0) < 0),
  };
}
