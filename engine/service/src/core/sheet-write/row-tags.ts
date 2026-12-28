// Attributes of a worksheet part's <row> tags (ECMA-376 Part 1, 18.3.1.73 row) set on the rows it holds, and a <row>
// with no cells for each row it lacks, placed in row order. Every other character of the part is kept.
import { attrAt, attrRemoval, attrSplice, rowsFrom, rowsOf, sheetDataOf } from "../refs/sheet-xml.ts";
import { elementRange, escapeAttribute, tagName, TOKEN, type XmlSplice, type XmlTokens } from "../xml/index.ts";

type Row = ReturnType<typeof rowsOf>[number];
/** Attributes by name; null: the tag is to have none. */
export type RowAttrs = Readonly<Record<string, string | null>>;

/** A tag's attributes set: those it lacks in one insert, as two splices at one place may not share it. */
function heldSplices(t: XmlTokens, el: number, attrs: RowAttrs): XmlSplice[] {
  const out: XmlSplice[] = [];
  let fresh = null as XmlSplice | null;
  for (const [name, value] of Object.entries(attrs)) {
    const there = attrAt(t, el, name) !== null;
    if (value === null) out.push(...(there ? [attrRemoval(t, el, name)] : []).filter((x) => x !== null));
    else if (there) out.push(attrSplice(t, el, name, value));
    else {
      const s = attrSplice(t, el, name, value);
      fresh = fresh === null ? s : { ...fresh, text: `${fresh.text}${s.text}` };
    }
  }
  return fresh === null ? out : [...out, fresh];
}

const attrsText = (attrs: RowAttrs): string =>
  Object.entries(attrs)
    .flatMap(([name, v]) => (v === null ? [] : [` ${name}="${escapeAttribute(v, '"')}"`]))
    .join("");

const rowText = (n: number, attrs: RowAttrs, p: string): string => `<${p}row r="${n}"${attrsText(attrs)}/>`;

/** A <row> with no cells for each row that is not `held`, before the first of these below it, or at `end`. */
function freshSplices(
  t: XmlTokens,
  held: readonly Row[],
  end: number,
  fresh: readonly (readonly [number, RowAttrs])[],
  p: string,
): XmlSplice[] {
  const byOffset = new Map<number, string[]>();
  let k = 0;
  for (const [n, attrs] of fresh) {
    while (k < held.length && (held[k]?.row ?? 0) < n) k++;
    const next = held[k];
    const at = next === undefined ? end : (t.start[next.el] ?? end);
    const texts = byOffset.get(at);
    if (texts === undefined) byOffset.set(at, [rowText(n, attrs, p)]);
    else texts.push(rowText(n, attrs, p));
  }
  return [...byOffset].map(([at, texts]) => ({ from: at, to: at, text: texts.join("") }));
}

/** Each row's attributes set on its <row>, and a <row> with no cells for a row the part lacks that takes any. */
export function rowTagSplices(t: XmlTokens, rows: ReadonlyMap<number, RowAttrs>, p: string): XmlSplice[] {
  if (rows.size === 0) return [];
  const data = sheetDataOf(t);
  const [held, end] = [rowsOf(t, data), t.start[t.pair[data] ?? data] ?? 0];
  if (t.kind[data] !== TOKEN.empty) return tagsAmong(t, held, end, rows, p);
  const name = tagName(t, data);
  const fresh = freshOf([], rows);
  return fresh.length === 0 ? [] : [{ ...elementRange(t, data), text: `<${name}>${fresh.map(([n, attrs]) => rowText(n, attrs, p)).join("")}</${name}>` }];
}

/** The same for rows of one piece of a sheet, by its own tokens. */
export const pieceTagSplices = (t: XmlTokens, rows: ReadonlyMap<number, RowAttrs>, p: string): XmlSplice[] => tagsAmong(t, rowsFrom(t, 0, t.count), t.source.length, rows, p);

/** The rows that take attributes and are not there yet. */
function freshOf(held: readonly Row[], rows: ReadonlyMap<number, RowAttrs>): (readonly [number, RowAttrs])[] {
  const there = new Set(held.map((r) => r.row));
  return [...rows].filter(([n, attrs]) => !there.has(n) && Object.values(attrs).some((v) => v !== null)).toSorted(([a], [b]) => a - b);
}

function tagsAmong(t: XmlTokens, held: readonly Row[], end: number, rows: ReadonlyMap<number, RowAttrs>, p: string): XmlSplice[] {
  const fresh = freshOf(held, rows);
  return [
    ...held.flatMap((r) => {
      const attrs = rows.get(r.row);
      return attrs === undefined ? [] : heldSplices(t, r.el, attrs);
    }),
    ...(fresh.length === 0 ? [] : freshSplices(t, held, end, fresh, p)),
  ];
}
